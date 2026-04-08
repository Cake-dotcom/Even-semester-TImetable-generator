"""Core scheduling logic for generating timetables from Excel data."""
import pandas as pd
import random
from config import DAYS, TEACHING_SLOTS, LECTURE_DURATION, TUTORIAL_DURATION, LAB_DURATION, MINOR_DURATION
from config import PRE_MID, POST_MID, MINOR_SUBJECT, MINOR_CLASSES_PER_WEEK, DEPARTMENTS
from config import MINOR_SLOTS, LUNCH_SLOTS
from excel_loader import ExcelLoader


class ScheduleGenerator:
    """Generates weekly class schedules for semesters and departments from Excel data."""

    def __init__(self, data_frames):
        """Initialize ScheduleGenerator with data frames."""
        self.dfs = data_frames
        # Track global slots per semester to avoid clashes between departments in same semester
        self.semester_global_slots = {}
        # Track room occupancy per (semester, day, slot)
        self.room_occupancy = {}
        # Track detailed room bookings per (sem_key, day, slot) for conflict validation
        self.room_bookings = {}
        # Load classrooms (room_name, capacity) and classify by type
        self.classrooms = []
        self.lab_rooms = []
        self.software_lab_rooms = []
        self.hardware_lab_rooms = []
        self.nonlab_rooms = []
        self.c004_room = None  # Special room for combined classes only
        self.shared_rooms = set()

        try:
            cls_df = self.dfs.get('classroom')
            if cls_df is not None and not cls_df.empty:
                name_col = None
                cap_col = None
                type_col = None
                for col in cls_df.columns:
                    cl = str(col).lower()
                    if name_col is None and any(k in cl for k in ['room', 'class', 'hall', 'name']):
                        name_col = col
                    if cap_col is None and any(k in cl for k in ['cap', 'seats', 'capacity']):
                        cap_col = col
                    if type_col is None and any(k in cl for k in ['type', 'category', 'room type']):
                        type_col = col
                if name_col is None:
                    name_col = cls_df.columns[0]

                for _, row in cls_df.iterrows():
                    room_name = str(row.get(name_col, '')).strip()
                    try:
                        capacity = int(float(row.get(cap_col, 0))) if cap_col is not None else 0
                    except Exception:
                        capacity = 0
                    room_type = str(row.get(type_col, '')).strip().lower() if type_col is not None else ''

                    if room_name:
                        room_name_upper = room_name.upper()
                        if room_name_upper == 'C004':
                            self.c004_room = (room_name, capacity)
                            self.shared_rooms.add(room_name_upper)
                            continue

                        self.classrooms.append((room_name, capacity))

                        if 'lab' in room_type:
                            self.lab_rooms.append((room_name, capacity))
                            if 'software' in room_type or 'soft' in room_type:
                                self.software_lab_rooms.append((room_name, capacity))
                            if 'hardware' in room_type or 'hard' in room_type:
                                self.hardware_lab_rooms.append((room_name, capacity))
                        else:
                            self.nonlab_rooms.append((room_name, capacity))

                self.classrooms.sort(key=lambda x: (x[1], x[0]))
                self.lab_rooms.sort(key=lambda x: (x[1], x[0]))
                self.software_lab_rooms.sort(key=lambda x: (x[1], x[0]))
                self.hardware_lab_rooms.sort(key=lambda x: (x[1], x[0]))
                self.nonlab_rooms.sort(key=lambda x: (x[1], x[0]))

                print(f"Room configuration loaded:")
                print(f"  - C004 (Combined): {self.c004_room if self.c004_room else 'Not found'}")
                print(f"  - Normal classrooms: {len(self.nonlab_rooms)}")
                print(f"  - Software labs: {len(self.software_lab_rooms)}")
                print(f"  - Hardware labs: {len(self.hardware_lab_rooms)}")

        except Exception as e:
            print(f"Error loading classroom data: {e}")
            self.classrooms = []
            self.lab_rooms = []
            self.software_lab_rooms = []
            self.hardware_lab_rooms = []
            self.nonlab_rooms = []
            self.c004_room = None

        self.semester_minor_slots = {}
        self.semester_elective_slots = {}
        self.semester_elective_tutorial_slots = {}
        self.semester_combined_capacity = {}
        self.semester_combined_course_slots = {}
        self.global_combined_course_slots = {}
        self.scheduled_slots = {}
        self.scheduled_courses = {}
        # -----------------------------------------------------------------------
        # FIX 1 / FIX 3: actual_allocations is now the single source of truth.
        # It is initialised BEFORE any component of a course is scheduled, and
        # every scheduling helper increments it immediately after placing one
        # instance.  All retry loops check the counter before attempting.
        # -----------------------------------------------------------------------
        self.actual_allocations = {}
        self.assigned_rooms = {}
        self.assigned_lab_rooms = {}

    # ───────────────────────────────────────────────────────────────────────────
    # FIX 1 helper: safe initialiser — never overwrites an existing record.
    # ───────────────────────────────────────────────────────────────────────────
    def _init_allocation(self, semester_id, department, session, course_code):
        """Ensure an allocation record exists; never reset an existing one."""
        key = (semester_id, department, session, course_code)
        if key not in self.actual_allocations:
            self.actual_allocations[key] = {
                'lectures':  0,
                'tutorials': 0,
                'labs':      0,
                'combined_class': False,
                'room':      '',
                'lab_room':  '',
            }
        return key

    # ───────────────────────────────────────────────────────────────────────────
    # FIX 2 helper: check whether a component has already hit its target.
    # Returns True  → already at or above limit, caller must skip.
    # Returns False → still room to schedule another instance.
    # ───────────────────────────────────────────────────────────────────────────
    def _at_limit(self, key, component, required):
        """Return True if the component has already reached its required count."""
        return self.actual_allocations.get(key, {}).get(component, 0) >= required

    def _increment_allocation(self, key, component):
        """Increment the allocation counter for a component by 1."""
        if key in self.actual_allocations:
            self.actual_allocations[key][component] = \
                self.actual_allocations[key].get(component, 0) + 1

    # ───────────────────────────────────────────────────────────────────────────

    def _initialize_schedule(self):
        """Initialize an empty schedule with Days as rows and Time Slots as columns."""
        schedule = pd.DataFrame(index=DAYS, columns=TEACHING_SLOTS)

        for day in DAYS:
            for slot in TEACHING_SLOTS:
                schedule.loc[day, slot] = 'Free'

        for day in DAYS:
            for lunch_slot in LUNCH_SLOTS:
                if lunch_slot in schedule.columns:
                    schedule.loc[day, lunch_slot] = 'LUNCH BREAK'

        return schedule

    def _get_consecutive_slots(self, start_slot, duration):
        """Get consecutive time slots for a given duration."""
        try:
            start_index = TEACHING_SLOTS.index(start_slot)
            end_index = start_index + duration
            if end_index > len(TEACHING_SLOTS):
                return []
            return TEACHING_SLOTS[start_index:end_index]
        except ValueError:
            pass
        return []

    def _ends_at_thirty(self, slots):
        """Check if a sequence of slots ends at :30."""
        if not slots:
            return False
        last_slot = slots[-1]
        try:
            end_time = last_slot.split('-')[1]
            return end_time.endswith(':30')
        except (IndexError, AttributeError):
            return False

    def _get_preferred_start_slots(self, duration, regular_slots):
        """Return (preferred_slots, remaining_slots) where preferred end at :30."""
        preferred = []
        remaining = []

        for start_slot in regular_slots:
            slots = self._get_consecutive_slots(start_slot, duration)
            if len(slots) == duration and all(s in regular_slots for s in slots):
                if self._ends_at_thirty(slots):
                    preferred.append(start_slot)
                else:
                    remaining.append(start_slot)

        return preferred, remaining

    def _get_dept_from_global_key(self, dept_key):
        return dept_key.split('_')[0] if dept_key else ''

    def _departments_can_share_slots(self, dept_a, dept_b):
        """Sharing disabled — every department is independent."""
        return False

    def _is_time_slot_available_global(self, day, slots, department, session, semester_id):
        semester_key = f"sem_{semester_id}"

        if semester_key not in self.semester_global_slots:
            return True

        for slot in slots:
            for dept_key, used_slots in self.semester_global_slots[semester_key].items():
                if (day, slot) in used_slots:
                    dept_in_slot = dept_key.split('_')[0] if '_' in dept_key else dept_key
                    session_in_slot = dept_key.split('_')[1] if '_' in dept_key else ''

                    if self._departments_can_share_slots(department, dept_in_slot):
                        continue
                    if department == dept_in_slot and session != session_in_slot:
                        continue
                    if department != dept_in_slot:
                        continue
                    return False
        return True

    def _mark_slots_busy_global(self, day, slots, department, session, semester_id):
        key = f"{department}_{session}"
        semester_key = f"sem_{semester_id}"

        if semester_key not in self.semester_global_slots:
            self.semester_global_slots[semester_key] = {}

        if key not in self.semester_global_slots[semester_key]:
            self.semester_global_slots[semester_key][key] = set()

        for slot in slots:
            self.semester_global_slots[semester_key][key].add((day, slot))
            occ_key = (semester_key, day, slot)
            if occ_key not in self.room_occupancy:
                self.room_occupancy[occ_key] = set()

    def _is_time_slot_available_local(self, schedule, day, slots):
        """A slot is available only when it holds exactly 'Free'."""
        for slot in slots:
            if schedule.loc[day, slot] != 'Free':
                return False
        return True

    def _mark_slots_busy_local(self, schedule, day, slots, course_code, class_type):
        """Write to a slot only when it is still 'Free' — never stack courses."""
        suffix = ''
        if class_type == 'Lab':
            suffix = ' (Lab)'
        elif class_type == 'Tutorial':
            suffix = ' (Tut)'
        elif class_type == 'Minor':
            suffix = ' (Minor)'

        new_val = f"{course_code}{suffix}"
        for slot in slots:
            current_val = str(schedule.loc[day, slot])
            if current_val != 'Free':
                print(f"      WARNING: Slot {day} {slot} already occupied by "
                      f"'{current_val}', skipping '{new_val}'")
                continue
            schedule.loc[day, slot] = new_val

    def _log_room_booking(self, semester_id, day, slot, room_name, department, course_code, session):
        semester_key = f"sem_{semester_id}"
        slot_key = (day, slot)
        booking = {
            'room': room_name,
            'dept': department,
            'course': str(course_code).strip(),
            'session': session,
        }
        if semester_key not in self.room_bookings:
            self.room_bookings[semester_key] = {}
        if slot_key not in self.room_bookings[semester_key]:
            self.room_bookings[semester_key][slot_key] = []
        self.room_bookings[semester_key][slot_key].append(booking)

    def _assign_room(self, day, slot, course_code, department, session, semester_id,
                     is_lab=False, is_combined=False, required_capacity=0, slots=None):
        """Assign a room for a course at the specified slots."""
        semester_key = f"sem_{semester_id}"
        slot_sequence = slots if slots else [slot]

        def _room_available(room_name):
            for slot_label in slot_sequence:
                for exist_sem_id in [1, 3, 5, 7]:
                    cross_key = (f"sem_{exist_sem_id}", day, slot_label)
                    if cross_key in self.room_occupancy and room_name in self.room_occupancy[cross_key]:
                        return False
            return True

        def _mark_room_usage(room_name, target_allocation):
            for slot_label in slot_sequence:
                occ_key = (semester_key, day, slot_label)
                if occ_key not in self.room_occupancy:
                    self.room_occupancy[occ_key] = set()
                self.room_occupancy[occ_key].add(room_name)
                if not room_name or room_name.upper() not in self.shared_rooms:
                    self._log_room_booking(semester_id, day, slot_label, room_name, department, course_code, session)
                target_allocation.append((day, slot_label, room_name))

        if is_combined:
            if self.c004_room:
                room_name, room_capacity = self.c004_room
                if required_capacity > 0 and room_capacity < required_capacity:
                    print(f"      WARNING: C004 capacity ({room_capacity}) insufficient for "
                          f"combined class {course_code} ({required_capacity} students)")
                    return None
                allocation_key = (semester_id, department, session, course_code)
                if allocation_key not in self.assigned_rooms:
                    self.assigned_rooms[allocation_key] = []
                _mark_room_usage(room_name, self.assigned_rooms[allocation_key])
                print(f"      Assigned C004 for combined class {course_code} at {day} {slot}")
                return room_name
            else:
                print(f"      ERROR: C004 not found for combined class {course_code}")
                return None

        if is_lab:
            if department in ['CSE-A', 'CSE-B', 'CSE', 'DSAI']:
                available_rooms = self.software_lab_rooms.copy()
                lab_type = "software"
            elif department in ['ECE']:
                available_rooms = self.hardware_lab_rooms.copy()
                lab_type = "hardware"
            else:
                available_rooms = self.lab_rooms.copy()
                lab_type = "any"

            filtered_rooms = [(name, cap) for name, cap in available_rooms if _room_available(name)]
            available_rooms = filtered_rooms

            if required_capacity > 0:
                fitting_rooms = [(name, cap) for name, cap in available_rooms if cap >= required_capacity]
                if fitting_rooms:
                    fitting_rooms.sort(key=lambda x: x[1])
                    available_rooms = fitting_rooms

            if available_rooms:
                available_rooms.sort(key=lambda x: x[1])
                selected_room = available_rooms[0][0]
                allocation_key = (semester_id, department, session, course_code)
                if allocation_key not in self.assigned_lab_rooms:
                    self.assigned_lab_rooms[allocation_key] = []
                _mark_room_usage(selected_room, self.assigned_lab_rooms[allocation_key])
                print(f"      Assigned {lab_type} lab {selected_room} for {course_code} at {day} {slot}")
                return selected_room
            else:
                print(f"      WARNING: No {lab_type} lab available for {course_code} at {day} {slot}")
                return None

        available_rooms = [(name, cap) for name, cap in self.nonlab_rooms if name.upper() != 'C004']
        available_rooms = [(name, cap) for name, cap in available_rooms if _room_available(name)]

        if required_capacity > 0:
            fitting_rooms = [(name, cap) for name, cap in available_rooms if cap >= required_capacity]
            if fitting_rooms:
                fitting_rooms.sort(key=lambda x: x[1])
                available_rooms = fitting_rooms

        if available_rooms:
            available_rooms.sort(key=lambda x: x[1])
            selected_room = available_rooms[0][0]
            allocation_key = (semester_id, department, session, course_code)
            if allocation_key not in self.assigned_rooms:
                self.assigned_rooms[allocation_key] = []
            _mark_room_usage(selected_room, self.assigned_rooms[allocation_key])
            return selected_room

        return None

    # ───────────────────────────────────────────────────────────────────────────
    # Minor scheduling
    # ───────────────────────────────────────────────────────────────────────────
    def _schedule_minor_classes(self, schedule, department, session, semester_id):
        if int(semester_id) == 1:
            return
        scheduled = 0
        attempts = 0
        max_attempts = 200

        minor_starts = []
        for s in MINOR_SLOTS:
            seq = self._get_consecutive_slots(s, MINOR_DURATION)
            if len(seq) == MINOR_DURATION and all(x in MINOR_SLOTS for x in seq):
                minor_starts.append(s)

        if not minor_starts:
            return

        semester_key = f"sem_{semester_id}"
        if semester_key in self.semester_minor_slots:
            assigned = self.semester_minor_slots[semester_key]
            for day, start in assigned:
                slots = self._get_consecutive_slots(start, MINOR_DURATION)
                room_assigned = self._assign_room(day, start, MINOR_SUBJECT, department, session,
                                                  semester_id, is_lab=False, is_combined=False,
                                                  required_capacity=0, slots=slots)
                if room_assigned is not None:
                    self._mark_slots_busy_local(schedule, day, slots, MINOR_SUBJECT, 'Minor')
                    self._mark_slots_busy_global(day, slots, department, session, semester_id)
            return

        assigned = []
        while scheduled < MINOR_CLASSES_PER_WEEK and attempts < max_attempts:
            attempts += 1

            day = random.choice(DAYS)
            start = random.choice(minor_starts)
            slots = self._get_consecutive_slots(start, MINOR_DURATION)

            if (len(slots) == MINOR_DURATION
                    and self._is_time_slot_available_local(schedule, day, slots)
                    and self._is_time_slot_available_global(day, slots, department, session, semester_id)):

                room_assigned = self._assign_room(day, start, MINOR_SUBJECT, department, session,
                                                  semester_id, is_lab=False, is_combined=False,
                                                  required_capacity=0, slots=slots)
                if room_assigned is not None:
                    self._mark_slots_busy_local(schedule, day, slots, MINOR_SUBJECT, 'Minor')
                    self._mark_slots_busy_global(day, slots, department, session, semester_id)
                    assigned.append((day, start))
                    scheduled += 1

        if assigned:
            self.semester_minor_slots[semester_key] = assigned

    # ───────────────────────────────────────────────────────────────────────────
    # Combined-class helpers
    # ───────────────────────────────────────────────────────────────────────────
    def _find_combined_slots(self, schedule, component, duration, department, session,
                              semester_id, avoid_days=None):
        combined_slots = []
        attempts = 0
        max_attempts = 500
        avoid_days = set(avoid_days or [])
        regular_slots = [slot for slot in TEACHING_SLOTS if slot not in (MINOR_SLOTS + LUNCH_SLOTS)]

        preferred_starts, remaining_starts = self._get_preferred_start_slots(duration, regular_slots)
        all_possible_starts = preferred_starts + remaining_starts

        def _get_combined_group(dept_label):
            if dept_label in {'CSE-A', 'CSE-B'}:
                return 'CSE'
            if dept_label in {'DSAI', 'ECE'}:
                return 'DSAI_ECE'
            return None

        group_key = _get_combined_group(department)
        if not group_key:
            return combined_slots

        while attempts < max_attempts:
            attempts += 1
            day = random.choice([d for d in DAYS if d not in avoid_days])
            if not all_possible_starts:
                break
            start_slot = random.choice(all_possible_starts)
            slots = self._get_consecutive_slots(start_slot, duration)
            slots = [slot for slot in slots if slot in regular_slots]

            if len(slots) == duration:
                all_available = True
                for dept in DEPARTMENTS:
                    if _get_combined_group(dept) == group_key:
                        if not self._is_time_slot_available_local(schedule, day, slots):
                            all_available = False
                            break
                        if not self._is_time_slot_available_global(day, slots, dept, session, semester_id):
                            all_available = False
                            break

                if all_available:
                    combined_slots.append((day, start_slot))
                    break

        return combined_slots

    def _schedule_combined_class(self, schedule, course_code, component, duration, required_count,
                                  department, session, semester_id, avoid_days=None, required_capacity=0):
        scheduled_count = 0
        scheduled_slots = []
        assigned_rooms = []

        def _get_combined_group(dept_label):
            if dept_label in {'CSE-A', 'CSE-B'}:
                return 'CSE'
            if dept_label in {'DSAI', 'ECE'}:
                return 'DSAI_ECE'
            return None

        group_key = _get_combined_group(department)
        course_key = str(course_code).strip()
        is_lab = (component == 'Lab')

        if group_key:
            global_key = ('GLOBAL', group_key, course_key, component)
            assigned = self.global_combined_course_slots.get(global_key, [])

            if assigned and len(assigned) >= required_count:
                for day, start in assigned[:required_count]:
                    slots = self._get_consecutive_slots(start, duration)
                    self._mark_slots_busy_local(schedule, day, slots, course_code, component)
                    self._mark_slots_busy_global(day, slots, department, session, semester_id)
                    scheduled_slots.extend([(day, slot) for slot in slots])
                    room = self._assign_room(day, start, course_code, department, session, semester_id,
                                             is_lab=is_lab, is_combined=True,
                                             required_capacity=required_capacity, slots=slots)
                    if room:
                        assigned_rooms.append(room)
                    scheduled_count += 1
                return scheduled_count, scheduled_slots, assigned_rooms

            sem_key = (semester_id, course_key, component)
            assigned = self.semester_combined_course_slots.get(sem_key, [])

            if assigned and len(assigned) >= required_count:
                for day, start in assigned[:required_count]:
                    slots = self._get_consecutive_slots(start, duration)
                    self._mark_slots_busy_local(schedule, day, slots, course_code, component)
                    self._mark_slots_busy_global(day, slots, department, session, semester_id)
                    scheduled_slots.extend([(day, slot) for slot in slots])
                    room = self._assign_room(day, start, course_code, department, session, semester_id,
                                             is_lab=is_lab, is_combined=True,
                                             required_capacity=required_capacity, slots=slots)
                    if room:
                        assigned_rooms.append(room)
                    scheduled_count += 1
                return scheduled_count, scheduled_slots, assigned_rooms

        # -----------------------------------------------------------------------
        # FIX 4: hard-cap the inner retry loop to prevent infinite placement.
        # -----------------------------------------------------------------------
        inner_attempts = 0
        max_inner_attempts = 50
        while scheduled_count < required_count and inner_attempts < max_inner_attempts:
            inner_attempts += 1
            combined_slots = self._find_combined_slots(schedule, component, duration, department,
                                                       session, semester_id, avoid_days)
            if not combined_slots:
                break

            day, start_slot = combined_slots[0]
            slots = self._get_consecutive_slots(start_slot, duration)

            room = self._assign_room(day, start_slot, course_code, department, session, semester_id,
                                     is_lab=is_lab, is_combined=True,
                                     required_capacity=required_capacity, slots=slots)

            if room:
                for dept in DEPARTMENTS:
                    if _get_combined_group(dept) == group_key:
                        self._mark_slots_busy_global(day, slots, dept, session, semester_id)

                self._mark_slots_busy_local(schedule, day, slots, course_code, component)
                scheduled_slots.extend([(day, slot) for slot in slots])
                scheduled_count += 1
                assigned_rooms.append(room)

                if group_key:
                    global_key = ('GLOBAL', group_key, course_key, component)
                    if global_key not in self.global_combined_course_slots:
                        self.global_combined_course_slots[global_key] = []
                    self.global_combined_course_slots[global_key].append((day, start_slot))

                    sem_key = (semester_id, course_key, component)
                    if sem_key not in self.semester_combined_course_slots:
                        self.semester_combined_course_slots[sem_key] = []
                    self.semester_combined_course_slots[sem_key].append((day, start_slot))

        return scheduled_count, scheduled_slots, assigned_rooms

    # ───────────────────────────────────────────────────────────────────────────
    # Lecture scheduling
    # ───────────────────────────────────────────────────────────────────────────
    def _schedule_lectures(self, schedule, course_code, lectures_per_week, department, session,
                           semester_id, avoid_days=None, is_combined=False, is_elective=False,
                           is_minor=False, required_capacity=0):
        """Schedule lecture sessions.

        FIX 1/2/3: Checks the allocation counter before every placement and
        increments it immediately after — the loop therefore HARD-STOPS the
        moment the required count is reached, regardless of attempt count.
        """
        if lectures_per_week == 0:
            return []

        alloc_key = self._init_allocation(semester_id, department, session, course_code)

        # ── FIX 2: abort immediately if already at the limit ──
        if self._at_limit(alloc_key, 'lectures', lectures_per_week):
            print(f"      SKIP (already at limit): {course_code} lectures "
                  f"({self.actual_allocations[alloc_key]['lectures']}/{lectures_per_week})")
            return []

        scheduled_slots = []
        attempts = 0
        max_attempts = 2000
        used_days = set()
        avoid_days = set(avoid_days or [])
        regular_slots = [slot for slot in TEACHING_SLOTS if slot not in (MINOR_SLOTS + LUNCH_SLOTS)]

        if is_combined:
            scheduled_count, combined_slots, assigned_rooms = self._schedule_combined_class(
                schedule, course_code, 'Lecture', LECTURE_DURATION,
                lectures_per_week, department, session, semester_id, avoid_days, required_capacity,
            )
            for _ in range(scheduled_count):
                self._increment_allocation(alloc_key, 'lectures')
            if scheduled_count >= lectures_per_week:
                return combined_slots

        if is_elective:
            elective_slots = self._schedule_elective_classes(
                schedule, course_code, lectures_per_week, department, session,
                semester_id, avoid_days, required_capacity,
            )
            if elective_slots:
                count = len(elective_slots) // LECTURE_DURATION
                for _ in range(count):
                    self._increment_allocation(alloc_key, 'lectures')
                return elective_slots

        skip_room_assignment = is_elective or is_minor

        preferred_starts, remaining_starts = self._get_preferred_start_slots(LECTURE_DURATION, regular_slots)

        preferred_combinations = []
        remaining_combinations = []
        for day in DAYS:
            for start_slot in preferred_starts:
                slots = self._get_consecutive_slots(start_slot, LECTURE_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == LECTURE_DURATION:
                    preferred_combinations.append((day, start_slot, slots))
            for start_slot in remaining_starts:
                slots = self._get_consecutive_slots(start_slot, LECTURE_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == LECTURE_DURATION:
                    remaining_combinations.append((day, start_slot, slots))

        random.shuffle(preferred_combinations)
        random.shuffle(remaining_combinations)
        all_combinations = preferred_combinations + remaining_combinations

        # ── FIX 3/4: loop condition checks the allocation counter, not just slot count ──
        while (not self._at_limit(alloc_key, 'lectures', lectures_per_week)
               and attempts < max_attempts):
            attempts += 1

            available_combos = [c for c in all_combinations
                                if c[0] not in used_days and c[0] not in avoid_days]
            if not available_combos:
                available_combos = all_combinations
            if not available_combos:
                break

            day, start_slot, slots = random.choice(available_combos)

            if (self._is_time_slot_available_local(schedule, day, slots)
                    and self._is_time_slot_available_global(day, slots, department, session, semester_id)):

                room_available = True
                if not skip_room_assignment:
                    room = self._assign_room(day, start_slot, course_code, department, session,
                                             semester_id, is_lab=False, is_combined=False,
                                             required_capacity=required_capacity, slots=slots)
                    room_available = room is not None

                if room_available:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Lecture')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
                    # ── FIX 3: increment immediately after ONE successful placement ──
                    self._increment_allocation(alloc_key, 'lectures')
                    used_days.add(day)
                    avoid_days.add(day)
                    all_combinations = [c for c in all_combinations if c != (day, start_slot, slots)]

        placed = self.actual_allocations[alloc_key]['lectures']
        if placed < lectures_per_week:
            print(f"      WARNING: {course_code} — only placed {placed}/{lectures_per_week} "
                  f"lectures (attempts={attempts})")
        return scheduled_slots

    # ───────────────────────────────────────────────────────────────────────────
    # Elective scheduling
    # ───────────────────────────────────────────────────────────────────────────
    def _schedule_elective_classes(self, schedule, course_code, elective_per_week, department,
                                   session, semester_id, avoid_days=None, required_capacity=0):
        """Schedule elective classes at a common slot across all departments in a semester."""
        if elective_per_week == 0:
            return []

        scheduled_slots = []
        attempts = 0
        max_attempts = 1000
        semester_key = f"sem_{semester_id}"
        avoid_days = set(avoid_days or [])

        common_elective_key = (semester_key, 'ALL_ELECTIVES')
        elective_key = (semester_key, course_code)
        used_days = set()
        regular_slots = [slot for slot in TEACHING_SLOTS if slot not in (MINOR_SLOTS + LUNCH_SLOTS)]

        if common_elective_key in self.semester_elective_slots:
            assigned = self.semester_elective_slots[common_elective_key]
            print(f"      Using common elective slots for {course_code} (sem {semester_id})")
            for day, start in assigned:
                slots = self._get_consecutive_slots(start, LECTURE_DURATION)
                if day in avoid_days:
                    continue
                room_assigned = self._assign_room(day, start, course_code, department, session,
                                                  semester_id, required_capacity=required_capacity,
                                                  slots=slots)
                if room_assigned is not None:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Lecture')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
            self.semester_elective_slots[elective_key] = assigned
            return scheduled_slots

        if elective_key in self.semester_elective_slots:
            assigned = self.semester_elective_slots[elective_key]
            self.semester_elective_slots[common_elective_key] = assigned
            print(f"      Promoting elective slots for {course_code} to common (sem {semester_id})")
            for day, start in assigned:
                slots = self._get_consecutive_slots(start, LECTURE_DURATION)
                if day in avoid_days:
                    continue
                room_assigned = self._assign_room(day, start, course_code, department, session,
                                                  semester_id, required_capacity=required_capacity,
                                                  slots=slots)
                if room_assigned is not None:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Lecture')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
            return scheduled_slots

        preferred_starts, remaining_starts = self._get_preferred_start_slots(LECTURE_DURATION, regular_slots)

        preferred_combinations = []
        remaining_combinations = []
        for day in DAYS:
            for start_slot in preferred_starts:
                slots = self._get_consecutive_slots(start_slot, LECTURE_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == LECTURE_DURATION:
                    preferred_combinations.append((day, start_slot, slots))
            for start_slot in remaining_starts:
                slots = self._get_consecutive_slots(start_slot, LECTURE_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == LECTURE_DURATION:
                    remaining_combinations.append((day, start_slot, slots))

        random.shuffle(preferred_combinations)
        random.shuffle(remaining_combinations)
        all_combinations = preferred_combinations + remaining_combinations

        assigned = []
        scheduled = 0
        while scheduled < elective_per_week and attempts < max_attempts:
            attempts += 1
            available_combos = [c for c in all_combinations
                                if c[0] not in used_days and c[0] not in avoid_days]
            if not available_combos:
                available_combos = all_combinations
            if not available_combos:
                break

            day, start_slot, slots = random.choice(available_combos)

            if (self._is_time_slot_available_local(schedule, day, slots)
                    and self._is_time_slot_available_global(day, slots, department, session, semester_id)):

                room_assigned = self._assign_room(day, start_slot, course_code, department, session,
                                                  semester_id, required_capacity=required_capacity,
                                                  slots=slots)
                if room_assigned is not None:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Lecture')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
                    assigned.append((day, start_slot))
                    used_days.add(day)
                    avoid_days.add(day)
                    # ── FIX 4: hard stop — increment and break when limit reached ──
                    scheduled += 1

                all_combinations = [c for c in all_combinations if c != (day, start_slot, slots)]

        if assigned:
            self.semester_elective_slots[common_elective_key] = assigned
            self.semester_elective_slots[elective_key] = assigned
            print(f"      Assigned common elective slots for sem {semester_id}: {assigned}")

        scheduled_count = len(scheduled_slots) // LECTURE_DURATION
        if scheduled_count < elective_per_week:
            print(f"      WARNING: {course_code} — only {scheduled_count}/{elective_per_week} "
                  f"elective classes (attempts={attempts})")
        return scheduled_slots

    def _schedule_elective_tutorials(self, schedule, course_code, elective_tutorials_per_week,
                                     department, session, semester_id, avoid_days=None,
                                     required_capacity=0):
        """Schedule elective tutorials at a common slot across all departments in a semester."""
        if elective_tutorials_per_week == 0:
            return []

        scheduled_slots = []
        attempts = 0
        max_attempts = 1000
        semester_key = f"sem_{semester_id}"
        avoid_days = set(avoid_days or [])

        common_elective_tutorial_key = (semester_key, 'ALL_ELECTIVE_TUTORIALS')
        elective_tutorial_key = (semester_key, course_code, 'Tutorial')
        used_days = set()
        regular_slots = [slot for slot in TEACHING_SLOTS if slot not in (MINOR_SLOTS + LUNCH_SLOTS)]

        if common_elective_tutorial_key in self.semester_elective_tutorial_slots:
            assigned = self.semester_elective_tutorial_slots[common_elective_tutorial_key]
            print(f"      Using common elective tutorial slots for {course_code} (sem {semester_id})")
            for day, start in assigned:
                slots = self._get_consecutive_slots(start, TUTORIAL_DURATION)
                if day in avoid_days:
                    continue
                room_assigned = self._assign_room(day, start, course_code, department, session,
                                                  semester_id, required_capacity=required_capacity,
                                                  slots=slots)
                if room_assigned is not None:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Tutorial')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
            self.semester_elective_tutorial_slots[elective_tutorial_key] = assigned
            return scheduled_slots

        if elective_tutorial_key in self.semester_elective_tutorial_slots:
            assigned = self.semester_elective_tutorial_slots[elective_tutorial_key]
            self.semester_elective_tutorial_slots[common_elective_tutorial_key] = assigned
            print(f"      Promoting elective tutorial slots for {course_code} to common (sem {semester_id})")
            for day, start in assigned:
                slots = self._get_consecutive_slots(start, TUTORIAL_DURATION)
                if day in avoid_days:
                    continue
                room_assigned = self._assign_room(day, start, course_code, department, session,
                                                  semester_id, required_capacity=required_capacity,
                                                  slots=slots)
                if room_assigned is not None:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Tutorial')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
            return scheduled_slots

        preferred_starts, remaining_starts = self._get_preferred_start_slots(TUTORIAL_DURATION, regular_slots)

        preferred_combinations = []
        remaining_combinations = []
        for day in DAYS:
            for start_slot in preferred_starts:
                slots = self._get_consecutive_slots(start_slot, TUTORIAL_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == TUTORIAL_DURATION:
                    preferred_combinations.append((day, start_slot, slots))
            for start_slot in remaining_starts:
                slots = self._get_consecutive_slots(start_slot, TUTORIAL_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == TUTORIAL_DURATION:
                    remaining_combinations.append((day, start_slot, slots))

        random.shuffle(preferred_combinations)
        random.shuffle(remaining_combinations)
        all_combinations = preferred_combinations + remaining_combinations

        assigned = []
        scheduled = 0
        while scheduled < elective_tutorials_per_week and attempts < max_attempts:
            attempts += 1
            available_combos = [c for c in all_combinations
                                if c[0] not in used_days and c[0] not in avoid_days]
            if not available_combos:
                available_combos = all_combinations
            if not available_combos:
                break

            day, start_slot, slots = random.choice(available_combos)

            if (self._is_time_slot_available_local(schedule, day, slots)
                    and self._is_time_slot_available_global(day, slots, department, session, semester_id)):

                room_assigned = self._assign_room(day, start_slot, course_code, department, session,
                                                  semester_id, required_capacity=required_capacity,
                                                  slots=slots)
                if room_assigned is not None:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Tutorial')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
                    assigned.append((day, start_slot))
                    used_days.add(day)
                    avoid_days.add(day)
                    scheduled += 1

                all_combinations = [c for c in all_combinations if c != (day, start_slot, slots)]

        if assigned:
            self.semester_elective_tutorial_slots[common_elective_tutorial_key] = assigned
            self.semester_elective_tutorial_slots[elective_tutorial_key] = assigned
            print(f"      Assigned common elective tutorial slots for sem {semester_id}: {assigned}")

        scheduled_count = len(scheduled_slots) // TUTORIAL_DURATION
        if scheduled_count < elective_tutorials_per_week:
            print(f"      WARNING: {course_code} — only {scheduled_count}/{elective_tutorials_per_week} "
                  f"elective tutorials (attempts={attempts})")
        return scheduled_slots

    # ───────────────────────────────────────────────────────────────────────────
    # Tutorial scheduling
    # ───────────────────────────────────────────────────────────────────────────
    def _schedule_tutorials(self, schedule, course_code, tutorials_per_week, department, session,
                            semester_id, avoid_days=None, is_combined=False, is_elective=False,
                            is_minor=False, required_capacity=0):
        """Schedule tutorial sessions.

        Same allocation-guard pattern as _schedule_lectures.
        """
        if tutorials_per_week == 0:
            return []

        alloc_key = self._init_allocation(semester_id, department, session, course_code)

        if self._at_limit(alloc_key, 'tutorials', tutorials_per_week):
            print(f"      SKIP (already at limit): {course_code} tutorials "
                  f"({self.actual_allocations[alloc_key]['tutorials']}/{tutorials_per_week})")
            return []

        scheduled_slots = []
        attempts = 0
        max_attempts = 1000
        used_days = set()
        avoid_days = set(avoid_days or [])
        regular_slots = [slot for slot in TEACHING_SLOTS if slot not in (MINOR_SLOTS + LUNCH_SLOTS)]

        if is_combined:
            scheduled_count, combined_slots, assigned_rooms = self._schedule_combined_class(
                schedule, course_code, 'Tutorial', TUTORIAL_DURATION,
                tutorials_per_week, department, session, semester_id, avoid_days, required_capacity,
            )
            for _ in range(scheduled_count):
                self._increment_allocation(alloc_key, 'tutorials')
            if scheduled_count >= tutorials_per_week:
                return combined_slots

        if is_elective:
            elective_slots = self._schedule_elective_tutorials(
                schedule, course_code, tutorials_per_week, department, session,
                semester_id, avoid_days, required_capacity,
            )
            if elective_slots:
                count = len(elective_slots) // TUTORIAL_DURATION
                for _ in range(count):
                    self._increment_allocation(alloc_key, 'tutorials')
                return elective_slots

        skip_room_assignment = is_elective or is_minor

        preferred_starts, remaining_starts = self._get_preferred_start_slots(TUTORIAL_DURATION, regular_slots)

        preferred_combinations = []
        remaining_combinations = []
        for day in DAYS:
            for start_slot in preferred_starts:
                slots = self._get_consecutive_slots(start_slot, TUTORIAL_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == TUTORIAL_DURATION:
                    preferred_combinations.append((day, start_slot, slots))
            for start_slot in remaining_starts:
                slots = self._get_consecutive_slots(start_slot, TUTORIAL_DURATION)
                slots = [slot for slot in slots if slot in regular_slots]
                if len(slots) == TUTORIAL_DURATION:
                    remaining_combinations.append((day, start_slot, slots))

        random.shuffle(preferred_combinations)
        random.shuffle(remaining_combinations)
        all_combinations = preferred_combinations + remaining_combinations

        while (not self._at_limit(alloc_key, 'tutorials', tutorials_per_week)
               and attempts < max_attempts):
            attempts += 1

            available_combos = [c for c in all_combinations
                                if c[0] not in used_days and c[0] not in avoid_days]
            if not available_combos:
                available_combos = all_combinations
            if not available_combos:
                break

            day, start_slot, slots = random.choice(available_combos)

            if (self._is_time_slot_available_local(schedule, day, slots)
                    and self._is_time_slot_available_global(day, slots, department, session, semester_id)):

                room_available = True
                if not skip_room_assignment:
                    room = self._assign_room(day, start_slot, course_code, department, session,
                                             semester_id, is_lab=False, is_combined=False,
                                             required_capacity=required_capacity, slots=slots)
                    room_available = room is not None

                if room_available:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Tutorial')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
                    self._increment_allocation(alloc_key, 'tutorials')
                    used_days.add(day)
                    avoid_days.add(day)
                    all_combinations = [c for c in all_combinations if c != (day, start_slot, slots)]

        placed = self.actual_allocations[alloc_key]['tutorials']
        if placed < tutorials_per_week:
            print(f"      WARNING: {course_code} — only placed {placed}/{tutorials_per_week} "
                  f"tutorials (attempts={attempts})")
        return scheduled_slots

    # ───────────────────────────────────────────────────────────────────────────
    # Lab scheduling
    # ───────────────────────────────────────────────────────────────────────────
    def _schedule_labs(self, schedule, course_code, labs_per_week, department, session,
                       semester_id, avoid_days=None, is_combined=False, is_elective=False,
                       is_minor=False, required_capacity=0):
        """Schedule lab sessions.

        Same allocation-guard pattern as _schedule_lectures.
        """
        import math

        if labs_per_week == 0:
            return []

        alloc_key = self._init_allocation(semester_id, department, session, course_code)

        if self._at_limit(alloc_key, 'labs', labs_per_week):
            print(f"      SKIP (already at limit): {course_code} labs "
                  f"({self.actual_allocations[alloc_key]['labs']}/{labs_per_week})")
            return []

        scheduled_slots = []
        attempts = 0
        max_attempts = 1000
        used_days = set()
        avoid_days = set(avoid_days or [])
        regular_slots = [slot for slot in TEACHING_SLOTS if slot not in (MINOR_SLOTS + LUNCH_SLOTS)]

        if is_combined:
            scheduled_count, combined_slots, assigned_rooms = self._schedule_combined_class(
                schedule, course_code, 'Lab', LAB_DURATION,
                labs_per_week, department, session, semester_id, avoid_days, required_capacity,
            )
            for _ in range(scheduled_count):
                self._increment_allocation(alloc_key, 'labs')
            if scheduled_count >= labs_per_week:
                return combined_slots

        skip_room_assignment = is_elective or is_minor

        MAX_LAB_CAP = 40
        num_batches = 1
        if required_capacity > 0 and required_capacity > MAX_LAB_CAP:
            num_batches = math.ceil(required_capacity / MAX_LAB_CAP)

        if num_batches > 1:
            print(f"      BATCH SPLIT: {course_code} needs {num_batches} parallel lab rooms "
                  f"({required_capacity} students / {MAX_LAB_CAP} cap per lab)")

        preferred_starts, remaining_starts = self._get_preferred_start_slots(LAB_DURATION, regular_slots)

        preferred_combinations = []
        remaining_combinations = []
        for day in DAYS:
            for start_slot in preferred_starts:
                slots = self._get_consecutive_slots(start_slot, LAB_DURATION)
                if len(slots) == LAB_DURATION and all(s in regular_slots for s in slots):
                    preferred_combinations.append((day, start_slot, slots))
            for start_slot in remaining_starts:
                slots = self._get_consecutive_slots(start_slot, LAB_DURATION)
                if len(slots) == LAB_DURATION and all(s in regular_slots for s in slots):
                    remaining_combinations.append((day, start_slot, slots))

        random.shuffle(preferred_combinations)
        random.shuffle(remaining_combinations)
        all_combinations = preferred_combinations + remaining_combinations

        while (not self._at_limit(alloc_key, 'labs', labs_per_week)
               and attempts < max_attempts):
            attempts += 1

            available_combos = [c for c in all_combinations
                                if c[0] not in used_days and c[0] not in avoid_days]
            if not available_combos:
                available_combos = all_combinations
            if not available_combos:
                break

            day, start_slot, slots = random.choice(available_combos)

            if (self._is_time_slot_available_local(schedule, day, slots)
                    and self._is_time_slot_available_global(day, slots, department, session, semester_id)):

                rooms_ok = True
                if not skip_room_assignment:
                    assigned_batch_rooms = []
                    per_batch_cap = math.ceil(required_capacity / num_batches) if num_batches > 1 else required_capacity

                    for batch_idx in range(num_batches):
                        room = self._assign_room(
                            day, start_slot, course_code, department, session, semester_id,
                            is_lab=True, is_combined=False,
                            required_capacity=per_batch_cap, slots=slots,
                        )
                        if room is not None:
                            assigned_batch_rooms.append(room)
                        else:
                            rooms_ok = False
                            break

                    if rooms_ok and num_batches > 1:
                        print(f"      BATCH OK: {course_code} assigned {len(assigned_batch_rooms)} labs "
                              f"({', '.join(assigned_batch_rooms)}) at {day} {start_slot}")

                if rooms_ok:
                    for slot in slots:
                        self._mark_slots_busy_local(schedule, day, [slot], course_code, 'Lab')
                        self._mark_slots_busy_global(day, [slot], department, session, semester_id)
                        scheduled_slots.append((day, slot))
                    self._increment_allocation(alloc_key, 'labs')
                    used_days.add(day)
                    avoid_days.add(day)
                    all_combinations = [c for c in all_combinations if c != (day, start_slot, slots)]

        placed = self.actual_allocations[alloc_key]['labs']
        if placed < labs_per_week:
            print(f"      WARNING: {course_code} — only placed {placed}/{labs_per_week} "
                  f"labs (attempts={attempts})")
        return scheduled_slots

    # ───────────────────────────────────────────────────────────────────────────
    # Course-level dispatcher
    # ───────────────────────────────────────────────────────────────────────────
    def _schedule_course(self, schedule, course, department, session, semester_id):
        """Schedule all components of a course based on LTPSC with proper room allocation."""
        course_code = course['Course Code']

        total_L = course['Lectures_Per_Week']
        tutorials_per_week = course['Tutorials_Per_Week']
        labs_per_week = course['Labs_Per_Week']

        # ✅ Safety check (important)
        if tutorials_per_week > total_L:
            tutorials_per_week = total_L

        # ✅ Correct interpretation of LTPSC
        lectures_per_week = max(0, total_L - tutorials_per_week)

        elective_flag = False
        for colname in ['Elective (Yes/No)', 'Elective', 'Is Elective', 'Is_Elective']:
            if colname in course.index:
                elective_flag = str(course.get(colname, '')).upper() == 'YES'
                if elective_flag:
                    break
        course_code_str = str(course.get('Course Code', '')).upper()
        course_name_str = str(course.get('Course Name', '')).upper()
        if 'ELEC' in course_code_str or 'ELEC' in course_name_str:
            elective_flag = True
        if 'HSS' in course_code_str or 'HSS' in course_name_str:
            elective_flag = False

        is_minor_course = (MINOR_SUBJECT.upper() in course_code_str) or \
                          (MINOR_SUBJECT.upper() in course_name_str)

        combined_class_flag = False
        for colname in ['Combined Class', 'COMBINED CLASS', 'Combined Class ', 'COMBINED CLASS ']:
            if colname in course.index:
                combined_class_val = str(course.get(colname, '')).strip().upper()
                combined_class_flag = combined_class_val == 'YES'
                if combined_class_flag:
                    break

        registered_students = 0
        if 'Registered Students' in course.index:
            try:
                registered_students = int(float(course.get('Registered Students', 0)))
            except Exception:
                registered_students = 0

        if registered_students <= 0:
            registered_students = 120 if combined_class_flag else 60

        elective_status  = " [ELECTIVE]"  if elective_flag        else ""
        combined_status  = " [COMBINED]"  if combined_class_flag  else ""
        print(f"      Scheduling {course_code}{elective_status}{combined_status}: "
              f"L={lectures_per_week}, T={tutorials_per_week}, P={labs_per_week}, "
              f"Students={registered_students}")

        # ── FIX 1: Initialise allocation record BEFORE scheduling any component ──
        alloc_key = self._init_allocation(semester_id, department, session, course_code)

        # ── FIX 2: If this course was already fully scheduled (e.g. duplicate call),
        #           skip every component that has already hit its target. ──
        already_done = (
            self._at_limit(alloc_key, 'lectures',  lectures_per_week)
            and self._at_limit(alloc_key, 'tutorials', tutorials_per_week)
            and self._at_limit(alloc_key, 'labs',      labs_per_week)
        )
        if already_done:
            print(f"      SKIP (fully scheduled already): {course_code}")
            return {'lectures': lectures_per_week, 'tutorials': tutorials_per_week, 'labs': labs_per_week}

        # Tag as combined in allocation record for reference
        self.actual_allocations[alloc_key]['combined_class'] = combined_class_flag

        scoped_key = (semester_id, department, session, course_code)
        if scoped_key not in self.scheduled_courses:
            self.scheduled_courses[scoped_key] = set()

        avoid_days = set()
        all_scheduled_slots = []

        if lectures_per_week > 0:
            lecture_slots = self._schedule_lectures(
                schedule, course_code, lectures_per_week, department, session, semester_id,
                avoid_days, is_combined=combined_class_flag, is_elective=elective_flag,
                is_minor=is_minor_course, required_capacity=registered_students,
            )
            all_scheduled_slots.extend(lecture_slots)

        if tutorials_per_week > 0:
            tutorial_slots = self._schedule_tutorials(
                schedule, course_code, tutorials_per_week, department, session, semester_id,
                avoid_days, is_combined=combined_class_flag, is_elective=elective_flag,
                is_minor=is_minor_course, required_capacity=registered_students,
            )
            all_scheduled_slots.extend(tutorial_slots)

        if labs_per_week > 0:
            lab_slots = self._schedule_labs(
                schedule, course_code, labs_per_week, department, session, semester_id,
                avoid_days, is_combined=combined_class_flag, is_elective=elective_flag,
                is_minor=is_minor_course, required_capacity=registered_students,
            )
            all_scheduled_slots.extend(lab_slots)

        # Persist room info into the allocation record
        if alloc_key in self.assigned_rooms:
            rooms = [r for _, _, r in self.assigned_rooms[alloc_key]]
            if rooms:
                self.actual_allocations[alloc_key]['room'] = rooms[0]
        if alloc_key in self.assigned_lab_rooms:
            rooms = [r for _, _, r in self.assigned_lab_rooms[alloc_key]]
            if rooms:
                self.actual_allocations[alloc_key]['lab_room'] = rooms[0]

        if scoped_key not in self.scheduled_slots:
            self.scheduled_slots[scoped_key] = []
        self.scheduled_slots[scoped_key].extend(all_scheduled_slots)

        for day, slot in all_scheduled_slots:
            self.scheduled_courses[scoped_key].add(day)

        return {
            'lectures':  self.actual_allocations[alloc_key]['lectures'],
            'tutorials': self.actual_allocations[alloc_key]['tutorials'],
            'labs':      self.actual_allocations[alloc_key]['labs'],
        }

    # ───────────────────────────────────────────────────────────────────────────
    # Department-level entry point
    # ───────────────────────────────────────────────────────────────────────────
    def generate_department_schedule(self, semester_id, department, session):
        """Generate a complete weekly schedule for a department and session."""
        print(f"\nGenerating schedule for {department} {session} (Semester {semester_id})")

        schedule = self._initialize_schedule()

        sem_courses = ExcelLoader.get_semester_courses(self.dfs, semester_id)
        if sem_courses.empty:
            print(f"WARNING: No courses found for semester {semester_id}")
            return schedule

        sem_courses = ExcelLoader.parse_ltpsc(sem_courses)
        if sem_courses.empty:
            print(f"WARNING: No valid courses after LTPSC parsing for semester {semester_id}")
            return schedule

        if 'Department' in sem_courses.columns:
            dept_mask = sem_courses['Department'].astype(str).str.contains(
                f"^{department}$", na=False, regex=True)
            dept_courses = sem_courses[dept_mask].copy()
        else:
            dept_courses = sem_courses.copy()

        if dept_courses.empty:
            print(f"WARNING: No courses found for {department} in semester {semester_id}")
            return schedule

        pre_mid_courses, post_mid_courses = ExcelLoader.divide_courses_by_session(
            dept_courses, department, all_sem_courses=sem_courses)

        session_courses = pre_mid_courses if session == PRE_MID else post_mid_courses

        if session_courses.empty:
            print(f"WARNING: No courses assigned to {department} {session} session")
            return schedule

        self._schedule_minor_classes(schedule, department, session, semester_id)

        course_priority = []
        regular_courses = []

        for _, course in session_courses.iterrows():
            combined_class_flag = False
            for colname in ['Combined Class', 'COMBINED CLASS', 'Combined Class ', 'COMBINED CLASS ']:
                if colname in course.index:
                    combined_class_val = str(course.get(colname, '')).strip().upper()
                    combined_class_flag = combined_class_val == 'YES'
                    break

            elective_flag = False
            for colname in ['Elective (Yes/No)', 'Elective', 'Is Elective', 'Is_Elective']:
                if colname in course.index:
                    elective_flag = str(course.get(colname, '')).upper() == 'YES'
                    if elective_flag:
                        break
            course_code_str = str(course.get('Course Code', '')).upper()
            course_name_str = str(course.get('Course Name', '')).upper()
            if 'ELEC' in course_code_str or 'ELEC' in course_name_str:
                elective_flag = True
            if 'HSS' in course_code_str or 'HSS' in course_name_str:
                elective_flag = False

            if combined_class_flag or elective_flag:
                course_priority.append(course)
            else:
                regular_courses.append(course)

        print(f"  Scheduling {len(course_priority)} priority courses (combined/electives)...")
        for course in course_priority:
            self._schedule_course(schedule, course, department, session, semester_id)

        print(f"  Scheduling {len(regular_courses)} regular courses...")
        for course in regular_courses:
            self._schedule_course(schedule, course, department, session, semester_id)

        # Room annotation pass — one entry per cell (FIX 2 guarantees single occupancy)
        for day in schedule.index:
            for slot in schedule.columns:
                val = str(schedule.loc[day, slot])
                if val in ('Free', 'LUNCH BREAK', '-', ''):
                    continue

                course_code_cell = val.split(' (')[0].strip()
                allocation_key = (semester_id, department, session, course_code_cell)

                found_rooms = []
                if '(Lab)' in val:
                    if allocation_key in self.assigned_lab_rooms:
                        found_rooms = list(set(
                            r for d, s, r in self.assigned_lab_rooms[allocation_key]
                            if d == day and s == slot
                        ))
                else:
                    if allocation_key in self.assigned_rooms:
                        found_rooms = list(set(
                            r for d, s, r in self.assigned_rooms[allocation_key]
                            if d == day and s == slot
                        ))

                if found_rooms:
                    room_str = ",".join(sorted(found_rooms))
                    schedule.loc[day, slot] = f"{val}\n[{room_str}]"

        print(f"Schedule generated for {department} {session}")
        return schedule

    # ───────────────────────────────────────────────────────────────────────────
    # Public helpers
    # ───────────────────────────────────────────────────────────────────────────
    def get_actual_allocations(self, semester_id, department, session, course_code):
        """Get actual number of classes allocated for a course."""
        allocation_key = (semester_id, department, session, course_code)
        return self.actual_allocations.get(allocation_key, {
            'lectures':      0,
            'tutorials':     0,
            'labs':          0,
            'combined_class': False,
            'room':          '',
            'lab_room':      '',
        })

    def validate_room_conflicts(self):
        """Validate room allocation conflicts across all schedules."""
        conflicts = []

        for semester_key, semester_data in self.room_bookings.items():
            for (day, slot), bookings in semester_data.items():
                if len(bookings) > 1:
                    conflict = {
                        'semester': semester_key,
                        'day':      day,
                        'slot':     slot,
                        'room':     bookings[0]['room'],
                        'entries':  [(b['dept'], b['course'], b['session']) for b in bookings],
                    }
                    conflicts.append(conflict)

        return conflicts