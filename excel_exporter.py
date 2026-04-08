"""Excel export utilities — Enhanced UI (merged cells, rich colours, borders, freeze)."""

import re
import pandas as pd
from config import DEPARTMENTS, TARGET_SEMESTERS, PRE_MID, POST_MID
from file_manager import FileManager
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter


# ─────────────────────────────────────────────────────────────────────────────
# DESIGN TOKENS  —  Timetable sheets
# ─────────────────────────────────────────────────────────────────────────────

HEADER_BG        = "1F3864"
HEADER_FG        = "FFFFFF"

DAY_BG           = "2E5090"
DAY_FG           = "FFFFFF"

FILL_LECTURE     = "DDEEFF"
FILL_LAB         = "FFD6D6"
FILL_TUTORIAL    = "D6F5D6"
FILL_MINOR       = "FFE8CC"
FILL_ELECTIVE    = "EBD9F5"
FILL_LUNCH       = "E8E8E8"
FILL_FREE        = "FAFAFA"

TITLE_BG         = "112255"
TITLE_FG         = "F0F4FF"

ROW_ALT_SHADE    = "F2F6FF"
BORDER_COLOR     = "B0B8CC"

# ─────────────────────────────────────────────────────────────────────────────
# DESIGN TOKENS  —  Exam sheets (premium palette)
# ─────────────────────────────────────────────────────────────────────────────

EXAM_TITLE_BG        = "0D1B4B"   # deep indigo
EXAM_TITLE_FG        = "E8EFFF"

EXAM_HEADER_BG       = "1F3864"   # navy (shared)
EXAM_HEADER_FG       = "FFFFFF"

EXAM_SUBHEADER_BG    = "2D4A8A"   # medium navy
EXAM_SUBHEADER_FG    = "FFFFFF"

EXAM_DATE_BG         = "3A5BA0"   # steel blue
EXAM_DATE_FG         = "FFFFFF"

EXAM_FN_BG           = "D6E8FF"   # soft sky blue  — Forenoon
EXAM_FN_ACCENT       = "4A7BC4"   # accent border colour for FN rows
EXAM_AN_BG           = "FFF0DC"   # warm peach     — Afternoon
EXAM_AN_ACCENT       = "D4813A"   # accent border colour for AN rows

EXAM_FN_CELL_BG      = "EBF4FF"   # lighter FN for course cells
EXAM_AN_CELL_BG      = "FFF7EE"   # lighter AN for course cells

EXAM_ROW_ALT         = "F5F8FF"
EXAM_BORDER          = "BBC8E0"

EXAM_WEEKEND_BG      = "F0F0F0"
EXAM_WEEKEND_FG      = "888888"


# ─────────────────────────────────────────────────────────────────────────────
# SHARED HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _side(style="thin", color=BORDER_COLOR):
    return Side(style=style, color=color)


def _thin_border(color=BORDER_COLOR):
    s = _side("thin", color)
    return Border(left=s, right=s, top=s, bottom=s)


def _medium_border(color="7B8CCC"):
    m = _side("medium", color)
    return Border(left=m, right=m, top=m, bottom=m)


def _thick_border(color="4A5FA0"):
    t = _side("medium", color)
    return Border(left=t, right=t, top=t, bottom=t)


def _fill(hex_color):
    return PatternFill(fill_type="solid", fgColor=hex_color)


def _font(color="000000", bold=False, size=10, italic=False, name="Segoe UI"):
    return Font(name=name, color=color, bold=bold, size=size, italic=italic)


def _align(horizontal="center", wrap=True, vertical="center"):
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap)


def _apply_outer_border(ws, min_row, max_row, min_col, max_col, color="2D4A8A"):
    """Draw a thick outer border around a rectangular range."""
    thick = _side("medium", color)
    thin  = _side("thin", EXAM_BORDER)

    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            left   = thick if c == min_col   else thin
            right  = thick if c == max_col   else thin
            top    = thick if r == min_row   else thin
            bottom = thick if r == max_row   else thin
            cell.border = Border(left=left, right=right, top=top, bottom=bottom)


# ─────────────────────────────────────────────────────────────────────────────
# TIMETABLE HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _classify_cell(value: str) -> str:
    v = str(value).upper()
    if not value or value in ("-", "FREE", ""):
        return "free"
    if "LUNCH" in v:
        return "lunch"
    if "LAB" in v or "L " in v or v.endswith("L"):
        return "lab"
    if "TUT" in v or "T " in v:
        return "tutorial"
    if "MINOR" in v or "MIN" in v:
        return "minor"
    if "ELEC" in v or "HSS" in v or "OE" in v:
        return "elective"
    return "lecture"


def _cell_fill(value: str):
    cat = _classify_cell(value)
    mapping = {
        "lecture":  FILL_LECTURE,
        "lab":      FILL_LAB,
        "tutorial": FILL_TUTORIAL,
        "minor":    FILL_MINOR,
        "elective": FILL_ELECTIVE,
        "lunch":    FILL_LUNCH,
        "free":     FILL_FREE,
    }
    return _fill(mapping.get(cat, FILL_LECTURE))


def _format_cell_text(value: str) -> str:
    if not value or value in ("-", "Free", "FREE"):
        return ""
    if "LUNCH" in str(value).upper():
        return "🍽  LUNCH BREAK"
    parts = str(value).split("\n---\n")
    formatted = []
    for part in parts:
        part = part.strip()
        room = ""
        m = re.search(r"[\[\(]([^\]\)]+)[\]\)]", part)
        if m:
            room = m.group(1)
            part = re.sub(r"\s*[\[\(][^\]\)]+[\]\)]", "", part).strip()
        if room:
            formatted.append(f"{part}\nRoom: {room}")
        else:
            formatted.append(part)
    return "\n──\n".join(formatted)


# ─────────────────────────────────────────────────────────────────────────────
# EXAM SHEET HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _exam_thin_border():
    s = _side("thin", EXAM_BORDER)
    return Border(left=s, right=s, top=s, bottom=s)


def _exam_fn_border():
    """Distinctive left-accent border for FN rows."""
    return Border(
        left=_side("medium", EXAM_FN_ACCENT),
        right=_side("thin",  EXAM_BORDER),
        top=_side("thin",    EXAM_BORDER),
        bottom=_side("thin", EXAM_BORDER),
    )


def _exam_an_border():
    """Distinctive left-accent border for AN rows."""
    return Border(
        left=_side("medium", EXAM_AN_ACCENT),
        right=_side("thin",  EXAM_BORDER),
        top=_side("thin",    EXAM_BORDER),
        bottom=_side("thin", EXAM_BORDER),
    )


def _write_exam_title_banner(ws, title: str, n_cols: int, row: int = 1):
    """
    Full-width premium title banner with gradient-like layered look.
    Returns the next available row.
    """
    # Row 1 — main title
    ws.row_dimensions[row].height = 38
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=n_cols)
    cell = ws.cell(row=row, column=1, value=f"  {title}")
    cell.fill      = _fill(EXAM_TITLE_BG)
    cell.font      = Font(name="Segoe UI", color=EXAM_TITLE_FG,
                          bold=True, size=16)
    cell.alignment = _align("center", wrap=False)
    cell.border    = _thick_border("1A2F6E")

    # Row 2 — thin accent strip
    accent_row = row + 1
    ws.row_dimensions[accent_row].height = 5
    ws.merge_cells(start_row=accent_row, start_column=1,
                   end_row=accent_row, end_column=n_cols)
    acc = ws.cell(row=accent_row, column=1, value="")
    acc.fill   = _fill("4A7BC4")
    acc.border = _thin_border("4A7BC4")

    return accent_row + 1  # first usable data row


def _write_exam_column_headers(ws, headers: list, row: int):
    """
    Write styled column header row. Returns next row.
    """
    ws.row_dimensions[row].height = 26
    for ci, hdr in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=ci, value=hdr)
        cell.fill      = _fill(EXAM_HEADER_BG)
        cell.font      = _font(color=EXAM_HEADER_FG, bold=True, size=9)
        cell.alignment = _align("center", wrap=False)
        cell.border    = _exam_thin_border()
    return row + 1


def _auto_col_width(ws, max_width: int = 32, min_width: int = 10):
    """Set column widths based on content length, with guardrails."""
    for col in ws.columns:
        best = min_width
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                # Multi-line values: measure longest line
                lines   = str(cell.value).split("\n")
                longest = max(len(ln) for ln in lines)
                best    = max(best, longest)
        ws.column_dimensions[col_letter].width = min(best + 3, max_width)


# ─────────────────────────────────────────────────────────────────────────────
# MAIN EXPORTER
# ─────────────────────────────────────────────────────────────────────────────

class ExcelExporter:
    def __init__(self, data_frames, schedule_generator):
        self.dfs          = data_frames
        self.schedule_gen = schedule_generator
        self.palette = [
            "FFCDD2", "F8BBD0", "E1BEE7", "D1C4E9", "C5CAE9",
            "BBDEFB", "B3E5FC", "B2EBF2", "B2DFDB", "C8E6C9",
            "DCEDC8", "F0F4C3", "FFF9C4", "FFECB3", "FFE0B2", "FFCCBC",
        ]
        self.color_map = {}

    # ── colour helpers (legacy) ────────────────────────────────────────────
    def _color_for(self, key):
        if key not in self.color_map:
            self.color_map[key] = self.palette[len(self.color_map) % len(self.palette)]
        return self.color_map[key]

    # ═════════════════════════════════════════════════════════════════════════
    # TIMETABLE RENDER ENGINE
    # ═════════════════════════════════════════════════════════════════════════

    def _render_timetable(self, ws, df, title: str = ""):
        n_rows, n_cols = df.shape
        ws.sheet_view.showGridLines = False

        # ── Title banner ──────────────────────────────────────────────────
        title_row = 1
        ws.row_dimensions[title_row].height = 34
        ws.merge_cells(start_row=title_row, start_column=1,
                       end_row=title_row, end_column=n_cols + 1)
        tc = ws.cell(row=title_row, column=1, value=f"  {title}")
        tc.fill      = _fill(TITLE_BG)
        tc.font      = _font(color=TITLE_FG, bold=True, size=14)
        tc.alignment = _align("left", wrap=False)
        tc.border    = _medium_border()

        # ── Column-header row ─────────────────────────────────────────────
        header_row = 2
        ws.row_dimensions[header_row].height = 28

        corner = ws.cell(row=header_row, column=1, value="DAY  ↓   TIME  →")
        corner.fill      = _fill(HEADER_BG)
        corner.font      = _font(color=HEADER_FG, bold=True, size=9)
        corner.alignment = _align("center", wrap=True)
        corner.border    = _thin_border()

        for c_idx, slot in enumerate(df.columns, start=2):
            cell = ws.cell(row=header_row, column=c_idx, value=slot)
            cell.fill      = _fill(HEADER_BG)
            cell.font      = _font(color=HEADER_FG, bold=True, size=9)
            cell.alignment = _align("center", wrap=False)
            cell.border    = _thin_border()

        # ── Data rows ─────────────────────────────────────────────────────
        for r_idx, day in enumerate(df.index):
            excel_row = r_idx + 3
            ws.row_dimensions[excel_row].height = 52

            day_cell = ws.cell(row=excel_row, column=1, value=day)
            day_cell.fill      = _fill(DAY_BG)
            day_cell.font      = _font(color=DAY_FG, bold=True, size=10)
            day_cell.alignment = _align("center", wrap=False)
            day_cell.border    = _thin_border()

            values = [str(df.iloc[r_idx, c]) for c in range(n_cols)]
            self._write_merged_row(ws, excel_row, values, df.columns)

        # ── Freeze & widths ───────────────────────────────────────────────
        ws.freeze_panes = "B3"
        ws.column_dimensions["A"].width = 14
        for c_idx in range(2, n_cols + 2):
            ws.column_dimensions[get_column_letter(c_idx)].width = 19

    def _write_merged_row(self, ws, excel_row: int, values: list, columns):
        n = len(values)
        c = 0
        while c < n:
            val = values[c]
            end = c + 1
            if val not in ("", "-", "Free", "FREE") and "LUNCH" not in val.upper():
                while end < n and values[end] == val:
                    end += 1

            excel_col_start = c + 2
            excel_col_end   = end + 1

            display_text = _format_cell_text(val)
            fill_style   = _cell_fill(val)
            is_lunch     = "LUNCH" in str(val).upper()
            is_free      = val in ("", "-", "Free", "FREE")

            if excel_col_end > excel_col_start:
                ws.merge_cells(
                    start_row=excel_row, start_column=excel_col_start,
                    end_row=excel_row,   end_column=excel_col_end
                )

            cell = ws.cell(row=excel_row, column=excel_col_start, value=display_text)
            cell.fill      = fill_style
            cell.alignment = _align("center", wrap=True)
            cell.border    = _thin_border()

            if is_lunch:
                cell.font = _font(color="555555", bold=True, size=9, italic=True)
            elif is_free:
                cell.font = _font(color="AAAAAA", size=9)
            else:
                cell.font = _font(color="1A1A2E", bold=(end - c > 1), size=9)

            c = end

    # ── Faculty mapping table ──────────────────────────────────────────────
    def _write_faculty_mapping(self, writer, sheet, df, semester, dept):
        if "course" not in self.dfs:
            return
        course_df = self.dfs["course"]
        if not {"Course Code", "Instructor", "Semester", "Department"}.issubset(
            course_df.columns
        ):
            return

        used = set()
        for v in df.values.flatten():
            if v and v not in ["-", "Free"] and not str(v).upper().startswith("LUNCH"):
                for parallel_part in str(v).split("\n---\n"):
                    clean_code = re.sub(r"\s*[\[\(][^\]\)]+[\]\)]", "", parallel_part)
                    clean_code = clean_code.split()[0].strip() if clean_code.split() else ""
                    if clean_code:
                        used.add(clean_code)

        if not used:
            return

        course_df["Semester"] = pd.to_numeric(course_df["Semester"], errors="coerce")
        mapping = course_df[
            (course_df["Semester"] == semester)
            & (course_df["Course Code"].isin(used))
        ][["Course Code", "Course Name", "Instructor"]].drop_duplicates(
            subset=["Course Code"]
        )

        if mapping.empty:
            return

        ws = writer.sheets[sheet]
        n_data_rows    = len(df) + 3
        start_excel_row = n_data_rows + 3

        section_hdr = ws.cell(row=start_excel_row - 1, column=1,
                               value="  FACULTY – COURSE MAPPING")
        section_hdr.fill      = _fill("2E5090")
        section_hdr.font      = _font(color="FFFFFF", bold=True, size=10)
        section_hdr.alignment = _align("left", wrap=False)
        section_hdr.border    = _thin_border()
        ws.merge_cells(start_row=start_excel_row - 1, start_column=1,
                       end_row=start_excel_row - 1, end_column=4)

        for ci, hdr in enumerate(["Course Code", "Course Name", "Instructor"], start=1):
            c = ws.cell(row=start_excel_row, column=ci, value=hdr)
            c.fill      = _fill(HEADER_BG)
            c.font      = _font(color=HEADER_FG, bold=True, size=9)
            c.alignment = _align()
            c.border    = _thin_border()

        for ri, (_, row) in enumerate(mapping.iterrows(), start=start_excel_row + 1):
            for ci, col in enumerate(["Course Code", "Course Name", "Instructor"],
                                     start=1):
                val  = row.get(col, "")
                cell = ws.cell(row=ri, column=ci, value=str(val))
                cell.fill      = _fill("EEF2FF" if ri % 2 == 0 else "FAFBFF")
                cell.font      = _font(size=9)
                cell.alignment = _align("left", wrap=True)
                cell.border    = _thin_border()

    # ── Legend sheet ──────────────────────────────────────────────────────
    def _write_legend_sheet(self, writer):
        legend_data = [
            ("Lecture / Theory",  FILL_LECTURE,  "Regular lecture session"),
            ("Lab Session",       FILL_LAB,       "Laboratory / practical class"),
            ("Tutorial",          FILL_TUTORIAL,  "Tutorial or problem-solving session"),
            ("Minor / Elective",  FILL_MINOR,     "Open elective / minor course"),
            ("HSS / OE Elective", FILL_ELECTIVE,  "Humanities, Social Science or OE"),
            ("Lunch Break",       FILL_LUNCH,     "Lunch / mid-day break"),
            ("Free Slot",         FILL_FREE,       "No class scheduled"),
        ]

        ws = writer.book.create_sheet("Legend")
        ws.merge_cells("A1:C1")
        t = ws.cell(row=1, column=1, value="  TIMETABLE COLOUR LEGEND")
        t.fill      = _fill(TITLE_BG)
        t.font      = _font(color=TITLE_FG, bold=True, size=12)
        t.alignment = _align("left", wrap=False)
        t.border    = _thin_border()
        ws.row_dimensions[1].height = 28

        for ci, hdr in enumerate(["Type", "Colour", "Description"], start=1):
            c = ws.cell(row=2, column=ci, value=hdr)
            c.fill      = _fill(HEADER_BG)
            c.font      = _font(color=HEADER_FG, bold=True, size=9)
            c.alignment = _align()
            c.border    = _thin_border()

        for ri, (name, color, desc) in enumerate(legend_data, start=3):
            ws.cell(row=ri, column=1, value=name).fill  = _fill(color)
            ws.cell(row=ri, column=1).font              = _font(size=9)
            ws.cell(row=ri, column=1).alignment         = _align("left")
            ws.cell(row=ri, column=1).border            = _thin_border()

            swatch       = ws.cell(row=ri, column=2, value="")
            swatch.fill  = _fill(color)
            swatch.border = _thin_border()

            desc_cell           = ws.cell(row=ri, column=3, value=desc)
            desc_cell.font      = _font(size=9)
            desc_cell.alignment = _align("left")
            desc_cell.border    = _thin_border()
            desc_cell.fill      = _fill("F8F9FF")

        ws.column_dimensions["A"].width = 24
        ws.column_dimensions["B"].width = 12
        ws.column_dimensions["C"].width = 40
        ws.sheet_view.showGridLines     = False

    # ═════════════════════════════════════════════════════════════════════════
    # EXAM TIMETABLE  —  private helpers
    # ═════════════════════════════════════════════════════════════════════════

    def _create_exam_sheet(self, exam_data: list) -> pd.DataFrame:
        """
        Build a wide-format DataFrame for the exam timetable.

        exam_data  : list of dicts with keys
                     { 'date': datetime, 'day': str,
                       'fn_courses': [...], 'an_courses': [...] }
        Returns a DataFrame where each column is one exam date and rows are
        fixed labels: ['Day', 'Date', 'FN: 9:00 – 12:00', <courses...>,
                        'AN: 2:00 – 5:00',  <courses...>].
        """
        rows_fn = []
        rows_an = []
        col_labels = []

        for entry in exam_data:
            # ▸ Improvement #5: '15 Apr 2026' format
            col_labels.append(entry["date"].strftime("%d %b %Y"))
            rows_fn.append("\n".join(entry.get("fn_courses", [])))
            rows_an.append("\n".join(entry.get("an_courses", [])))

        days  = [e["day"]                        for e in exam_data]
        dates = [e["date"].strftime("%d %b %Y")  for e in exam_data]

        df = pd.DataFrame({
            "Label": ["Day", "Date", "FN: 9:00 AM – 12:00 PM", "AN: 2:00 PM – 5:00 PM"],
        })
        for i, label in enumerate(col_labels):
            df[label] = [days[i], dates[i], rows_fn[i], rows_an[i]]

        df = df.set_index("Label")
        return df

    def _format_exam_worksheet(self, worksheet, exam_type: str = ""):
        """
        Apply full premium styling to an exam timetable worksheet.
        All 8 improvements are applied here.
        """
        # ── Improvement #1: colour fills ──────────────────────────────────
        FN_COLOR     = _fill(EXAM_FN_BG)
        AN_COLOR     = _fill(EXAM_AN_BG)
        FN_CELL      = _fill(EXAM_FN_CELL_BG)
        AN_CELL      = _fill(EXAM_AN_CELL_BG)
        HEADER_COLOR = _fill(EXAM_HEADER_BG)
        DATE_COLOR   = _fill(EXAM_DATE_BG)
        TITLE_COLOR  = _fill(EXAM_TITLE_BG)
        WKND_FILL    = _fill(EXAM_WEEKEND_BG)

        # ── Fonts ──────────────────────────────────────────────────────────
        title_font   = Font(name="Segoe UI", color=EXAM_TITLE_FG, bold=True, size=16)
        header_font  = Font(name="Segoe UI", color=EXAM_HEADER_FG, bold=True, size=10)
        section_font = Font(name="Segoe UI", color="FFFFFF", bold=True, size=10)
        day_font     = Font(name="Segoe UI", color=EXAM_HEADER_FG, bold=True, size=10)
        date_font    = Font(name="Segoe UI", color="FFFFFF", bold=True, size=9)
        course_font  = Font(name="Segoe UI", color="1A1A2E", size=9)
        wknd_font    = Font(name="Segoe UI", color=EXAM_WEEKEND_FG, italic=True, size=9)

        # ── Alignments ────────────────────────────────────────────────────
        center_align = Alignment(horizontal="center", vertical="center",
                                 wrap_text=True)
        left_align   = Alignment(horizontal="left",   vertical="center",
                                 wrap_text=True)

        # ── Improvement #4: universal thin border ─────────────────────────
        thin_b = _exam_thin_border()

        max_col = worksheet.max_column
        max_row = worksheet.max_row

        for row_idx, row in enumerate(worksheet.iter_rows(), start=1):
            for col_idx, cell in enumerate(row, start=1):
                cell_value = str(cell.value) if cell.value is not None else ""

                # Apply thin border to every cell first
                cell.border = thin_b

                # ── Title banner row (row 1 after insert) ─────────────────
                if row_idx == 1:
                    cell.fill      = TITLE_COLOR
                    cell.font      = title_font
                    cell.alignment = center_align

                # ── Improvement #2: Day row ────────────────────────────────
                elif row_idx == 3 and col_idx > 1:
                    cell.fill      = HEADER_COLOR
                    cell.font      = day_font
                    cell.alignment = center_align

                # ── Improvement #2: Date row ───────────────────────────────
                elif row_idx == 4 and col_idx > 1:
                    cell.fill      = DATE_COLOR
                    cell.font      = date_font
                    cell.alignment = center_align
                    worksheet.row_dimensions[row_idx].height = 22

                # ── Improvement #1: FN label & Improvement #3: FN courses ─
                elif row_idx == 5 and col_idx == 1:
                    # Row label column
                    cell.fill      = _fill(EXAM_FN_ACCENT)
                    cell.font      = section_font
                    cell.alignment = left_align
                    cell.border    = _exam_fn_border()

                elif row_idx == 5 and col_idx > 1:
                    # ▸ Improvement #3: color course cells by session
                    cell.fill      = FN_CELL
                    cell.font      = course_font
                    cell.alignment = center_align
                    cell.border    = _exam_fn_border()
                    if cell_value:
                        lines = len(cell_value.split("\n"))
                        worksheet.row_dimensions[row_idx].height = max(36, 18 * lines)

                # ── AN label ─────────────────────────────────────────────
                elif row_idx == 6 and col_idx == 1:
                    cell.fill      = _fill(EXAM_AN_ACCENT)
                    cell.font      = section_font
                    cell.alignment = left_align
                    cell.border    = _exam_an_border()

                elif row_idx == 6 and col_idx > 1:
                    cell.fill      = AN_CELL
                    cell.font      = course_font
                    cell.alignment = center_align
                    cell.border    = _exam_an_border()
                    if cell_value:
                        lines = len(cell_value.split("\n"))
                        worksheet.row_dimensions[row_idx].height = max(36, 18 * lines)

                # ── Row index label column (col 1, non-header) ────────────
                elif col_idx == 1:
                    cell.fill      = HEADER_COLOR
                    cell.font      = header_font
                    cell.alignment = left_align

                # ── Alternating row shading fallback ─────────────────────
                elif row_idx % 2 == 0:
                    cell.fill      = _fill(EXAM_ROW_ALT)
                    cell.alignment = center_align

                else:
                    cell.alignment = center_align

        # ── Improvement #8: auto column width ─────────────────────────────
        _auto_col_width(worksheet, max_width=30, min_width=12)
        worksheet.column_dimensions["A"].width = 28   # Label column wider

        # ── Row heights for fixed rows ─────────────────────────────────────
        worksheet.row_dimensions[1].height = 40   # Title
        worksheet.row_dimensions[2].height = 6    # Accent strip (if present)
        worksheet.row_dimensions[3].height = 24   # Day
        worksheet.row_dimensions[4].height = 22   # Date

        worksheet.sheet_view.showGridLines = False

    # ═════════════════════════════════════════════════════════════════════════
    # EXAM TIMETABLE  —  public export
    # ═════════════════════════════════════════════════════════════════════════

    def export_exam_timetable(self,
                               mid_sem_data: list,
                               end_sem_data: list,
                               academic_year: str = "Even Sem 2026"):
        """
        Generate a polished exam timetable workbook with 'mid sem' and
        'end sem' sheets.

        Parameters
        ----------
        mid_sem_data : list of dicts — same schema as _create_exam_sheet
        end_sem_data : list of dicts
        academic_year: str — used in the title banner
        """
        filename = FileManager.get_output_path("exam_timetable.xlsx")

        mid_df = self._create_exam_sheet(mid_sem_data)
        end_df = self._create_exam_sheet(end_sem_data)

        with pd.ExcelWriter(filename, engine="openpyxl") as w:
            # ── Write raw data ─────────────────────────────────────────────
            mid_df.to_excel(w, sheet_name="mid sem", index=True, header=True)
            end_df.to_excel(w, sheet_name="end sem", index=True, header=True)

            # ══════════════════════════════════════════════════════════════
            # MID-SEM sheet
            # ══════════════════════════════════════════════════════════════
            ws_mid = w.sheets["mid sem"]

            # ▸ Improvement #6: Insert title row
            ws_mid.insert_rows(1)
            n_cols_mid = mid_df.shape[1] + 1   # +1 for index col
            ws_mid.merge_cells(start_row=1, start_column=1,
                               end_row=1, end_column=n_cols_mid)

            t_mid = ws_mid.cell(row=1, column=1)
            t_mid.value     = f"  MID SEM EXAMINATION  —  {academic_year.upper()}"
            t_mid.font      = Font(name="Segoe UI", size=16, bold=True,
                                   color=EXAM_TITLE_FG)
            t_mid.fill      = _fill(EXAM_TITLE_BG)
            t_mid.alignment = Alignment(horizontal="center", vertical="center")
            t_mid.border    = _thick_border("1A2F6E")
            ws_mid.row_dimensions[1].height = 42

            # Accent strip under title
            ws_mid.insert_rows(2)
            ws_mid.merge_cells(start_row=2, start_column=1,
                               end_row=2, end_column=n_cols_mid)
            acc_mid = ws_mid.cell(row=2, column=1, value="")
            acc_mid.fill   = _fill("4A7BC4")
            acc_mid.border = _thin_border("4A7BC4")
            ws_mid.row_dimensions[2].height = 5

            # ▸ Improvement #7: Freeze panes
            ws_mid.freeze_panes = "B4"

            # Apply full formatting
            self._format_exam_worksheet(ws_mid, exam_type="mid")

            # ══════════════════════════════════════════════════════════════
            # END-SEM sheet
            # ══════════════════════════════════════════════════════════════
            ws_end = w.sheets["end sem"]

            # ▸ Improvement #6: Insert title row
            ws_end.insert_rows(1)
            n_cols_end = end_df.shape[1] + 1
            ws_end.merge_cells(start_row=1, start_column=1,
                               end_row=1, end_column=n_cols_end)

            t_end = ws_end.cell(row=1, column=1)
            t_end.value     = f"  END SEM EXAMINATION  —  {academic_year.upper()}"
            t_end.font      = Font(name="Segoe UI", size=16, bold=True,
                                   color=EXAM_TITLE_FG)
            t_end.fill      = _fill(EXAM_TITLE_BG)
            t_end.alignment = Alignment(horizontal="center", vertical="center")
            t_end.border    = _thick_border("1A2F6E")
            ws_end.row_dimensions[1].height = 42

            # Accent strip under title
            ws_end.insert_rows(2)
            ws_end.merge_cells(start_row=2, start_column=1,
                               end_row=2, end_column=n_cols_end)
            acc_end = ws_end.cell(row=2, column=1, value="")
            acc_end.fill   = _fill("4A7BC4")
            acc_end.border = _thin_border("4A7BC4")
            ws_end.row_dimensions[2].height = 5

            # ▸ Improvement #7: Freeze panes
            ws_end.freeze_panes = "B4"

            # Apply full formatting
            self._format_exam_worksheet(ws_end, exam_type="end")

            # ── Exam legend sheet ─────────────────────────────────────────
            self._write_exam_legend_sheet(w)

        print("SUCCESS: exam_timetable.xlsx generated successfully")
        return True

    def _write_exam_legend_sheet(self, writer):
        """Dedicated legend for exam sheet colour codes."""
        legend_data = [
            ("FN  —  Forenoon Session",  EXAM_FN_CELL_BG,
             "Morning exam slot: 9:00 AM – 12:00 PM",   EXAM_FN_ACCENT),
            ("AN  —  Afternoon Session", EXAM_AN_CELL_BG,
             "Afternoon exam slot: 2:00 PM – 5:00 PM",  EXAM_AN_ACCENT),
            ("Day Header",               EXAM_HEADER_BG,
             "Day of the week label",                    EXAM_HEADER_BG),
            ("Date Header",              EXAM_DATE_BG,
             "Formatted date (DD MMM YYYY)",             EXAM_DATE_BG),
        ]

        ws = writer.book.create_sheet("Exam Legend")

        # Title
        ws.merge_cells("A1:D1")
        t = ws.cell(row=1, column=1, value="  EXAM TIMETABLE  —  COLOUR LEGEND")
        t.fill      = _fill(EXAM_TITLE_BG)
        t.font      = Font(name="Segoe UI", color=EXAM_TITLE_FG, bold=True, size=13)
        t.alignment = _align("left", wrap=False)
        t.border    = _thick_border()
        ws.row_dimensions[1].height = 32

        # Accent strip
        ws.merge_cells("A2:D2")
        acc = ws.cell(row=2, column=1, value="")
        acc.fill   = _fill("4A7BC4")
        acc.border = _thin_border("4A7BC4")
        ws.row_dimensions[2].height = 5

        # Column headers
        for ci, hdr in enumerate(["Session / Element", "Cell Colour",
                                   "Description", "Accent"], start=1):
            c = ws.cell(row=3, column=ci, value=hdr)
            c.fill      = _fill(EXAM_HEADER_BG)
            c.font      = Font(name="Segoe UI", color=EXAM_HEADER_FG,
                               bold=True, size=9)
            c.alignment = _align()
            c.border    = _exam_thin_border()

        for ri, (name, cell_color, desc, accent_color) in enumerate(
                legend_data, start=4):
            ws.cell(row=ri, column=1, value=name).fill      = _fill(cell_color)
            ws.cell(row=ri, column=1).font                  = _font(size=9, bold=True)
            ws.cell(row=ri, column=1).alignment             = _align("left")
            ws.cell(row=ri, column=1).border                = _exam_thin_border()

            swatch        = ws.cell(row=ri, column=2, value="")
            swatch.fill   = _fill(cell_color)
            swatch.border = Border(
                left=_side("medium", accent_color),
                right=_side("thin", EXAM_BORDER),
                top=_side("thin", EXAM_BORDER),
                bottom=_side("thin", EXAM_BORDER),
            )

            desc_cell           = ws.cell(row=ri, column=3, value=desc)
            desc_cell.font      = _font(size=9)
            desc_cell.alignment = _align("left")
            desc_cell.border    = _exam_thin_border()
            desc_cell.fill      = _fill("F5F8FF")

            acc_cell           = ws.cell(row=ri, column=4, value="◀  Accent")
            acc_cell.fill      = _fill(accent_color)
            acc_cell.font      = Font(name="Segoe UI", color="FFFFFF",
                                      bold=True, size=8)
            acc_cell.alignment = _align()
            acc_cell.border    = _exam_thin_border()
            ws.row_dimensions[ri].height = 22

        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 42
        ws.column_dimensions["D"].width = 14
        ws.sheet_view.showGridLines = False

    # ═════════════════════════════════════════════════════════════════════════
    # SEMESTER TIMETABLE EXPORTS
    # ═════════════════════════════════════════════════════════════════════════

    def export_semester_timetable(self, semester):
        pre_file  = FileManager.get_output_path(f"sem{semester}_pre_mid.xlsx")
        post_file = FileManager.get_output_path(f"sem{semester}_post_mid.xlsx")

        with pd.ExcelWriter(pre_file,  engine="openpyxl") as pre_w, \
             pd.ExcelWriter(post_file, engine="openpyxl") as post_w:

            pd.DataFrame().to_excel(pre_w,  sheet_name="INIT")
            pd.DataFrame().to_excel(post_w, sheet_name="INIT")

            for dept in DEPARTMENTS:
                pre_df = self.schedule_gen.generate_department_schedule(
                    semester, dept, PRE_MID
                )
                if pre_df is not None:
                    pre_df = pre_df.replace("Free", "-")
                    pre_df.to_excel(pre_w, sheet_name=dept)
                    ws = pre_w.sheets[dept]
                    self._render_timetable(
                        ws, pre_df,
                        title=f"SEMESTER {semester} — {dept}  |  PRE-MID TIMETABLE"
                    )
                    self._write_faculty_mapping(pre_w, dept, pre_df, semester, dept)

                post_df = self.schedule_gen.generate_department_schedule(
                    semester, dept, POST_MID
                )
                if post_df is not None:
                    post_df = post_df.replace("Free", "-")
                    post_df.to_excel(post_w, sheet_name=dept)
                    ws = post_w.sheets[dept]
                    self._render_timetable(
                        ws, post_df,
                        title=f"SEMESTER {semester} — {dept}  |  POST-MID TIMETABLE"
                    )
                    self._write_faculty_mapping(post_w, dept, post_df, semester, dept)

            self._write_legend_sheet(pre_w)
            self._write_legend_sheet(post_w)

            del pre_w.book["INIT"]
            del post_w.book["INIT"]

        return True

    # ── Semester 7 ────────────────────────────────────────────────────────
    def export_semester7_timetable(self):
        filename = "sem7_timetable.xlsx"
        path     = FileManager.get_output_path(filename)

        sem7_df = None
        for key in self.dfs:
            if "7th" in key.lower():
                sem7_df = self.dfs[key]
                break

        if sem7_df is None or sem7_df.empty:
            print("WARNING: No 7th semester data found")
            return False

        basket_col = code_col = name_col = faculty_col = None
        for col in sem7_df.columns:
            c = str(col).lower()
            if "basket" in c:                         basket_col  = col
            elif "course code" in c:                  code_col    = col
            elif "course name" in c or c == "course": name_col    = col
            elif "faculty" in c or "instructor" in c: faculty_col = col

        if not basket_col or not code_col:
            print("ERROR: Basket / Course Code column missing in 7th sem sheet")
            return False

        basket_courses = {}
        for _, row in sem7_df.iterrows():
            basket = str(row.get(basket_col, "")).strip()
            if not basket:
                continue
            basket_courses.setdefault(basket, []).append({
                "Course Code": str(row.get(code_col, "")).strip(),
                "Course Name": str(row.get(name_col, "")).strip() if name_col else "",
                "Instructor":  str(row.get(faculty_col, "")).strip() if faculty_col else "",
            })

        if not basket_courses:
            print("ERROR: No baskets built for semester 7")
            return False

        from config import DAYS, TEACHING_SLOTS, LUNCH_SLOTS

        slots     = [s for s in TEACHING_SLOTS if "09:" <= s <= "15:"]
        timetable = pd.DataFrame("-", index=DAYS, columns=slots)

        for d in DAYS:
            for s in LUNCH_SLOTS:
                if s in timetable.columns:
                    timetable.loc[d, s] = "LUNCH BREAK"

        basket_list              = list(basket_courses.keys())
        day_i = slot_i           = 0
        course_room_allocations  = {}

        for basket in basket_list:
            placed           = 0
            attempts         = 0
            candidate_blocks = []

            while placed < 2 and attempts < 1000:
                day = DAYS[day_i % len(DAYS)]
                if slot_i + 1 < len(slots):
                    s1, s2 = slots[slot_i], slots[slot_i + 1]
                    if timetable.loc[day, s1] == "-" and timetable.loc[day, s2] == "-":
                        free_rooms_here = []
                        for rm, cap in getattr(self.schedule_gen, "nonlab_rooms", []):
                            is_free = True
                            for sl in [s1, s2]:
                                for ex_sem in [1, 3, 5, 7]:
                                    k = (f"sem_{ex_sem}", day, sl)
                                    if (k in self.schedule_gen.room_occupancy and
                                            rm in self.schedule_gen.room_occupancy[k]):
                                        is_free = False
                                        break
                                if not is_free:
                                    break
                            if is_free:
                                free_rooms_here.append(rm)

                        if len(free_rooms_here) >= len(basket_courses[basket]):
                            candidate_blocks.append((day, s1, s2, set(free_rooms_here)))
                            placed += 1
                            if placed == 2:
                                intersection = (candidate_blocks[0][3]
                                                .intersection(candidate_blocks[1][3]))
                                if len(intersection) < len(basket_courses[basket]):
                                    candidate_blocks.pop()
                                    placed -= 1

                slot_i  = (slot_i + 2) % len(slots)
                day_i  += 1
                attempts += 1

            if len(candidate_blocks) < 2:
                print(f"WARNING: Basket {basket} could not be placed without collisions.")

            if len(candidate_blocks) > 0:
                valid_rooms = list(candidate_blocks[0][3])
                if len(candidate_blocks) == 2:
                    valid_rooms = list(
                        candidate_blocks[0][3].intersection(candidate_blocks[1][3])
                    )
                for i, c_dict in enumerate(basket_courses[basket]):
                    code        = c_dict["Course Code"]
                    chosen_room = valid_rooms[i % len(valid_rooms)]
                    course_room_allocations[code] = chosen_room
                    for block in candidate_blocks:
                        b_day, b_s1, b_s2, _ = block
                        timetable.loc[b_day, b_s1] = basket
                        timetable.loc[b_day, b_s2] = basket
                        self.schedule_gen._assign_room(
                            b_day, b_s1, code, "ALL", "Sem7", 7,
                            False, False, 0, [b_s1, b_s2]
                        )

        with pd.ExcelWriter(path, engine="openpyxl") as w:
            timetable.to_excel(w, sheet_name="Timetable")
            ws = w.sheets["Timetable"]
            self._render_timetable(ws, timetable,
                                   title="SEMESTER 7 — BASKET TIMETABLE")
            self._write_legend_sheet(w)

            rows = []
            for basket, courses in basket_courses.items():
                for course in courses:
                    allocated = course_room_allocations.get(
                        course["Course Code"], "UNASSIGNED"
                    )
                    rows.append({
                        "Basket Code":          basket,
                        "Course Code":          course["Course Code"],
                        "Course Name":          course["Course Name"],
                        "Instructor":           course["Instructor"],
                        "Classroom Allocated":  allocated,
                    })

            ba_df = pd.DataFrame(rows)
            ba_df.to_excel(w, sheet_name="Basket_Assignments", index=False)
            ba_ws = w.sheets["Basket_Assignments"]

            ba_ws.row_dimensions[1].height = 22
            headers = ["Basket Code", "Course Code", "Course Name",
                       "Instructor", "Classroom Allocated"]
            for ci, hdr in enumerate(headers, start=1):
                c = ba_ws.cell(row=1, column=ci)
                c.fill      = _fill(HEADER_BG)
                c.font      = _font(color=HEADER_FG, bold=True, size=9)
                c.alignment = _align()
                c.border    = _thin_border()

            for ri in range(2, len(rows) + 2):
                for ci in range(1, len(headers) + 1):
                    cell = ba_ws.cell(row=ri, column=ci)
                    cell.fill      = _fill("EEF2FF" if ri % 2 == 0 else "FAFBFF")
                    cell.font      = _font(size=9)
                    cell.alignment = _align("left", wrap=True)
                    cell.border    = _thin_border()
                ba_ws.row_dimensions[ri].height = 22

            for ci, w_ in enumerate([14, 14, 32, 24, 20], start=1):
                ba_ws.column_dimensions[get_column_letter(ci)].width = w_
            ba_ws.freeze_panes           = "A2"
            ba_ws.sheet_view.showGridLines = False

        print("SUCCESS: sem7_timetable.xlsx generated correctly")
        return True

    # ── Export all ────────────────────────────────────────────────────────
    def export_all(self):
        for sem in TARGET_SEMESTERS:
            self.export_semester_timetable(sem)
        self.export_semester7_timetable()
        return True