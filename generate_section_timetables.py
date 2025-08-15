from __future__ import annotations

import argparse
import os
import re
import sys
from dataclasses import dataclass
from datetime import datetime, time
from typing import Dict, List, Optional, Sequence, Tuple

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)


PRIMARY_COLOR = colors.HexColor("#1F4E79")
ACCENT_COLOR = colors.HexColor("#E8EEF7")
GRID_COLOR = colors.HexColor("#D0D7DE")
ZEBRA_COLOR = colors.HexColor("#F7F9FB")
TEXT_MUTED = colors.HexColor("#44546A")


DAY_ORDER = [
    "Mon",
    "Tue",
    "Wed",
    "Thu",
    "Fri",
    "Sat",
    "Sun",
]


COLUMN_ALIASES: Dict[str, Sequence[str]] = {
    "section": ["section", "class", "group", "section id", "section_name", "sec"],
    "day": ["day", "weekday", "dow"],
    "start_time": [
        "start time",
        "start",
        "from",
        "begin",
        "time start",
        "starttime",
    ],
    "end_time": ["end time", "end", "to", "finish", "time end", "endtime"],
    "course_code": ["course code", "code", "course", "subject", "catalog", "course id"],
    "course_title": ["course title", "title", "name", "course name"],
    "room": ["room", "location", "venue", "classroom", "place"],
    "instructor": ["instructor", "teacher", "lecturer", "faculty", "professor", "prof"],
}


def normalize_header(header: str) -> str:
    return re.sub(r"[^a-z0-9]", "", header.lower())


def infer_term_from_filename(path: str) -> Optional[str]:
    base = os.path.basename(path)
    m = re.search(r"(spring|summer|fall|autumn|winter)\s*(20\d{2})", base, re.I)
    if m:
        season = m.group(1).title()
        year = m.group(2)
        if season.lower() == "autumn":
            season = "Fall"
        return f"{season} {year}"
    y = re.search(r"(20\d{2})", base)
    if y:
        return y.group(1)
    return None


def coerce_time(value) -> Optional[time]:
    if pd.isna(value):
        return None
    if isinstance(value, time):
        return value
    if isinstance(value, datetime):
        return value.time()
    try:
        dt = pd.to_datetime(value, errors="coerce")
        if pd.isna(dt):
            return None
        return dt.time()
    except Exception:
        return None


def fmt_time_range(start: Optional[time], end: Optional[time]) -> str:
    def fmt(t: time) -> str:
        return datetime.strftime(datetime.combine(datetime.today(), t), "%I:%M %p").lstrip("0")

    if start and end:
        return f"{fmt(start)} – {fmt(end)}"
    if start:
        return f"{fmt(start)}"
    if end:
        return f"– {fmt(end)}"
    return ""


def parse_time_range_str(s: str) -> Tuple[Optional[time], Optional[time]]:
    if not isinstance(s, str):
        return (None, None)
    m = re.match(r"\s*(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})\s*", s)
    if not m:
        return (None, None)
    try:
        sh, sm, eh, em = map(int, m.groups())
        st = time(hour=sh % 24, minute=sm % 60)
        et = time(hour=eh % 24, minute=em % 60)
        return (st, et)
    except Exception:
        return (None, None)


def normalize_day(value: str) -> Optional[str]:
    if not isinstance(value, str):
        return None
    v = value.strip().lower()
    mapping = {
        "m": "Mon",
        "mon": "Mon",
        "monday": "Mon",
        "t": "Tue",
        "tu": "Tue",
        "tue": "Tue",
        "tues": "Tue",
        "tuesday": "Tue",
        "w": "Wed",
        "wed": "Wed",
        "weds": "Wed",
        "wednesday": "Wed",
        "r": "Thu",
        "th": "Thu",
        "thu": "Thu",
        "thur": "Thu",
        "thurs": "Thu",
        "thursday": "Thu",
        "f": "Fri",
        "fri": "Fri",
        "friday": "Fri",
        "sa": "Sat",
        "sat": "Sat",
        "saturday": "Sat",
        "su": "Sun",
        "sun": "Sun",
        "sunday": "Sun",
    }
    return mapping.get(v)


@dataclass
class Row:
    section: str
    day: Optional[str]
    start_time: Optional[time]
    end_time: Optional[time]
    course_code: Optional[str]
    course_title: Optional[str]
    room: Optional[str]
    instructor: Optional[str]


def read_first_nonempty_sheet(path: str, sheet_name: Optional[str]) -> pd.DataFrame:
    if sheet_name is not None:
        return pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")

    xl = pd.ExcelFile(path, engine="openpyxl")
    for name in xl.sheet_names:
        df = xl.parse(name)
        if not df.empty:
            return df
    return pd.DataFrame()


def read_sheet_no_header(path: str, sheet_name: Optional[str]) -> Tuple[pd.DataFrame, str]:
    xl = pd.ExcelFile(path, engine="openpyxl")
    name = sheet_name if sheet_name is not None else xl.sheet_names[0]
    df = xl.parse(name, header=None)
    return df, name


def build_header_map(df_columns: Sequence[str], user_map: Optional[Dict[str, str]]) -> Dict[str, str]:
    canonical_to_actual: Dict[str, str] = {}
    normalized_to_actual = {normalize_header(c): c for c in df_columns}

    if user_map:
        for canonical, actual in user_map.items():
            if actual in df_columns:
                canonical_to_actual[canonical] = actual
            else:
                norm = normalize_header(actual)
                if norm in normalized_to_actual:
                    canonical_to_actual[canonical] = normalized_to_actual[norm]

    for canonical, aliases in COLUMN_ALIASES.items():
        if canonical in canonical_to_actual:
            continue
        for alias in aliases:
            n = normalize_header(alias)
            if n in normalized_to_actual:
                canonical_to_actual[canonical] = normalized_to_actual[n]
                break

    return canonical_to_actual


def ensure_required_columns(header_map: Dict[str, str]) -> Tuple[bool, List[str]]:
    required = ["section", "day", "start_time", "end_time", "course_code"]
    missing = [c for c in required if c not in header_map]
    return (len(missing) == 0, missing)


def dataframe_to_rows(df: pd.DataFrame, header_map: Dict[str, str]) -> List[Row]:
    def get(col: str):
        actual = header_map.get(col)
        return df[actual] if actual in df.columns else pd.Series([None] * len(df))

    rows: List[Row] = []
    for i in range(len(df)):
        row = Row(
            section=str(get("section").iloc[i]).strip() if pd.notna(get("section").iloc[i]) else "",
            day=normalize_day(str(get("day").iloc[i])) if pd.notna(get("day").iloc[i]) else None,
            start_time=coerce_time(get("start_time").iloc[i]) if "start_time" in header_map else None,
            end_time=coerce_time(get("end_time").iloc[i]) if "end_time" in header_map else None,
            course_code=str(get("course_code").iloc[i]).strip() if pd.notna(get("course_code").iloc[i]) else None,
            course_title=str(get("course_title").iloc[i]).strip() if "course_title" in header_map and pd.notna(get("course_title").iloc[i]) else None,
            room=str(get("room").iloc[i]).strip() if "room" in header_map and pd.notna(get("room").iloc[i]) else None,
            instructor=str(get("instructor").iloc[i]).strip() if "instructor" in header_map and pd.notna(get("instructor").iloc[i]) else None,
        )
        if row.section and row.day:
            rows.append(row)
    return rows


def derive_col_to_time(df_nohdr: pd.DataFrame, search_rows: int = 40) -> Dict[int, Tuple[Optional[time], Optional[time]]]:
    col_to_time: Dict[int, Tuple[Optional[time], Optional[time]]] = {}
    rows, cols = df_nohdr.shape
    max_r = min(search_rows, rows)
    current: Tuple[Optional[time], Optional[time]] = (None, None)
    for c in range(cols):
        found = False
        for r in range(max_r):
            val = df_nohdr.iat[r, c]
            if isinstance(val, str) and re.search(r"\d{1,2}:\d{2}\s*-\s*\d{1,2}:\d{2}", val):
                current = parse_time_range_str(val)
                found = True
                break
        col_to_time[c] = current
    return col_to_time


SECTION_PATTERN = re.compile(r"\b([A-Z]{2,4}-\d{1,2}[A-Z]?)\b")


def parse_entry_cell_to_rows(cell_text: str, day: str, room: str, start_end: Tuple[Optional[time], Optional[time]]) -> List[Row]:
    if not isinstance(cell_text, str):
        return []
    text = cell_text.strip()
    if not text:
        return []

    course_title = text
    idx = text.find("(")
    if idx != -1:
        course_title = text[:idx].strip()

    instructor = None
    if ":" in text:
        instructor = text.split(":", 1)[1].strip() or None

    sections = SECTION_PATTERN.findall(text)
    if not sections:
        return []

    rows: List[Row] = []
    for sec in sections:
        rows.append(
            Row(
                section=sec,
                day=day,
                start_time=start_end[0],
                end_time=start_end[1],
                course_code=None,
                course_title=course_title,
                room=room,
                instructor=instructor,
            )
        )
    return rows


def parse_matrix_rows(excel_path: str, sheet_name: Optional[str]) -> List[Row]:
    df, used_sheet = read_sheet_no_header(excel_path, sheet_name)
    col_to_time = derive_col_to_time(df)
    rows_out: List[Row] = []

    current_day: Optional[str] = None
    current_room: Optional[str] = None

    total_rows, total_cols = df.shape
    for r in range(total_rows):
        val_day = df.iat[r, 0] if total_cols > 0 else None
        nd = normalize_day(str(val_day)) if isinstance(val_day, str) else None
        if nd:
            current_day = nd
        if total_cols > 1:
            val_room = df.iat[r, 1]
            if isinstance(val_room, str) and val_room.strip():
                current_room = val_room.strip()

        if not current_day or not current_room:
            continue

        for c in range(2, total_cols):
            cell = df.iat[r, c]
            if not isinstance(cell, str) or not cell.strip():
                continue
            start_end = col_to_time.get(c, (None, None))
            rows_here = parse_entry_cell_to_rows(cell, current_day, current_room, start_end)
            rows_out.extend(rows_here)

    return rows_out


def _normalize_text_for_key(value: Optional[str]) -> str:
    if not value:
        return ""
    s = str(value).strip().lower()
    s = re.sub(r"\s+", " ", s)
    return s


def deduplicate_rows(rows: List[Row]) -> List[Row]:
    seen = set()
    unique: List[Row] = []
    for r in rows:
        section_key = _normalize_text_for_key(r.section).upper()
        course_token = _normalize_text_for_key(r.course_code) or _normalize_text_for_key(r.course_title)
        room_token = _normalize_text_for_key(r.room)
        key = (
            section_key,
            r.day,
            r.start_time,
            r.end_time,
            course_token,
            room_token,
        )
        if key in seen:
            continue
        seen.add(key)
        unique.append(r)
    return unique


def build_day_table_data(rows: List[Row]) -> List[List[str]]:
    data: List[List[str]] = [["Time", "", "Title", "Room", "Instructor"]]
    for r in rows:
        time_str = fmt_time_range(r.start_time, r.end_time)
        data.append([
            time_str,
            r.course_code or "",
            r.course_title or "",
            r.room or "",
            r.instructor or "",
        ])
    return data


def make_table_style(zebra: bool, num_rows: int) -> TableStyle:
    style_cmds = [
        ("FONT", (0, 0), (-1, 0), "Helvetica-Bold", 10),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 0), (-1, 0), PRIMARY_COLOR),
        ("ALIGN", (0, 0), (-1, -1), "LEFT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("FONTSIZE", (0, 1), (-1, -1), 9.5),
        ("TEXTCOLOR", (0, 1), (-1, -1), TEXT_MUTED),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ("GRID", (0, 0), (-1, -1), 0.25, GRID_COLOR),
    ]
    if zebra and num_rows > 2:
        for i in range(1, num_rows, 2):
            style_cmds.append(("BACKGROUND", (0, i), (-1, i), ZEBRA_COLOR))
    return TableStyle(style_cmds)


def section_story(section: str, term: Optional[str], day_to_rows: Dict[str, List[Row]]):
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        name="Title",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=18,
        leading=22,
        spaceAfter=10,
        textColor=PRIMARY_COLOR,
    )
    h2_style = ParagraphStyle(
        name="H2",
        parent=styles["Heading2"],
        fontName="Helvetica-Bold",
        fontSize=12.5,
        spaceBefore=10,
        spaceAfter=6,
        textColor=PRIMARY_COLOR,
        backColor=ACCENT_COLOR,
        leftIndent=0,
        rightIndent=0,
        borderPadding=(6, 4, 6, 4),
    )

    story = []
    title_text = f"Section {section} — Timetable" if section else "Timetable"
    if term:
        title_text += f" ({term})"
    story.append(Paragraph(title_text, title_style))
    story.append(Spacer(1, 6))

    for day in DAY_ORDER:
        rows = day_to_rows.get(day, [])
        if not rows:
            continue
        rows_sorted = sorted(
            rows,
            key=lambda r: (
                r.start_time or time.min,
                r.end_time or time.min,
                r.course_code or "",
            ),
        )
        story.append(Paragraph(day, h2_style))
        data = build_day_table_data(rows_sorted)
        table = Table(
            data,
            colWidths=[3.4 * cm, 3.2 * cm, 7.2 * cm, 3.0 * cm, 4.0 * cm],
            repeatRows=1,
        )
        table.setStyle(make_table_style(zebra=True, num_rows=len(data)))
        story.append(table)
        story.append(Spacer(1, 10))

    if all(len(v) == 0 for v in day_to_rows.values()):
        story.append(Paragraph("No classes found.", styles["Normal"]))

    return story


def sanitize_filename(name: str) -> str:
    name = name.strip()
    name = re.sub(r"[\\/:*?\"<>|]+", "_", name)
    name = re.sub(r"\s+", "_", name)
    return name or "section"


def group_rows_by_section_and_day(rows: List[Row]) -> Dict[str, Dict[str, List[Row]]]:
    result: Dict[str, Dict[str, List[Row]]] = {}
    for r in rows:
        sec = r.section
        if sec not in result:
            result[sec] = {d: [] for d in DAY_ORDER}
        if r.day in DAY_ORDER:
            result[sec][r.day].append(r)
    return result


def render_consolidated_pdf(
    out_path: str,
    section_to_day_rows: Dict[str, Dict[str, List[Row]]],
    term: Optional[str],
) -> None:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    doc = SimpleDocTemplate(
        out_path,
        pagesize=A4,
        rightMargin=28,
        leftMargin=28,
        topMargin=36,
        bottomMargin=34,
        title="Section Timetables",
        author="Timetable Generator",
    )
    story = []

    for idx, section in enumerate(sorted(section_to_day_rows.keys())):
        if idx > 0:
            story.append(PageBreak())
        story.extend(section_story(section, term, section_to_day_rows[section]))

    def _on_page(canvas, doc_):
        canvas.saveState()
        w, h = A4
        canvas.setFillColor(ACCENT_COLOR)
        canvas.rect(0, h - 24, w, 24, stroke=0, fill=1)
        canvas.setFillColor(PRIMARY_COLOR)
        canvas.setFont("Helvetica-Bold", 10)
        canvas.drawString(28, h - 18, "FAST School of Computing — Timetables")
        canvas.setFont("Helvetica", 9)
        canvas.setFillColor(TEXT_MUTED)
        canvas.drawRightString(w - 28, 18, f"Page {doc_.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=_on_page, onLaterPages=_on_page)


def render_per_section_pdfs(
    out_dir: str,
    section_to_day_rows: Dict[str, Dict[str, List[Row]]],
    term: Optional[str],
) -> None:
    os.makedirs(out_dir, exist_ok=True)
    for section, day_map in section_to_day_rows.items():
        filename = sanitize_filename(section) + ".pdf"
        out_path = os.path.join(out_dir, filename)
        doc = SimpleDocTemplate(
            out_path,
            pagesize=A4,
            rightMargin=28,
            leftMargin=28,
            topMargin=36,
            bottomMargin=34,
            title=f"{section} Timetable",
            author="Timetable Generator",
        )
        story = section_story(section, term, day_map)

        def _on_page(canvas, doc_):
            canvas.saveState()
            w, h = A4
            canvas.setFillColor(ACCENT_COLOR)
            canvas.rect(0, h - 24, w, 24, stroke=0, fill=1)
            canvas.setFillColor(PRIMARY_COLOR)
            canvas.setFont("Helvetica-Bold", 10)
            label = f"Section {section} — Timetable"
            if term:
                label += f" ({term})"
            canvas.drawString(28, h - 18, label)
            canvas.setFont("Helvetica", 9)
            canvas.setFillColor(TEXT_MUTED)
            canvas.drawRightString(w - 28, 18, f"Page {doc_.page}")
            canvas.restoreState()

        doc.build(story, onFirstPage=_on_page, onLaterPages=_on_page)


def parse_column_map_arg(arg: Optional[str]) -> Optional[Dict[str, str]]:
    if not arg:
        return None
    mapping: Dict[str, str] = {}
    pieces = [p.strip() for p in arg.split(";") if p.strip()]
    for piece in pieces:
        if "=" not in piece:
            continue
        k, v = piece.split("=", 1)
        k = k.strip()
        v = v.strip()
        if k and v:
            mapping[k] = v
    return mapping or None


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Generate PDF timetables per section from Excel.")
    parser.add_argument("excel_path", help="Path to the consolidated timetable .xlsx file")
    parser.add_argument("--sheet", dest="sheet", default=None, help="Sheet name (defaults to first non-empty sheet)")
    parser.add_argument("--outdir", dest="outdir", default="output", help="Output directory (default: output)")
    parser.add_argument("--per-section", dest="per_section", action="store_true", help="Also generate one PDF per section")
    parser.add_argument("--consolidated", dest="consolidated", action="store_true", help="Generate a single consolidated PDF")
    parser.add_argument(
        "--consolidated-starts7",
        dest="consolidated_starts7",
        action="store_true",
        help="Generate a consolidated PDF including only sections whose numeric part starts with 7 (e.g., BCS-7A)",
    )
    parser.add_argument(
        "--consolidated-7-bcs",
        dest="consolidated_7_bcs",
        action="store_true",
        help="Generate a consolidated PDF including only BSCS sections whose numeric part starts with 7 (e.g., BCS-7A)",
    )
    parser.add_argument(
        "--column-map",
        dest="column_map",
        default=None,
        help=(
            "Optional mapping for columns. Example: "
            "section=Section Name;day=Day of Week;start_time=Start;end_time=End;course_code=Course Code;room=Room"
        ),
    )
    parser.add_argument("--print-columns", dest="print_columns", action="store_true", help="Print detected columns and exit")
    parser.add_argument("--matrix", dest="matrix", action="store_true", help="Parse matrix-style sheet (rooms as rows, time slots as columns)")

    args = parser.parse_args(argv)

    if not os.path.exists(args.excel_path):
        print(f"Error: Excel file not found: {args.excel_path}")
        return 2

    if args.matrix:
        rows = parse_matrix_rows(args.excel_path, args.sheet)
    else:
        try:
            df = read_first_nonempty_sheet(args.excel_path, args.sheet)
        except Exception as e:
            print(f"Failed to read Excel: {e}")
            return 2

        if df.empty:
            print("No data found in the provided workbook/sheet.")
            return 1

        header_map = build_header_map(df.columns, parse_column_map_arg(args.column_map))

        if args.print_columns:
            print("Columns in sheet:")
            for c in df.columns:
                print(f"- {c}")
            print("\nInferred mapping (canonical -> actual):")
            for k in sorted(header_map.keys()):
                print(f"  {k} -> {header_map[k]}")
            return 0

        ok, missing = ensure_required_columns(header_map)
        if not ok:
            print("Missing required columns. Please use --print-columns to inspect headers or --column-map to provide a mapping.")
            print("Required canonicals:", ", ".join(missing))
            print("Known aliases:")
            for m in missing:
                print(f"  {m}: {', '.join(COLUMN_ALIASES.get(m, []))}")
            return 1

        rows = dataframe_to_rows(df, header_map)
    if not rows:
        print("No valid rows found after normalization.")
        return 1

    rows = deduplicate_rows(rows)
    section_to_day_rows = group_rows_by_section_and_day(rows)
    term = infer_term_from_filename(args.excel_path)

    outdir = os.path.abspath(args.outdir)
    os.makedirs(outdir, exist_ok=True)

    made_any = False

    if args.consolidated:
        consolidated_path = os.path.join(outdir, "timetables_all_sections.pdf")
        render_consolidated_pdf(consolidated_path, section_to_day_rows, term)
        print(f"Wrote: {consolidated_path}")
        made_any = True

    if args.consolidated_starts7:
        def starts7(section_id: str) -> bool:
            m = re.search(r"-\s*(\d+)", section_id)
            return bool(m and m.group(1).startswith("7"))

        filtered = {s: day for s, day in section_to_day_rows.items() if starts7(s)}
        filtered_path = os.path.join(outdir, "timetables_sections_starting_with_7.pdf")
        render_consolidated_pdf(filtered_path, filtered, term)
        print(f"Wrote: {filtered_path}")
        made_any = True

    if args.consolidated_7_bcs:
        def is_bcs7(section_id: str) -> bool:
            s = section_id.strip().upper()
            return bool(re.match(r"^BCS-\s*7", s))

        filtered = {s: day for s, day in section_to_day_rows.items() if is_bcs7(s)}
        filtered_path = os.path.join(outdir, "timetables_BCS_sections_starting_with_7.pdf")
        render_consolidated_pdf(filtered_path, filtered, term)
        print(f"Wrote: {filtered_path}")
        made_any = True

    if args.per_section:
        per_section_dir = os.path.join(outdir, "sections")
        render_per_section_pdfs(per_section_dir, section_to_day_rows, term)
        print(f"Wrote per-section PDFs under: {per_section_dir}")
        made_any = True

    if not made_any:
        consolidated_path = os.path.join(outdir, "timetables_all_sections.pdf")
        render_consolidated_pdf(consolidated_path, section_to_day_rows, term)
        print(f"Wrote: {consolidated_path}")

    return 0


if __name__ == "__main__":
    sys.exit(main())


