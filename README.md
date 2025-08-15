# Timetable Generator

Generate neat PDF timetables per section from consolidated Excel files.

## Features

- Read Excel workbooks (first non-empty sheet by default)
- Normalize common column name variations (e.g., "Start Time" → "start_time")
- Group rows by section and render clean PDF timetables
- Create day-wise tables with: Start-End | Course Code | Course Title | Room | Instructor
- Generate consolidated PDFs with all sections or individual section PDFs

## Installation

```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

```bash
py -3 generate_section_timetables.py "timetable.xlsx" --outdir output --consolidated --per-section
```

### Command Line Options

- `excel_path`: Path to the consolidated timetable .xlsx file
- `--sheet`: Sheet name (defaults to first non-empty sheet)
- `--outdir`: Output directory (default: output)
- `--per-section`: Generate one PDF per section
- `--consolidated`: Generate a single consolidated PDF
- `--consolidated-starts7`: Generate PDF for sections starting with 7 (e.g., BCS-7A)
- `--consolidated-7-bcs`: Generate PDF for BCS sections starting with 7
- `--column-map`: Custom column mapping (see examples below)
- `--print-columns`: Print detected columns and exit
- `--matrix`: Parse matrix-style sheet (rooms as rows, time slots as columns)

### Expected Columns

The script expects these columns (flexible aliases supported):

**Required:**
- Section
- Day (Mon/Tue/Wed/Thu/Fri/Sat/Sun; accepts full names or initials)
- Start Time
- End Time
- Course Code

**Optional:**
- Course Title
- Room
- Instructor

### Column Aliases

The script automatically recognizes these column name variations:

- **Section**: section, class, group, section id, section_name, sec
- **Day**: day, weekday, dow
- **Start Time**: start time, start, from, begin, time start, starttime
- **End Time**: end time, end, to, finish, time end, endtime
- **Course Code**: course code, code, course, subject, catalog, course id
- **Course Title**: course title, title, name, course name
- **Room**: room, location, venue, classroom, place
- **Instructor**: instructor, teacher, lecturer, faculty, professor, prof

### Examples

#### Generate all outputs
```bash
py -3 generate_section_timetables.py "FSC Timetable Fall 2025.xlsx" --outdir output --consolidated --per-section
```

#### Custom column mapping
```bash
py -3 generate_section_timetables.py "timetable.xlsx" --column-map "section=Section Name;day=Day of Week;start_time=Start;end_time=End;course_code=Course Code;room=Room"
```

#### Inspect available columns
```bash
py -3 generate_section_timetables.py "timetable.xlsx" --print-columns
```

#### Generate only BCS 7th semester sections
```bash
py -3 generate_section_timetables.py "timetable.xlsx" --consolidated-7-bcs
```

#### Parse matrix-style sheet
```bash
py -3 generate_section_timetables.py "timetable.xlsx" --matrix
```

## Output

The script generates:

- **Consolidated PDF**: All sections in one file (each on a new page)
- **Per-section PDFs**: Individual PDF files for each section
- **Filtered PDFs**: Specific sections based on criteria (e.g., 7th semester)

## File Structure

```
output/
├── timetables_all_sections.pdf
├── timetables_sections_starting_with_7.pdf
├── timetables_BCS_sections_starting_with_7.pdf
└── sections/
    ├── BCS-1A.pdf
    ├── BCS-1B.pdf
    └── ...
```

## Requirements

- Python 3.7+
- pandas
- reportlab
- openpyxl

## License

This project is open source and available under the MIT License.


