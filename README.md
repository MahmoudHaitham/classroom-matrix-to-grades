# Classroom Matrix to Grades Converter

<p align="center">
  <img src="docs/screenshots/01-terminal-session.png" alt="Matrix to grades conversion" width="920"/>
</p>

<p align="center">
  <strong>Convert Classroom status matrices (Done / Late / Missing) into numeric grade spreadsheets with colour-aware rules and registration-number columns.</strong>
</p>

---

## Overview

Transforms the XLSX/CSV output of the assignment matrix exporter into **`classroom_assignments_grades.xlsx`** suitable for registrar sheets or Google Sheets upload.

### Default mapping

| Status | Grade |
|--------|-------|
| Done | **1.0** |
| Late* | **0.5** |
| Missing | **0.0** |
| Open | **0.0** |

### Advanced XLSX rules (when meta sheets present)

| Cell fill | Grade logic |
|-----------|-------------|
| **Red** | 0 — turned in without attachment |
| **Green** | Missing text + attachment timing: < 8h from created → 1.0; else 0.5; after due → 0 |

---

## Architecture

```mermaid
flowchart LR
    A[Input .xlsx / .csv] --> B{Has Matrix + Meta sheets?}
    B -->|Yes| C[Colour-aware grader]
    B -->|No| D[status_to_grade]
    C --> E[Registration lookup]
    D --> E
    E --> F[classroom_assignments_grades.xlsx]
```

---

## Installation

```bash
git clone https://github.com/MahmoudHaitham/classroom-matrix-to-grades.git
cd classroom-matrix-to-grades
python -m pip install -r requirements.txt
```

No Google API credentials required — **offline** conversion.

---

## Usage

```bash
python matrix_to_grades.py -i classroom_assignments_matrix.xlsx -o classroom_assignments_grades.xlsx
```

### Options

| Flag | Description |
|------|-------------|
| `-i, --input` | Matrix file (.xlsx or .csv) |
| `-o, --output` | Output grades workbook |
| `-r, --registration` | External registration mapping CSV/XLSX |

### Registration column

Looks for `student_registrations.csv` beside input, or columns named `Registration number`, `Reg number`, `Student ID`.

---

## Output schema

| Column | Description |
|--------|-------------|
| Student name | Roster name |
| Registration number | Matched or blank |
| Assignment columns | Float grades 0 / 0.5 / 1 |

Sheet name: `Assignment name and grade`

---

## License

Internal academic tooling.
