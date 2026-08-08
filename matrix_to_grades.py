"""
Read the classroom status matrix (CSV or Excel), map statuses to numeric grades,
and write a new Excel workbook.

Default mapping: Done -> 1, any Late* -> 0.5, Missing -> 0, Open -> 0 (grace window not ended)

If the input is classroom_export's .xlsx (sheets Matrix + AssignmentMeta + AttachmentMeta),
cell fill colors are applied:
  Red  -> 0 (turn-in without attachment)
  Green -> Missing text in source; grade: if attachment_time > due -> 0;
 else if hours from CreatedUTC to AttachmentTimeUTC < 8 -> 1, else 0.5.
          If AttachmentTimeUTC missing, uses hours from CreatedUTC to now.

Output columns: Student name | Registration number | assignment grades...
"""

from __future__ import annotations

import argparse
import os
import sys
from datetime import datetime, timezone

import pandas as pd

STUDENT_COL_CANDIDATES = ("Student name", "Name", "Student", "student name")
REGISTRATION_COL = "Registration number"
REG_COL_ALIASES = (
    "Registration number",
    "Reg number",
    "Registration No",
    "Student ID",
    "ID",
)

MATRIX_SHEET = "Matrix"
ASSIGNMENT_META_SHEET = "AssignmentMeta"
ATTACHMENT_META_SHEET = "AttachmentMeta"

DEFAULT_INPUT_XLSX = "classroom_assignments_matrix.xlsx"
DEFAULT_INPUT_CSV = "classroom_assignments_matrix.csv"
DEFAULT_OUTPUT_XLSX = "classroom_assignments_grades.xlsx"
SHEET_NAME = "Assignment name and grade"

GREEN_HOURS_THRESHOLD = 8.0


def status_to_grade(val) -> float:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0.0
    s = str(val).strip()
    if not s:
        return 0.0
    if s == "Done":
        return 1.0
    if s == "Missing":
        return 0.0
    if s == "Open":
        return 0.0
    if s.startswith("Late"):
        return 0.5
    return 0.0


def resolve_student_column(df: pd.DataFrame) -> str:
    for c in STUDENT_COL_CANDIDATES:
        if c in df.columns:
            return c
    return df.columns[0]


def resolve_registration_source_column(df: pd.DataFrame) -> str | None:
    for c in REG_COL_ALIASES:
        if c in df.columns:
            return c
    return None


def read_matrix(path: str) -> pd.DataFrame:
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        try:
            return pd.read_excel(path, sheet_name=MATRIX_SHEET, engine="openpyxl")
        except ValueError:
            return pd.read_excel(path, sheet_name=0, engine="openpyxl")
    if ext == ".csv":
        return pd.read_csv(path)
    raise SystemExit(f"Unsupported input type: {ext} (use .csv, .xlsx, or .xlsm)")


def workbook_has_grade_meta(path: str) -> bool:
    from openpyxl import load_workbook

    wb = load_workbook(path, read_only=True, data_only=False)
    try:
        names = wb.sheetnames
        return MATRIX_SHEET in names and ASSIGNMENT_META_SHEET in names
    finally:
        wb.close()


def parse_iso_utc(val) -> datetime | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).strip()
    if not s:
        return None
    try:
        dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(timezone.utc)
    except ValueError:
        return None


def load_assignment_meta(path: str) -> dict[str, dict]:
    df = pd.read_excel(path, sheet_name=ASSIGNMENT_META_SHEET, engine="openpyxl")
    out: dict[str, dict] = {}
    for _, row in df.iterrows():
        title = str(row.get("Assignment", "")).strip()
        if not title:
            continue
        created = parse_iso_utc(row.get("CreatedUTC"))
        due_raw = row.get("DueUTC")
        due = parse_iso_utc(due_raw) if due_raw is not None and str(due_raw).strip() else None
        out[title] = {"created": created, "due": due}
    return out


def load_attachment_meta(path: str) -> dict[tuple[str, str], datetime]:
    df = pd.read_excel(path, sheet_name=ATTACHMENT_META_SHEET, engine="openpyxl")
    out: dict[tuple[str, str], datetime] = {}
    for _, row in df.iterrows():
        stu = str(row.get("Student name", "")).strip()
        asn = str(row.get("Assignment", "")).strip()
        att = parse_iso_utc(row.get("AttachmentTimeUTC"))
        if stu and asn and att is not None:
            out[(stu, asn)] = att
    return out


def cell_rgb_string(cell) -> str | None:
    fill = cell.fill
    if fill is None or fill.fill_type is None or fill.fill_type != "solid":
        return None
    c = fill.fgColor
    if c.type == "rgb" and c.rgb:
        return str(c.rgb).upper()
    return None


def fill_is_red(rgb: str | None) -> bool:
    if not rgb:
        return False
    return "FF6B6B" in rgb.upper()


def fill_is_green(rgb: str | None) -> bool:
    if not rgb:
        return False
    return "6BCF7F" in rgb.upper()


def grade_from_colored_cell(
    cell_value,
    rgb: str | None,
    student: str,
    assignment: str,
    assignment_meta: dict[str, dict],
    attachment_meta: dict[tuple[str, str], datetime],
    now_utc: datetime,
) -> float:
    if fill_is_red(rgb):
        return 0.0

    if fill_is_green(rgb):
        meta = assignment_meta.get(assignment)
        created = meta.get("created") if meta else None
        due = meta.get("due") if meta else None
        att_t = attachment_meta.get((student, assignment))

        if due is not None and att_t is not None and att_t > due:
            return 0.0

        if created is not None and att_t is not None:
            hours = (att_t - created).total_seconds() / 3600.0
            return 1.0 if hours < GREEN_HOURS_THRESHOLD else 0.5

        if created is not None:
            ref = att_t if att_t is not None else now_utc
            hours = (ref - created).total_seconds() / 3600.0
            return 1.0 if hours < GREEN_HOURS_THRESHOLD else 0.5

        return 0.0

    return status_to_grade(cell_value)


def default_registration_path(input_path: str) -> str | None:
    base = os.path.dirname(os.path.abspath(input_path)) or "."
    for name in ("student_registrations.csv", "student_registrations.xlsx"):
        p = os.path.join(base, name)
        if os.path.isfile(p):
            return p
    return None


def read_registration_table(path: str) -> pd.DataFrame:
    if path.lower().endswith(".csv"):
        return pd.read_csv(path)
    return pd.read_excel(path, sheet_name=0, engine="openpyxl")


def load_registration_lookup(path: str, student_col_name: str) -> pd.Series:
    """Returns Series index=student name (str stripped), value=registration."""
    rdf = read_registration_table(path)
    stu = resolve_student_column(rdf)
    reg_src = resolve_registration_source_column(rdf)
    if reg_src is None:
        others = [c for c in rdf.columns if c != stu]
        if len(others) == 1:
            reg_src = others[0]
        else:
            raise SystemExit(
                "Registration file needs a registration column "
                f"({', '.join(REG_COL_ALIASES[:2])}...) or exactly two columns (name, id)."
            )
    tmp = rdf[[stu, reg_src]].copy()
    tmp.columns = [student_col_name, REGISTRATION_COL]
    tmp[student_col_name] = tmp[student_col_name].astype(str).str.strip()
    tmp = tmp.drop_duplicates(subset=[student_col_name], keep="last")
    return tmp.set_index(student_col_name)[REGISTRATION_COL]


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Convert status matrix (Done/Late/Missing) to grades (1/0.5/0) in Excel."
    )
    parser.add_argument(
        "-i",
        "--input",
        default=None,
        help="Input matrix file (.xlsx from classroom_export with meta, or .csv)",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=DEFAULT_OUTPUT_XLSX,
        help=f"Output Excel path (default: {DEFAULT_OUTPUT_XLSX})",
    )
    parser.add_argument(
        "-r",
        "--registration",
        default=None,
        help="CSV/XLSX mapping students to registration (optional). "
        "If omitted, uses student_registrations.csv/xlsx next to input when present.",
    )
    args = parser.parse_args()

    inp = args.input
    if inp is None:
        if os.path.isfile(DEFAULT_INPUT_XLSX):
            inp = DEFAULT_INPUT_XLSX
        else:
            inp = DEFAULT_INPUT_CSV

    if not os.path.isfile(inp):
        print(f"Error: input file not found: {inp}", file=sys.stderr)
        sys.exit(1)

    df = read_matrix(inp)
    if df.empty or len(df.columns) < 2:
        print("Error: input has no data or only one column.", file=sys.stderr)
        sys.exit(1)

    student_col = resolve_student_column(df)
    reg_src_col = resolve_registration_source_column(df)

    skip_cols = {student_col}
    if reg_src_col:
        skip_cols.add(reg_src_col)
    assignment_cols = [c for c in df.columns if c not in skip_cols]

    names = df[student_col].astype(str).str.strip()

    use_color_rules = (
        inp.lower().endswith((".xlsx", ".xlsm"))
        and workbook_has_grade_meta(inp)
    )
    assignment_meta: dict[str, dict] = {}
    attachment_meta: dict[tuple[str, str], datetime] = {}
    now_utc = datetime.now(timezone.utc)

    if use_color_rules:
        assignment_meta = load_assignment_meta(inp)
        attachment_meta = load_attachment_meta(inp)

    used_registration_file = False
    if reg_src_col:
        reg_values = df[reg_src_col].fillna("")
    else:
        reg_path = args.registration
        if reg_path is None:
            reg_path = default_registration_path(inp)
        if reg_path and os.path.isfile(reg_path):
            lookup = load_registration_lookup(reg_path, student_col)
            reg_values = names.map(lookup).fillna("")
            used_registration_file = True
        else:
            reg_values = pd.Series([""] * len(df), index=df.index)

    out = pd.DataFrame()
    out[student_col] = names
    out[REGISTRATION_COL] = reg_values.map(
        lambda x: "" if x is None or (isinstance(x, float) and pd.isna(x)) else str(x).strip()
    )

    unknown_samples: list[str] = []

    if use_color_rules:
        from openpyxl import load_workbook

        wb = load_workbook(inp, data_only=False)
        ws = wb[MATRIX_SHEET]
        headers = [c.value for c in ws[1]]
        col_idx = {h: i + 1 for i, h in enumerate(headers) if h is not None}

        for col in assignment_cols:
            grades = []
            for r_i, name in enumerate(names):
                excel_row = r_i + 2
                if col not in col_idx:
                    grades.append(0.0)
                    continue
                cell = ws.cell(row=excel_row, column=col_idx[col])
                rgb = cell_rgb_string(cell)
                val = cell.value
                g = grade_from_colored_cell(
                    val,
                    rgb,
                    str(name).strip(),
                    str(col).strip(),
                    assignment_meta,
                    attachment_meta,
                    now_utc,
                )
                grades.append(g)
                if (
                    not fill_is_red(rgb)
                    and not fill_is_green(rgb)
                    and g == 0.0
                    and val is not None
                    and pd.notna(val)
                ):
                    s = str(val).strip()
                    if s and s not in ("Done", "Missing", "Open") and not s.startswith("Late"):
                        if len(unknown_samples) < 5 and s not in unknown_samples:
                            unknown_samples.append(s)
            out[col] = grades
        wb.close()
    else:
        for col in assignment_cols:
            grades = []
            for v in df[col]:
                g = status_to_grade(v)
                grades.append(g)
                if g == 0.0 and pd.notna(v):
                    s = str(v).strip()
                    if s and s not in ("Done", "Missing", "Open") and not s.startswith("Late"):
                        if len(unknown_samples) < 5 and s not in unknown_samples:
                            unknown_samples.append(s)
            out[col] = grades

    for c in assignment_cols:
        if c not in out.columns:
            out[c] = 0.0

    ordered_cols = [student_col, REGISTRATION_COL] + assignment_cols
    out = out.reindex(columns=ordered_cols)

    sheet = SHEET_NAME[:31]

    with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
        out.to_excel(writer, sheet_name=sheet, index=False)

    print("Wrote:", args.output)
    print("Sheet:", sheet)
    if use_color_rules:
        print(
            "Used colored .xlsx rules: red -> 0; green -> Missing band using",
            GREEN_HOURS_THRESHOLD,
            "h from CreatedUTC to attachment (or now); attachment after due -> 0.",
        )
    print(
        "Columns:",
        student_col,
        "+",
        REGISTRATION_COL,
        "+",
        len(assignment_cols),
        "assignment grade(s)",
    )
    if unknown_samples:
        print("Note: unmapped status strings treated as 0:", unknown_samples)
    if not reg_src_col and not used_registration_file:
        print(
            "Note: no registration column in matrix and no registration file used; "
            f"'{REGISTRATION_COL}' left blank. Add column to matrix or -r / student_registrations.*"
        )


if __name__ == "__main__":
    main()
