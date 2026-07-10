"""
build.py — Tự động build dashboard i-Learning từ data/latest.xlsx + template.html
Chạy: python build.py
(GitHub Action build.yml sẽ tự chạy file này mỗi khi data/latest.xlsx được cập nhật)
"""

import json
import re
import sys
from pathlib import Path

import openpyxl

TEMPLATE_PATH = Path("template.html")
DATA_PATH = Path("data/latest.xlsx")
OUTPUT_PATH = Path("index.html")

REQUIRED_CLASS_SHEET = "i-Learning Summary"
REQUIRED_STUDENT_SHEET = "i-Learning Student Summary"


def load_region_map(template_text: str) -> dict:
    """Lấy REGION_MAP đã được bake sẵn trong template.html, không cần khai báo lại ở đây."""
    m = re.search(r"const REGION_MAP = (\{.*?\});", template_text, re.S)
    if not m:
        raise RuntimeError("Không tìm thấy REGION_MAP trong template.html — kiểm tra lại file template.")
    return json.loads(m.group(1))


def num(v):
    return v if v is not None else 0


def build_records(ws, region_map: dict, is_student: bool) -> list:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header = rows[0]
    idx = {h: i for i, h in enumerate(header)}

    def col(key):
        if key not in idx:
            raise RuntimeError(f'Sheet "{ws.title}" thiếu cột "{key}". Kiểm tra lại file export.')
        return idx[key]

    branch_col = col("Branch")
    program_col = col("Program")
    syllabus_col = col("Syllabus")
    class_col = col("Class")
    field_cols = {
        "ib_c": col("i-Build Completed"), "ib_t": col("i-Build Total"),
        "ir_c": col("i-Read Completed"), "ir_t": col("i-Read Total"),
        "il_c": col("i-Listen Completed"), "il_t": col("i-Listen Total"),
        "im_c": col("i-Imagine Completed"), "im_t": col("i-Imagine Total"),
        "ic_c": col("i-Create Completed"), "ic_t": col("i-Create Total"),
        "tot_c": col("Completed Activities"), "tot_t": col("Total Activities"),
    }
    if is_student:
        id_col = col("ID")
        name_col = col("Name")

    out = []
    for r in rows[1:]:
        if r is None or r[branch_col] is None:
            continue
        branch = str(r[branch_col]).strip()
        rec = {
            "region": region_map.get(branch, "Chưa gán vùng"),
            "branch": branch,
            "program": r[program_col],
            "syllabus": r[syllabus_col],
            "class_name": r[class_col],
        }
        for key, c in field_cols.items():
            rec[key] = num(r[c])
        if is_student:
            rec["student_id"] = r[id_col]
            rec["name"] = str(r[name_col]).strip() if r[name_col] else ""
        out.append(rec)
    return out


def main():
    if not TEMPLATE_PATH.exists():
        sys.exit(f"Không tìm thấy {TEMPLATE_PATH}")
    if not DATA_PATH.exists():
        sys.exit(f"Không tìm thấy {DATA_PATH} — hãy upload đè file export mới vào data/latest.xlsx")

    template_text = TEMPLATE_PATH.read_text(encoding="utf-8")
    region_map = load_region_map(template_text)

    wb = openpyxl.load_workbook(DATA_PATH, data_only=True)
    missing = [s for s in (REQUIRED_CLASS_SHEET, REQUIRED_STUDENT_SHEET) if s not in wb.sheetnames]
    if missing:
        sys.exit(
            f"File {DATA_PATH} thiếu sheet: {', '.join(missing)}. "
            f"Sheet hiện có: {', '.join(wb.sheetnames)}"
        )

    class_data = build_records(wb[REQUIRED_CLASS_SHEET], region_map, is_student=False)
    student_data = build_records(wb[REQUIRED_STUDENT_SHEET], region_map, is_student=True)

    class_json = json.dumps(class_data, ensure_ascii=False, separators=(",", ":"))
    student_json = json.dumps(student_data, ensure_ascii=False, separators=(",", ":"))

    if "__CLASS_DATA__" not in template_text or "__STUDENT_DATA__" not in template_text:
        sys.exit("template.html bị thiếu placeholder __CLASS_DATA__ / __STUDENT_DATA__.")

    output = template_text.replace("__CLASS_DATA__", class_json).replace("__STUDENT_DATA__", student_json)
    OUTPUT_PATH.write_text(output, encoding="utf-8")

    print(f"✅ Build xong: {len(class_data)} lớp, {len(student_data)} học viên -> {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
