from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation


HEADERS = [
    "序号",
    "姓名",
    "身份证号",
    "岗位",
    "单位",
    "用工性质",
    "证书大类",
    "证书名称",
    "证书编号",
    "证书到期时间",
    "发证机构",
    "备注",
]

CATEGORIES = ["特种作业证", "特种设备证", "安防证"]

EXAMPLE_ROWS = [
    [1, "张三", "110101199001011234", "电工", "一队", "合同工", "特种作业证", "电工证", "TZ-A001", "2027-05-01", "XX应急管理局", ""],
    [1, "张三", "110101199001011234", "电工", "一队", "合同工", "特种作业证", "登高证", "TZ-A002", "2026-08-01", "XX应急管理局", ""],
    [1, "张三", "110101199001011234", "电工", "一队", "合同工", "安防证", "保安员证", "AF-B001", "2028-03-01", "XX机构", ""],
]


def create_template() -> Path:
    root = Path(__file__).resolve().parents[1]
    output_dir = root / "templates"
    output_dir.mkdir(exist_ok=True)
    output_path = output_dir / "证书信息模板.xlsx"

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "证书信息"
    sheet.append(HEADERS)

    for row in EXAMPLE_ROWS:
        sheet.append(row)

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = [8, 12, 22, 14, 18, 14, 14, 16, 18, 16, 22, 18]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[sheet.cell(row=1, column=index).column_letter].width = width

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:L{max(sheet.max_row, 200)}"

    category_validation = DataValidation(
        type="list",
        formula1='"' + ",".join(CATEGORIES) + '"',
        allow_blank=True,
    )
    sheet.add_data_validation(category_validation)
    category_validation.add("G2:G500")

    for cell in sheet["J"][1:]:
        cell.number_format = "yyyy-mm-dd"

    workbook.save(output_path)
    return output_path


if __name__ == "__main__":
    print(create_template())
