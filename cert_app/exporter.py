from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from .constants import BASE_COLUMNS
from .excel_loader import certificate_status, summarize_category
from .models import Person


def export_people_to_excel(people: list[Person], categories: list[str], output_path: str | Path) -> None:
    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "人员汇总"
    detail_sheet = workbook.create_sheet("证书明细")

    _write_summary(summary_sheet, people, categories)
    _write_details(detail_sheet, people)

    workbook.save(output_path)


def _write_summary(sheet, people: list[Person], categories: list[str]) -> None:
    headers = BASE_COLUMNS + categories
    sheet.append(headers)

    for person in people:
        row = [
            person.sequence,
            person.name,
            person.id_number,
            person.position,
            person.department,
            person.employment_type,
        ]
        row.extend(summarize_category(person, category) for category in categories)
        sheet.append(row)

    _style_sheet(sheet, widths=[8, 12, 22, 14, 20, 14, *([18] * len(categories))])


def _write_details(sheet, people: list[Person]) -> None:
    headers = [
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
        "状态",
        "备注",
    ]
    sheet.append(headers)

    for person in people:
        for certificates in person.certificates.values():
            for cert in certificates:
                sheet.append(
                    [
                        person.sequence,
                        person.name,
                        person.id_number,
                        person.position,
                        person.department,
                        person.employment_type,
                        cert.category,
                        cert.name,
                        cert.number,
                        cert.expires_on,
                        cert.issuer,
                        certificate_status(cert.expires_on),
                        cert.note,
                    ]
                )

    _style_sheet(sheet, widths=[8, 12, 22, 14, 20, 14, 14, 16, 18, 16, 22, 12, 20])
    for cell in sheet["J"][1:]:
        cell.number_format = "yyyy-mm-dd"


def _style_sheet(sheet, widths: list[int]) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for index, width in enumerate(widths, start=1):
        column_letter = sheet.cell(row=1, column=index).column_letter
        sheet.column_dimensions[column_letter].width = width

    sheet.freeze_panes = "A2"
    if sheet.max_row > 1:
        sheet.auto_filter.ref = sheet.dimensions

    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="center")
