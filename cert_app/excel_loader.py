from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .constants import CERT_CATEGORIES, EXPIRING_SOON_DAYS, REQUIRED_COLUMNS
from .models import Certificate, Person


class ExcelFormatError(ValueError):
    """Raised when the selected Excel file does not match the expected table."""

    def __init__(self, message: str, errors: list[str] | None = None) -> None:
        super().__init__(message)
        self.errors = errors or [message]


def load_people_from_excel(path: str | Path) -> list[Person]:
    return load_people_from_excels([path])


def load_people_from_excels(paths: list[str | Path] | tuple[str | Path, ...]) -> list[Person]:
    people_by_key: dict[str, Person] = {}
    order: list[str] = []
    errors: list[str] = []

    for path in paths:
        _load_people_into(path, people_by_key, order, errors)

    if errors:
        raise ExcelFormatError("Excel 数据校验未通过", errors)

    return [people_by_key[key] for key in order]


def _load_people_into(
    path: str | Path,
    people_by_key: dict[str, Person],
    order: list[str],
    errors: list[str],
) -> None:
    source = Path(path)
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active

    header_map = _read_header(sheet)
    missing = [column for column in REQUIRED_COLUMNS if column not in header_map]
    if missing:
        errors.append(f"{source.name}：缺少必要表头：{'、'.join(missing)}")
        return

    for row_index in range(2, sheet.max_row + 1):
        row = {column: _cell_value(sheet.cell(row=row_index, column=col_index)) for column, col_index in header_map.items()}
        if _is_blank_row(row):
            continue

        row_errors = _validate_row(row, source.name, row_index)
        if row_errors:
            errors.extend(row_errors)
            continue

        person = _person_from_row(row)
        key = person.key
        if key not in people_by_key:
            people_by_key[key] = person
            order.append(key)
        else:
            errors.extend(_validate_person_consistency(people_by_key[key], person, source.name, row_index))
            _merge_person_base_info(people_by_key[key], person)

        cert = _certificate_from_row(row)
        if cert:
            people_by_key[key].certificates.setdefault(cert.category, []).append(cert)


def certificate_status(expires_on: date | None, today: date | None = None) -> str:
    if expires_on is None:
        return "未填日期"

    current = today or date.today()
    days_left = (expires_on - current).days
    if days_left < 0:
        return "已过期"
    if days_left <= EXPIRING_SOON_DAYS:
        return "即将到期"
    return "正常"


def summarize_category(person: Person, category: str) -> str:
    certificates = person.certificates.get(category, [])
    if not certificates:
        return "0 本"

    expired = sum(1 for item in certificates if certificate_status(item.expires_on) == "已过期")
    expiring = sum(1 for item in certificates if certificate_status(item.expires_on) == "即将到期")

    summary = f"{len(certificates)} 本"
    if expired:
        return f"{summary}，{expired} 本过期"
    if expiring:
        return f"{summary}，{expiring} 本即将到期"
    return summary


def _read_header(sheet: Any) -> dict[str, int]:
    header_map: dict[str, int] = {}
    for cell in sheet[1]:
        value = _normalize_text(cell.value)
        if value:
            header_map[value] = cell.column
    return header_map


def _person_from_row(row: dict[str, Any]) -> Person:
    return Person(
        sequence=_normalize_text(row.get("序号")),
        name=_normalize_text(row.get("姓名")),
        id_number=_normalize_text(row.get("身份证号")),
        position=_normalize_text(row.get("岗位")),
        department=_normalize_text(row.get("单位")),
        employment_type=_normalize_text(row.get("用工性质")),
    )


def _certificate_from_row(row: dict[str, Any]) -> Certificate | None:
    category = _normalize_text(row.get("证书大类"))
    name = _normalize_text(row.get("证书名称"))
    number = _normalize_text(row.get("证书编号"))
    expires_on = _parse_date(row.get("证书到期时间"))
    issuer = _normalize_text(row.get("发证机构"))
    note = _normalize_text(row.get("备注"))

    if not any([category, name, number, expires_on, issuer, note]):
        return None

    if not category:
        category = "未分类"

    return Certificate(
        category=category,
        name=name,
        number=number,
        expires_on=expires_on,
        issuer=issuer,
        note=note,
    )


def _validate_row(row: dict[str, Any], source_name: str, row_index: int) -> list[str]:
    errors: list[str] = []
    prefix = f"{source_name} 第 {row_index} 行"

    for column in ["序号", "姓名", "身份证号", "岗位", "单位", "用工性质"]:
        if not _normalize_text(row.get(column)):
            errors.append(f"{prefix}：{column} 不能为空")

    id_number = _normalize_text(row.get("身份证号"))
    if id_number and not _is_valid_id_number(id_number):
        errors.append(f"{prefix}：身份证号格式不规范")

    category = _normalize_text(row.get("证书大类"))
    name = _normalize_text(row.get("证书名称"))
    number = _normalize_text(row.get("证书编号"))
    expires_raw = row.get("证书到期时间")
    expires_text = _normalize_text(expires_raw)
    expires_on = _parse_date(expires_raw)
    issuer = _normalize_text(row.get("发证机构"))

    cert_values = [category, name, number, expires_text, issuer]
    has_any_cert_value = any(cert_values)
    if has_any_cert_value:
        required_cert_fields = {
            "证书大类": category,
            "证书名称": name,
            "证书编号": number,
            "证书到期时间": expires_text,
            "发证机构": issuer,
        }
        for column, value in required_cert_fields.items():
            if not value:
                errors.append(f"{prefix}：已填写证书信息时，{column} 不能为空")

        if expires_text and expires_on is None:
            errors.append(f"{prefix}：证书到期时间格式不正确，请使用 yyyy-mm-dd，例如 2027-05-01")

    return errors


def _validate_person_consistency(existing: Person, incoming: Person, source_name: str, row_index: int) -> list[str]:
    errors: list[str] = []
    prefix = f"{source_name} 第 {row_index} 行"
    fields = [
        ("姓名", existing.name, incoming.name),
        ("岗位", existing.position, incoming.position),
        ("单位", existing.department, incoming.department),
        ("用工性质", existing.employment_type, incoming.employment_type),
    ]
    for label, existing_value, incoming_value in fields:
        if existing_value and incoming_value and existing_value != incoming_value:
            errors.append(
                f"{prefix}：同一身份证号的{label}不一致，已有值为“{existing_value}”，当前值为“{incoming_value}”"
            )
    return errors


def _merge_person_base_info(existing: Person, incoming: Person) -> None:
    if not existing.sequence:
        existing.sequence = incoming.sequence
    if not existing.name:
        existing.name = incoming.name
    if not existing.id_number:
        existing.id_number = incoming.id_number
    if not existing.position:
        existing.position = incoming.position
    if not existing.department:
        existing.department = incoming.department
    if not existing.employment_type:
        existing.employment_type = incoming.employment_type


def _is_blank_row(row: dict[str, Any]) -> bool:
    return not any(_normalize_text(value) for value in row.values())


def _cell_value(cell: Any) -> Any:
    return cell.value


def _normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _parse_date(value: Any) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    text = _normalize_text(value)
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _is_valid_id_number(value: str) -> bool:
    normalized = value.strip()
    if len(normalized) == 18:
        return normalized[:17].isdigit() and (normalized[-1].isdigit() or normalized[-1].upper() == "X")
    if len(normalized) == 15:
        return normalized.isdigit()
    return False


def known_categories(people: list[Person]) -> list[str]:
    categories = list(CERT_CATEGORIES)
    seen = set(categories)
    for person in people:
        for category in person.certificates:
            if category not in seen:
                categories.append(category)
                seen.add(category)
    return categories
