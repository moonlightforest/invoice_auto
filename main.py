# -*- coding: utf-8 -*-
from __future__ import annotations

import csv
import math
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import numbers


def u(text: str) -> str:
    return text.encode("ascii").decode("unicode_escape")


BASE_DIR = Path(r"D:\AI-Codex\invoice_auto")
TAOBAO_DIR = BASE_DIR / "input" / "taobao_export"
TEMPLATE_DIR = BASE_DIR / "input" / "tax_template"
OUTPUT_DIR = BASE_DIR / "output"
ARCHIVE_DIR = BASE_DIR / "archive" / u(r"\u5df2\u5904\u7406\u539f\u59cb\u6587\u4ef6")
CONFIG_FILE = BASE_DIR / "config.yaml"

BASE_SHEET = u(r"1-\u53d1\u7968\u57fa\u672c\u4fe1\u606f")
DETAIL_SHEET = u(r"2-\u53d1\u7968\u660e\u7ec6\u4fe1\u606f")
WRITE_START_ROW = 4

DEFAULT_CONFIG = {
    "project_name": u(r"\u529e\u516c\u7528\u54c1"),
    "tax_code": "1060401990000000000",
    "seller_bank": "1",
    "seller_bank_account": "1",
    "default_tax_rate": "0.01",
    "amount_tolerance": 0.01,
}

TAOBAO_KEYWORD = "invoice_taxBureauInvoiceInfo"
TEMPLATE_KEYWORDS = (
    u(r"\u6279\u91cf\u5f00\u7968"),
    u(r"\u5bfc\u5165\u5f00\u7968\u6a21\u677f"),
    u(r"\u5f00\u7968\u6a21\u677f"),
)
BAD_SUFFIXES = {".tmp", ".crdownload", ".part"}

S = {
    "invoice_no": u(r"\u53d1\u7968\u6d41\u6c34\u53f7"),
    "buyer_name": u(r"\u8d2d\u4e70\u65b9\u540d\u79f0"),
    "buyer_tax_no": u(r"\u8d2d\u4e70\u65b9\u7a0e\u53f7"),
    "seller_bank": u(r"\u9500\u552e\u65b9\u5f00\u6237\u884c"),
    "seller_bank_account": u(r"\u9500\u552e\u65b9\u94f6\u884c\u8d26\u53f7"),
    "project_name": u(r"\u9879\u76ee\u540d\u79f0"),
    "tax_code": u(r"\u5546\u54c1\u548c\u670d\u52a1\u7a0e\u6536\u7f16\u7801"),
    "amount": u(r"\u91d1\u989d"),
    "tax_rate": u(r"\u7a0e\u7387"),
    "error_type": u(r"\u5f02\u5e38\u7c7b\u578b"),
    "row_no": u(r"\u6e90\u884c\u53f7"),
    "description": u(r"\u8bf4\u660e"),
    "headers": u(r"\u5f53\u524d\u8868\u5934"),
}

BASE_REQUIRED = {
    "invoice_no": (
        S["invoice_no"], u(r"\u53d1\u7968\u8bf7\u6c42\u6d41\u6c34\u53f7"),
        u(r"\u6d41\u6c34\u53f7"), u(r"\u8ba2\u5355\u53f7"), u(r"\u7533\u8bf7\u6d41\u6c34\u53f7"),
    ),
    "buyer_name": (
        S["buyer_name"], u(r"\u8d2d\u65b9\u540d\u79f0"), u(r"\u5ba2\u6237\u540d\u79f0"),
        u(r"\u62ac\u5934\u540d\u79f0"), u(r"\u53d1\u7968\u62ac\u5934"),
    ),
    "buyer_tax_no": (
        S["buyer_tax_no"], u(r"\u8d2d\u65b9\u7a0e\u53f7"), u(r"\u7eb3\u7a0e\u4eba\u8bc6\u522b\u53f7"),
        u(r"\u7edf\u4e00\u793e\u4f1a\u4fe1\u7528\u4ee3\u7801"), u(r"\u7a0e\u53f7"),
    ),
}

DETAIL_REQUIRED = {
    "invoice_no": BASE_REQUIRED["invoice_no"],
    "amount": (
        S["amount"], u(r"\u4e0d\u542b\u7a0e\u91d1\u989d"), u(r"\u4ef7\u7a0e\u5408\u8ba1"),
        u(r"\u5546\u54c1\u91d1\u989d"), u(r"\u5f00\u7968\u91d1\u989d"),
    ),
    "tax_code": (
        u(r"\u5546\u54c1\u7f16\u7801"), S["tax_code"],
        u(r"\u7a0e\u6536\u5206\u7c7b\u7f16\u7801"), u(r"\u7a0e\u6536\u7f16\u7801"),
    ),
}

OPTIONAL_ALIASES = {
    "tax_rate": (S["tax_rate"], u(r"\u5f81\u6536\u7387")),
    "project_name": (
        S["project_name"], u(r"\u5546\u54c1\u540d\u79f0"),
        u(r"\u8d27\u7269\u6216\u5e94\u7a0e\u52b3\u52a1\u3001\u670d\u52a1\u540d\u79f0"),
    ),
    "seller_bank": (S["seller_bank"], u(r"\u9500\u65b9\u5f00\u6237\u884c")),
    "seller_bank_account": (S["seller_bank_account"], u(r"\u9500\u65b9\u94f6\u884c\u8d26\u53f7")),
}

LONG_TEXT_FIELDS = (
    u(r"\u7a0e\u53f7"), u(r"\u7eb3\u7a0e\u4eba\u8bc6\u522b\u53f7"),
    u(r"\u7edf\u4e00\u793e\u4f1a\u4fe1\u7528\u4ee3\u7801"), S["tax_code"],
    u(r"\u7a0e\u6536\u5206\u7c7b\u7f16\u7801"), u(r"\u5546\u54c1\u7f16\u7801"),
    S["invoice_no"], u(r"\u6d41\u6c34\u53f7"), u(r"\u94f6\u884c\u8d26\u53f7"), u(r"\u8d26\u53f7"),
)


class InvoiceError(Exception):
    pass


def msg(text: str) -> str:
    return u(text)


def ensure_dirs() -> None:
    for path in (TAOBAO_DIR, TEMPLATE_DIR, OUTPUT_DIR, ARCHIVE_DIR):
        path.mkdir(parents=True, exist_ok=True)


def load_config() -> dict[str, Any]:
    config = DEFAULT_CONFIG.copy()
    if not CONFIG_FILE.exists():
        return config
    for line in CONFIG_FILE.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or ":" not in line:
            continue
        key, value = line.split(":", 1)
        key = key.strip()
        value = value.strip().strip("'").strip('"')
        if key == "amount_tolerance":
            try:
                config[key] = float(value)
            except ValueError:
                config[key] = DEFAULT_CONFIG[key]
        elif key:
            config[key] = value
    return config


def is_usable_file(path: Path, suffixes: set[str]) -> bool:
    return (
        path.is_file()
        and path.suffix.lower() in suffixes
        and not path.name.startswith("~$")
        and path.suffix.lower() not in BAD_SUFFIXES
    )


def choose_latest_file(folder: Path, suffixes: set[str], keywords: tuple[str, ...]) -> Path:
    files = [p for p in folder.iterdir() if is_usable_file(p, suffixes)]
    if not files:
        raise InvoiceError(msg(r"\u6ca1\u6709\u627e\u5230\u53ef\u7528\u6587\u4ef6\uff1a") + str(folder))
    matched = [p for p in files if any(k.lower() in p.name.lower() for k in keywords)]
    return max(matched or files, key=lambda p: p.stat().st_mtime)


def read_csv_text(path: Path) -> pd.DataFrame:
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "gbk", "gb18030"):
        try:
            return pd.read_csv(path, encoding=encoding, dtype=str, keep_default_na=False, quoting=csv.QUOTE_MINIMAL)
        except UnicodeDecodeError as exc:
            last_error = exc
        except Exception as exc:
            last_error = exc
    raise InvoiceError(msg(r"CSV \u7f16\u7801\u8bfb\u53d6\u5931\u8d25\uff1a") + f"{path}; {last_error}")


def read_taobao_file(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        df = read_csv_text(path)
    elif path.suffix.lower() in {".xlsx", ".xls"}:
        df = pd.read_excel(path, dtype=str, keep_default_na=False)
    else:
        raise InvoiceError(msg(r"\u4e0d\u652f\u6301\u7684\u6dd8\u5b9d\u6587\u4ef6\u7c7b\u578b\uff1a") + str(path))
    df.columns = [str(c).strip() for c in df.columns]
    return df.fillna("").astype(str)


def has_tax_export_sheets(path: Path) -> bool:
    if path.suffix.lower() != ".xlsx":
        return False
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ok = BASE_SHEET in wb.sheetnames and DETAIL_SHEET in wb.sheetnames
        wb.close()
        return ok
    except Exception:
        return False


def sheet_records(ws) -> list[dict[str, str]]:
    headers = [normalize(cell.value) for cell in ws[3]]
    records: list[dict[str, str]] = []
    for row in ws.iter_rows(min_row=WRITE_START_ROW, values_only=True):
        if not any(normalize(value) for value in row):
            continue
        record: dict[str, str] = {}
        for header, value in zip(headers, row):
            if header and header not in record:
                record[header] = normalize(value)
        records.append(record)
    return records


def record_value(record: dict[str, str], aliases: tuple[str, ...]) -> str:
    for alias in aliases:
        if alias in record:
            value = normalize(record.get(alias, ""))
            if value:
                return value
    compact_record = {key.replace(" ", "").replace("\n", ""): value for key, value in record.items()}
    for alias in aliases:
        compact_alias = alias.replace(" ", "").replace("\n", "")
        for key, value in compact_record.items():
            if compact_alias in key:
                value = normalize(value)
                if value:
                    return value
    return ""


def make_records_from_tax_export(path: Path, config: dict[str, Any]) -> tuple[list[dict[str, str]], list[dict[str, str]], list[dict[str, str]]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        base_records = sheet_records(wb[BASE_SHEET])
        detail_records = sheet_records(wb[DETAIL_SHEET])
    finally:
        wb.close()

    errors: list[dict[str, str]] = []
    default_tax_rate = normalize(config.get("default_tax_rate", ""))
    if to_decimal(default_tax_rate) is None:
        default_tax_rate = ""

    tax_code = normalize(config.get("tax_code", ""))
    project_name = normalize(config.get("project_name", DEFAULT_CONFIG["project_name"]))
    seller_bank = normalize(config.get("seller_bank", "1"))
    seller_bank_account = normalize(config.get("seller_bank_account", "1"))

    for index, record in enumerate(base_records, start=WRITE_START_ROW):
        invoice_no = record_value(record, BASE_REQUIRED["invoice_no"])
        buyer_name = record_value(record, BASE_REQUIRED["buyer_name"])
        buyer_tax_no = record_value(record, BASE_REQUIRED["buyer_tax_no"])
        record[S["seller_bank"]] = seller_bank
        record[S["seller_bank_account"]] = seller_bank_account
        if not invoice_no:
            errors.append(err(msg(r"\u53d1\u7968\u6d41\u6c34\u53f7\u4e3a\u7a7a"), **{S["row_no"]: str(index), S["buyer_name"]: buyer_name}))
        if not buyer_name:
            errors.append(err(msg(r"\u8d2d\u4e70\u65b9\u540d\u79f0\u4e3a\u7a7a"), **{S["row_no"]: str(index), S["invoice_no"]: invoice_no}))
        if buyer_name and is_enterprise_title(buyer_name, buyer_tax_no) and not buyer_tax_no:
            errors.append(err(msg(r"\u4f01\u4e1a\u62ac\u5934\u4f46\u7a0e\u53f7\u4e3a\u7a7a"), **{S["row_no"]: str(index), S["invoice_no"]: invoice_no, S["buyer_name"]: buyer_name}))

    for index, record in enumerate(detail_records, start=WRITE_START_ROW):
        invoice_no = record_value(record, DETAIL_REQUIRED["invoice_no"])
        amount = record_value(record, DETAIL_REQUIRED["amount"])
        tax_rate = record_value(record, OPTIONAL_ALIASES["tax_rate"])
        record[S["project_name"]] = project_name
        record[S["tax_code"]] = tax_code
        if not tax_rate:
            record[S["tax_rate"]] = default_tax_rate
            tax_rate = default_tax_rate
        if not invoice_no:
            errors.append(err(msg(r"\u53d1\u7968\u6d41\u6c34\u53f7\u4e3a\u7a7a"), **{S["row_no"]: str(index)}))
        if to_decimal(amount) is None:
            errors.append(err(msg(r"\u91d1\u989d\u4e3a\u7a7a\u6216\u4e0d\u662f\u6570\u5b57"), **{S["row_no"]: str(index), S["invoice_no"]: invoice_no}))
        if not tax_code:
            errors.append(err(msg(r"\u5546\u54c1\u7f16\u7801\u4e3a\u7a7a"), **{S["row_no"]: str(index), S["invoice_no"]: invoice_no}))
        if not tax_rate:
            errors.append(err(msg(r"\u7a0e\u7387\u4e3a\u7a7a\u4e14\u9ed8\u8ba4\u7a0e\u7387\u4e0d\u53ef\u7528"), **{S["row_no"]: str(index), S["invoice_no"]: invoice_no}))

    base_nos = {record_value(record, BASE_REQUIRED["invoice_no"]) for record in base_records if record_value(record, BASE_REQUIRED["invoice_no"])}
    detail_nos = {record_value(record, DETAIL_REQUIRED["invoice_no"]) for record in detail_records if record_value(record, DETAIL_REQUIRED["invoice_no"])}
    for invoice_no in sorted(detail_nos - base_nos):
        errors.append(err(msg(r"\u660e\u7ec6\u6ca1\u6709\u5bf9\u5e94\u57fa\u672c\u4fe1\u606f"), **{S["invoice_no"]: invoice_no}))
    for invoice_no in sorted(base_nos - detail_nos):
        errors.append(err(msg(r"\u57fa\u672c\u4fe1\u606f\u6ca1\u6709\u5bf9\u5e94\u660e\u7ec6"), **{S["invoice_no"]: invoice_no}))

    return base_records, detail_records, errors


def normalize(value: Any) -> str:
    text = "" if value is None else str(value).strip()
    return "" if text.lower() in {"nan", "none"} else text


def find_col(columns: list[str], aliases: tuple[str, ...]) -> str | None:
    compact = {col: col.replace(" ", "").replace("\n", "") for col in columns}
    for alias in aliases:
        alias = alias.replace(" ", "").replace("\n", "")
        for col, col_value in compact.items():
            if col_value == alias or alias in col_value:
                return col
    return None


def build_mapping(columns: list[str]) -> tuple[dict[str, str | None], dict[str, str | None]]:
    base = {key: find_col(columns, aliases) for key, aliases in BASE_REQUIRED.items()}
    detail = {key: find_col(columns, aliases) for key, aliases in DETAIL_REQUIRED.items()}
    for key, aliases in OPTIONAL_ALIASES.items():
        found = find_col(columns, aliases)
        base[key] = found
        detail[key] = found
    return base, detail


def to_decimal(value: str) -> float | None:
    text = normalize(value).replace(",", "")
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return None if math.isnan(number) or math.isinf(number) else number


def is_enterprise_title(name: str, tax_no: str) -> bool:
    if tax_no:
        return True
    words = (
        u(r"\u516c\u53f8"), u(r"\u4f01\u4e1a"), u(r"\u96c6\u56e2"), u(r"\u4e2d\u5fc3"),
        u(r"\u5e97"), u(r"\u5382"), u(r"\u9662"), u(r"\u6240"), u(r"\u90e8"), u(r"\u5408\u4f5c\u793e"),
    )
    return any(word in name for word in words)


def err(error_type: str, **fields: Any) -> dict[str, str]:
    row = {S["error_type"]: error_type}
    row.update({k: normalize(v) for k, v in fields.items()})
    return row


def make_records(df: pd.DataFrame, config: dict[str, Any]) -> tuple[list[dict[str, str]], list[dict[str, str]], list[dict[str, str]]]:
    if df.empty or not list(df.columns):
        return [], [], [err(msg(r"\u8868\u5934\u65e0\u6cd5\u8bc6\u522b"), **{S["description"]: msg(r"\u6dd8\u5b9d\u6587\u4ef6\u4e3a\u7a7a\u6216\u6ca1\u6709\u8868\u5934")})]

    columns = list(df.columns)
    base_map, detail_map = build_mapping(columns)
    missing = [
        key for key, value in {
            "base.invoice_no": base_map["invoice_no"],
            "base.buyer_name": base_map["buyer_name"],
            "base.buyer_tax_no": base_map["buyer_tax_no"],
            "detail.invoice_no": detail_map["invoice_no"],
            "detail.amount": detail_map["amount"],
            "detail.tax_code": detail_map["tax_code"],
        }.items() if not value
    ]
    if missing:
        return [], [], [err(
            msg(r"\u8868\u5934\u65e0\u6cd5\u8bc6\u522b"),
            **{
                S["description"]: msg(r"\u7f3a\u5c11\u5b57\u6bb5\uff1a") + ", ".join(missing),
                S["headers"]: " | ".join(columns),
            },
        )]

    default_tax_rate = normalize(config.get("default_tax_rate", ""))
    if to_decimal(default_tax_rate) is None:
        default_tax_rate = ""

    errors: list[dict[str, str]] = []
    base_by_invoice: dict[str, dict[str, str]] = {}
    details: list[dict[str, str]] = []

    for index, row in df.iterrows():
        row_no = str(index + 2)
        invoice_no = normalize(row[base_map["invoice_no"]])
        buyer_name = normalize(row[base_map["buyer_name"]])
        buyer_tax_no = normalize(row[base_map["buyer_tax_no"]])
        amount = normalize(row[detail_map["amount"]])
        source_tax_code = normalize(row[detail_map["tax_code"]])

        tax_rate_col = detail_map.get("tax_rate")
        project_col = detail_map.get("project_name")
        tax_rate = normalize(row[tax_rate_col]) if tax_rate_col else ""
        project_name = normalize(row[project_col]) if project_col else ""
        if not tax_rate:
            tax_rate = default_tax_rate
        if not project_name:
            project_name = normalize(config.get("project_name", DEFAULT_CONFIG["project_name"]))
        tax_code = normalize(config.get("tax_code", "")) or source_tax_code

        checks = []
        if not invoice_no:
            checks.append(msg(r"\u53d1\u7968\u6d41\u6c34\u53f7\u4e3a\u7a7a"))
        if not buyer_name:
            checks.append(msg(r"\u8d2d\u4e70\u65b9\u540d\u79f0\u4e3a\u7a7a"))
        if buyer_name and is_enterprise_title(buyer_name, buyer_tax_no) and not buyer_tax_no:
            checks.append(msg(r"\u4f01\u4e1a\u62ac\u5934\u4f46\u7a0e\u53f7\u4e3a\u7a7a"))
        if to_decimal(amount) is None:
            checks.append(msg(r"\u91d1\u989d\u4e3a\u7a7a\u6216\u4e0d\u662f\u6570\u5b57"))
        if not tax_code and not source_tax_code:
            checks.append(msg(r"\u5546\u54c1\u7f16\u7801\u4e3a\u7a7a"))
        if not tax_rate:
            checks.append(msg(r"\u7a0e\u7387\u4e3a\u7a7a\u4e14\u9ed8\u8ba4\u7a0e\u7387\u4e0d\u53ef\u7528"))

        for item in checks:
            errors.append(err(item, **{S["row_no"]: row_no, S["invoice_no"]: invoice_no, S["buyer_name"]: buyer_name}))

        if invoice_no:
            base_by_invoice.setdefault(invoice_no, {
                S["invoice_no"]: invoice_no,
                S["buyer_name"]: buyer_name,
                S["buyer_tax_no"]: buyer_tax_no,
                S["seller_bank"]: normalize(config.get("seller_bank", "1")),
                S["seller_bank_account"]: normalize(config.get("seller_bank_account", "1")),
            })
            details.append({
                S["invoice_no"]: invoice_no,
                S["project_name"]: project_name,
                S["tax_code"]: tax_code,
                S["amount"]: amount,
                S["tax_rate"]: tax_rate,
            })

    base_nos = set(base_by_invoice)
    detail_nos = {record[S["invoice_no"]] for record in details}
    for invoice_no in sorted(detail_nos - base_nos):
        errors.append(err(msg(r"\u660e\u7ec6\u6ca1\u6709\u5bf9\u5e94\u57fa\u672c\u4fe1\u606f"), **{S["invoice_no"]: invoice_no}))
    for invoice_no in sorted(base_nos - detail_nos):
        errors.append(err(msg(r"\u57fa\u672c\u4fe1\u606f\u6ca1\u6709\u5bf9\u5e94\u660e\u7ec6"), **{S["invoice_no"]: invoice_no}))
    return list(base_by_invoice.values()), details, errors


def find_header_columns(ws, names: list[str]) -> dict[str, int]:
    headers: dict[str, int] = {}
    for cell in ws[WRITE_START_ROW - 1]:
        value = normalize(cell.value)
        if value and value not in headers:
            headers[value] = cell.column
    result: dict[str, int] = {}
    for name in names:
        if name in headers:
            result[name] = headers[name]
            continue
        for header, col in headers.items():
            if header == name or name in header:
                result[name] = col
                break
    return result


def write_records_to_sheet(ws, records: list[dict[str, str]]) -> None:
    if not records:
        return
    columns = find_header_columns(ws, list(records[0].keys()))
    if not columns:
        columns = {name: i for i, name in enumerate(records[0].keys(), start=1)}
    for row_index, record in enumerate(records, start=WRITE_START_ROW):
        for key, value in record.items():
            col = columns.get(key)
            if not col:
                continue
            cell = ws.cell(row=row_index, column=col)
            cell.value = normalize(value)
            if any(field in key for field in LONG_TEXT_FIELDS):
                cell.number_format = numbers.FORMAT_TEXT


def save_rows(path: Path, rows: list[dict[str, Any]], default_headers: list[str]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    headers = list(dict.fromkeys(default_headers + [key for row in rows for key in row.keys()]))
    ws.append(headers)
    for row in rows:
        ws.append([row.get(header, "") for header in headers])
    wb.save(path)


def write_summary(path: Path, taobao_file: Path, template_file: Path, base_count: int, detail_count: int, error_count: int) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = msg(r"\u5f00\u7968\u6c47\u603b")
    for row in [
        (msg(r"\u8fd0\u884c\u65f6\u95f4"), datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        (msg(r"\u6dd8\u5b9d\u6587\u4ef6"), str(taobao_file)),
        (msg(r"\u7a0e\u5c40\u6a21\u677f"), str(template_file)),
        (msg(r"\u53d1\u7968\u6570\u91cf"), base_count),
        (msg(r"\u660e\u7ec6\u6570\u91cf"), detail_count),
        (msg(r"\u5f02\u5e38\u8ba2\u5355\u6570\u91cf"), error_count),
    ]:
        ws.append(row)
    wb.save(path)


def archive_used_file(path: Path, timestamp: str) -> Path:
    target = ARCHIVE_DIR / f"{path.stem}_{timestamp}{path.suffix}"
    shutil.copy2(path, target)
    return target


def create_outputs(
    taobao_file: Path,
    template_file: Path,
    base_records: list[dict[str, str]],
    detail_records: list[dict[str, str]],
    errors: list[dict[str, str]],
    timestamp: str,
) -> tuple[Path | None, Path, Path]:
    final_path = OUTPUT_DIR / f"{msg(r'\u7a0e\u5c40\u53ef\u5bfc\u5165\u6a21\u677f')}_{timestamp}.xlsx"
    error_path = OUTPUT_DIR / f"{msg(r'\u5f02\u5e38\u8ba2\u5355')}_{timestamp}.xlsx"
    summary_path = OUTPUT_DIR / f"{msg(r'\u5f00\u7968\u6c47\u603b')}_{timestamp}.xlsx"

    final_output: Path | None
    if template_file.suffix.lower() == ".xls":
        errors.append(err(
            msg(r"\u7a0e\u5c40\u6a21\u677f\u683c\u5f0f\u4e0d\u652f\u6301\u5199\u5165"),
            **{S["description"]: msg(r"\u5f53\u524d\u73af\u5883\u65e0\u6cd5\u5728\u4fdd\u7559\u9690\u85cf\u8868\u3001\u683c\u5f0f\u3001\u6570\u636e\u9a8c\u8bc1\u548c\u7248\u672c\u4fe1\u606f\u7684\u524d\u63d0\u4e0b\u5199\u5165 .xls \u6a21\u677f\uff0c\u8bf7\u4f7f\u7528\u7a0e\u5c40 .xlsx \u6a21\u677f\u3002")},
        ))
        final_output = None
    else:
        check_wb = load_workbook(template_file, read_only=True)
        missing = [name for name in (BASE_SHEET, DETAIL_SHEET) if name not in check_wb.sheetnames]
        check_wb.close()
        if missing:
            errors.append(err(
                msg(r"\u5fc5\u9700\u5de5\u4f5c\u8868\u4e0d\u5b58\u5728"),
                **{S["description"]: msg(r"\u7f3a\u5c11\u5de5\u4f5c\u8868\uff1a") + " | ".join(missing)},
            ))
            final_output = None
        else:
            shutil.copy2(template_file, final_path)
            wb = load_workbook(final_path)
            write_records_to_sheet(wb[BASE_SHEET], base_records)
            write_records_to_sheet(wb[DETAIL_SHEET], detail_records)
            wb.save(final_path)
            wb.close()
            final_output = final_path

    save_rows(error_path, errors, [S["error_type"], S["row_no"], S["invoice_no"], S["buyer_name"], S["description"], S["headers"]])
    write_summary(summary_path, taobao_file, template_file, len(base_records), len(detail_records), len(errors))
    return final_output, error_path, summary_path


def run() -> int:
    ensure_dirs()
    config = load_config()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    taobao_file = choose_latest_file(TAOBAO_DIR, {".csv", ".xlsx", ".xls"}, (TAOBAO_KEYWORD,))
    template_file = choose_latest_file(TEMPLATE_DIR, {".xlsx", ".xls"}, TEMPLATE_KEYWORDS)
    print(msg(r"\u672c\u6b21\u9009\u62e9\u7684\u6dd8\u5b9d\u6587\u4ef6\uff1a") + str(taobao_file))
    print(msg(r"\u672c\u6b21\u9009\u62e9\u7684\u7a0e\u5c40\u6a21\u677f\uff1a") + str(template_file))

    if has_tax_export_sheets(taobao_file):
        base_records, detail_records, errors = make_records_from_tax_export(taobao_file, config)
    else:
        df = read_taobao_file(taobao_file)
        base_records, detail_records, errors = make_records(df, config)
    final_path, error_path, summary_path = create_outputs(taobao_file, template_file, base_records, detail_records, errors, timestamp)

    print(msg(r"\u8bc6\u522b\u5230\u53d1\u7968\uff1a") + f"{len(base_records)} " + msg(r"\u5f20"))
    print(msg(r"\u8bc6\u522b\u5230\u660e\u7ec6\uff1a") + f"{len(detail_records)} " + msg(r"\u6761"))
    print(msg(r"\u5f02\u5e38\u8ba2\u5355\u6570\u91cf\uff1a") + str(len(errors)))
    print(msg(r"\u751f\u6210\u6587\u4ef6\uff1a"))
    print(f"  {final_path}" if final_path else msg(r"  \u7a0e\u5c40\u53ef\u5bfc\u5165\u6a21\u677f\u672a\u751f\u6210\uff0c\u8bf7\u67e5\u770b\u5f02\u5e38\u8ba2\u5355\u6587\u4ef6"))
    print(f"  {error_path}")
    print(f"  {summary_path}")

    if final_path and not errors:
        print(msg(r"\u5f52\u6863\u6587\u4ef6\uff1a"))
        print(f"  {archive_used_file(taobao_file, timestamp)}")
        print(f"  {archive_used_file(template_file, timestamp)}")
    elif final_path:
        print(msg(r"\u5df2\u751f\u6210\u7a0e\u5c40\u6a21\u677f\uff0c\u4f46\u5b58\u5728\u5f02\u5e38\u8ba2\u5355\uff1b\u4e3a\u907f\u514d\u8bef\u5f52\u6863\uff0c\u672c\u6b21\u672a\u5f52\u6863\u539f\u59cb\u6587\u4ef6\u3002"))
    else:
        print(msg(r"\u672c\u6b21\u672a\u6210\u529f\u751f\u6210\u7a0e\u5c40\u53ef\u5bfc\u5165\u6a21\u677f\uff0c\u672a\u5f52\u6863\u539f\u59cb\u6587\u4ef6\u3002"))
    return 0 if final_path else 1


def main() -> None:
    try:
        raise SystemExit(run())
    except InvoiceError as exc:
        print(msg(r"\u8fd0\u884c\u5931\u8d25\uff1a") + str(exc))
        raise SystemExit(1)
    except Exception as exc:
        print(msg(r"\u8fd0\u884c\u5931\u8d25\uff1a") + f"{type(exc).__name__}: {exc}")
        raise SystemExit(1)


if __name__ == "__main__":
    main()
