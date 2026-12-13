#!/usr/bin/env python3
"""Generate the classified highway-toll workbook and OBIC7 import CSV."""

from __future__ import annotations

import argparse
import calendar
import csv
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "assets" / "highway_toll_template.xlsx"
MASTER = ROOT / "references" / "sample_vehicle_master.csv"

RAW_ROWS = list(range(7, 19))
GROUP_TOTAL_CELLS = {"本社": "F37", "A営業所": "F42", "B営業所": "F49"}
CSV_COLUMN_COUNT = 48
COMPANY_NUMBER = "100"
FILENAME_COMPANY_CODE = "01"
VOUCHER_TYPE = "10"
CSV_FIXED_CODE = "70"
CSV_END_CODE = "5"
PARTNER_CODE = "999999"  # サニタイズ: ダミーの取引先コード

OFFICE_HEAD = "100"
OFFICE_A = "101"
OFFICE_B = "110"

ACCOUNT_TRAVEL = "6017"
AUX_COMPANY_CAR = "412"
AUX_BUSINESS_TRIP = "413"
ACCOUNT_PAYABLE = "2003"
ACCOUNT_HEAD_OFFICE = "0000"
ACCOUNT_A = "0001"
ACCOUNT_B = "0010"
ACCOUNT_SUNDRY = "9999"
ACCOUNT_CURRENT_DEPOSIT = "1001"
AUX_BANK = "003"  # サニタイズ: ダミーの銀行コード
INNER_BRANCH = "3"

# サニタイズ: ダミーのETCカード番号リスト
DUMMY_CARD_NUMBERS = [
    "0000-0000-0001", "0000-0000-0002", "0000-0000-0003",
    "0000-0000-0004", "0000-0000-0005", "0000-0000-0006",
    "0000-0000-0007", "0000-0000-0008", "0000-0000-0009",
    "0000-0000-0010", "0000-0000-0011", "0000-0000-0012",
]


def load_master() -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    with MASTER.open("r", encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            row["display_order"] = int(row["display_order"])
            row["target_row"] = int(row["target_row"])
            rows.append(row)
    return rows


def parse_month(value: str) -> tuple[int, int]:
    try:
        dt = datetime.strptime(value, "%Y-%m")
    except ValueError as e:
        raise ValueError("driving_month must be YYYY-MM") from e
    return dt.year, dt.month


def parse_date(value: str, field: str) -> datetime:
    try:
        return datetime.strptime(value, "%Y-%m-%d")
    except ValueError as e:
        raise ValueError(f"{field} must be YYYY-MM-DD") from e


def month_end_date(driving_month: str) -> datetime:
    year, month = parse_month(driving_month)
    return datetime(year, month, calendar.monthrange(year, month)[1])


def parse_generated_at(value: str | None) -> datetime:
    if value is None:
        return datetime.now(ZoneInfo("Asia/Tokyo"))
    for fmt in ("%Y-%m-%dT%H:%M", "%Y-%m-%d %H:%M"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            pass
    raise ValueError("generated_at must be YYYY-MM-DDTHH:MM")


def reiwa_year(year: int) -> int:
    # Reiwa 1 = 2019.
    if year < 2019:
        raise ValueError("This template supports Reiwa-era months only")
    return year - 2018


def normalize_int(value: Any, field: str) -> int:
    if isinstance(value, bool):
        raise ValueError(f"{field} must be an integer")
    try:
        return int(value)
    except (TypeError, ValueError) as e:
        raise ValueError(f"{field} must be an integer: {value!r}") from e


def validate_and_normalize(data: dict[str, Any], master: list[dict[str, Any]]) -> dict[str, Any]:
    required = [
        "source_filename", "invoice_date", "payment_date", "driving_month", "total_usage",
        "vehicle_discount_total", "special_discount", "final_invoice_amount", "cards",
    ]
    missing = [k for k in required if k not in data]
    if missing:
        raise ValueError(f"Missing required fields: {', '.join(missing)}")

    parse_date(str(data["invoice_date"]), "invoice_date")
    payment_date = parse_date(str(data["payment_date"]), "payment_date")
    parse_month(str(data["driving_month"]))
    if payment_date < month_end_date(str(data["driving_month"])):
        raise ValueError("payment_date must not be earlier than the driving-month end date")

    for key in ["total_usage", "vehicle_discount_total", "special_discount", "final_invoice_amount"]:
        data[key] = normalize_int(data[key], key)

    if not isinstance(data["cards"], list):
        raise ValueError("cards must be a list")

    expected = {m["card_number"] for m in master}
    seen: set[str] = set()
    normalized_cards: list[dict[str, Any]] = []
    for i, card in enumerate(data["cards"], start=1):
        if not isinstance(card, dict):
            raise ValueError(f"cards[{i}] must be an object")
        for key in ["card_number", "vehicle_number", "usage_count", "usage_amount", "vehicle_discount"]:
            if key not in card:
                raise ValueError(f"cards[{i}] missing {key}")
        card_number = str(card["card_number"]).strip()
        if card_number in seen:
            raise ValueError(f"Duplicate card number: {card_number}")
        seen.add(card_number)
        norm = {
            "card_number": card_number,
            "vehicle_number": str(card["vehicle_number"]).strip(),
            "usage_count": normalize_int(card["usage_count"], f"{card_number}.usage_count"),
            "usage_amount": normalize_int(card["usage_amount"], f"{card_number}.usage_amount"),
            "vehicle_discount": normalize_int(card["vehicle_discount"], f"{card_number}.vehicle_discount"),
        }
        calc_billed = norm["usage_amount"] + norm["vehicle_discount"]
        if "billed_amount" in card and card["billed_amount"] is not None:
            billed = normalize_int(card["billed_amount"], f"{card_number}.billed_amount")
            if billed != calc_billed:
                raise ValueError(
                    f"{card_number} billed amount mismatch: PDF={billed}, usage+discount={calc_billed}"
                )
        norm["billed_amount"] = calc_billed
        normalized_cards.append(norm)

    missing_cards = sorted(expected - seen)
    unknown_cards = sorted(seen - expected)
    if missing_cards or unknown_cards:
        parts = []
        if missing_cards:
            parts.append("missing expected cards: " + ", ".join(missing_cards))
        if unknown_cards:
            parts.append("unknown cards (do not auto-classify): " + ", ".join(unknown_cards))
        raise ValueError("; ".join(parts))

    data["cards"] = normalized_cards
    special_abs = abs(data["special_discount"])
    usage_sum = sum(c["usage_amount"] for c in normalized_cards)
    discount_sum = sum(c["vehicle_discount"] for c in normalized_cards)
    normal_total = sum(c["billed_amount"] for c in normalized_cards)
    final_calc = normal_total - special_abs

    errors = []
    if usage_sum != data["total_usage"]:
        errors.append(f"total_usage mismatch: cards={usage_sum}, PDF p1={data['total_usage']}")
    if discount_sum != data["vehicle_discount_total"]:
        errors.append(
            f"vehicle_discount_total mismatch: cards={discount_sum}, PDF p1={data['vehicle_discount_total']}"
        )
    if normal_total != data["total_usage"] + data["vehicle_discount_total"]:
        errors.append("normal discounted total does not equal total_usage + vehicle_discount_total")
    if final_calc != data["final_invoice_amount"]:
        errors.append(
            f"final invoice mismatch: cards-normal-special={final_calc}, PDF p1={data['final_invoice_amount']}"
        )
    if errors:
        raise ValueError(" | ".join(errors))

    data["special_discount_abs"] = special_abs
    data["normal_total"] = normal_total
    return data


def calculate_accounting_totals(
    data: dict[str, Any], master: list[dict[str, Any]]
) -> dict[str, int]:
    master_by_card = {m["card_number"]: m for m in master}
    by_card = {c["card_number"]: c for c in data["cards"]}
    group_sums: dict[str, int] = {"本社": 0, "A営業所": 0, "B営業所": 0}
    for card in data["cards"]:
        group_sums[master_by_card[card["card_number"]]["group"]] += card["billed_amount"]

    totals = {
        "head_office": group_sums["本社"],
        "office_a": group_sums["A営業所"] - data["special_discount_abs"],
        "office_b_company_car": (
            by_card[DUMMY_CARD_NUMBERS[9]]["billed_amount"]
            + by_card[DUMMY_CARD_NUMBERS[10]]["billed_amount"]
        ),
        "office_b_business_trip": by_card[DUMMY_CARD_NUMBERS[11]]["billed_amount"],
    }
    totals["office_b"] = totals["office_b_company_car"] + totals["office_b_business_trip"]
    totals["grand_total"] = totals["head_office"] + totals["office_a"] + totals["office_b"]

    if totals["grand_total"] != data["final_invoice_amount"]:
        raise RuntimeError("Accounting office totals do not reconcile to the PDF final invoice amount")
    return totals


def blank_csv_row() -> list[str]:
    return [""] * CSV_COLUMN_COUNT


def set_csv_value(row: list[str], column: int, value: Any) -> None:
    """Set a one-based OBIC7 short-format column."""
    row[column - 1] = "" if value is None else str(value)


def make_csv_row(
    *,
    voucher_number: str,
    posting_date: datetime,
    office: str,
    line_number: int,
    debit_account: str,
    debit_amount: int,
    credit_account: str,
    credit_amount: int,
    description: str,
    debit_aux: str = "",
    debit_inner: str = "",
    debit_partner: str = "",
    debit_tax_code: str = "0",
    debit_tax_mode: str = "0",
    debit_tax_amount: int | None = None,
    debit_analysis_f1: str = "",
    credit_aux: str = "",
    credit_inner: str = "",
    credit_partner: str = "",
    credit_tax_code: str = "0",
    credit_tax_mode: str = "0",
) -> list[str]:
    row = blank_csv_row()
    values = {
        1: COMPANY_NUMBER,
        2: voucher_number,
        3: posting_date.strftime("%Y/%m/%d"),
        4: CSV_FIXED_CODE,
        7: VOUCHER_TYPE,
        8: office,
        9: line_number,
        10: debit_account,
        11: debit_aux,
        12: debit_inner,
        13: "*",
        14: debit_partner,
        15: debit_tax_code,
        16: debit_tax_mode,
        17: debit_amount,
        18: debit_tax_amount,
        20: debit_analysis_f1,
        27: credit_account,
        28: credit_aux,
        29: credit_inner,
        30: "*",
        31: credit_partner,
        32: credit_tax_code,
        33: credit_tax_mode,
        34: credit_amount,
        44: description,
        46: CSV_END_CODE,
    }
    for column, value in values.items():
        set_csv_value(row, column, value)
    if len(row) != CSV_COLUMN_COUNT:
        raise RuntimeError("Generated OBIC7 row does not contain 48 columns")
    return row


def split_tax_inclusive(gross_amount: int) -> tuple[int, int]:
    tax_amount = gross_amount // 11
    return gross_amount - tax_amount, tax_amount


def voucher_number(generated_at: datetime, sequence: int) -> str:
    if not 1 <= sequence <= 99:
        raise ValueError("voucher sequence must be between 1 and 99")
    return f"{generated_at:%y%m%d%H%M}{sequence:02d}"


def build_csv_rows(
    data: dict[str, Any], master: list[dict[str, Any]], generated_at: datetime
) -> tuple[list[list[str]], dict[str, Any]]:
    data = validate_and_normalize(data, master)
    totals = calculate_accounting_totals(data, master)
    accrual_date = month_end_date(data["driving_month"])
    payment_date = parse_date(data["payment_date"], "payment_date")
    month = parse_month(data["driving_month"])[1]
    by_card = {card["card_number"]: card for card in data["cards"]}
    office_b_trip_vehicle = by_card[DUMMY_CARD_NUMBERS[11]]["vehicle_number"].split()[-1]
    accrual_description = f"株式会社ダミー {month}月分通行料"  # サニタイズ
    payment_description = f"株式会社ダミー {month}月分通行料支払" # サニタイズ

    rows: list[list[str]] = []
    line = 1

    def add_accrual(
        *, office: str, voucher_sequence: int, amount: int, aux: str,
        tax_code: str, description: str,
    ) -> None:
        nonlocal line
        base_amount, tax_amount = split_tax_inclusive(amount)
        rows.append(
            make_csv_row(
                voucher_number=voucher_number(generated_at, voucher_sequence),
                posting_date=accrual_date,
                office=office,
                line_number=line,
                debit_account=ACCOUNT_TRAVEL,
                debit_aux=aux,
                debit_amount=base_amount,
                debit_tax_code=tax_code,
                debit_tax_mode="3",
                debit_tax_amount=tax_amount,
                debit_analysis_f1="0",
                credit_account=ACCOUNT_PAYABLE,
                credit_partner=PARTNER_CODE,
                credit_amount=amount,
                description=description,
            )
        )
        line += 1

    add_accrual(
        office=OFFICE_HEAD,
        voucher_sequence=1,
        amount=totals["head_office"],
        aux=AUX_BUSINESS_TRIP,
        tax_code="83",
        description=accrual_description,
    )
    add_accrual(
        office=OFFICE_A,
        voucher_sequence=2,
        amount=totals["office_a"],
        aux=AUX_COMPANY_CAR,
        tax_code="81",
        description=accrual_description,
    )
    add_accrual(
        office=OFFICE_B,
        voucher_sequence=3,
        amount=totals["office_b_company_car"],
        aux=AUX_COMPANY_CAR,
        tax_code="81",
        description=accrual_description,
    )
    add_accrual(
        office=OFFICE_B,
        voucher_sequence=3,
        amount=totals["office_b_business_trip"],
        aux=AUX_BUSINESS_TRIP,
        tax_code="81",
        description=f"{accrual_description} No.{office_b_trip_vehicle}",
    )

    def add_payment(
        *, office: str, voucher_sequence: int, amount: int,
        debit_account: str, credit_account: str,
        debit_partner: str = "", credit_aux: str = "", credit_inner: str = "",
    ) -> None:
        nonlocal line
        rows.append(
            make_csv_row(
                voucher_number=voucher_number(generated_at, voucher_sequence),
                posting_date=payment_date,
                office=office,
                line_number=line,
                debit_account=debit_account,
                debit_partner=debit_partner,
                debit_amount=amount,
                credit_account=credit_account,
                credit_aux=credit_aux,
                credit_inner=credit_inner,
                credit_amount=amount,
                description=payment_description,
            )
        )
        line += 1

    # Branch vouchers clear each branch payable into the head-office account.
    add_payment(
        office=OFFICE_A,
        voucher_sequence=4,
        amount=totals["office_a"],
        debit_account=ACCOUNT_PAYABLE,
        debit_partner=PARTNER_CODE,
        credit_account=ACCOUNT_HEAD_OFFICE,
    )
    add_payment(
        office=OFFICE_B,
        voucher_sequence=5,
        amount=totals["office_b"],
        debit_account=ACCOUNT_PAYABLE,
        debit_partner=PARTNER_CODE,
        credit_account=ACCOUNT_HEAD_OFFICE,
    )

    # Head-office short-format voucher uses sundry account 9999 as the balancing hub.
    add_payment(
        office=OFFICE_HEAD,
        voucher_sequence=6,
        amount=totals["head_office"],
        debit_account=ACCOUNT_PAYABLE,
        debit_partner=PARTNER_CODE,
        credit_account=ACCOUNT_SUNDRY,
    )
    add_payment(
        office=OFFICE_HEAD,
        voucher_sequence=6,
        amount=totals["office_a"],
        debit_account=ACCOUNT_A,
        credit_account=ACCOUNT_SUNDRY,
    )
    add_payment(
        office=OFFICE_HEAD,
        voucher_sequence=6,
        amount=totals["office_b"],
        debit_account=ACCOUNT_B,
        credit_account=ACCOUNT_SUNDRY,
    )
    add_payment(
        office=OFFICE_HEAD,
        voucher_sequence=6,
        amount=totals["grand_total"],
        debit_account=ACCOUNT_SUNDRY,
        credit_account=ACCOUNT_CURRENT_DEPOSIT,
        credit_aux=AUX_BANK,
        credit_inner=INNER_BRANCH,
    )

    if len(rows) != 10 or any(len(row) != CSV_COLUMN_COUNT for row in rows):
        raise RuntimeError("Combined OBIC7 CSV must contain 10 rows of 48 columns")
    def amount(value: str) -> int:
        return int(value) if value else 0

    if any(
        amount(row[16]) + amount(row[17]) != amount(row[33]) + amount(row[34])
        for row in rows
    ):
        raise RuntimeError("Every OBIC7 short-format row must balance")

    head_voucher = voucher_number(generated_at, 6)
    head_rows = [row for row in rows if row[1] == head_voucher]
    sundry_debit = sum(int(row[16]) for row in head_rows if row[9] == ACCOUNT_SUNDRY)
    sundry_credit = sum(int(row[33]) for row in head_rows if row[26] == ACCOUNT_SUNDRY)
    if sundry_debit != sundry_credit or sundry_debit != totals["grand_total"]:
        raise RuntimeError("Head-office sundry account does not net to zero")

    return rows, {
        "accrual_date": accrual_date.strftime("%Y/%m/%d"),
        "payment_date": payment_date.strftime("%Y/%m/%d"),
        "voucher_numbers": [voucher_number(generated_at, i) for i in range(1, 7)],
        "office_totals": totals,
        "sundry_debit": sundry_debit,
        "sundry_credit": sundry_credit,
    }


def build_accounting_csv(
    data: dict[str, Any], output: Path, generated_at: datetime
) -> dict[str, Any]:
    master = load_master()
    rows, details = build_csv_rows(data, master, generated_at)
    output.parent.mkdir(parents=True, exist_ok=True)
    with output.open("w", encoding="cp932", newline="") as f:
        csv.writer(f, lineterminator="\r\n").writerows(rows)

    raw = output.read_bytes()
    if b"\r\n" not in raw or b"\n" in raw.replace(b"\r\n", b""):
        raise RuntimeError("CSV line endings are not CRLF")
    with output.open("r", encoding="cp932", newline="") as f:
        check_rows = list(csv.reader(f))
    if check_rows != rows:
        raise RuntimeError("Saved CP932 CSV does not match generated rows")

    return {
        "csv_output": str(output),
        "csv_rows": len(rows),
        "csv_accrual_rows": 4,
        "csv_payment_rows": 6,
        "csv_columns": CSV_COLUMN_COUNT,
        "csv_encoding": "CP932",
        "csv_line_ending": "CRLF",
        "csv_accrual_amount": details["office_totals"]["grand_total"],
        "csv_payment_amount": details["office_totals"]["grand_total"],
        **details,
    }


def write_card(ws, row: int, card: dict[str, Any]) -> None:
    ws.cell(row, 1).value = card["card_number"]
    ws.cell(row, 2).value = card["vehicle_number"]
    ws.cell(row, 3).value = card["usage_count"]
    ws.cell(row, 4).value = card["usage_amount"]
    ws.cell(row, 5).value = card["vehicle_discount"]
    ws.cell(row, 6).value = f"=D{row}+E{row}"


def build_workbook(data: dict[str, Any], output: Path) -> dict[str, Any]:
    master = load_master()
    data = validate_and_normalize(data, master)
    by_card = {c["card_number"]: c for c in data["cards"]}

    try:
        wb = load_workbook(TEMPLATE)
    except FileNotFoundError:
        # テンプレートがない場合のモック対応（ポートフォリオ実行用）
        print("Warning: Template not found. Skipping Excel generation for demo.")
        return {}
        
    ws = wb["車両別料金"]
    recon = wb["請求書照合"]

    year, month = parse_month(data["driving_month"])
    era_year = reiwa_year(year)
    title = f"高速道路通行料 車両別集計（令和{era_year}年{month}月走行分）"
    recon_title = f"請求書照合（令和{era_year}年{month}月走行分）"
    special_abs = data["special_discount_abs"]

    ws["A1"] = title
    ws["B3"] = data["invoice_date"].replace("-", "/")
    ws["E3"] = f"{data['source_filename']}（p.1-9）"
    ws["A4"] = (
        f"※「車両別請求額」は通常の車両単位割引反映後。請求書全体の特別割引 "
        f"{special_abs:,}円は車両別内訳がPDFにないため、各車両には配賦していません。"
    )

    # Raw 12-card block (PDF page 2 order is not trusted; master order is stable).
    raw_order = sorted(master, key=lambda m: int(m["target_row"]))
    raw_card_order = DUMMY_CARD_NUMBERS
    for row, card_number in zip(RAW_ROWS, raw_card_order):
        write_card(ws, row, by_card[card_number])

    ws["C19"] = "=SUM(C7:C18)"
    ws["D19"] = "=SUM(D7:D18)"
    ws["E19"] = "=SUM(E7:E18)"
    ws["F19"] = "=SUM(F7:F18)"
    ws["B23"] = "=F19"
    ws["B24"] = -special_abs
    ws["B25"] = "=B23+B24"

    # Classified block: fixed card-to-office mapping from vehicle_master.csv.
    for m in master:
        write_card(ws, int(m["target_row"]), by_card[m["card_number"]])

    ws["F37"] = "=SUM(F31:F36)"
    ws["F42"] = "=SUM(F39:F41)"
    ws["E43"] = "特別割引"
    ws["F43"] = special_abs
    ws["F44"] = "=F42-F43"
    ws["F49"] = "=SUM(F46:F48)"
    ws["F51"] = "=F37+F44+F49"
    ws["G47"] = "=SUM(F46:F47)"

    recon["A1"] = recon_title
    recon["A4"] = "利用走行額合計（三会社等）"
    recon["B4"] = data["total_usage"]
    recon["C4"] = "PDF p.1 / p.2"
    recon["B5"] = data["vehicle_discount_total"]
    recon["B6"] = "=B4+B5"
    recon["B7"] = -special_abs
    recon["B8"] = "=B6+B7"
    recon["A10"] = (
        f"注: 特別割引{special_abs:,}円は請求書全体の値で、車両別の内訳はPDFに記載されていません。"
    )

    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
        wb.calculation.calcMode = "auto"
    except Exception:
        pass

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)

    # Re-open and verify structural/formula requirements after save.
    check = load_workbook(output, data_only=False)
    cws = check["車両別料金"]
    if cws["G47"].value != "=SUM(F46:F47)":
        raise RuntimeError("G47 formula was not saved correctly")
    if cws["F51"].value != "=F37+F44+F49":
        raise RuntimeError("Grand-total formula was not saved correctly")
    if cws["F43"].value != special_abs:
        raise RuntimeError("Special-discount cell F43 was not saved correctly")

    group_sums: dict[str, int] = {"本社": 0, "A営業所": 0, "B営業所": 0}
    master_by_card = {m["card_number"]: m for m in master}
    for card in data["cards"]:
        group_sums[master_by_card[card["card_number"]]["group"]] += card["billed_amount"]
    accounting_totals = calculate_accounting_totals(data, master)
    classified_final = accounting_totals["grand_total"]
    g47_value = by_card[DUMMY_CARD_NUMBERS[9]]["billed_amount"] + by_card[DUMMY_CARD_NUMBERS[10]]["billed_amount"]

    if classified_final != data["final_invoice_amount"]:
        raise RuntimeError("Classified final total does not reconcile to PDF final invoice amount")

    return {
        "excel_output": str(output),
        "pdf_final_invoice_amount": data["final_invoice_amount"],
        "classified_final_amount": classified_final,
        "difference": classified_final - data["final_invoice_amount"],
        "special_discount": special_abs,
        "g47_expected_value": g47_value,
        "group_totals_before_special_discount": group_sums,
        "cards": len(data["cards"]),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, help="Path to structured JSON extracted from the PDF")
    parser.add_argument("--output-dir", help="Directory for both generated files")
    parser.add_argument("--output", help="Explicit path for generated .xlsx")
    parser.add_argument("--csv-output", help="Explicit path for generated OBIC7 .csv")
    parser.add_argument(
        "--generated-at",
        help="Generation timestamp for filenames and voucher numbers (YYYY-MM-DDTHH:MM); default: current JST",
    )
    args = parser.parse_args()

    try:
        with open(args.input, "r", encoding="utf-8") as f:
            data = json.load(f)
        generated_at = parse_generated_at(args.generated_at)
        year, month = parse_month(str(data["driving_month"]))
        output_dir = Path(args.output_dir) if args.output_dir else None
        excel_output = Path(args.output) if args.output else None
        csv_output = Path(args.csv_output) if args.csv_output else None
        if output_dir is not None:
            if excel_output is None:
                excel_output = output_dir / f"高速道路通行料_車両別_{year}年{month}月.xlsx"
            if csv_output is None:
                csv_output = output_dir / f"ETC{FILENAME_COMPANY_CODE}{generated_at:%Y%m%d%H%M}.csv"
        if excel_output is None or csv_output is None:
            raise ValueError("Specify --output-dir, or specify both --output and --csv-output")

        excel_summary = build_workbook(data, excel_output)
        csv_summary = build_accounting_csv(data, csv_output, generated_at)
        summary = {**excel_summary, **csv_summary}
    except Exception as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1

    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())