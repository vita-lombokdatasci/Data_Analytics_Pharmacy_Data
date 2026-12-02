"""Private cleaning pipeline for the pharmacy POS CSV exports.

Reads source rows as strings, preserves row lineage, writes cleaned private CSVs,
field-level profile summaries, and row-level issue codes. It never drops duplicates.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import re
import unicodedata
from pathlib import Path

import pandas as pd


EXCEL_ORIGIN = pd.Timestamp("1899-12-30")


def read_source(path: Path) -> pd.DataFrame:
    """Read a delimited file as text; preserve blanks and leading zeroes."""
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        sample = handle.read(65536)
    try:
        delimiter = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        delimiter = ","
    frame = pd.read_csv(
        path,
        sep=delimiter,
        encoding="utf-8-sig",
        dtype="string",
        keep_default_na=False,
        na_filter=False,
        low_memory=False,
    )
    frame.columns = [str(c).replace("\ufeff", "").strip() for c in frame.columns]
    return frame


def clean_text(series: pd.Series) -> pd.Series:
    out = series.astype("string").str.strip()
    out = out.mask(out.eq(""), pd.NA)
    return out


def normalize_label(value: object) -> object:
    if pd.isna(value):
        return pd.NA
    value = unicodedata.normalize("NFKC", str(value))
    value = re.sub(r"\s+", " ", value.strip())
    return value.casefold() if value else pd.NA


def numeric_column(series: pd.Series, decimal_comma: bool = False) -> tuple[pd.Series, pd.Series]:
    """Parse numbers. Flag ambiguous comma formats instead of silently changing value."""
    raw = clean_text(series)
    text = raw.str.replace(" ", "", regex=False)
    if decimal_comma:
        # Explicit Indonesian decimal style: dots are grouping marks, comma is decimal.
        text = text.str.replace(".", "", regex=False).str.replace(",", ".", regex=False)
        ambiguous = pd.Series(False, index=series.index)
    else:
        ambiguous = text.str.contains(",", regex=False, na=False)
    parsed = pd.to_numeric(text.mask(ambiguous), errors="coerce")
    bad = raw.notna() & (parsed.isna() | ambiguous)
    return parsed, bad.fillna(False)


def parse_date_value(value: object, allow_excel_serial: bool) -> tuple[object, str]:
    """Parse ISO dates, unambiguous DMY/MDY text, or Excel serials without guessing."""
    if pd.isna(value) or str(value).strip() == "":
        return pd.NaT, "missing"
    raw = str(value).strip()

    # The supplied invoice and sales dates are ISO year-month-day strings.
    if re.match(r"^[0-9]{4}-[0-9]{2}-[0-9]{2}(?:[ T].*)?$", raw):
        parsed = pd.to_datetime(raw, format="mixed", dayfirst=False, errors="coerce")
        return (parsed, "parsed") if pd.notna(parsed) else (pd.NaT, "invalid")

    # Excel dates sometimes arrive in CSV as a serial number. Never interpret as Unix ns.
    if allow_excel_serial and re.fullmatch(r"[0-9]+(?:\.[0-9]+)?", raw):
        serial = float(raw)
        if 10000 <= serial <= 80000:
            return EXCEL_ORIGIN + pd.to_timedelta(serial, unit="D"), "parsed_excel_serial"
        return pd.NaT, "invalid_serial_range"

    match = re.fullmatch(r"([0-9]{1,2})[-/]([0-9]{1,2})[-/]([0-9]{4})", raw)
    if match:
        first, second, year = map(int, match.groups())
        if first > 12 >= second:
            parsed = pd.to_datetime(raw, format="mixed", dayfirst=True, errors="coerce")
            return (parsed, "parsed_dmy") if pd.notna(parsed) else (pd.NaT, "invalid")
        if second > 12 >= first:
            parsed = pd.to_datetime(raw, format="mixed", dayfirst=False, errors="coerce")
            return (parsed, "parsed_mdy") if pd.notna(parsed) else (pd.NaT, "invalid")
        if first <= 12 and second <= 12:
            return pd.NaT, "ambiguous_day_month_order"
        return pd.NaT, "invalid_date_components"

    return pd.NaT, "invalid_or_unsupported_format"


def date_column(series: pd.Series, allow_excel_serial: bool) -> tuple[pd.Series, pd.Series]:
    results = [parse_date_value(value, allow_excel_serial) for value in series]
    dates = pd.to_datetime([item[0] for item in results])
    statuses = pd.Series([item[1] for item in results], index=series.index, dtype="string")
    return pd.Series(dates, index=series.index), statuses


def row_hashes(frame: pd.DataFrame) -> pd.Series:
    hashes = []
    for row in frame.itertuples(index=False, name=None):
        payload = "\x1f".join("" if pd.isna(v) else str(v) for v in row)
        hashes.append(hashlib.sha256(payload.encode("utf-8")).hexdigest())
    return pd.Series(hashes, index=frame.index, dtype="string")


def hash_key(series: pd.Series) -> pd.Series:
    def one(value: object) -> object:
        if pd.isna(value) or str(value).strip() == "":
            return pd.NA
        return hashlib.sha256(str(value).strip().casefold().encode("utf-8")).hexdigest()
    return series.map(one).astype("string")


def profile_source(source: str, frame: pd.DataFrame) -> pd.DataFrame:
    records = []
    for column in frame.columns:
        raw = frame[column].astype("string")
        missing = raw.str.strip().eq("")
        records.append({
            "source": source,
            "field": column,
            "import_type": "text_preserved",
            "rows": len(frame),
            "missing": int(missing.sum()),
            "missing_pct": round(float(missing.mean() * 100), 3) if len(frame) else 0,
            "distinct_including_blank": int(raw.nunique(dropna=False)),
        })
    return pd.DataFrame(records)


def add_flag(clean: pd.DataFrame, issues: dict[int, list[str]], name: str, mask: pd.Series, code: str) -> None:
    mask = mask.fillna(False).astype(bool)
    clean[name] = mask.to_numpy()
    for idx in mask.index[mask]:
        issues.setdefault(int(idx), []).append(code)


def base_output(source: str, raw: pd.DataFrame) -> tuple[pd.DataFrame, dict[int, list[str]]]:
    clean = pd.DataFrame(index=raw.index)
    clean["source_row_no"] = raw.index + 2  # CSV row 1 is the header.
    clean["source_row_hash"] = row_hashes(raw)
    duplicate = raw.duplicated(keep="first")
    issues: dict[int, list[str]] = {}
    add_flag(clean, issues, "exact_duplicate_candidate", duplicate, "exact_duplicate_candidate")
    return clean, issues


def require_columns(frame: pd.DataFrame, source: str, required: set[str]) -> None:
    missing = required - set(frame.columns)
    if missing:
        raise ValueError(f"{source}: kolom wajib tidak ditemukan: {sorted(missing)}")


def add_numeric(clean: pd.DataFrame, raw: pd.DataFrame, source_col: str, target: str,
                issues: dict[int, list[str]], decimal_comma: bool) -> None:
    clean[f"{target}_raw"] = clean_text(raw[source_col])
    parsed, bad = numeric_column(raw[source_col], decimal_comma=decimal_comma)
    clean[target] = parsed
    add_flag(clean, issues, f"{target}_parse_issue", bad, f"{target}_parse_issue")


def add_date(clean: pd.DataFrame, raw: pd.DataFrame, source_col: str, target: str,
             issues: dict[int, list[str]], allow_excel_serial: bool) -> None:
    parsed, status = date_column(raw[source_col], allow_excel_serial=allow_excel_serial)
    clean[f"{target}_raw"] = clean_text(raw[source_col])
    clean[target] = parsed
    clean[f"{target}_parse_status"] = status
    bad = status.isin(["invalid", "invalid_serial_range", "invalid_date_components",
                       "invalid_or_unsupported_format", "ambiguous_day_month_order"])
    add_flag(clean, issues, f"{target}_parse_issue", bad, f"{target}_parse_issue")


def clean_sales(raw: pd.DataFrame, decimal_comma: bool) -> tuple[pd.DataFrame, dict[int, list[str]]]:
    required = {"No. Transaksi", "Tanggal", "Nama Barang", "Harga", "Qty", "Sat", "Jumlah", "Ket", "KASIR"}
    require_columns(raw, "transaksi", required)
    out, issues = base_output("transaksi", raw)
    add_date(out, raw, "Tanggal", "transaction_date", issues, allow_excel_serial=False)
    out["source_receipt_no"] = clean_text(raw["No. Transaksi"])
    out["product_name_source"] = clean_text(raw["Nama Barang"])
    out["product_name_normalized"] = out["product_name_source"].map(normalize_label).astype("string")
    out["unit_source"] = clean_text(raw["Sat"])
    out["unit_normalized"] = out["unit_source"].map(normalize_label).astype("string")
    out["source_note"] = clean_text(raw["Ket"])
    out["cashier_key_hash"] = hash_key(raw["KASIR"])
    add_numeric(out, raw, "Harga", "unit_price", issues, decimal_comma)
    add_numeric(out, raw, "Qty", "quantity", issues, decimal_comma)
    add_numeric(out, raw, "Jumlah", "line_amount", issues, decimal_comma)
    add_flag(out, issues, "missing_unit_price_review", out["unit_price"].isna(), "missing_unit_price_review")
    add_flag(out, issues, "missing_quantity_review", out["quantity"].isna(), "missing_quantity_review")
    add_flag(out, issues, "missing_line_amount_review", out["line_amount"].isna(), "missing_line_amount_review")
    out["receipt_key_candidate"] = out["transaction_date"].dt.strftime("%Y-%m-%d").fillna("") + "|" + out["source_receipt_no"].fillna("")
    out["receipt_key_candidate"] = out["receipt_key_candidate"].replace("|", pd.NA)

    mismatch = (out["unit_price"] * out["quantity"] - out["line_amount"]).abs().gt(1)
    add_flag(out, issues, "price_qty_amount_mismatch_review", mismatch, "price_qty_amount_mismatch_review")
    add_flag(out, issues, "nonpositive_quantity_review", out["quantity"].le(0), "nonpositive_quantity_review")
    add_flag(out, issues, "nonpositive_line_amount_review", out["line_amount"].le(0), "nonpositive_line_amount_review")
    add_flag(out, issues, "missing_product_name_review", out["product_name_source"].isna(), "missing_product_name_review")
    return out, issues


def clean_purchases(raw: pd.DataFrame, decimal_comma: bool) -> tuple[pd.DataFrame, dict[int, list[str]]]:
    required = {"Tanggal", "NoFaktur", "KODE", "NAMA BARANG", "Satuan", "HARGA POKOK", "Jual", "QTY", "Suplier", "ED", "Jatuh_Tempo", "Nilai"}
    require_columns(raw, "pembelian", required)
    out, issues = base_output("pembelian", raw)
    add_date(out, raw, "Tanggal", "invoice_date", issues, allow_excel_serial=False)
    out["purchase_date"] = out["invoice_date"]  # Owner-confirmed invoice date used as usual receipt-date proxy.
    out["purchase_date_basis"] = "invoice_proxy_receipt"
    add_date(out, raw, "ED", "expiry_date", issues, allow_excel_serial=True)
    add_date(out, raw, "Jatuh_Tempo", "payment_due_date", issues, allow_excel_serial=True)
    out["invoice_no"] = clean_text(raw["NoFaktur"])
    out["product_code"] = clean_text(raw["KODE"])
    out["product_name_source"] = clean_text(raw["NAMA BARANG"])
    out["product_name_normalized"] = out["product_name_source"].map(normalize_label).astype("string")
    out["unit_source"] = clean_text(raw["Satuan"])
    out["unit_normalized"] = out["unit_source"].map(normalize_label).astype("string")
    out["supplier_key_hash"] = hash_key(raw["Suplier"])
    for source_col, target in [("HARGA POKOK", "unit_cost_reported"), ("Jual", "retail_price_reported"),
                               ("QTY", "quantity"), ("Nilai", "line_value_reported")]:
        add_numeric(out, raw, source_col, target, issues, decimal_comma)
    add_flag(out, issues, "missing_unit_cost_review", out["unit_cost_reported"].isna(), "missing_unit_cost_review")
    add_flag(out, issues, "missing_quantity_review", out["quantity"].isna(), "missing_quantity_review")
    add_flag(out, issues, "due_date_before_invoice_review",
             out["payment_due_date"].notna() & out["invoice_date"].notna() & (out["payment_due_date"] < out["invoice_date"]),
             "due_date_before_invoice_review")
    add_flag(out, issues, "expiry_before_invoice_review",
             out["expiry_date"].notna() & out["invoice_date"].notna() & (out["expiry_date"] < out["invoice_date"]),
             "expiry_before_invoice_review")
    mismatch = (out["unit_cost_reported"] * out["quantity"] - out["line_value_reported"]).abs().gt(1)
    add_flag(out, issues, "cost_qty_value_mismatch_review", mismatch, "cost_qty_value_mismatch_review")
    add_flag(out, issues, "nonpositive_purchase_quantity_review", out["quantity"].le(0), "nonpositive_purchase_quantity_review")
    add_flag(out, issues, "missing_supplier_review", out["supplier_key_hash"].isna(), "missing_supplier_review")
    return out, issues


def clean_inventory(raw: pd.DataFrame, decimal_comma: bool) -> tuple[pd.DataFrame, dict[int, list[str]]]:
    required = {"KODE", "NAMA BARANG", "Satuan", "HARGA POKOK", "HARGA JUAL", "STOK AWAL", "BRG-IN", "TERJUAL", "STOK AKHIR", "TOTAL PENJUALAN"}
    require_columns(raw, "stok", required)
    out, issues = base_output("stok", raw)
    out["source_product_code"] = clean_text(raw["KODE"])
    out["product_name_source"] = clean_text(raw["NAMA BARANG"])
    out["product_name_normalized"] = out["product_name_source"].map(normalize_label).astype("string")
    out["unit_source"] = clean_text(raw["Satuan"])
    out["unit_normalized"] = out["unit_source"].map(normalize_label).astype("string")
    # No snapshot date is invented; attach one only after the report date is confirmed.
    out["snapshot_date"] = pd.NaT
    for source_col, target in [("HARGA POKOK", "unit_cost_reported"), ("HARGA JUAL", "retail_price_reported"),
                               ("STOK AWAL", "opening_qty"), ("BRG-IN", "goods_in_qty_reported"),
                               ("TERJUAL", "sold_qty_reported"), ("STOK AKHIR", "closing_qty"),
                               ("TOTAL PENJUALAN", "sales_value_reported")]:
        add_numeric(out, raw, source_col, target, issues, decimal_comma)
    variance = out["opening_qty"] + out["goods_in_qty_reported"] - out["sold_qty_reported"] - out["closing_qty"]
    out["stock_movement_variance"] = variance
    add_flag(out, issues, "stock_movement_variance_review", variance.abs().gt(0.001), "stock_movement_variance_review")
    add_flag(out, issues, "negative_closing_stock_review", out["closing_qty"].lt(0), "negative_closing_stock_review")
    return out, issues


def issue_frame(source: str, clean: pd.DataFrame, issues: dict[int, list[str]]) -> pd.DataFrame:
    rows = []
    for idx, codes in issues.items():
        rows.append({"source": source, "source_row_no": int(clean.loc[idx, "source_row_no"]),
                     "issue_codes": "|".join(sorted(set(codes)))})
    return pd.DataFrame(rows, columns=["source", "source_row_no", "issue_codes"])


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean pharmacy CSV files into private normalized CSVs.")
    parser.add_argument("--sales", required=True, type=Path, help="CSV transaksi POS")
    parser.add_argument("--purchases", required=True, type=Path, help="CSV pembelian")
    parser.add_argument("--inventory", required=True, type=Path, help="CSV laporan stok")
    parser.add_argument("--out-dir", type=Path, default=Path("private_outputs/cleaned"))
    parser.add_argument("--decimal-comma", action="store_true", help="Use only if numeric source values use comma decimals.")
    args = parser.parse_args()

    inputs = {
        "sales": read_source(args.sales),
        "purchases": read_source(args.purchases),
        "inventory": read_source(args.inventory),
    }
    outputs = {
        "sales": clean_sales(inputs["sales"], args.decimal_comma),
        "purchases": clean_purchases(inputs["purchases"], args.decimal_comma),
        "inventory": clean_inventory(inputs["inventory"], args.decimal_comma),
    }

    args.out_dir.mkdir(parents=True, exist_ok=True)
    profiles = [profile_source(name, frame) for name, frame in inputs.items()]
    all_issues = []
    for name, (cleaned, issues) in outputs.items():
        cleaned.to_csv(args.out_dir / f"{name}_clean.csv", index=False, encoding="utf-8-sig", date_format="%Y-%m-%d")
        all_issues.append(issue_frame(name, cleaned, issues))
        print(f"{name}: {len(cleaned):,} baris; {len(issues):,} baris memiliki issue; tidak ada baris yang dihapus")
    pd.concat(profiles, ignore_index=True).to_csv(args.out_dir / "field_profile.csv", index=False, encoding="utf-8-sig")
    pd.concat(all_issues, ignore_index=True).to_csv(args.out_dir / "quality_issues.csv", index=False, encoding="utf-8-sig")
    print(f"Output privat ditulis ke: {args.out_dir.resolve()}")


if __name__ == "__main__":
    main()
