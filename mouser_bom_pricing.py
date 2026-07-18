#!/usr/bin/env python3
from __future__ import annotations

import argparse
import csv
import json
import os
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

import requests
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

API_URL = "https://api.mouser.com/api/v1/search/partnumber"
TARGET_QTYS = [1, 100, 1000, 10000]
DEFAULT_CACHE_FILE = ".mouser_cache.json"
DEFAULT_DELAY_SECONDS = 2.2


@dataclass
class MouserCandidate:
    manufacturer_part_number: str
    mouser_part_number: str
    manufacturer: str
    availability: Optional[int]
    min_order_qty: Optional[int]
    product_detail_url: str
    lifecycle_status: str
    category: str
    description: str
    price_breaks: List[Dict[str, Any]]
    raw: Dict[str, Any]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Read KiCad BOM CSV files and enrich them with Mouser pricing."
    )
    parser.add_argument("input_csv", type=Path, help="Path to the KiCad BOM CSV file")
    parser.add_argument(
        "-o",
        "--output-xlsx",
        type=Path,
        default=None,
        help="Output Excel path (default: <input>_mouser_pricing.xlsx)",
    )
    parser.add_argument(
        "--api-key",
        default=None,
        help="Mouser API key. If omitted, MOUSER_API_KEY is used.",
    )
    parser.add_argument(
        "--cache-file",
        type=Path,
        default=Path(DEFAULT_CACHE_FILE),
        help="Path to a JSON cache file for API responses.",
    )
    parser.add_argument(
        "--delay-seconds",
        type=float,
        default=DEFAULT_DELAY_SECONDS,
        help="Delay between uncached API requests.",
    )
    parser.add_argument(
        "--currency",
        default="EUR",
        help="Preferred currency code for output prices, e.g. EUR or USD.",
    )
    parser.add_argument(
        "--timeout",
        type=float,
        default=30.0,
        help="HTTP timeout in seconds.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Only process the first N BOM rows (useful for testing).",
    )
    parser.add_argument(
        "--verbose",
        action="store_true",
        help="Print progress information.",
    )
    return parser.parse_args()


def get_api_key(cli_value: Optional[str]) -> str:
    api_key = cli_value or os.environ.get("MOUSER_API_KEY")
    if not api_key:
        raise SystemExit(
            "No API key found. Pass --api-key or set MOUSER_API_KEY in your environment."
        )
    return api_key


def load_bom(path: Path) -> List[Dict[str, str]]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        rows = []
        for row in reader:
            normalized = {str(k).strip(): (v.strip() if isinstance(v, str) else v) for k, v in row.items()}
            rows.append(normalized)
    if not rows:
        raise SystemExit(f"No BOM rows found in {path}")
    return rows


def load_cache(path: Path) -> Dict[str, Any]:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return {}


def save_cache(path: Path, cache: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(cache, indent=2, ensure_ascii=False), encoding="utf-8")


def parse_int(value: Any) -> Optional[int]:
    if value is None:
        return None
    if isinstance(value, int):
        return value
    text = str(value).strip()
    if not text:
        return None
    m = re.search(r"-?\d+", text.replace(",", ""))
    if not m:
        return None
    try:
        return int(m.group(0))
    except ValueError:
        return None


def parse_price_value(value: Any) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    text = text.replace("€", "").replace("$", "").replace("£", "")
    text = text.replace("USD", "").replace("EUR", "").replace("GBP", "")
    text = text.strip()
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def normalize_currency(raw_currency: Optional[str], price_text: Optional[str]) -> str:
    if raw_currency:
        return raw_currency.strip().upper()
    text = (price_text or "").upper()
    if "EUR" in text or "€" in text:
        return "EUR"
    if "USD" in text or "$" in text:
        return "USD"
    if "GBP" in text or "£" in text:
        return "GBP"
    return ""


def normalize_price_breaks(price_breaks: Any) -> List[Dict[str, Any]]:
    if not isinstance(price_breaks, list):
        return []
    normalized = []
    for item in price_breaks:
        if not isinstance(item, dict):
            continue
        quantity = parse_int(item.get("Quantity") or item.get("quantity") or item.get("BreakQuantity"))
        price_text = item.get("Price") or item.get("price") or item.get("UnitPrice")
        price_value = parse_price_value(price_text)
        currency = normalize_currency(item.get("Currency"), str(price_text) if price_text is not None else None)
        normalized.append(
            {
                "quantity": quantity,
                "price": price_value,
                "price_text": price_text,
                "currency": currency,
            }
        )
    normalized = [x for x in normalized if x["quantity"] is not None]
    normalized.sort(key=lambda x: x["quantity"])
    return normalized


def derive_price_for_qty(price_breaks: List[Dict[str, Any]], qty: int) -> Tuple[Optional[float], Optional[str], Optional[int]]:
    if not price_breaks:
        return None, None, None
    selected = None
    for pb in price_breaks:
        if pb["quantity"] is not None and pb["quantity"] <= qty and pb["price"] is not None:
            selected = pb
    if selected is None:
        for pb in price_breaks:
            if pb["price"] is not None:
                selected = pb
                break
    if selected is None:
        return None, None, None
    return selected["price"], selected["currency"] or None, selected["quantity"]


def select_currency_breaks(price_breaks: List[Dict[str, Any]], preferred_currency: str) -> List[Dict[str, Any]]:
    preferred_currency = preferred_currency.strip().upper()
    if not preferred_currency:
        return price_breaks
    matches = [pb for pb in price_breaks if (pb.get("currency") or "").upper() == preferred_currency]
    return matches if matches else price_breaks


def to_candidate(item: Dict[str, Any]) -> MouserCandidate:
    return MouserCandidate(
        manufacturer_part_number=str(item.get("ManufacturerPartNumber") or "").strip(),
        mouser_part_number=str(item.get("MouserPartNumber") or "").strip(),
        manufacturer=str(item.get("Manufacturer") or "").strip(),
        availability=parse_int(item.get("AvailabilityInStock") or item.get("Availability")),
        min_order_qty=parse_int(item.get("Min") or item.get("MinOrderQty") or item.get("MinOrderQuantity")),
        product_detail_url=str(item.get("ProductDetailUrl") or "").strip(),
        lifecycle_status=str(item.get("LifecycleStatus") or "").strip(),
        category=str(item.get("Category") or "").strip(),
        description=str(item.get("Description") or "").strip(),
        price_breaks=normalize_price_breaks(item.get("PriceBreaks")),
        raw=item,
    )


def score_candidate(candidate: MouserCandidate, preferred_currency: str) -> Tuple[float, float, float]:
    price_breaks = select_currency_breaks(candidate.price_breaks, preferred_currency)
    price_1000, _, _ = derive_price_for_qty(price_breaks, 1000)
    sort_price = price_1000 if price_1000 is not None else float("inf")
    availability = candidate.availability if candidate.availability is not None else -1
    return (sort_price, -availability, 0.0)


def fetch_mouser_partnumber(part_number: str, api_key: str, timeout: float) -> Dict[str, Any]:
    payload = {
        "SearchByPartRequest": {
            "mouserPartNumber": part_number,
            "partSearchOptions": "None",
        }
    }
    response = requests.post(
        f"{API_URL}?apiKey={api_key}",
        json=payload,
        timeout=timeout,
        headers={"Content-Type": "application/json"},
    )
    response.raise_for_status()
    return response.json()


def search_part(
    part_number: str,
    api_key: str,
    cache: Dict[str, Any],
    delay_seconds: float,
    timeout: float,
    verbose: bool,
) -> Dict[str, Any]:
    key = part_number.strip()
    if key in cache:
        return cache[key]
    if verbose:
        print(f"Querying Mouser for {key}...", file=sys.stderr)
    data = fetch_mouser_partnumber(key, api_key, timeout)
    cache[key] = data
    time.sleep(max(delay_seconds, 0.0))
    return data


def extract_candidates(response_json: Dict[str, Any]) -> List[MouserCandidate]:
    search_results = response_json.get("SearchResults") or {}
    parts = search_results.get("Parts") or []
    candidates = []
    for item in parts:
        if isinstance(item, dict):
            candidates.append(to_candidate(item))
    return candidates


def choose_best_candidate(candidates: List[MouserCandidate], preferred_currency: str) -> Optional[MouserCandidate]:
    if not candidates:
        return None
    ranked = sorted(candidates, key=lambda c: score_candidate(c, preferred_currency))
    return ranked[0]


def is_not_populated(row: Dict[str, str]) -> bool:
    description = (row.get("Description") or "").strip().lower()
    mfg = (row.get("MFG Part#") or row.get("MFG Part #") or "").strip()
    return description == "not populated" or not mfg


def format_price(value: Optional[float]) -> str:
    if value is None:
        return ""
    return f"{value:.6g}"


def process_rows(rows: List[Dict[str, str]], args: argparse.Namespace, api_key: str) -> List[Dict[str, str]]:
    cache = load_cache(args.cache_file)
    output_rows: List[Dict[str, str]] = []
    rows_to_process = rows[: args.limit] if args.limit else rows

    for idx, row in enumerate(rows_to_process, start=1):
        out = dict(row)
        reference = row.get("Reference", "")
        quantity = row.get("Quantity", "")
        mfg_part = (row.get("MFG Part#") or row.get("MFG Part #") or "").strip()

        out.setdefault("Reference", reference)
        out.setdefault("Quantity", quantity)
        out.setdefault("MFG Part#", mfg_part)
        out["search_part_number"] = mfg_part
        out["mouser_part_number"] = ""
        out["manufacturer_part_number"] = ""
        out["manufacturer"] = ""
        out["availability"] = ""
        out["min_order_qty"] = ""
        out["lifecycle_status"] = ""
        out["category"] = ""
        out["mouser_url"] = ""
        out["price_currency"] = ""
        out["price_1"] = ""
        out["price_100"] = ""
        out["price_1000"] = ""
        out["price_10000"] = ""
        out["price_break_qty_used_1"] = ""
        out["price_break_qty_used_100"] = ""
        out["price_break_qty_used_1000"] = ""
        out["price_break_qty_used_10000"] = ""
        out["match_status"] = ""
        out["match_note"] = ""
        out["candidate_count"] = ""

        if is_not_populated(row):
            out["match_status"] = "skipped_not_populated"
            out["match_note"] = "Empty MFG Part# or Description is 'Not populated'."
            output_rows.append(out)
            continue

        try:
            response_json = search_part(
                mfg_part,
                api_key=api_key,
                cache=cache,
                delay_seconds=args.delay_seconds,
                timeout=args.timeout,
                verbose=args.verbose,
            )
            candidates = extract_candidates(response_json)
            out["candidate_count"] = str(len(candidates))

            if not candidates:
                out["match_status"] = "no_match"
                out["match_note"] = "No parts returned by Mouser API."
                output_rows.append(out)
                continue

            best = choose_best_candidate(candidates, args.currency)
            if best is None:
                out["match_status"] = "no_match"
                out["match_note"] = "Candidates found, but none could be ranked."
                output_rows.append(out)
                continue

            selected_breaks = select_currency_breaks(best.price_breaks, args.currency)
            p1, c1, b1 = derive_price_for_qty(selected_breaks, 1)
            p100, c100, b100 = derive_price_for_qty(selected_breaks, 100)
            p1000, c1000, b1000 = derive_price_for_qty(selected_breaks, 1000)
            p10000, c10000, b10000 = derive_price_for_qty(selected_breaks, 10000)
            currency = c1 or c100 or c1000 or c10000 or ""

            out["mouser_part_number"] = best.mouser_part_number
            out["manufacturer_part_number"] = best.manufacturer_part_number
            out["manufacturer"] = best.manufacturer
            out["availability"] = "" if best.availability is None else str(best.availability)
            out["min_order_qty"] = "" if best.min_order_qty is None else str(best.min_order_qty)
            out["lifecycle_status"] = best.lifecycle_status
            out["category"] = best.category
            out["mouser_url"] = best.product_detail_url
            out["price_currency"] = currency
            out["price_1"] = format_price(p1)
            out["price_100"] = format_price(p100)
            out["price_1000"] = format_price(p1000)
            out["price_10000"] = format_price(p10000)
            out["price_break_qty_used_1"] = "" if b1 is None else str(b1)
            out["price_break_qty_used_100"] = "" if b100 is None else str(b100)
            out["price_break_qty_used_1000"] = "" if b1000 is None else str(b1000)
            out["price_break_qty_used_10000"] = "" if b10000 is None else str(b10000)
            out["match_status"] = "matched"
            out["match_note"] = "Selected by lowest unit price at qty 1000, then highest availability, then original API order."
        except requests.HTTPError as exc:
            out["match_status"] = "http_error"
            out["match_note"] = f"{exc.__class__.__name__}: {exc}"
        except requests.RequestException as exc:
            out["match_status"] = "request_error"
            out["match_note"] = f"{exc.__class__.__name__}: {exc}"
        except Exception as exc:
            out["match_status"] = "error"
            out["match_note"] = f"{exc.__class__.__name__}: {exc}"

        output_rows.append(out)

        if args.verbose:
            print(
                f"[{idx}/{len(rows_to_process)}] {reference or mfg_part}: {out['match_status']}",
                file=sys.stderr,
            )

    save_cache(args.cache_file, cache)
    return output_rows


def collect_fieldnames(rows: List[Dict[str, str]]) -> List[str]:
    all_keys: List[str] = []
    seen = set()
    for row in rows:
        for key in row.keys():
            if key not in seen:
                seen.add(key)
                all_keys.append(key)
    return all_keys


def write_output_xlsx(path: Path, rows: List[Dict[str, str]]) -> None:
    fieldnames = collect_fieldnames(rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Mouser Pricing"
    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    top_align = Alignment(vertical="top", wrap_text=True)
    ws.append(fieldnames)
    for col_idx, name in enumerate(fieldnames, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = top_align
    price_columns = {"price_1", "price_100", "price_1000", "price_10000"}
    integer_columns = {"Quantity", "availability", "min_order_qty", "candidate_count", "price_break_qty_used_1", "price_break_qty_used_100", "price_break_qty_used_1000", "price_break_qty_used_10000"}
    for row in rows:
        ws.append([row.get(name, "") for name in fieldnames])
    for row_idx in range(2, ws.max_row + 1):
        for col_idx, field in enumerate(fieldnames, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.alignment = top_align
            value = cell.value
            if value in (None, ""):
                continue
            if field in price_columns:
                try:
                    cell.value = float(value)
                    cell.number_format = "0.000000"
                except (TypeError, ValueError):
                    pass
            elif field in integer_columns:
                try:
                    cell.value = int(str(value).strip())
                    cell.number_format = "0"
                except (TypeError, ValueError):
                    pass
    for col_idx, field in enumerate(fieldnames, start=1):
        max_len = len(field)
        for row_idx in range(2, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=col_idx).value
            text = "" if value is None else str(value)
            if len(text) > max_len:
                max_len = len(text)
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 12), 60)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main() -> None:
    args = parse_args()
    api_key = get_api_key(args.api_key)
    input_csv = args.input_csv.expanduser().resolve()
    output_xlsx = (
        args.output_xlsx.expanduser().resolve()
        if args.output_xlsx is not None
        else input_csv.with_name(f"{input_csv.stem}_mouser_pricing.xlsx")
    )
    cache_file = args.cache_file.expanduser().resolve()
    args.cache_file = cache_file

    rows = load_bom(input_csv)
    output_rows = process_rows(rows, args, api_key)
    write_output_xlsx(output_xlsx, output_rows)
    print(f"Wrote {len(output_rows)} rows to {output_xlsx}")


if __name__ == "__main__":
    main()
