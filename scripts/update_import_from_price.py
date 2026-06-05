from __future__ import annotations

import argparse
import math
import re
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional
import csv
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

CHUNK_SIZE = 1000

FILL_CHANGED = PatternFill("solid", fgColor="C6EFCE")   # green
FILL_SAME = PatternFill("solid", fgColor="D9EAD3")      # light gray/green
FILL_NOT_FOUND = PatternFill("solid", fgColor="FCE4D6") # light red

UA_MAP = {
    "а": "a", "б": "b", "в": "v", "г": "h", "ґ": "g", "д": "d", "е": "e", "є": "ie",
    "ж": "zh", "з": "z", "и": "y", "і": "i", "ї": "i", "й": "i", "к": "k", "л": "l",
    "м": "m", "н": "n", "о": "o", "п": "p", "р": "r", "с": "s", "т": "t", "у": "u",
    "ф": "f", "х": "kh", "ц": "ts", "ч": "ch", "ш": "sh", "щ": "shch", "ь": "", "ю": "iu", "я": "ia",
}


def normalize_text(value: Any) -> str:
    """Common normalization before SKU/match generation."""
    if value is None:
        return ""

    text = str(value).strip().lower()

    # Decimal comma between digits: 8,7 -> 8.7. Other commas are separators.
    text = re.sub(r"(?<=\d),(?=\d)", ".", text)

    # Domain replacements before generic transliteration.
    # Order matters: longer tokens first.
    replacements = {
        "квт": "kvt",
        "вт": "vt",
        "мм": "mm",
        "см": "sm",
        "м²": "m2",
        "м2": "m2",
        "°с": "c",
        "м": "m",
    }
    for src, dst in replacements.items():
        text = text.replace(src, dst)

    text = "".join(UA_MAP.get(ch, ch) for ch in text)
    return text


def sku_slug(value: Any) -> str:
    """
    Public SKU format: latin letters, digits and '-'.

    Important: units are glued to numbers:
    6 м / 6m -> 6m
    100 Вт / 100vt -> 100vt
    0,6 м2 / 0.6m2 -> 0-6m2
    """
    text = normalize_text(value)

    # Remove spaces between number and unit: "6 m" -> "6m", "100 vt" -> "100vt".
    text = re.sub(r"(?<=\d)\s+(?=(m2|kvt|vt|mm|sm|m|c)\b)", "", text)

    # Dot is not allowed in final SKU, so decimal dot becomes hyphen.
    text = re.sub(r"[^a-z0-9]+", "-", text)
    text = re.sub(r"-+", "-", text).strip("-")
    return text


def match_key(value: Any) -> str:
    """
    Technical comparison key.

    It ignores separators completely, so all variants match:
    ok-hot-6m-100vt
    ok-hot-6-m-100-vt
    ok hot 6 м 100 Вт
    """
    return re.sub(r"[^a-z0-9]", "", sku_slug(value))


def old_price(price: float) -> int:
    return int(round(float(price) * 1.10))


def to_float(value: Any) -> Optional[float]:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    cleaned = re.sub(r"[^0-9,.-]", "", str(value)).replace(",", ".")
    try:
        return float(cleaned)
    except ValueError:
        return None


def non_empty(values: Iterable[Any]) -> List[Any]:
    return [v for v in values if v is not None and str(v).strip() != ""]


def build_price_map(price_file: Path) -> Dict[str, Dict[str, Any]]:
    """
    Builds price map by normalized match key.

    Supported in this example:
    - Woks sheet: ready SKU exists in the first column.
    - OK-hot sheet: no SKU, so we generate it as ok-hot-col1-col2.
    """
    wb = load_workbook(price_file, read_only=True, data_only=True)
    price_map: Dict[str, Dict[str, Any]] = {}

    for ws in wb.worksheets:
        sheet_name = ws.title.strip().lower()

        if "woks" in sheet_name:
            header_row = None
            sku_col = None
            price_col = None

            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                lowered = [str(v).strip().lower() if v is not None else "" for v in row]
                if "артикул" in lowered:
                    header_row = row_idx
                    sku_col = lowered.index("артикул")
                    for idx, title in enumerate(lowered):
                        if "грн" in title or "комплект" in title:
                            price_col = idx
                            break
                    break

            if header_row is None or sku_col is None or price_col is None:
                continue

            for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
                sku = row[sku_col] if sku_col < len(row) else None
                price = row[price_col] if price_col < len(row) else None
                name = row[1] if len(row) > 1 else None
                price_num = to_float(price)
                if sku and price_num is not None:
                    generated_sku = sku_slug(sku)
                    price_map[match_key(generated_sku)] = {
                        "sku": generated_sku,
                        "price": price_num,
                        "name": name,
                        "brand": "Woks",
                        "category": "Тепла підлога",
                    }

        elif "hot" in sheet_name:
            table_category: Optional[str] = None

            for row in ws.iter_rows(values_only=True):
                vals = non_empty(row)
                if not vals:
                    continue

                row_text = " ".join(str(v).strip().lower() for v in vals)

                if "нагрівальний кабель" in row_text:
                    table_category = "Кабель"
                    continue
                if "нагрівальний мат" in row_text:
                    table_category = "Мат"
                    continue
                if "довжина" in row_text or "площа" in row_text:
                    continue
                if "характеристики" in row_text:
                    table_category = None
                    continue

                if table_category and len(vals) >= 3:
                    col1, col2, price = vals[0], vals[1], vals[2]
                    price_num = to_float(price)
                    if price_num is None:
                        continue

                    generated_sku = sku_slug(f"ok-hot-{col1}-{col2}")
                    name = f"OK-hot {table_category.lower()} {col1} {col2}"

                    price_map[match_key(generated_sku)] = {
                        "sku": generated_sku,
                        "price": price_num,
                        "name": name,
                        "brand": "OK-hot",
                        "category": table_category,
                    }

    return price_map


def iter_row_chunks(ws, start_row: int, end_row: int, chunk_size: int):
    for chunk_start in range(start_row, end_row + 1, chunk_size):
        chunk_end = min(chunk_start + chunk_size - 1, end_row)
        yield range(chunk_start, chunk_end + 1)


def update_import(import_file: Path, price_map: Dict[str, Dict[str, Any]], output_file: Path, chunk_size: int) -> Dict[str, int]:
    wb = load_workbook(import_file)
    ws = wb["Import"] if "Import" in wb.sheetnames else wb.active

    headers = {str(cell.value).strip(): cell.column for cell in ws[1] if cell.value}
    required = ["Артикул", "Цена", "Старая цена", "Статус"]
    missing = [col for col in required if col not in headers]
    if missing:
        raise RuntimeError(f"Missing required columns in Import file: {missing}")

    sku_col = headers["Артикул"]
    price_col = headers["Цена"]
    old_price_col = headers["Старая цена"]
    status_col = headers["Статус"]

    stats = {"changed": 0, "same": 0, "not_found": 0}

    for row_numbers in iter_row_chunks(ws, 2, ws.max_row, chunk_size):
        for row_num in row_numbers:
            sku_cell = ws.cell(row_num, sku_col)
            item = price_map.get(match_key(sku_cell.value))

            if not item:
                ws.cell(row_num, status_col).value = "not_found"
                fill = FILL_NOT_FOUND
                stats["not_found"] += 1
            else:
                current_price = to_float(ws.cell(row_num, price_col).value)
                new_price = float(item["price"])
                ws.cell(row_num, price_col).value = new_price
                ws.cell(row_num, old_price_col).value = old_price(new_price)

                if current_price is not None and math.isclose(current_price, new_price, rel_tol=0, abs_tol=0.001):
                    ws.cell(row_num, status_col).value = "same"
                    fill = FILL_SAME
                    stats["same"] += 1
                else:
                    ws.cell(row_num, status_col).value = "changed"
                    fill = FILL_CHANGED
                    stats["changed"] += 1

            for cell in ws[row_num]:
                cell.fill = fill

    output_file.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_file)


    return stats

def export_csv(ws, csv_file):
    with open(csv_file, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)

        for row in ws.iter_rows(values_only=True):
            writer.writerow(row)

def main() -> None:
    parser = argparse.ArgumentParser(
        description="Update Import.xlsx prices from Price.xlsx and mark rows by status."
    )

    parser.add_argument(
        "--base-dir",
        default=r"C:\data-logic",
        help="Base folder with import, price and export subfolders"
    )

    parser.add_argument(
        "--import-file",
        default="import_final_clean_marketplace.xlsx"
    )

    parser.add_argument(
        "--price-file",
        default="price_final_2_sheets.xlsx"
    )

    parser.add_argument(
        "--output-file",
        default="import_updated.xlsx"
    )

    parser.add_argument(
        "--chunk-size",
        type=int,
        default=CHUNK_SIZE
    )

    args = parser.parse_args()

    base_dir = Path(args.base_dir)

    import_file = base_dir / "import" / args.import_file
    price_file = base_dir / "price" / args.price_file
    output_file = base_dir / "export" / args.output_file

    if not import_file.exists():
        raise FileNotFoundError(f"Import file not found: {import_file}")

    if not price_file.exists():
        raise FileNotFoundError(f"Price file not found: {price_file}")

    price_map = build_price_map(price_file)

    print(f"Price map items: {len(price_map)}")

    stats = update_import(
        import_file,
        price_map,
        output_file,
        args.chunk_size
    )

    print(f"Saved: {output_file}")
    print(stats)

    csv_file = base_dir / "export" / "products.csv"

    wb = load_workbook(output_file, data_only=True)
    ws = wb["Import"] if "Import" in wb.sheetnames else wb.active

    export_csv(ws, csv_file)

    print(f"CSV saved: {csv_file}")


if __name__ == "__main__":
    main()
