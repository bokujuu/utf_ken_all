# -*- coding: utf-8 -*-
"""utf_ken_all.csv の正規化とシステム用郵便番号ファイルの一括出力。"""

from __future__ import annotations

import csv
import re
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

try:
    import jaconv
except ImportError:
    jaconv = None  # type: ignore[assignment]

try:
    import openpyxl
    from openpyxl import Workbook
except ImportError:
    openpyxl = None  # type: ignore[assignment]
    Workbook = None  # type: ignore[assignment,misc]

SYSTEM_HEADERS = (
    "コード",
    "都道府県",
    "市町村",
    "街路",
    "国/地域コード",
    "タイムゾーン",
    "検索都道府県",
    "市町村検索名",
    "検索街路",
)
SYSTEM_SHEET_NAME = "郵便番号"
COUNTRY_CODE = "JP"

PLACEHOLDER_EXACT = frozenset({"以下に掲載がない場合"})
PLACEHOLDER_KANA_EXACT = frozenset({"イカニケイサイガナイバアイ"})
PLACEHOLDER_SUBSTR = ("一円", "番地がくる場合", "掲載がない", "の次に番地")
CP_MIN_LEN = 2
NEW_COL = "town_normalized"
PAREN_RE = re.compile(r"（[^）]*）")


def normalize_digits(s: str) -> str:
    """全角数字などを NFKC で半角数字に正規化する。"""
    return unicodedata.normalize("NFKC", s)


def to_halfwidth(s: str) -> str:
    """英数字・カタカナ・記号を半角に正規化する（jaconv 使用）。"""
    s = normalize_digits(s)
    if jaconv is None:
        raise RuntimeError("jaconv is required: pip install jaconv")
    return jaconv.z2h(s, kana=True, ascii=True, digit=True)


def strip_parens(town: str) -> str:
    return normalize_digits(PAREN_RE.sub("", town))


def is_placeholder(town: str) -> bool:
    if town in PLACEHOLDER_EXACT or town in PLACEHOLDER_KANA_EXACT:
        return True
    return any(s in town for s in PLACEHOLDER_SUBSTR)


def longest_common_prefix(strings: list[str]) -> str:
    if not strings:
        return ""
    if len(strings) == 1:
        return strings[0]
    prefix = strings[0]
    for s in strings[1:]:
        i = 0
        limit = min(len(prefix), len(s))
        while i < limit and prefix[i] == s[i]:
            i += 1
        prefix = prefix[:i]
        if not prefix:
            break
    return prefix


def is_valid_common_prefix(cp: str) -> bool:
    """共通部分として採用するか。末尾が数字の場合は採用しない。"""
    if len(cp) < CP_MIN_LEN:
        return False
    if not cp:
        return False
    return not cp[-1].isdigit()


def norm_for_zip(towns: list[str]) -> str:
    if not towns:
        return ""

    non_ph = [t for t in towns if not is_placeholder(t)]
    if not non_ph:
        return ""

    cleaned = [strip_parens(t) for t in non_ph]
    unique_cleaned = list(dict.fromkeys(cleaned))

    if len(unique_cleaned) == 1:
        return unique_cleaned[0]

    cp = longest_common_prefix(unique_cleaned)
    if is_valid_common_prefix(cp):
        return cp
    return ""


def format_postal_code(zip7: str) -> str:
    z = zip7.strip()
    if len(z) == 7 and z.isdigit():
        return f"{z[:3]}-{z[3:]}"
    return z


class ZipMeta:
    __slots__ = ("pref", "city", "pref_kana", "city_kana")

    def __init__(self, pref: str, city: str, pref_kana: str, city_kana: str) -> None:
        self.pref = pref
        self.city = city
        self.pref_kana = pref_kana
        self.city_kana = city_kana


def build_system_rows(
    zip_meta: dict[str, ZipMeta],
    norm_by_zip: dict[str, str],
    norm_kana_by_zip: dict[str, str],
) -> list[list[str]]:
    """郵便番号ごとに1行（システム用・一意キー）。"""
    rows: list[list[str]] = []
    for zip7 in sorted(norm_by_zip.keys()):
        meta = zip_meta[zip7]
        street = norm_by_zip[zip7]
        street_kana = norm_kana_by_zip[zip7]
        rows.append(
            [
                format_postal_code(zip7),
                meta.pref,
                meta.city,
                street,
                COUNTRY_CODE,
                "",
                to_halfwidth(meta.pref_kana),
                to_halfwidth(meta.city_kana),
                to_halfwidth(street_kana),
            ]
        )
    return rows


def export_system_files(
    root: Path,
    zip_meta: dict[str, ZipMeta],
    norm_by_zip: dict[str, str],
    norm_kana_by_zip: dict[str, str],
) -> tuple[Path, Path]:
    """システム取込形式の CSV / XLSX を出力する。"""
    system_rows = build_system_rows(zip_meta, norm_by_zip, norm_kana_by_zip)
    csv_path = root / "郵便番号_system.csv"
    xlsx_path = root / "郵便番号_system.xlsx"

    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, lineterminator="\r\n")
        writer.writerow(SYSTEM_HEADERS)
        writer.writerows(system_rows)

    if openpyxl is None or Workbook is None:
        print("[WARN] openpyxl not installed; skipped xlsx export")
        return csv_path, xlsx_path

    wb = Workbook()
    ws = wb.active
    ws.title = SYSTEM_SHEET_NAME
    ws.append(list(SYSTEM_HEADERS))
    for row in system_rows:
        ws.append(row)
    wb.save(xlsx_path)
    return csv_path, xlsx_path


def export_system_from_normalized(normalized_csv: Path, root: Path) -> tuple[Path, Path]:
    """既存の utf_ken_all_normalized.csv からシステム用ファイルのみ出力。"""
    zip_meta: dict[str, ZipMeta] = {}
    norm_by_zip: dict[str, str] = {}
    by_zip_kana: dict[str, list[str]] = defaultdict(list)
    seen_kana_in_zip: dict[str, set[str]] = defaultdict(set)

    with normalized_csv.open(encoding="utf-8", newline="") as f:
        for row in csv.reader(f):
            if len(row) < 16:
                continue
            z = row[2].strip()
            if z not in zip_meta:
                zip_meta[z] = ZipMeta(row[6], row[7], row[3], row[4])
                norm_by_zip[z] = row[15]
            town_kana = row[5]
            town_kanji = row[8]
            if not is_placeholder(town_kanji) and town_kana not in seen_kana_in_zip[z]:
                seen_kana_in_zip[z].add(town_kana)
                by_zip_kana[z].append(town_kana)

    norm_kana_by_zip = {z: norm_for_zip(towns) for z, towns in by_zip_kana.items()}
    for z in norm_by_zip:
        norm_kana_by_zip.setdefault(z, "")

    return export_system_files(root, zip_meta, norm_by_zip, norm_kana_by_zip)


def main() -> int:
    root = Path(__file__).resolve().parent
    src = root / "utf_ken_all.csv"
    dst = root / "utf_ken_all_normalized.csv"

    if len(sys.argv) >= 2 and sys.argv[1] == "--export-only":
        norm_path = Path(sys.argv[2]) if len(sys.argv) >= 3 else root / "utf_ken_all_normalized.csv"
        csv_path, xlsx_path = export_system_from_normalized(norm_path, root)
        with norm_path.open(encoding="utf-8", newline="") as f:
            zip_count = len({row[2].strip() for row in csv.reader(f) if len(row) >= 16})
        print(f"[OK] system CSV: {csv_path}")
        print(f"[OK] system XLSX: {xlsx_path}")
        print(f" system rows (unique zip7): {zip_count}")
        return 0

    if len(sys.argv) >= 2:
        src = Path(sys.argv[1])
    if len(sys.argv) >= 3:
        dst = Path(sys.argv[2])

    by_zip: dict[str, list[str]] = defaultdict(list)
    by_zip_kana: dict[str, list[str]] = defaultdict(list)
    zip_meta: dict[str, ZipMeta] = {}
    seen_in_zip: dict[str, set[str]] = defaultdict(set)
    seen_kana_in_zip: dict[str, set[str]] = defaultdict(set)

    with src.open(encoding="utf-8", newline="") as f:
        for row in csv.reader(f):
            if len(row) < 9:
                continue
            z = row[2].strip()
            town = row[8]
            town_kana = row[5]
            if z not in zip_meta:
                zip_meta[z] = ZipMeta(row[6], row[7], row[3], row[4])
            if town not in seen_in_zip[z]:
                seen_in_zip[z].add(town)
                by_zip[z].append(town)
            if not is_placeholder(town) and town_kana not in seen_kana_in_zip[z]:
                seen_kana_in_zip[z].add(town_kana)
                by_zip_kana[z].append(town_kana)

    norm_by_zip = {z: norm_for_zip(towns) for z, towns in by_zip.items()}
    norm_kana_by_zip = {z: norm_for_zip(towns) for z, towns in by_zip_kana.items()}
    for z in norm_by_zip:
        norm_kana_by_zip.setdefault(z, "")

    stats = {
        "total_rows": 0,
        "empty": 0,
        "from_single": 0,
        "from_cp": 0,
        "placeholder_forced_empty": 0,
    }

    with src.open(encoding="utf-8", newline="") as fin, dst.open(
        "w", encoding="utf-8", newline=""
    ) as fout:
        reader = csv.reader(fin)
        writer = csv.writer(fout, lineterminator="\r\n")

        for row in reader:
            stats["total_rows"] += 1
            if len(row) < 9:
                writer.writerow(row + [""])
                stats["empty"] += 1
                continue

            z = row[2].strip()
            town = row[8]
            val = norm_by_zip.get(z, "")

            if is_placeholder(town):
                val = ""
                stats["placeholder_forced_empty"] += 1

            if val == "":
                stats["empty"] += 1
            elif len(by_zip.get(z, [])) == 1:
                stats["from_single"] += 1
            else:
                stats["from_cp"] += 1

            writer.writerow(row + [val])

    print(f"[OK] wrote: {dst}")
    print(f" total_rows: {stats['total_rows']}")
    print(f" town_normalized empty: {stats['empty']}")
    print(f" from single-row ZIP: {stats['from_single']}")
    print(f" from multi-row CP (len>={CP_MIN_LEN}, not digit suffix): {stats['from_cp']}")
    print(f" placeholder rows (forced empty): {stats['placeholder_forced_empty']}")

    csv_path, xlsx_path = export_system_files(
        root, zip_meta, norm_by_zip, norm_kana_by_zip
    )
    system_count = len(norm_by_zip)
    empty_street = sum(1 for v in norm_by_zip.values() if not v)
    print(f"[OK] system CSV: {csv_path}")
    print(f"[OK] system XLSX: {xlsx_path}")
    print(f" system rows (unique zip7): {system_count}")
    print(f" system rows with empty street: {empty_street}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
