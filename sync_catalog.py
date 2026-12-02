#!/usr/bin/env python3
"""Eksportuje wyłącznie publiczny katalog BrixSub z arkusza MAGAZYN_KATALOG do catalog.json."""
from __future__ import annotations
import argparse
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path
import openpyxl

STATUS_MAP = {
    "Dostępny": ("Dostępny", "available"),
    "U klienta": ("Wypożyczony", "available"),
    "Wypożyczony": ("Wypożyczony", "available"),
    "W kontroli": ("Kontrola", "available"),
    "Kontrola": ("Kontrola", "available"),
    # W arkuszu operacyjnym „Serwis” oznacza zestaw wyłączony z bieżącego obiegu;
    # na stronie jest prezentowany jako „Kontrola”, zgodnie z uzgodnionymi statusami publicznymi.
    "Serwis": ("Kontrola", "available"),
    "Rozważany": ("Rozważany", "planned"),
}
LEVEL_MAP = {"Odkrywca": "odkrywca", "Konstruktor": "konstruktor", "Ekspert": "ekspert"}

def clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()

def main():
    parser = argparse.ArgumentParser(description="Aktualizuje publiczny katalog BrixSub.")
    parser.add_argument("--input", required=True, help="Ścieżka do prywatnego pliku BrixSub_MVP_operacyjny.xlsx")
    parser.add_argument("--output", default="catalog.json", help="Docelowy plik JSON (domyślnie catalog.json)")
    args = parser.parse_args()

    source = Path(args.input).expanduser().resolve()
    target = Path(args.output).expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Nie znaleziono pliku Excel: {source}")

    wb = openpyxl.load_workbook(source, data_only=True, read_only=True)
    if "MAGAZYN_KATALOG" not in wb.sheetnames:
        raise ValueError("W skoroszycie nie ma arkusza MAGAZYN_KATALOG.")
    ws = wb["MAGAZYN_KATALOG"]
    headers = [clean(x) for x in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    col = {name: i for i, name in enumerate(headers)}
    required = ["Nr zestawu", "Nazwa zestawu", "Poziom", "Status magazynowy"]
    missing = [x for x in required if x not in col]
    if missing:
        raise ValueError(f"Brak kolumn: {', '.join(missing)}")

    items, seen, skipped = [], set(), []
    for row in ws.iter_rows(min_row=2, values_only=True):
        number = row[col["Nr zestawu"]]
        name = clean(row[col["Nazwa zestawu"]])
        if number in (None, "") or not name:
            continue
        number = str(int(number)) if isinstance(number, (int, float)) else clean(number)
        if number in seen:
            raise ValueError(f"Powtórzony numer zestawu: {number}")
        seen.add(number)

        level = clean(row[col["Poziom"]])
        raw_status = clean(row[col["Status magazynowy"]])
        if raw_status == "Wycofany":
            skipped.append(number)
            continue
        if raw_status not in STATUS_MAP:
            raise ValueError(f"Nieznany status '{raw_status}' dla zestawu {number}; popraw Excel lub mapowanie.")
        if level not in LEVEL_MAP:
            raise ValueError(f"Nieznany poziom '{level}' dla zestawu {number}.")

        public_status, availability = STATUS_MAP[raw_status]
        item = {
            "set_number": number,
            "name": name,
            "level": level,
            "level_class": LEVEL_MAP[level],
            "status": public_status,
            "availability": availability,
            "image": f"images/{number}.jpg",
        }
        if "Liczba elementów" in col and row[col["Liczba elementów"]] not in (None, ""):
            try:
                item["parts_count"] = int(row[col["Liczba elementów"]])
            except (TypeError, ValueError):
                pass
        items.append(item)

    if not items:
        raise ValueError("Eksport przerwany: katalog nie zawiera żadnych zestawów.")

    counts = {
        "all": len(items),
        "available": sum(x["availability"] == "available" for x in items),
        "planned": sum(x["availability"] == "planned" for x in items),
    }
    payload = {
        "generated_at": datetime.now(timezone.utc).astimezone().isoformat(timespec="seconds"),
        "source": "MAGAZYN_KATALOG",
        "counts": counts,
        "items": items,
    }
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Gotowe: {target}")
    print(f"Wszystkie: {counts['all']} | Dostępne: {counts['available']} | Wkrótce: {counts['planned']}")
    if skipped:
        print("Pominięto zestawy ze statusem „Wycofany”: " + ", ".join(skipped))

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print(f"BŁĄD: {exc}", file=sys.stderr)
        sys.exit(1)
