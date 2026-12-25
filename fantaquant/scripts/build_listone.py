#!/usr/bin/env python3
"""
FantaQuant — Script 1: build_listone.py
Converte il file Excel (.xlsx) o CSV ufficiale delle quotazioni Fantacalcio.it
nel file JSON pulito (data/listone.json) pronto per FantaQuant e GitHub Pages.

Dipendenze (solo per .xlsx):
    pip install openpyxl

Uso rapido da terminale (Windows / Mac / Linux):
    python scripts/build_listone.py Quotazioni_Fantacalcio_Stagione_2026_27.xlsx
    python scripts/build_listone.py Quotazioni_Fantacalcio_Stagione_2026_27.xlsx -o data/listone.json
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import unicodedata
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

ROLE_ORDER = {"P": 0, "D": 1, "C": 2, "A": 3}

# Soglie per fascia (tier) per ruolo: numero massimo di giocatori di punta per fascia
# combinato con soglie minime di FVM/Qt.A, così da restare coerenti tra stagioni diverse.
TIER_CUTOFFS_RANK = {
    "P": {"Top": 6, "Semitop": 14, "Titolare": 24},
    "D": {"Top": 8, "Semitop": 24, "Titolare": 85},
    "C": {"Top": 10, "Semitop": 30, "Titolare": 95},
    "A": {"Top": 8, "Semitop": 22, "Titolare": 48},
}


def normalize_text(value: str) -> str:
    """Restituisce una chiave ASCII minuscola senza accenti né punteggiatura per il matching."""
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text).strip()
    return text


def to_int(value: Any, default: int = 0) -> int:
    """Converte in intero in modo sicuro gestendo stringhe vuote, float e separatori."""
    if value is None or value == "":
        return default
    if isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return int(round(value))
    cleaned = str(value).strip().replace(",", ".")
    try:
        return int(round(float(cleaned)))
    except ValueError:
        return default


def detect_season(title_cell: Any, filename: str) -> str:
    """Estrae la stagione (es. '2026/27') dal titolo del foglio Excel o dal nome file."""
    for source in (str(title_cell or ""), filename):
        m = re.search(r"(20\d{2})\s*[-_/ ]\s*(\d{2,4})", source)
        if m:
            y1, y2 = m.group(1), m.group(2)
            return f"{y1}/{y2[-2:]}"
    return "2026/27"


def find_header_row(rows: list[tuple[Any, ...]]) -> int:
    """Individua l'indice della riga intestazione contenente 'Id', 'R', 'Nome' e 'Squadra'."""
    for idx, row in enumerate(rows[:10]):
        cells = {str(c).strip().lower() for c in row if c is not None}
        if {"id", "r", "nome", "squadra"}.issubset(cells):
            return idx
    raise ValueError(
        "Intestazione non trovata: attese almeno le colonne 'Id', 'R', 'Nome', 'Squadra'."
    )


def parse_sheet_rows(rows: list[tuple[Any, ...]]) -> tuple[list[dict[str, Any]], Any]:
    """Trasforma le righe grezze di un foglio Excel/CSV in lista di dizionari puliti."""
    if not rows:
        return [], ""
    title_cell = rows[0][0] if rows[0] else ""
    header_idx = find_header_row(rows)
    headers = [str(c).strip() if c is not None else "" for c in rows[header_idx]]

    records: list[dict[str, Any]] = []
    for raw in rows[header_idx + 1 :]:
        if not raw or all(c is None or str(c).strip() == "" for c in raw):
            continue
        row_dict = {
            headers[i]: raw[i] if i < len(raw) else None
            for i in range(len(headers))
            if headers[i]
        }
        if not row_dict.get("Nome") or not row_dict.get("R"):
            continue
        records.append(row_dict)
    return records, title_cell


def load_excel(filepath: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], str]:
    """Carica i fogli 'Tutti' e 'Ceduti' dal file Excel ufficiale Fantacalcio.it."""
    try:
        import openpyxl
    except ImportError as exc:
        raise SystemExit(
            "Libreria 'openpyxl' non trovata. Installala con:\n    pip install openpyxl"
        ) from exc

    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    sheet_names = wb.sheetnames

    main_sheet = "Tutti" if "Tutti" in sheet_names else sheet_names[0]
    main_rows = list(wb[main_sheet].iter_rows(values_only=True))
    active_records, title_cell = parse_sheet_rows(main_rows)

    sold_records: list[dict[str, Any]] = []
    if "Ceduti" in sheet_names:
        sold_rows = list(wb["Ceduti"].iter_rows(values_only=True))
        if len(sold_rows) > 1:
            sold_records, _ = parse_sheet_rows(sold_rows)

    wb.close()
    season = detect_season(title_cell, filepath.name)
    return active_records, sold_records, season


def load_csv(filepath: Path) -> tuple[list[dict[str, Any]], list[dict[str, Any]], str]:
    """Carica un file CSV/TSV esportato da Fantacalcio.it."""
    text = filepath.read_text(encoding="utf-8-sig")
    sample = text[:2048]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=";,\t")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ";" if ";" in sample else ","

    rows = list(csv.reader(text.splitlines(), delimiter=delimiter))
    active_records, title_cell = parse_sheet_rows([tuple(r) for r in rows])
    season = detect_season(title_cell, filepath.name)
    return active_records, [], season


def build_player_record(raw: dict[str, Any], is_sold: bool = False) -> dict[str, Any] | None:
    """Normalizza un singolo calciatore nel formato JSON standard di FantaQuant."""
    role = str(raw.get("R", "")).strip().upper()
    if role not in ROLE_ORDER:
        return None

    player_id = to_int(raw.get("Id"), default=-1)
    name = str(raw.get("Nome", "")).strip()
    team = str(raw.get("Squadra", "")).strip()
    if player_id < 0 or not name or not team:
        return None

    qt_a = max(1, to_int(raw.get("Qt.A"), default=1))
    qt_i = max(1, to_int(raw.get("Qt.I"), default=qt_a))
    diff = to_int(raw.get("Diff."), default=qt_a - qt_i)
    fvm = max(1, to_int(raw.get("FVM"), default=qt_a))

    if is_sold:
        return {
            "id": player_id,
            "name": name,
            "role": role,
            "team": team,
            "qt_a": qt_a,
            "fvm": fvm,
        }

    rm_raw = str(raw.get("RM", "") or "").strip()
    roles_mantra = [r.strip() for r in re.split(r"[;,\s]+", rm_raw) if r.strip()]

    trend = "up" if diff >= 2 else ("down" if diff <= -2 else "stable")

    return {
        "id": player_id,
        "name": name,
        "search_key": normalize_text(name),
        "role": role,
        "roles_mantra": roles_mantra,
        "team": team,
        "qt_a": qt_a,
        "qt_i": qt_i,
        "diff": diff,
        "fvm": fvm,
        "base_price_500": max(1, round(fvm / 2)),
        "trend": trend,
        "tier": "Riserva",  # assegnato nel passaggio successivo per ruolo
    }


def assign_tiers(players: list[dict[str, Any]]) -> None:
    """Assegna la fascia (Top, Semitop, Titolare, Scommessa, Riserva) per ciascun ruolo."""
    by_role: dict[str, list[dict[str, Any]]] = {r: [] for r in ROLE_ORDER}
    for p in players:
        by_role[p["role"]].append(p)

    for role, group in by_role.items():
        group.sort(key=lambda x: (-x["fvm"], -x["qt_a"], x["name"]))
        cutoffs = TIER_CUTOFFS_RANK[role]

        for idx, p in enumerate(group, start=1):
            if idx <= cutoffs["Top"] and p["fvm"] >= 20:
                p["tier"] = "Top"
            elif idx <= cutoffs["Semitop"] and p["fvm"] >= 12:
                p["tier"] = "Semitop"
            elif idx <= cutoffs["Titolare"] and (p["fvm"] >= 6 or p["qt_a"] >= 5):
                p["tier"] = "Titolare"
            elif p["fvm"] >= 3 or p["qt_a"] >= 3 or p["diff"] >= 2:
                p["tier"] = "Scommessa"
            else:
                p["tier"] = "Riserva"


def convert_listone(input_path: Path, output_path: Path) -> dict[str, Any]:
    """Pipeline completa: lettura -> pulizia -> validazione -> salvataggio JSON."""
    suffix = input_path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        active_raw, sold_raw, season = load_excel(input_path)
    elif suffix in {".csv", ".tsv", ".txt"}:
        active_raw, sold_raw, season = load_csv(input_path)
    else:
        raise ValueError(f"Formato file non supportato: {suffix} (usa .xlsx o .csv)")

    players: list[dict[str, Any]] = []
    seen_ids: set[int] = set()
    for raw in active_raw:
        rec = build_player_record(raw, is_sold=False)
        if rec is None:
            continue
        if rec["id"] in seen_ids:
            print(f"[WARN] ID duplicato ignorato: {rec['id']} ({rec['name']})", file=sys.stderr)
            continue
        seen_ids.add(rec["id"])
        players.append(rec)

    sold: list[dict[str, Any]] = []
    for raw in sold_raw:
        rec = build_player_record(raw, is_sold=True)
        if rec is not None:
            sold.append(rec)

    assign_tiers(players)

    players.sort(key=lambda x: (ROLE_ORDER[x["role"]], -x["fvm"], -x["qt_a"], x["name"]))
    sold.sort(key=lambda x: (ROLE_ORDER[x["role"]], -x["fvm"], x["name"]))

    role_counts = Counter(p["role"] for p in players)
    tier_counts = Counter(p["tier"] for p in players)
    teams = sorted({p["team"] for p in players})

    payload = {
        "meta": {
            "schema_version": "1.0",
            "season": season,
            "generated_at": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "source_file": input_path.name,
            "total_players": len(players),
            "total_sold": len(sold),
            "teams_count": len(teams),
            "teams": teams,
            "counts_by_role": {r: role_counts.get(r, 0) for r in ("P", "D", "C", "A")},
            "counts_by_tier": dict(tier_counts),
        },
        "players": players,
        "sold": sold,
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return payload


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Converte il listone Excel/CSV di Fantacalcio.it in data/listone.json per FantaQuant."
    )
    parser.add_argument(
        "input_file",
        type=Path,
        help="Percorso al file .xlsx o .csv (es. Quotazioni_Fantacalcio_Stagione_2026_27.xlsx)",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("data/listone.json"),
        help="Percorso di output del file JSON (default: data/listone.json)",
    )
    args = parser.parse_args()

    if not args.input_file.exists():
        raise SystemExit(f"Errore: file non trovato -> {args.input_file}")

    payload = convert_listone(args.input_file, args.output)
    meta = payload["meta"]

    print(f"OK! Generato {args.output} ({args.output.stat().st_size / 1024:.1f} KB)")
    print(
        f"Stagione: {meta['season']} | Squadre: {meta['teams_count']} | "
        f"Giocatori: {meta['total_players']} | Ceduti: {meta['total_sold']}"
    )
    print("Per ruolo:", meta["counts_by_role"])
    print("Per fascia:", meta["counts_by_tier"])


if __name__ == "__main__":
    main()
