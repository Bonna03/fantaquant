#!/usr/bin/env python3
"""
FantaQuant — Script 2: fetch_stats_calendar.py (Opzione A: 100% Automatica, Zero Excel)
Aggiorna automaticamente calendario Serie A (38 giornate), classifica, difficoltà match,
statistiche live stagione in corso e storico multi-stagione in data/stats_calendar.json.

Fonti 100% gratuite e automatiche (nessun Excel/CSV manuale, nessun dato inventato):
  1. football-data.org v4 (API key gratuita -> env FOOTBALL_DATA_API_KEY)
     -> Calendario completo 38 giornate, risultati, classifica, difficoltà match (1-5), top scorers.
  2. ESPN Soccer Public JSON API (ita.1 + carriera atleta, nessuna API key richiesta)
     -> PG, Titolari, Subentrato, Minuti, Gol, Assist, Gialli, Rossi, Tiri, Tiri in porta,
        Parate, Gol Subiti + storico ultime stagioni (anche campionati esteri) con cache 30gg.
  3. Metriche matematiche Fantacalcio (calcolate dai dati reali ESPN):
     -> BM totale, BM/PG, FMV* stimata (6.0 + BM/PG), Precisione tiro %, Conversione %,
        G+A/90', % Parate e GS/90' per portieri.

Dipendenze:
    pip install requests

Uso:
    python scripts/fetch_stats_calendar.py
    python scripts/fetch_stats_calendar.py --max-history-fetch 90
"""

# Versione: 2.0 (Opzione A - Zero Excel)
from __future__ import annotations

import argparse
import difflib
import json
import os
import re
import sys
import time
import unicodedata
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

try:
    import requests
except ImportError:
    requests = None

# ==============================================================================
# CONFIGURAZIONE & MAPPING SQUADRE / LEGHE
# ==============================================================================

FOOTBALL_DATA_BASE = "https://api.football-data.org/v4"
ESPN_SITE_BASE = "https://site.api.espn.com/apis/site/v2/sports/soccer/ita.1"
ESPN_WEB_ATHLETE_STATS = "https://site.web.api.espn.com/apis/common/v3/sports/soccer/all/athletes/{athlete_id}/stats"
USER_AGENT = "FantaQuant-Bot/2.0 (+https://github.com/bonna03/fantaquant)"

TEAM_ALIASES: dict[str, str] = {
    "atalanta": "Atalanta",
    "atalanta bc": "Atalanta",
    "atalanta bergamasca calcio": "Atalanta",
    "bologna": "Bologna",
    "bologna fc": "Bologna",
    "bologna fc 1909": "Bologna",
    "cagliari": "Cagliari",
    "cagliari calcio": "Cagliari",
    "como": "Como",
    "como 1907": "Como",
    "fiorentina": "Fiorentina",
    "acf fiorentina": "Fiorentina",
    "frosinone": "Frosinone",
    "frosinone calcio": "Frosinone",
    "genoa": "Genoa",
    "genoa cfc": "Genoa",
    "genoa cricket and football club": "Genoa",
    "inter": "Inter",
    "inter milan": "Inter",
    "fc internazionale milano": "Inter",
    "internazionale": "Inter",
    "football club internazionale milano": "Inter",
    "juventus": "Juventus",
    "juventus fc": "Juventus",
    "juventus football club": "Juventus",
    "lazio": "Lazio",
    "ss lazio": "Lazio",
    "societa sportiva lazio": "Lazio",
    "lecce": "Lecce",
    "us lecce": "Lecce",
    "unione sportiva lecce": "Lecce",
    "milan": "Milan",
    "ac milan": "Milan",
    "monza": "Monza",
    "ac monza": "Monza",
    "associazione calcio monza": "Monza",
    "napoli": "Napoli",
    "ssc napoli": "Napoli",
    "societa sportiva calcio napoli": "Napoli",
    "parma": "Parma",
    "parma calcio": "Parma",
    "parma calcio 1913": "Parma",
    "roma": "Roma",
    "as roma": "Roma",
    "sassuolo": "Sassuolo",
    "us sassuolo": "Sassuolo",
    "us sassuolo calcio": "Sassuolo",
    "unione sportiva sassuolo calcio": "Sassuolo",
    "torino": "Torino",
    "torino fc": "Torino",
    "torino football club": "Torino",
    "udinese": "Udinese",
    "udinese calcio": "Udinese",
    "venezia": "Venezia",
    "venezia fc": "Venezia",
    "venezia football club": "Venezia",
}

# Normalizzazione nomi campionati ESPN -> etichette pulite in italiano
LEAGUE_NAME_MAP: dict[str, str] = {
    "italian serie a": "Serie A",
    "serie a": "Serie A",
    "italian serie b": "Serie B",
    "serie b": "Serie B",
    "english premier league": "Premier League",
    "premier league": "Premier League",
    "english league championship": "Championship",
    "spanish laliga": "LaLiga",
    "spanish primera division": "LaLiga",
    "laliga": "LaLiga",
    "german bundesliga": "Bundesliga",
    "bundesliga": "Bundesliga",
    "french ligue 1": "Ligue 1",
    "ligue 1": "Ligue 1",
    "dutch eredivisie": "Eredivisie",
    "eredivisie": "Eredivisie",
    "portuguese primeira liga": "Liga Portugal",
    "portuguese liga": "Liga Portugal",
    "belgian pro league": "Pro League",
    "swiss super league": "Super League",
    "austrian bundesliga": "Bundesliga AUT",
    "turkish super lig": "Süper Lig",
    "scottish premiership": "Premiership SCO",
    "greek super league": "Super League GRE",
    "argentine liga profesional de futbol": "Liga Argentina",
    "brazilian serie a": "Brasileirão",
    "saudi pro league": "Saudi Pro League",
    "mls": "MLS",
}

# Parole chiave per escludere coppe/amichevoli dallo storico di campionato
CUP_KEYWORDS = (
    "champions",
    "europa",
    "conference",
    "coppa",
    "cup",
    "copa",
    "coupe",
    "pokal",
    "supercoppa",
    "super cup",
    "supercopa",
    "friendly",
    "world cup",
    "euro ",
    "nations league",
    "qualif",
    "olympic",
    "libertadores",
    "sudamericana",
    "club world",
)


def normalize_text(value: Any) -> str:
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text).strip()
    return text


def normalize_team(raw_team: str, known_teams: set[str] | None = None) -> str:
    key = normalize_text(raw_team)
    if key in TEAM_ALIASES:
        return TEAM_ALIASES[key]
    for alias, canonical in TEAM_ALIASES.items():
        if alias in key or key in alias:
            return canonical
    if known_teams:
        for kt in known_teams:
            if normalize_text(kt) in key:
                return kt
    return str(raw_team or "").strip()


def normalize_league(raw_league: str) -> str | None:
    """Restituisce il nome pulito del campionato nazionale oppure None se è una coppa/nazionale."""
    raw = str(raw_league or "").strip()
    if not raw:
        return None
    norm = normalize_text(raw)
    if any(kw in norm for kw in CUP_KEYWORDS):
        return None
    if norm in LEAGUE_NAME_MAP:
        return LEAGUE_NAME_MAP[norm]
    for k, v in LEAGUE_NAME_MAP.items():
        if k in norm:
            return v
    return raw


def format_season_label(raw_season: Any) -> str | None:
    """Normalizza '2025-26', '2025/2026', '2025' -> '2025/26'."""
    s = str(raw_season or "").strip()
    if not s:
        return None
    m = re.search(r"(20\d{2})\s*[-_/]\s*(\d{2,4})", s)
    if m:
        return f"{m.group(1)}/{m.group(2)[-2:]}"
    m2 = re.fullmatch(r"(20\d{2})", s)
    if m2:
        y = int(m2.group(1))
        return f"{y}/{str(y + 1)[-2:]}"
    return None


def to_int(value: Any, default: int = 0) -> int:
    if value is None or value == "" or isinstance(value, bool):
        return default
    try:
        return int(round(float(str(value).strip().replace(",", "."))))
    except ValueError:
        return default


def to_float(value: Any, default: float | None = None) -> float | None:
    if value is None or value == "" or isinstance(value, bool):
        return default
    s = str(value).strip().replace(",", ".")
    if s in {"-", "—", "n/a", "na", "null", "none"}:
        return default
    try:
        return round(float(s), 2)
    except ValueError:
        return default


# ==============================================================================
# CALCOLO METRICHE FANTACALCIO & IMPATTO (100% DA DATI REALI)
# ==============================================================================

def enrich_fantasy_metrics(stats: dict[str, Any], role: str) -> dict[str, Any]:
    """
    Calcola in modo deterministico dai soli dati reali ESPN:
      - bm_total: Bonus/Malus netti totali (+3 Gol, +1 Assist, -0.5 Amm, -1 Esp, -1 GS per P)
      - bm_pg: Media Bonus/Malus a partita
      - fmv_est: Fantamedia stimata (6.0 + BM/PG) — etichettata FMV* in interfaccia
      - ga_90: (Gol + Assist) per 90 minuti
      - shot_acc_pct: Precisione al tiro % (Tiri in porta / Tiri totali)
      - conv_pct: Conversione % (Gol / Tiri in porta)
      - save_pct, gs_90: Metriche portieri
    """
    pg = to_int(stats.get("pg"))
    minutes = stats.get("min")
    gol = to_int(stats.get("gol"))
    ast = to_int(stats.get("ast"))
    amm = to_int(stats.get("amm"))
    esp = to_int(stats.get("esp"))
    gs = to_int(stats.get("gs"))
    shots = stats.get("shots")
    sot = stats.get("shots_on_target")
    saves = stats.get("saves")

    bm_total = round(
        gol * 3.0
        + ast * 1.0
        - amm * 0.5
        - esp * 1.0
        - (gs * 1.0 if role == "P" else 0.0),
        2,
    )
    bm_pg = round(bm_total / pg, 2) if pg > 0 else None
    fmv_est = round(6.0 + bm_pg, 2) if bm_pg is not None else None

    ga_90 = round(((gol + ast) / minutes) * 90.0, 2) if minutes and minutes >= 45 else None
    shot_acc_pct = (
        round((sot / shots) * 100.0, 1)
        if shots is not None and sot is not None and shots > 0
        else None
    )
    conv_pct = (
        round((gol / sot) * 100.0, 1)
        if sot is not None and sot > 0
        else None
    )

    save_pct = None
    gs_90 = None
    if role == "P":
        if saves is not None and (saves + gs) > 0:
            save_pct = round((saves / (saves + gs)) * 100.0, 1)
        if minutes and minutes >= 45:
            gs_90 = round((gs / minutes) * 90.0, 2)

    stats["bm_total"] = bm_total if pg > 0 else None
    stats["bm_pg"] = bm_pg
    stats["fmv_est"] = fmv_est
    stats["ga_90"] = ga_90
    stats["shot_acc_pct"] = shot_acc_pct
    stats["conv_pct"] = conv_pct
    if role == "P":
        stats["save_pct"] = save_pct
        stats["gs_90"] = gs_90
    return stats


# ==============================================================================
# PLAYER MATCHING ENGINE (External full name -> Fantacalcio.it abbreviated name)
# ==============================================================================

class PlayerMatcher:
    """Collega nomi completi esterni (es. 'Lautaro Martínez') al listone ('Martinez L.')."""

    def __init__(self, players: list[dict[str, Any]]) -> None:
        self.players = players
        self.by_id: dict[int, dict[str, Any]] = {int(p["id"]): p for p in players}
        self.by_team: dict[str, list[dict[str, Any]]] = {}
        for p in players:
            self.by_team.setdefault(p["team"], []).append(p)

    @staticmethod
    def _parse_fanta_name(fanta_name: str) -> tuple[str, str]:
        raw = str(fanta_name or "").strip()
        m = re.match(r"^(.*?)\s+((?:[A-Za-zÀ-ÿ]{1,4}\.\s*)+)$", raw)
        if m:
            surname = normalize_text(m.group(1))
            initials = re.sub(r"[^a-z]", "", normalize_text(m.group(2)))
            return surname, initials
        return normalize_text(raw), ""

    def match(self, external_name: str, team_name: str | None = None) -> dict[str, Any] | None:
        ext_norm = normalize_text(external_name)
        if not ext_norm:
            return None
        ext_tokens = ext_norm.split()

        canonical_team = normalize_team(team_name) if team_name else None
        candidates = self.by_team.get(canonical_team, []) if canonical_team else self.players
        if not candidates:
            candidates = self.players

        for p in candidates:
            if p.get("search_key") == ext_norm:
                return p

        scored: list[tuple[float, dict[str, Any]]] = []
        for p in candidates:
            surname, initials = self._parse_fanta_name(p["name"])
            if not surname:
                continue
            surname_tokens = surname.split()

            surname_match = (len(surname_tokens) == 1 and surname in ext_tokens) or (surname in ext_norm)
            if surname_match:
                other_tokens = [t for t in ext_tokens if t not in surname_tokens]
                if not initials:
                    scored.append((0.96 if canonical_team else 0.85, p))
                    continue

                first_join = "".join(t[0] for t in other_tokens if t)
                first_word = other_tokens[0] if other_tokens else ""
                any_prefix = any(t.startswith(initials) for t in other_tokens)

                if first_word.startswith(initials) or first_join.startswith(initials) or any_prefix:
                    scored.append((0.99, p))
                elif not other_tokens:
                    scored.append((0.80, p))
                elif canonical_team:
                    same_surname_in_team = sum(
                        1 for cand in candidates if self._parse_fanta_name(cand["name"])[0] == surname
                    )
                    if same_surname_in_team == 1:
                        scored.append((0.90, p))
            else:
                if canonical_team and ext_tokens:
                    last_ext = ext_tokens[-1]
                    ratio = max(
                        difflib.SequenceMatcher(None, surname, ext_norm).ratio(),
                        difflib.SequenceMatcher(None, surname, last_ext).ratio(),
                    )
                    if ratio >= 0.84:
                        scored.append((ratio * 0.92, p))

        if not scored:
            return None

        scored.sort(key=lambda item: item[0], reverse=True)
        best_score, best_player = scored[0]
        if len(scored) > 1 and (best_score - scored[1][0]) < 0.03 and best_score < 0.95:
            return None
        return best_player if best_score >= 0.78 else None


# ==============================================================================
# HTTP HELPER CON RETRY LEGGERO SU 429
# ==============================================================================

def http_get_json(
    url: str,
    headers: dict[str, str] | None = None,
    timeout: int = 20,
    retries: int = 2,
) -> dict[str, Any]:
    if requests is None:
        raise RuntimeError("Libreria 'requests' non installata. Esegui: pip install requests")
    req_headers = {"User-Agent": USER_AGENT}
    if headers:
        req_headers.update(headers)

    for attempt in range(retries + 1):
        resp = requests.get(url, headers=req_headers, timeout=timeout)
        if resp.status_code == 429 and attempt < retries:
            wait_s = 2.0 * (attempt + 1)
            time.sleep(wait_s)
            continue
        resp.raise_for_status()
        return resp.json()
    raise RuntimeError(f"Impossibile completare la richiesta GET {url}")


# ==============================================================================
# MODULO 1: CALENDARIO, RISULTATI & CLASSIFICA (football-data.org v4 - FREE)
# ==============================================================================

def compute_team_difficulty(standings: list[dict[str, Any]]) -> dict[str, int]:
    diff_map: dict[str, int] = {}
    for row in standings:
        pos = row["pos"]
        rating = 5 if pos <= 4 else (4 if pos <= 8 else (3 if pos <= 13 else (2 if pos <= 17 else 1)))
        row["difficulty_rating"] = rating
        diff_map[row["team"]] = rating
    return diff_map


def parse_football_data(
    matches_json: dict[str, Any],
    standings_json: dict[str, Any],
    known_teams: set[str],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    standings: list[dict[str, Any]] = []
    for block in standings_json.get("standings", []):
        if block.get("type") == "TOTAL":
            for entry in block.get("table", []):
                team_raw = entry.get("team", {}).get("name") or entry.get("team", {}).get("shortName", "")
                team = normalize_team(team_raw, known_teams)
                standings.append(
                    {
                        "pos": to_int(entry.get("position")),
                        "team": team,
                        "pg": to_int(entry.get("playedGames")),
                        "w": to_int(entry.get("won")),
                        "d": to_int(entry.get("draw")),
                        "l": to_int(entry.get("lost")),
                        "gf": to_int(entry.get("goalsFor")),
                        "ga": to_int(entry.get("goalsAgainst")),
                        "gd": to_int(entry.get("goalDifference")),
                        "pts": to_int(entry.get("points")),
                        "form": str(entry.get("form") or ""),
                        "difficulty_rating": 3,
                    }
                )
            break

    standings.sort(key=lambda x: x["pos"])
    diff_map = compute_team_difficulty(standings)

    matchdays: dict[str, list[dict[str, Any]]] = {}
    next_by_team: dict[str, list[dict[str, Any]]] = {t: [] for t in known_teams}
    current_md = to_int(
        matches_json.get("competition", {}).get("currentSeason", {}).get("currentMatchday"),
        default=0,
    )

    upcoming_mds: list[int] = []
    finished_mds: list[int] = []

    for m in matches_json.get("matches", []):
        md = to_int(m.get("matchday"))
        if md <= 0:
            continue
        status = str(m.get("status") or "SCHEDULED").upper()
        home = normalize_team(m.get("homeTeam", {}).get("name", ""), known_teams)
        away = normalize_team(m.get("awayTeam", {}).get("name", ""), known_teams)
        ft = m.get("score", {}).get("fullTime", {}) or {}
        home_score = ft.get("home")
        away_score = ft.get("away")
        utc_date = str(m.get("utcDate") or "")

        away_base = diff_map.get(away, 3)
        home_base = diff_map.get(home, 3)
        home_diff = max(1, min(5, away_base - (1 if away_base >= 4 else 0)))
        away_diff = max(1, min(5, home_base + (1 if home_base <= 3 else 0)))

        item = {
            "matchday": md,
            "date": utc_date,
            "status": status,
            "home": home,
            "away": away,
            "home_score": home_score if home_score is not None else None,
            "away_score": away_score if away_score is not None else None,
            "home_diff": home_diff,
            "away_diff": away_diff,
        }
        matchdays.setdefault(str(md), []).append(item)

        if status == "FINISHED":
            finished_mds.append(md)
        elif status in {"SCHEDULED", "TIMED", "IN_PLAY", "PAUSED"}:
            upcoming_mds.append(md)
            if home in next_by_team:
                next_by_team[home].append(
                    {"matchday": md, "opponent": away, "home": True, "difficulty": home_diff, "date": utc_date}
                )
            if away in next_by_team:
                next_by_team[away].append(
                    {"matchday": md, "opponent": home, "home": False, "difficulty": away_diff, "date": utc_date}
                )

    if current_md <= 0:
        current_md = min(upcoming_mds) if upcoming_mds else (max(finished_mds) if finished_mds else 1)

    for md_key in matchdays:
        matchdays[md_key].sort(key=lambda x: (x["date"], x["home"]))
    for team in next_by_team:
        next_by_team[team].sort(key=lambda x: x["matchday"])
        next_by_team[team] = next_by_team[team][:5]

    calendar_data = {
        "current_matchday": current_md,
        "total_matchdays": len(matchdays),
        "matchdays": dict(sorted(matchdays.items(), key=lambda kv: int(kv[0]))),
        "next_by_team": next_by_team,
    }
    return calendar_data, standings


def fetch_football_data(api_key: str, known_teams: set[str]) -> tuple[dict[str, Any], list[dict[str, Any]], list[dict[str, Any]]]:
    headers = {"X-Auth-Token": api_key}
    matches_json = http_get_json(f"{FOOTBALL_DATA_BASE}/competitions/SA/matches", headers=headers)
    standings_json = http_get_json(f"{FOOTBALL_DATA_BASE}/competitions/SA/standings", headers=headers)
    scorers_list: list[dict[str, Any]] = []
    try:
        scorers_json = http_get_json(f"{FOOTBALL_DATA_BASE}/competitions/SA/scorers?limit=100", headers=headers)
        scorers_list = scorers_json.get("scorers", [])
    except Exception as exc:
        print(f"[WARN] football-data scorers non disponibili: {exc}", file=sys.stderr)

    calendar_data, standings = parse_football_data(matches_json, standings_json, known_teams)
    return calendar_data, standings, scorers_list


# ==============================================================================
# MODULO 2: STATISTICHE LIVE STAGIONALI (ESPN Soccer Public API — NO KEY)
# ==============================================================================

def _extract_espn_stat_map(athlete: dict[str, Any]) -> dict[str, float]:
    out: dict[str, float] = {}
    stats_blocks = athlete.get("statistics", {})
    categories: list[dict[str, Any]] = []
    if isinstance(stats_blocks, dict):
        categories = stats_blocks.get("splits", {}).get("categories", [])
    elif isinstance(stats_blocks, list):
        categories = stats_blocks

    for cat in categories:
        for st in cat.get("stats", []):
            name = str(st.get("name") or "").strip()
            val = st.get("value")
            if name and val is not None:
                try:
                    out[name] = float(val)
                except (TypeError, ValueError):
                    pass
    return out


def fetch_espn_current_season(known_teams: set[str], pause_sec: float = 0.20) -> list[dict[str, Any]]:
    teams_json = http_get_json(f"{ESPN_SITE_BASE}/teams")
    raw_teams: list[dict[str, Any]] = []
    sports = teams_json.get("sports", [])
    if sports:
        leagues = sports[0].get("leagues", [])
        if leagues:
            raw_teams = [t.get("team", t) for t in leagues[0].get("teams", [])]

    extracted: list[dict[str, Any]] = []
    for t in raw_teams:
        espn_team_id = t.get("id")
        team_raw = t.get("displayName") or t.get("name") or ""
        team_name = normalize_team(team_raw, known_teams)
        if not espn_team_id:
            continue
        try:
            roster_json = http_get_json(f"{ESPN_SITE_BASE}/teams/{espn_team_id}/roster?enable=stats")
        except Exception as exc:
            print(f"[WARN] ESPN roster fallito per {team_name}: {exc}", file=sys.stderr)
            continue

        for ath in roster_json.get("athletes", []):
            if not isinstance(ath, dict):
                continue
            full_name = ath.get("fullName") or ath.get("displayName") or ""
            if not full_name:
                continue
            espn_athlete_id = str(ath.get("id") or "").strip() or None
            st = _extract_espn_stat_map(ath)

            pg = to_int(st.get("appearances"))
            tit = to_int(st.get("starts", st.get("gamesStarted"))) if st else None
            sub = to_int(st.get("subIns"), default=max(0, pg - (tit or 0))) if st else None
            minutes = to_int(st.get("minutes", st.get("timePlayed"))) if st else None
            goals = to_int(st.get("totalGoals", st.get("goals")))
            assists = to_int(st.get("goalAssists", st.get("assists")))
            yellows = to_int(st.get("yellowCards"))
            reds = to_int(st.get("redCards"))
            shots = to_int(st.get("totalShots")) if "totalShots" in st else None
            sot = to_int(st.get("shotsOnTarget")) if "shotsOnTarget" in st else None
            goals_conceded = to_int(st.get("goalsConceded"))
            saves = to_int(st.get("saves")) if "saves" in st else None
            clean_sheets = to_int(st.get("cleanSheets")) if "cleanSheets" in st else None

            extracted.append(
                {
                    "espn_id": espn_athlete_id,
                    "name": full_name,
                    "team": team_name,
                    "has_stats": bool(st),
                    "pg": pg,
                    "tit": tit,
                    "sub": sub,
                    "min": minutes,
                    "gol": goals,
                    "ast": assists,
                    "amm": yellows,
                    "esp": reds,
                    "shots": shots,
                    "shots_on_target": sot,
                    "gs": goals_conceded,
                    "saves": saves,
                    "cs": clean_sheets,
                }
            )
        time.sleep(pause_sec)

    return extracted


# ==============================================================================
# MODULO 3: STORICO MULTI-STAGIONE AUTOMATICO (ESPN Athlete Stats — NO KEY)
# ==============================================================================

def parse_espn_athlete_history(
    payload: dict[str, Any],
    role: str,
    current_season: str,
    max_seasons: int = 4,
) -> list[dict[str, Any]]:
    """
    Estrae fino alle ultime `max_seasons` stagioni di campionato nazionale (inclusi campionati esteri)
    dal payload JSON di ESPN `common/v3/sports/soccer/all/athletes/{id}/stats`.
    Aggrega eventuali trasferimenti a metà stagione nella stessa stagione/lega.
    """
    categories = payload.get("categories", [])
    if not isinstance(categories, list) or not categories:
        return []

    aggregated: dict[tuple[str, str], dict[str, Any]] = {}

    for cat in categories:
        if not isinstance(cat, dict):
            continue
        names = [str(n).strip().lower() for n in (cat.get("names") or [])]
        labels = [str(n).strip().lower() for n in (cat.get("labels") or [])]
        keys = names if len(names) >= len(labels) else labels
        if not keys:
            continue

        # Helper per trovare l'indice della colonna per nome o alias
        def col_idx(*aliases: str) -> int | None:
            for al in aliases:
                if al in keys:
                    return keys.index(al)
            return None

        idx_pg = col_idx("appearances", "gp", "app", "apps")
        idx_min = col_idx("minutes", "timeplayed", "min")
        idx_gol = col_idx("totalgoals", "goals", "g")
        idx_ast = col_idx("goalassists", "assists", "a")
        idx_amm = col_idx("yellowcards", "yc")
        idx_esp = col_idx("redcards", "rc")
        idx_shots = col_idx("totalshots", "sh")
        idx_sot = col_idx("shotsontarget", "st", "sot")
        idx_gs = col_idx("goalsconceded", "ga")
        idx_saves = col_idx("saves", "sv")

        if idx_pg is None and idx_gol is None:
            continue

        for row in cat.get("statistics", []) or []:
            if not isinstance(row, dict):
                continue
            season_obj = row.get("season", {}) or {}
            season_label = format_season_label(
                season_obj.get("displayName") or season_obj.get("year") or row.get("seasonYear")
            )
            if not season_label or season_label == current_season:
                continue

            league_raw = (
                row.get("leagueName")
                or (row.get("league") or {}).get("name")
                or row.get("competition")
                or ""
            )
            league_clean = normalize_league(league_raw)
            if not league_clean:
                continue

            team_raw = (
                row.get("teamName")
                or (row.get("team") or {}).get("displayName")
                or (row.get("team") or {}).get("shortDisplayName")
                or ""
            )
            team_clean = normalize_team(team_raw) if team_raw else ""

            vals = row.get("stats", []) or []

            def val_at(idx: int | None) -> int | None:
                if idx is None or idx >= len(vals):
                    return None
                v = vals[idx]
                if v is None or str(v).strip() in {"", "-", "—"}:
                    return None
                return to_int(v, default=0)

            pg = val_at(idx_pg) or 0
            if pg <= 0:
                continue

            key = (season_label, league_clean)
            if key not in aggregated:
                aggregated[key] = {
                    "season": season_label,
                    "league": league_clean,
                    "team": team_clean,
                    "pg": 0,
                    "min": None,
                    "gol": 0,
                    "ast": 0,
                    "gs": 0,
                    "amm": 0,
                    "esp": 0,
                    "shots": None,
                    "shots_on_target": None,
                    "saves": None,
                }
            rec = aggregated[key]
            rec["pg"] += pg
            if team_clean and team_clean not in rec["team"]:
                rec["team"] = f"{rec['team']} / {team_clean}".strip(" /")
            rec["gol"] += val_at(idx_gol) or 0
            rec["ast"] += val_at(idx_ast) or 0
            rec["amm"] += val_at(idx_amm) or 0
            rec["esp"] += val_at(idx_esp) or 0
            if role == "P":
                rec["gs"] += val_at(idx_gs) or 0
                sv = val_at(idx_saves)
                if sv is not None:
                    rec["saves"] = (rec["saves"] or 0) + sv
            m_val = val_at(idx_min)
            if m_val is not None:
                rec["min"] = (rec["min"] or 0) + m_val
            sh_val = val_at(idx_shots)
            if sh_val is not None:
                rec["shots"] = (rec["shots"] or 0) + sh_val
            sot_val = val_at(idx_sot)
            if sot_val is not None:
                rec["shots_on_target"] = (rec["shots_on_target"] or 0) + sot_val

    rows = [enrich_fantasy_metrics(rec, role) for rec in aggregated.values()]
    rows.sort(key=lambda r: (r["season"], r["pg"]), reverse=True)
    return rows[:max_seasons]


# ==============================================================================
# PIPELINE COMPLETA (ZERO EXCEL, 100% AUTOMATICA)
# ==============================================================================

def make_empty_current(season: str) -> dict[str, Any]:
    return {
        "season": season,
        "league": "Serie A",
        "pg": 0,
        "tit": None,
        "sub": None,
        "min": None,
        "gol": 0,
        "ast": 0,
        "gs": 0,
        "cs": None,
        "amm": 0,
        "esp": 0,
        "shots": None,
        "shots_on_target": None,
        "saves": None,
        "bm_total": None,
        "bm_pg": None,
        "fmv_est": None,
        "ga_90": None,
        "shot_acc_pct": None,
        "conv_pct": None,
    }


def upsert_season_entry(seasons: list[dict[str, Any]], entry: dict[str, Any]) -> None:
    for idx, existing in enumerate(seasons):
        if existing.get("season") == entry.get("season") and existing.get("league") == entry.get("league"):
            merged = dict(existing)
            for k, v in entry.items():
                if v is not None:
                    merged[k] = v
            seasons[idx] = merged
            break
    else:
        seasons.append(entry)
    seasons.sort(key=lambda s: str(s.get("season", "")), reverse=True)


def is_history_stale(updated_at_iso: str | None, ttl_days: int = 30) -> bool:
    if not updated_at_iso:
        return True
    try:
        dt = datetime.fromisoformat(updated_at_iso.replace("Z", "+00:00"))
        return (datetime.now(timezone.utc) - dt) > timedelta(days=ttl_days)
    except ValueError:
        return True


def run_pipeline(
    listone_path: Path,
    output_path: Path,
    api_key: str,
    max_history_fetch: int = 90,
    refresh_history: bool = False,
    skip_espn: bool = False,
    skip_football_data: bool = False,
) -> dict[str, Any]:
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    listone = json.loads(listone_path.read_text(encoding="utf-8"))
    season = listone.get("meta", {}).get("season", "2026/27")
    players_list: list[dict[str, Any]] = listone.get("players", [])
    known_teams = set(listone.get("meta", {}).get("teams", []))
    matcher = PlayerMatcher(players_list)

    # Mappa FVM per dare priorità ai titolari/top player nello scaricamento dello storico
    fvm_by_id = {str(p["id"]): to_int(p.get("fvm"), default=1) for p in players_list}

    previous: dict[str, Any] = {}
    if output_path.exists():
        try:
            previous = json.loads(output_path.read_text(encoding="utf-8"))
        except Exception:
            previous = {}

    sources_meta: dict[str, Any] = {
        "calendar": previous.get("meta", {}).get("sources", {}).get("calendar"),
        "standings": previous.get("meta", {}).get("sources", {}).get("standings"),
        "player_stats_live": previous.get("meta", {}).get("sources", {}).get("player_stats_live"),
        "player_history": previous.get("meta", {}).get("sources", {}).get("player_history"),
    }

    calendar_data: dict[str, Any] = previous.get("calendar", {})
    standings: list[dict[str, Any]] = previous.get("standings", [])
    scorers_list: list[dict[str, Any]] = []

    # 1. Calendario, Risultati & Classifica (football-data.org v4)
    if not skip_football_data and api_key:
        try:
            calendar_data, standings, scorers_list = fetch_football_data(api_key, known_teams)
            sources_meta["calendar"] = "football-data.org v4 (SA)"
            sources_meta["standings"] = "football-data.org v4 (SA)"
            print(
                f"[OK] football-data.org: giornata corrente G{calendar_data.get('current_matchday')}, "
                f"{calendar_data.get('total_matchdays')} giornate, {len(standings)} squadre."
            )
        except Exception as exc:
            print(f"[WARN] Errore football-data.org (mantengo dati precedenti): {exc}", file=sys.stderr)
    elif not skip_football_data:
        print("[INFO] FOOTBALL_DATA_API_KEY non impostata: salto download calendario/classifica.")

    prev_players = previous.get("players", {})
    players_out: dict[str, dict[str, Any]] = {}
    for p in players_list:
        pid_str = str(p["id"])
        old = prev_players.get(pid_str, {})
        players_out[pid_str] = {
            "id": int(p["id"]),
            "espn_id": old.get("espn_id"),
            "name": p["name"],
            "team": p["team"],
            "role": p["role"],
            "history_updated_at": old.get("history_updated_at"),
            "current": old.get("current") or make_empty_current(season),
            "seasons": list(old.get("seasons") or []),
        }

    # 2. Statistiche Live Stagione in Corso (ESPN Soccer Public API)
    matched_live = 0
    if not skip_espn:
        try:
            espn_rows = fetch_espn_current_season(known_teams)
            for row in espn_rows:
                m = matcher.match(row["name"], row["team"])
                if not m:
                    continue
                pid_str = str(m["id"])
                if row.get("espn_id"):
                    players_out[pid_str]["espn_id"] = row["espn_id"]

                if not row["has_stats"]:
                    continue

                cur = players_out[pid_str]["current"]
                cur["season"] = season
                cur["league"] = "Serie A"
                cur["pg"] = row["pg"]
                cur["tit"] = row["tit"]
                cur["sub"] = row["sub"]
                cur["min"] = row["min"]
                cur["gol"] = row["gol"]
                cur["ast"] = row["ast"]
                cur["amm"] = row["amm"]
                cur["esp"] = row["esp"]
                cur["shots"] = row["shots"]
                cur["shots_on_target"] = row["shots_on_target"]
                if m["role"] == "P":
                    cur["gs"] = row["gs"]
                    cur["saves"] = row["saves"]
                    cur["cs"] = row["cs"]
                enrich_fantasy_metrics(cur, m["role"])

                if row["pg"] > 0:
                    upsert_season_entry(
                        players_out[pid_str]["seasons"],
                        {
                            "season": season,
                            "league": "Serie A",
                            "team": m["team"],
                            "pg": cur["pg"],
                            "min": cur["min"],
                            "gol": cur["gol"],
                            "ast": cur["ast"],
                            "gs": cur["gs"] if m["role"] == "P" else 0,
                            "amm": cur["amm"],
                            "esp": cur["esp"],
                            "shots": cur["shots"],
                            "shots_on_target": cur["shots_on_target"],
                            "saves": cur["saves"] if m["role"] == "P" else None,
                            "bm_total": cur["bm_total"],
                            "bm_pg": cur["bm_pg"],
                            "fmv_est": cur["fmv_est"],
                        },
                    )
                matched_live += 1

            sources_meta["player_stats_live"] = "ESPN Soccer API (ita.1)"
            print(f"[OK] ESPN live Serie A: abbinati {matched_live} giocatori.")
        except Exception as exc:
            print(f"[WARN] Errore ESPN live (non bloccante): {exc}", file=sys.stderr)

    # 2b. Fallback marcatori da football-data.org (se ESPN non ha ancora presenze per un giocatore)
    if scorers_list:
        fd_matched = 0
        for sc in scorers_list:
            pname = sc.get("player", {}).get("name", "")
            tname = sc.get("team", {}).get("name", "")
            m = matcher.match(pname, tname)
            if not m:
                continue
            pid_str = str(m["id"])
            cur = players_out[pid_str]["current"]
            if to_int(cur.get("pg")) == 0:
                cur["pg"] = to_int(sc.get("playedMatches"))
                cur["gol"] = to_int(sc.get("goals"))
                cur["ast"] = to_int(sc.get("assists"))
                enrich_fantasy_metrics(cur, m["role"])
                fd_matched += 1
        if fd_matched:
            sources_meta["player_stats_live"] = (
                f"{sources_meta['player_stats_live']} + football-data.org scorers"
                if sources_meta["player_stats_live"]
                else "football-data.org scorers"
            )

    # 3. Storico Multi-Stagione Automatico (ESPN Athlete Stats con cache 30 giorni)
    history_fetched = 0
    if not skip_espn and max_history_fetch > 0:
        candidates_hist = [
            pdata
            for pid_str, pdata in players_out.items()
            if pdata.get("espn_id")
            and (refresh_history or is_history_stale(pdata.get("history_updated_at"), ttl_days=30))
        ]
        # Priorità ai giocatori con FVM più alto (titolari e top player prima di tutti)
        candidates_hist.sort(key=lambda d: fvm_by_id.get(str(d["id"]), 0), reverse=True)

        for pdata in candidates_hist[:max_history_fetch]:
            espn_id = pdata["espn_id"]
            try:
                hist_json = http_get_json(ESPN_WEB_ATHLETE_STATS.format(athlete_id=espn_id), timeout=15)
                past_seasons = parse_espn_athlete_history(
                    hist_json,
                    role=pdata["role"],
                    current_season=season,
                    max_seasons=4,
                )
                for s_entry in past_seasons:
                    upsert_season_entry(pdata["seasons"], s_entry)
                pdata["seasons"] = pdata["seasons"][:5]
                pdata["history_updated_at"] = now_iso
                history_fetched += 1
            except Exception as exc:
                # Se un atleta non ha storico (es. esordiente Primavera -> 404), segnalo comunque aggiornato
                if "404" in str(exc):
                    pdata["history_updated_at"] = now_iso
                else:
                    print(f"[WARN] Storico ESPN fallito per {pdata['name']} ({espn_id}): {exc}", file=sys.stderr)
            time.sleep(0.18)

        if history_fetched > 0:
            sources_meta["player_history"] = "ESPN Athlete Career API (auto-cache 30gg)"
            print(f"[OK] Storico multi-stagione ESPN aggiornato per {history_fetched} giocatori.")

    # Tieni nel JSON solo giocatori con dati reali o espn_id già risolto
    compact_players = {
        pid: pdata
        for pid, pdata in players_out.items()
        if (pdata["current"].get("pg") or 0) > 0
        or len(pdata["seasons"]) > 0
        or pdata.get("espn_id") is not None
    }

    players_with_live = sum(1 for p in compact_players.values() if (p["current"].get("pg") or 0) > 0)
    players_with_history = sum(1 for p in compact_players.values() if len(p["seasons"]) > 1)

    payload = {
        "meta": {
            "schema_version": "2.0",
            "mode": "auto_zero_excel",
            "season": season,
            "generated_at": now_iso,
            "current_matchday": calendar_data.get("current_matchday"),
            "sources": sources_meta,
            "players_with_stats": players_with_live,
            "players_with_history": players_with_history,
            "matched_live": matched_live,
            "history_fetched_this_run": history_fetched,
            "fmv_formula": "6.0 + (Gol*3 + Assist*1 - Amm*0.5 - Esp*1 - GS_portiere*1) / PG",
        },
        "calendar": calendar_data,
        "standings": standings,
        "players": compact_players,
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(
        f"OK! Salvato {output_path} ({output_path.stat().st_size / 1024:.1f} KB) | "
        f"Live: {players_with_live} | Con storico: {players_with_history}"
    )
    return payload


def main() -> None:
    parser = argparse.ArgumentParser(
        description="FantaQuant Opzione A: aggiorna calendario, classifica, stats live e storico multi-stagione (100% gratis, zero Excel)."
    )
    parser.add_argument(
        "--listone",
        type=Path,
        default=Path("data/listone.json"),
        help="Percorso a data/listone.json (default: data/listone.json)",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("data/stats_calendar.json"),
        help="Percorso di output JSON (default: data/stats_calendar.json)",
    )
    parser.add_argument(
        "--api-key",
        default=os.environ.get("FOOTBALL_DATA_API_KEY", ""),
        help="API key gratuita football-data.org (oppure env FOOTBALL_DATA_API_KEY)",
    )
    parser.add_argument(
        "--max-history-fetch",
        type=int,
        default=90,
        help="Numero massimo di giocatori di cui scaricare lo storico in un singolo run (default: 90)",
    )
    parser.add_argument(
        "--refresh-history",
        action="store_true",
        help="Forza il ri-download dello storico ignorando la cache 30 giorni",
    )
    parser.add_argument(
        "--skip-espn",
        action="store_true",
        help="Salta il download da ESPN",
    )
    parser.add_argument(
        "--skip-football-data",
        action="store_true",
        help="Salta il download da football-data.org",
    )
    args = parser.parse_args()

    if not args.listone.exists():
        raise SystemExit(f"Errore: listone non trovato -> {args.listone}")

    run_pipeline(
        listone_path=args.listone,
        output_path=args.output,
        api_key=args.api_key.strip(),
        max_history_fetch=args.max_history_fetch,
        refresh_history=args.refresh_history,
        skip_espn=args.skip_espn,
        skip_football_data=args.skip_football_data,
    )


if __name__ == "__main__":
    main()
