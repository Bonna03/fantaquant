#!/usr/bin/env python3
"""
FantaQuant — Script 2: fetch_stats_calendar.py (v3.0 — Core API Minuti + Storico + MV* Dinamica)
Aggiorna automaticamente calendario Serie A (38 giornate), classifica, difficoltà match,
statistiche live con MINUTI REALI, storico ultime 4 stagioni (anche campionati esteri)
e stima calibrata di Media Voto (MV*) e Fantamedia (FMV*) in data/stats_calendar.json.

Fonti 100% gratuite e automatiche (zero Excel/CSV manuali, zero dati inventati):
  1. football-data.org v4 (API key gratuita -> env FOOTBALL_DATA_API_KEY)
     -> Calendario 38 giornate, risultati, classifica, win/loss rate, clean sheet di squadra,
        difficoltà match (1-5) e top scorers.
  2. ESPN Soccer Site API v2 (ita.1/teams + roster?enable=stats)
     -> Anagrafica e ID ESPN dei calciatori delle 20 squadre di Serie A + stats base rapide.
  3. ESPN Soccer Core API v2 (sports.core.api.espn.com — nessuna API key richiesta)
     -> Statistiche complete stagione corrente (95-106 metriche: MINUTI reali, titolarità,
        subentri, clean sheets, parate, gol subiti, tiri, cartellini).
     -> Storico multi-stagione via `statisticslog` (+ fallback stagioni passate multi-lega)
        con cache automatica a 30 giorni e salvataggio minuti reali per ogni stagione.
  4. Modello MV* e FMV* dinamico (non semplice 6.0 + BM):
     -> Base 6.00 modulata su: rendimento squadra (vittorie/sconfitte + solidità difensiva),
        impatto bonus offensivi sul voto puro, prestazione di ruolo (tiri in porta / parate
        e porte inviolate per portieri), disciplinare e continuità di minutaggio.

Dipendenze:
    pip install requests

Uso:
    python scripts/fetch_stats_calendar.py
    python scripts/fetch_stats_calendar.py --max-history-fetch 180
"""

# Versione: 3.0 (ESPN Core API Minuti + Storico + MV* Dinamica)
from __future__ import annotations

import argparse
import difflib
import json
import os
import re
import sys
import threading
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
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
ESPN_CORE_BASE = "https://sports.core.api.espn.com/v2/sports/soccer"
USER_AGENT = "FantaQuant-Bot/3.0 (+https://github.com/bonna03/fantaquant)"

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

# Slug ufficiali ESPN Core API -> Etichetta campionato nazionale (solo campionati, zero coppe)
DOMESTIC_LEAGUE_SLUGS: dict[str, str] = {
    "ita.1": "Serie A",
    "ita.2": "Serie B",
    "eng.1": "Premier League",
    "eng.2": "Championship",
    "esp.1": "LaLiga",
    "esp.2": "LaLiga 2",
    "ger.1": "Bundesliga",
    "ger.2": "2. Bundesliga",
    "fra.1": "Ligue 1",
    "fra.2": "Ligue 2",
    "ned.1": "Eredivisie",
    "por.1": "Liga Portugal",
    "bel.1": "Pro League",
    "sui.1": "Super League",
    "aut.1": "Bundesliga AUT",
    "tur.1": "Süper Lig",
    "sco.1": "Premiership SCO",
    "gre.1": "Super League GRE",
    "den.1": "Superliga DEN",
    "nor.1": "Eliteserien",
    "swe.1": "Allsvenskan",
    "pol.1": "Ekstraklasa",
    "cro.1": "HNL Croazia",
    "arg.1": "Liga Argentina",
    "bra.1": "Brasileirão",
    "usa.1": "MLS",
    "mex.1": "Liga MX",
    "ksa.1": "Saudi Pro League",
    "jpn.1": "J1 League",
}

# Ordine di fallback per cercare stagioni passate se statisticslog non le elenca
FALLBACK_HISTORY_SLUGS = ("ita.1", "ita.2", "eng.1", "esp.1", "ger.1", "fra.1", "ned.1", "por.1")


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


def season_start_year(season_label: str) -> int:
    m = re.search(r"(20\d{2})", str(season_label or ""))
    return int(m.group(1)) if m else 2026


def format_season_from_year(year: int) -> str:
    return f"{year}/{str(year + 1)[-2:]}"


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


def ensure_https(url: str) -> str:
    if url.startswith("http://"):
        return "https://" + url[len("http://"):]
    return url


def extract_league_slug_from_url(url: str) -> str | None:
    m = re.search(r"/leagues/([^/?#]+)", str(url or "").lower())
    return m.group(1) if m else None


def extract_season_year_from_url(url: str) -> int | None:
    m = re.search(r"/seasons/(20\d{2})", str(url or ""))
    return int(m.group(1)) if m else None


# ==============================================================================
# MODELLO MV* & FMV* DINAMICO (BASE 6.00 MODULATA SU PRESTAZIONE & SQUADRA)
# ==============================================================================

def enrich_fantasy_metrics(
    stats: dict[str, Any],
    role: str,
    team_ctx: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """
    Calcola in modo trasparente e deterministico dai dati reali:
      - mv_est (MV*): stima del voto puro in pagella (base 6.00 modulata su risultati
        della squadra, impatto bonus sul voto, qualità prestazione di ruolo, disciplinare
        e continuità di minutaggio, clampata in [4.80, 7.40]).
      - bm_total, bm_pg: Bonus/Malus matematici reali (+3 Gol, +1 Assist, -0.5 Amm, -1 Esp, -1 GS per P).
      - fmv_est (FMV*): MV* + BM/PG.
      - mv_breakdown: dettaglio numerico di ogni componente per il popup informativo.
      - ga_90, shot_acc_pct, conv_pct, save_pct, gs_90.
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
    cs = stats.get("cs")

    if pg <= 0:
        stats.update(
            {
                "mv_est": None,
                "bm_total": None,
                "bm_pg": None,
                "fmv_est": None,
                "mv_breakdown": None,
                "ga_90": None,
                "shot_acc_pct": None,
                "conv_pct": None,
            }
        )
        if role == "P":
            stats["save_pct"] = None
            stats["gs_90"] = None
        return stats

    avg_min = (minutes / pg) if (minutes is not None and minutes > 0) else 65.0
    # Shrinkage leggero verso 6.00 per chi gioca solo brevi spezzoni (< 60'/gara)
    reliability = min(1.0, max(0.35, avg_min / 60.0))

    # 1. Contesto risultati squadra (da classifica & partite concluse football-data.org)
    team_effect = 0.0
    def_team_effect = 0.0
    team_cs_rate = None
    if team_ctx and to_int(team_ctx.get("pg")) > 0:
        t_pg = float(team_ctx["pg"])
        win_rate = to_int(team_ctx.get("w")) / t_pg
        loss_rate = to_int(team_ctx.get("l")) / t_pg
        ga_pg = to_int(team_ctx.get("ga")) / t_pg
        if team_ctx.get("cs") is not None:
            team_cs_rate = to_int(team_ctx.get("cs")) / t_pg
        # Vittorie nette della squadra spostano il voto medio fino a ±0.20
        team_effect = max(-0.20, min(0.20, 0.26 * (win_rate - loss_rate)))
        if role in ("P", "D"):
            # Solidità difensiva rispetto alla media Serie A (~1.28 gol subiti/gara)
            def_team_effect = max(-0.14, min(0.14, 0.14 * (1.28 - ga_pg)))

    # 2. Impatto bonus & prestazione di ruolo sul voto puro
    gol_pg = gol / pg
    ast_pg = ast / pg
    amm_pg = amm / pg
    esp_pg = esp / pg
    sot_pg = (sot / pg) if sot is not None else None

    bonus_vote_effect = 0.0
    role_perf_effect = 0.0

    if role == "P":
        gs_pg = gs / pg
        saves_pg = (saves / pg) if saves is not None else None
        cs_rate = (
            (cs / pg)
            if cs is not None
            else (team_cs_rate if team_cs_rate is not None else max(0.0, 0.52 - 0.28 * gs_pg))
        )
        # Porta inviolata (+0.42 * cs_rate), parate oltre la soglia di 2/gara (+0.11 per parata, max +0.28),
        # penalità pagella per gol subiti sopra 1.0/gara (-0.18 per gol extra)
        cs_vote = 0.42 * cs_rate
        saves_vote = max(-0.08, min(0.28, 0.11 * ((saves_pg if saves_pg is not None else 2.2) - 2.0)))
        gs_vote = -0.18 * max(0.0, gs_pg - 1.0)
        bonus_vote_effect = cs_vote + saves_vote + gs_vote
        role_perf_effect = def_team_effect * 0.5
    elif role == "A":
        # Gol e assist alzano anche il voto base (es. 1 gol in vittoria porta verso il 7.0 + 3)
        bonus_vote_effect = 0.54 * gol_pg + 0.28 * ast_pg
        # Attaccante a secco (< 0.25 G+0.5A per gara) tende sotto la sufficienza
        dry_penalty = -0.18 * max(0.0, 0.25 - (gol_pg + 0.5 * ast_pg))
        sot_bonus = (0.07 * min(2.0, sot_pg)) if sot_pg is not None else 0.0
        role_perf_effect = dry_penalty + sot_bonus
    elif role == "C":
        bonus_vote_effect = 0.58 * gol_pg + 0.34 * ast_pg
        sot_bonus = (0.09 * min(1.5, sot_pg)) if sot_pg is not None else 0.0
        role_perf_effect = sot_bonus
    else:  # D
        bonus_vote_effect = 0.65 * gol_pg + 0.38 * ast_pg
        sot_bonus = (0.08 * min(1.0, sot_pg)) if sot_pg is not None else 0.0
        role_perf_effect = sot_bonus + def_team_effect

    # 3. Disciplinare sul voto puro (giallo ~ -0.18 in pagella, rosso ~ -0.85)
    disc_effect = -(0.18 * amm_pg + 0.85 * esp_pg)

    # 4. Continuità di minutaggio
    min_effect = 0.04 if avg_min >= 75 else (0.02 if avg_min >= 60 else (-0.04 if avg_min < 30 else 0.0))

    raw_delta = (team_effect + bonus_vote_effect + role_perf_effect + disc_effect + min_effect) * reliability
    mv_est = round(max(4.80, min(7.40, 6.0 + raw_delta)), 2)

    bm_total = round(
        gol * 3.0
        + ast * 1.0
        - amm * 0.5
        - esp * 1.0
        - (gs * 1.0 if role == "P" else 0.0),
        2,
    )
    bm_pg = round(bm_total / pg, 2)
    fmv_est = round(mv_est + bm_pg, 2)

    ga_90 = round(((gol + ast) / minutes) * 90.0, 2) if (minutes is not None and minutes >= 45) else None
    shot_acc_pct = (
        round((sot / shots) * 100.0, 1)
        if shots is not None and sot is not None and shots > 0
        else None
    )
    conv_pct = round((gol / sot) * 100.0, 1) if sot is not None and sot > 0 else None

    stats["mv_est"] = mv_est
    stats["bm_total"] = bm_total
    stats["bm_pg"] = bm_pg
    stats["fmv_est"] = fmv_est
    stats["mv_breakdown"] = {
        "base": 6.0,
        "team": round(team_effect * reliability, 2),
        "bonus_impact": round(bonus_vote_effect * reliability, 2),
        "role_perf": round((role_perf_effect + min_effect) * reliability, 2),
        "discipline": round(disc_effect * reliability, 2),
    }
    stats["ga_90"] = ga_90
    stats["shot_acc_pct"] = shot_acc_pct
    stats["conv_pct"] = conv_pct

    if role == "P":
        stats["save_pct"] = (
            round((saves / (saves + gs)) * 100.0, 1)
            if saves is not None and (saves + gs) > 0
            else None
        )
        stats["gs_90"] = round((gs / minutes) * 90.0, 2) if (minutes is not None and minutes >= 45) else None
    return stats


# ==============================================================================
# PLAYER MATCHING ENGINE
# ==============================================================================

class PlayerMatcher:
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
# HTTP CLIENT THREAD-SAFE CON POOLING E RETRY
# ==============================================================================

_thread_local = threading.local()


def _get_session() -> Any:
    if requests is None:
        raise RuntimeError("Libreria 'requests' non installata. Esegui: pip install requests")
    sess = getattr(_thread_local, "session", None)
    if sess is None:
        sess = requests.Session()
        sess.headers.update({"User-Agent": USER_AGENT})
        _thread_local.session = sess
    return sess


def http_get_json(
    url: str,
    headers: dict[str, str] | None = None,
    timeout: int = 18,
    retries: int = 2,
    allow_404: bool = False,
) -> dict[str, Any] | None:
    sess = _get_session()
    target_url = ensure_https(url)
    for attempt in range(retries + 1):
        try:
            resp = sess.get(target_url, headers=headers, timeout=timeout)
        except Exception:
            if attempt < retries:
                time.sleep(0.8 * (attempt + 1))
                continue
            raise
        if resp.status_code == 404 and allow_404:
            return None
        if resp.status_code in (429, 500, 502, 503, 504) and attempt < retries:
            time.sleep(1.5 * (attempt + 1))
            continue
        resp.raise_for_status()
        return resp.json()
    return None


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
                        "cs": 0,
                        "form": str(entry.get("form") or ""),
                        "difficulty_rating": 3,
                    }
                )
            break

    standings.sort(key=lambda x: x["pos"])
    diff_map = compute_team_difficulty(standings)
    standings_by_team = {r["team"]: r for r in standings}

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
            if home_score is not None and away_score is not None:
                if away_score == 0 and home in standings_by_team:
                    standings_by_team[home]["cs"] += 1
                if home_score == 0 and away in standings_by_team:
                    standings_by_team[away]["cs"] += 1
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
    matches_json = http_get_json(f"{FOOTBALL_DATA_BASE}/competitions/SA/matches", headers=headers) or {}
    standings_json = http_get_json(f"{FOOTBALL_DATA_BASE}/competitions/SA/standings", headers=headers) or {}
    scorers_list: list[dict[str, Any]] = []
    try:
        scorers_json = http_get_json(f"{FOOTBALL_DATA_BASE}/competitions/SA/scorers?limit=100", headers=headers) or {}
        scorers_list = scorers_json.get("scorers", [])
    except Exception as exc:
        print(f"[WARN] football-data scorers non disponibili: {exc}", file=sys.stderr)

    calendar_data, standings = parse_football_data(matches_json, standings_json, known_teams)
    return calendar_data, standings, scorers_list


# ==============================================================================
# MODULO 2: PARSER STATISTICHE ESPN (SITE API + CORE API v2 COMPLETA)
# ==============================================================================

def extract_espn_stat_map(payload: dict[str, Any]) -> dict[str, float]:
    """
    Estrae una mappa case-insensitive nome_stat -> valore sia dal formato Roster Site API
    sia dal formato Core API v2 (`splits.categories[].stats[]`).
    """
    out: dict[str, float] = {}
    categories: list[dict[str, Any]] = []

    if isinstance(payload.get("splits"), dict):
        categories = payload["splits"].get("categories", []) or []
    elif isinstance(payload.get("statistics"), dict):
        categories = payload["statistics"].get("splits", {}).get("categories", []) or []
    elif isinstance(payload.get("statistics"), list):
        categories = payload["statistics"]
    elif isinstance(payload.get("categories"), list):
        categories = payload["categories"]

    for cat in categories:
        if not isinstance(cat, dict):
            continue
        for st in cat.get("stats", []) or []:
            if not isinstance(st, dict):
                continue
            val = st.get("value")
            if val is None:
                continue
            try:
                fval = float(val)
            except (TypeError, ValueError):
                continue
            for key_field in ("name", "shortDisplayName", "abbreviation"):
                raw_k = str(st.get(key_field) or "").strip().lower()
                if raw_k and raw_k not in out:
                    out[raw_k] = fval
    return out


def stat_pick(stat_map: dict[str, float], *keys: str) -> float | None:
    for k in keys:
        kl = k.lower()
        if kl in stat_map:
            return stat_map[kl]
    return None


def stat_map_to_record(stat_map: dict[str, float], role: str) -> dict[str, Any]:
    """Converte la mappa stat ESPN (Core o Site) nel record pulito FantaQuant."""
    pg_raw = stat_pick(stat_map, "appearances", "gamesplayed", "gp")
    pg = to_int(pg_raw, default=0)

    sub_raw = stat_pick(stat_map, "subins", "substitutionsin", "sub")
    # Nota: 'gs' può significare gamesStarted o goalsConceded; usiamo solo chiavi non ambigue
    starts_raw = stat_pick(stat_map, "starts", "gamesstarted")

    tit = to_int(starts_raw) if starts_raw is not None else None
    sub = to_int(sub_raw) if sub_raw is not None else None
    if pg > 0:
        if tit is None and sub is not None:
            tit = max(0, pg - sub)
        elif sub is None and tit is not None:
            sub = max(0, pg - tit)

    min_raw = stat_pick(stat_map, "minutes", "timeplayed", "minutesplayed", "minsplayed")
    minutes = to_int(min_raw) if min_raw is not None else None
    if (minutes is None or minutes == 0) and pg > 0:
        avg_m = stat_pick(stat_map, "averageminutes", "minutespergame")
        if avg_m is not None and avg_m > 0:
            minutes = int(round(avg_m * pg))
        elif minutes == 0:
            # Non salvare 0 fittizio se ESPN ha omesso i minuti mentre il giocatore ha presenze
            minutes = None

    gol = to_int(stat_pick(stat_map, "totalgoals", "goals"))
    ast = to_int(stat_pick(stat_map, "goalassists", "assists"))
    amm = to_int(stat_pick(stat_map, "yellowcards"))
    esp = to_int(stat_pick(stat_map, "redcards"))

    shots_raw = stat_pick(stat_map, "totalshots", "shots")
    sot_raw = stat_pick(stat_map, "shotsontarget", "shotsongoal")
    shots = to_int(shots_raw) if shots_raw is not None else None
    sot = to_int(sot_raw) if sot_raw is not None else None

    gs_raw = stat_pick(stat_map, "goalsconceded", "goalsagainst")
    saves_raw = stat_pick(stat_map, "saves")
    cs_raw = stat_pick(stat_map, "cleansheets", "shutouts")

    return {
        "pg": pg,
        "tit": tit,
        "sub": sub,
        "min": minutes,
        "gol": gol,
        "ast": ast,
        "amm": amm,
        "esp": esp,
        "shots": shots,
        "shots_on_target": sot,
        "gs": to_int(gs_raw) if role == "P" else 0,
        "saves": to_int(saves_raw) if (role == "P" and saves_raw is not None) else None,
        "cs": to_int(cs_raw) if (role == "P" and cs_raw is not None) else None,
    }


def fetch_espn_roster_index(known_teams: set[str], pause_sec: float = 0.12) -> list[dict[str, Any]]:
    """Scarica l'elenco atleti + ID ESPN + stats base delle 20 squadre di Serie A."""
    teams_json = http_get_json(f"{ESPN_SITE_BASE}/teams") or {}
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
            roster_json = http_get_json(f"{ESPN_SITE_BASE}/teams/{espn_team_id}/roster?enable=stats") or {}
        except Exception as exc:
            print(f"[WARN] ESPN roster fallito per {team_name}: {exc}", file=sys.stderr)
            continue

        for ath in roster_json.get("athletes", []) or []:
            if not isinstance(ath, dict):
                continue
            full_name = ath.get("fullName") or ath.get("displayName") or ""
            if not full_name:
                continue
            espn_athlete_id = str(ath.get("id") or "").strip() or None
            stat_map = extract_espn_stat_map(ath)
            extracted.append(
                {
                    "espn_id": espn_athlete_id,
                    "name": full_name,
                    "team": team_name,
                    "stat_map": stat_map,
                }
            )
        time.sleep(pause_sec)
    return extracted


# ==============================================================================
# MODULO 3: ESPN CORE API v2 — MINUTI REALI CORRENTI + STORICO MULTI-STAGIONE
# ==============================================================================

_team_name_cache: dict[str, str] = {}
_team_cache_lock = threading.Lock()


def resolve_core_team_name(team_ref: str | None) -> str:
    if not team_ref:
        return ""
    url = ensure_https(team_ref)
    with _team_cache_lock:
        if url in _team_name_cache:
            return _team_name_cache[url]
    try:
        data = http_get_json(url, timeout=12, allow_404=True) or {}
        raw_name = data.get("displayName") or data.get("shortDisplayName") or data.get("name") or ""
        clean = normalize_team(raw_name) if raw_name else ""
    except Exception:
        clean = ""
    with _team_cache_lock:
        _team_name_cache[url] = clean
    return clean


def fetch_core_season_stats(league_slug: str, year: int, espn_id: str, role: str) -> tuple[dict[str, Any] | None, str]:
    """
    Recupera le statistiche complete (inclusi MINUTI reali, titolarità, clean sheets)
    dalla ESPN Core API v2 per una singola coppia (lega, stagione, atleta).
    """
    athlete_url = f"{ESPN_CORE_BASE}/leagues/{league_slug}/seasons/{year}/athletes/{espn_id}"
    ath_json = http_get_json(athlete_url, timeout=12, allow_404=True)
    if not ath_json:
        return None, ""

    stats_ref = (ath_json.get("statistics") or {}).get("$ref")
    if not stats_ref:
        stats_ref = f"{ESPN_CORE_BASE}/leagues/{league_slug}/seasons/{year}/types/1/athletes/{espn_id}/statistics"

    stats_json = http_get_json(stats_ref, timeout=12, allow_404=True)
    if not stats_json:
        return None, ""

    stat_map = extract_espn_stat_map(stats_json)
    if not stat_map:
        return None, ""

    rec = stat_map_to_record(stat_map, role)
    if rec["pg"] <= 0:
        return None, ""

    team_ref = (ath_json.get("team") or {}).get("$ref")
    team_name = resolve_core_team_name(team_ref)
    return rec, team_name


def parse_statisticslog_entries(
    log_json: dict[str, Any],
    current_year: int,
    max_past_years: int = 4,
) -> list[dict[str, Any]]:
    """
    Estrae da `statisticslog` i riferimenti alle sole competizioni di campionato nazionale
    per gli ultimi `max_past_years` anni (escludendo coppe/nazionali).
    """
    min_year = current_year - max_past_years
    jobs: list[dict[str, Any]] = []
    seen_refs: set[str] = set()

    for entry in log_json.get("entries", []) or []:
        if not isinstance(entry, dict):
            continue
        season_ref = (entry.get("season") or {}).get("$ref", "")
        entry_year = extract_season_year_from_url(season_ref)

        for st_item in entry.get("statistics", []) or []:
            if not isinstance(st_item, dict):
                continue
            st_type = str(st_item.get("type") or "").lower()
            if st_type == "total":
                # Preferiamo i record per singola squadra/lega se presenti; teniamo total solo se ha slug lega valido
                pass
            st_ref = (st_item.get("statistics") or {}).get("$ref", "")
            if not st_ref:
                continue
            st_ref_https = ensure_https(st_ref)
            if st_ref_https in seen_refs:
                continue

            slug = extract_league_slug_from_url(st_ref_https)
            year = extract_season_year_from_url(st_ref_https) or entry_year
            if not slug or slug not in DOMESTIC_LEAGUE_SLUGS:
                continue
            if year is None or year < min_year or year > current_year:
                continue

            seen_refs.add(st_ref_https)
            jobs.append(
                {
                    "year": year,
                    "season": format_season_from_year(year),
                    "slug": slug,
                    "league": DOMESTIC_LEAGUE_SLUGS[slug],
                    "stats_ref": st_ref_https,
                    "team_ref": (st_item.get("team") or {}).get("$ref"),
                    "is_total": st_type == "total",
                }
            )
    return jobs


def fetch_player_core_bundle(
    espn_id: str,
    role: str,
    current_year: int,
    need_history: bool,
    team_ctx_current: dict[str, Any] | None,
) -> dict[str, Any]:
    """
    Eseguita in parallelo per ciascun calciatore:
      1. Scarica sempre le stats complete della stagione corrente (minuti reali, starts, cs, parate, ecc.).
      2. Se `need_history=True`, scarica lo storico delle ultime 4 stagioni via `statisticslog`
         (con fallback automatico multi-lega se `statisticslog` non copre le stagioni passate).
    """
    result: dict[str, Any] = {
        "current_rec": None,
        "past_seasons": [],
        "history_ok": False,
    }

    # 1. Stagione corrente (ita.1) con minuti reali
    try:
        cur_rec, _ = fetch_core_season_stats("ita.1", current_year, espn_id, role)
        if cur_rec is not None:
            result["current_rec"] = cur_rec
    except Exception:
        pass

    if not need_history:
        return result

    # 2. Storico multi-stagione via Core API `statisticslog`
    aggregated: dict[tuple[str, str], dict[str, Any]] = {}
    log_url = f"{ESPN_CORE_BASE}/leagues/ita.1/athletes/{espn_id}/statisticslog"
    try:
        log_json = http_get_json(log_url, timeout=14, allow_404=True)
    except Exception:
        log_json = None

    if log_json:
        jobs = parse_statisticslog_entries(log_json, current_year=current_year, max_past_years=4)
        # Se esistono sia righe 'team' che 'total' per stessa (season, league), preferisci le righe 'team' per evitare doppi conteggi
        has_team_row = {(j["season"], j["league"]) for j in jobs if not j["is_total"]}
        for j in jobs:
            if j["year"] == current_year and j["slug"] == "ita.1":
                # Se la chiamata diretta corrente era fallita, usiamo questo ref!
                if result["current_rec"] is None:
                    try:
                        st_json = http_get_json(j["stats_ref"], timeout=12, allow_404=True)
                        if st_json:
                            rec = stat_map_to_record(extract_espn_stat_map(st_json), role)
                            if rec["pg"] > 0:
                                result["current_rec"] = rec
                    except Exception:
                        pass
                continue

            if j["is_total"] and (j["season"], j["league"]) in has_team_row:
                continue

            try:
                st_json = http_get_json(j["stats_ref"], timeout=12, allow_404=True)
                if not st_json:
                    continue
                rec = stat_map_to_record(extract_espn_stat_map(st_json), role)
                if rec["pg"] <= 0:
                    continue
                tname = resolve_core_team_name(j["team_ref"])
                key = (j["season"], j["league"])
                if key not in aggregated:
                    aggregated[key] = {
                        "season": j["season"],
                        "league": j["league"],
                        "team": tname,
                        "pg": 0,
                        "tit": None,
                        "sub": None,
                        "min": None,
                        "gol": 0,
                        "ast": 0,
                        "gs": 0,
                        "cs": None,
                        "saves": None,
                        "amm": 0,
                        "esp": 0,
                        "shots": None,
                        "shots_on_target": None,
                    }
                acc = aggregated[key]
                acc["pg"] += rec["pg"]
                if tname and tname not in acc["team"]:
                    acc["team"] = f"{acc['team']} / {tname}".strip(" /")
                acc["gol"] += rec["gol"]
                acc["ast"] += rec["ast"]
                acc["amm"] += rec["amm"]
                acc["esp"] += rec["esp"]
                acc["gs"] += rec["gs"]
                for opt_k in ("tit", "sub", "min", "cs", "saves", "shots", "shots_on_target"):
                    if rec[opt_k] is not None:
                        acc[opt_k] = (acc[opt_k] or 0) + rec[opt_k]
            except Exception:
                continue

    # 3. Fallback automatico se statisticslog non ha trovato stagioni passate (es. nuovi arrivati o log incompleto)
    if not aggregated:
        for past_y in (current_year - 1, current_year - 2, current_year - 3):
            found_year = False
            for slug in FALLBACK_HISTORY_SLUGS:
                try:
                    rec, tname = fetch_core_season_stats(slug, past_y, espn_id, role)
                except Exception:
                    rec, tname = None, ""
                if rec and rec["pg"] > 0:
                    s_lbl = format_season_from_year(past_y)
                    l_lbl = DOMESTIC_LEAGUE_SLUGS[slug]
                    aggregated[(s_lbl, l_lbl)] = {
                        "season": s_lbl,
                        "league": l_lbl,
                        "team": tname,
                        **rec,
                    }
                    found_year = True
                    break
            if not found_year:
                continue

    past_list = [enrich_fantasy_metrics(v, role, team_ctx=None) for v in aggregated.values()]
    past_list.sort(key=lambda s: (s["season"], s["pg"]), reverse=True)
    result["past_seasons"] = past_list[:4]
    result["history_ok"] = True
    return result


# ==============================================================================
# PIPELINE COMPLETA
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
        "mv_est": None,
        "bm_total": None,
        "bm_pg": None,
        "fmv_est": None,
        "mv_breakdown": None,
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
    seasons.sort(key=lambda s: (str(s.get("season", "")), to_int(s.get("pg"))), reverse=True)


def needs_history_refresh(pdata: dict[str, Any], current_season: str, force: bool) -> bool:
    if force:
        return True
    updated_at = pdata.get("history_updated_at")
    if not updated_at:
        return True
    # Se nella v2.0 lo storico era rimasto vuoto (solo stagione corrente) o aveva min==0, forza il refresh!
    past_rows = [s for s in (pdata.get("seasons") or []) if s.get("season") != current_season]
    if not past_rows:
        # Ricontrolla se è stato salvato con schema precedente (< v3.0)
        if pdata.get("history_schema") != "3.0":
            return True
    try:
        dt = datetime.fromisoformat(updated_at.replace("Z", "+00:00"))
        return (datetime.now(timezone.utc) - dt) > timedelta(days=30)
    except ValueError:
        return True


def run_pipeline(
    listone_path: Path,
    output_path: Path,
    api_key: str,
    max_history_fetch: int = 180,
    refresh_history: bool = False,
    workers: int = 8,
    skip_espn: bool = False,
    skip_football_data: bool = False,
) -> dict[str, Any]:
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    listone = json.loads(listone_path.read_text(encoding="utf-8"))
    season = listone.get("meta", {}).get("season", "2026/27")
    current_year = season_start_year(season)
    players_list: list[dict[str, Any]] = listone.get("players", [])
    known_teams = set(listone.get("meta", {}).get("teams", []))
    matcher = PlayerMatcher(players_list)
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

    team_ctx_map: dict[str, dict[str, Any]] = {r["team"]: r for r in standings}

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
            "history_schema": old.get("history_schema"),
            "current": old.get("current") or make_empty_current(season),
            "seasons": list(old.get("seasons") or []),
        }

    # 2. Roster Index + Stats base ESPN (Site API)
    matched_live = 0
    if not skip_espn:
        try:
            roster_rows = fetch_espn_roster_index(known_teams)
            for row in roster_rows:
                m = matcher.match(row["name"], row["team"])
                if not m:
                    continue
                pid_str = str(m["id"])
                if row.get("espn_id"):
                    players_out[pid_str]["espn_id"] = row["espn_id"]
                if row["stat_map"]:
                    base_rec = stat_map_to_record(row["stat_map"], m["role"])
                    cur = players_out[pid_str]["current"]
                    cur["season"] = season
                    cur["league"] = "Serie A"
                    for k, v in base_rec.items():
                        # Non sovrascrivere minuti reali già presenti con None
                        if k == "min" and v is None and cur.get("min"):
                            continue
                        if k in ("tit", "sub", "cs") and v is None and cur.get(k) is not None:
                            continue
                        cur[k] = v
                    matched_live += 1
            print(f"[OK] ESPN roster Serie A: abbinati {matched_live} giocatori.")
        except Exception as exc:
            print(f"[WARN] Errore ESPN roster: {exc}", file=sys.stderr)

    # 3. ESPN Core API v2 in parallelo -> MINUTI REALI correnti + STORICO multi-stagione
    core_minutes_ok = 0
    history_fetched = 0
    if not skip_espn:
        # Tutti i giocatori con espn_id che hanno presenze o FVM >= 5 vanno arricchiti via Core API
        all_with_espn = [
            pdata
            for pdata in players_out.values()
            if pdata.get("espn_id")
            and ((pdata["current"].get("pg") or 0) > 0 or fvm_by_id.get(str(pdata["id"]), 0) >= 5)
        ]
        all_with_espn.sort(key=lambda d: fvm_by_id.get(str(d["id"]), 0), reverse=True)

        # Scegli fino a max_history_fetch giocatori per il download dello storico multi-stagione
        history_ids: set[int] = set()
        for pdata in all_with_espn:
            if len(history_ids) >= max_history_fetch:
                break
            if needs_history_refresh(pdata, season, refresh_history):
                history_ids.add(pdata["id"])

        print(
            f"[INFO] ESPN Core API v2: aggiorno minuti/stats live per {len(all_with_espn)} giocatori "
            f"(storico multi-stagione per {len(history_ids)})..."
        )

        with ThreadPoolExecutor(max_workers=max(1, workers)) as executor:
            future_map = {
                executor.submit(
                    fetch_player_core_bundle,
                    pdata["espn_id"],
                    pdata["role"],
                    current_year,
                    pdata["id"] in history_ids,
                    team_ctx_map.get(pdata["team"]),
                ): pdata
                for pdata in all_with_espn
            }
            for fut in as_completed(future_map):
                pdata = future_map[fut]
                try:
                    res = fut.result()
                except Exception:
                    continue

                cur_rec = res.get("current_rec")
                if cur_rec:
                    cur = pdata["current"]
                    cur["season"] = season
                    cur["league"] = "Serie A"
                    for k, v in cur_rec.items():
                        if v is not None or k in ("pg", "gol", "ast", "amm", "esp", "gs"):
                            cur[k] = v
                    if cur.get("min") and cur["min"] > 0:
                        core_minutes_ok += 1

                if res.get("history_ok"):
                    for past_entry in res.get("past_seasons", []):
                        upsert_season_entry(pdata["seasons"], past_entry)
                    pdata["history_updated_at"] = now_iso
                    pdata["history_schema"] = "3.0"
                    history_fetched += 1

        sources_meta["player_stats_live"] = "ESPN Core API v2 (ita.1 — minuti e stats complete)"
        if history_fetched > 0:
            sources_meta["player_history"] = "ESPN Core API v2 statisticslog (multi-campionato, cache 30gg)"
        print(
            f"[OK] ESPN Core API v2 completata: {core_minutes_ok} giocatori con minuti reali, "
            f"{history_fetched} storici aggiornati."
        )

    # 3b. Fallback marcatori da football-data.org (se mancassero presenze per qualche giocatore)
    if scorers_list:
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

    # 4. Ricalcolo finale MV* e FMV* dinamici su stagione corrente e storico per tutti i giocatori
    for pdata in players_out.values():
        role = pdata["role"]
        tctx = team_ctx_map.get(pdata["team"])
        cur = pdata["current"]
        enrich_fantasy_metrics(cur, role, team_ctx=tctx)

        if to_int(cur.get("pg")) > 0:
            upsert_season_entry(
                pdata["seasons"],
                {
                    "season": season,
                    "league": "Serie A",
                    "team": pdata["team"],
                    "pg": cur["pg"],
                    "tit": cur.get("tit"),
                    "sub": cur.get("sub"),
                    "min": cur.get("min"),
                    "gol": cur["gol"],
                    "ast": cur["ast"],
                    "gs": cur["gs"] if role == "P" else 0,
                    "cs": cur.get("cs") if role == "P" else None,
                    "saves": cur.get("saves") if role == "P" else None,
                    "amm": cur["amm"],
                    "esp": cur["esp"],
                    "shots": cur.get("shots"),
                    "shots_on_target": cur.get("shots_on_target"),
                    "mv_est": cur.get("mv_est"),
                    "bm_total": cur.get("bm_total"),
                    "bm_pg": cur.get("bm_pg"),
                    "fmv_est": cur.get("fmv_est"),
                    "mv_breakdown": cur.get("mv_breakdown"),
                },
            )

        # Aggiorna anche MV*/FMV* sulle stagioni passate (senza team_ctx storico)
        for s_row in pdata["seasons"]:
            if s_row.get("season") != season:
                enrich_fantasy_metrics(s_row, role, team_ctx=None)
        pdata["seasons"] = pdata["seasons"][:5]

    compact_players = {
        pid: pdata
        for pid, pdata in players_out.items()
        if (pdata["current"].get("pg") or 0) > 0
        or len(pdata["seasons"]) > 0
        or pdata.get("espn_id") is not None
    }

    players_with_live = sum(1 for p in compact_players.values() if (p["current"].get("pg") or 0) > 0)
    players_with_min = sum(1 for p in compact_players.values() if (p["current"].get("min") or 0) > 0)
    players_with_history = sum(
        1
        for p in compact_players.values()
        if any(s.get("season") != season for s in (p.get("seasons") or []))
    )

    payload = {
        "meta": {
            "schema_version": "3.0",
            "mode": "auto_zero_excel_core_v2",
            "season": season,
            "generated_at": now_iso,
            "current_matchday": calendar_data.get("current_matchday"),
            "sources": sources_meta,
            "players_with_stats": players_with_live,
            "players_with_minutes": players_with_min,
            "players_with_history": players_with_history,
            "matched_live": matched_live,
            "history_fetched_this_run": history_fetched,
            "mv_model": "Base 6.00 + contesto squadra (W-L & difesa) + impatto bonus sul voto + prestazione ruolo (tiri/parate/CS) - disciplinare, pesato sul minutaggio",
            "fmv_formula": "MV* + (Gol*3 + Assist*1 - Amm*0.5 - Esp*1 - GS_portiere*1) / PG (+ CS/PG se Imbattibilità ON)",
        },
        "calendar": calendar_data,
        "standings": standings,
        "players": compact_players,
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(
        f"OK! Salvato {output_path} ({output_path.stat().st_size / 1024:.1f} KB) | "
        f"Live: {players_with_live} | Con minuti: {players_with_min} | Con storico passato: {players_with_history}"
    )
    return payload


def main() -> None:
    parser = argparse.ArgumentParser(
        description="FantaQuant v3.0: aggiorna calendario, classifica, minuti reali, storico multi-stagione e MV*/FMV* dinamici."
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
        default=180,
        help="Numero massimo di giocatori di cui scaricare lo storico in un run (default: 180)",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=8,
        help="Thread paralleli per ESPN Core API v2 (default: 8)",
    )
    parser.add_argument(
        "--refresh-history",
        action="store_true",
        help="Forza il ri-download dello storico ignorando la cache 30 giorni",
    )
    parser.add_argument("--skip-espn", action="store_true", help="Salta ESPN")
    parser.add_argument("--skip-football-data", action="store_true", help="Salta football-data.org")
    args = parser.parse_args()

    if not args.listone.exists():
        raise SystemExit(f"Errore: listone non trovato -> {args.listone}")

    run_pipeline(
        listone_path=args.listone,
        output_path=args.output,
        api_key=args.api_key.strip(),
        max_history_fetch=args.max_history_fetch,
        refresh_history=args.refresh_history,
        workers=args.workers,
        skip_espn=args.skip_espn,
        skip_football_data=args.skip_football_data,
    )


if __name__ == "__main__":
    main()
