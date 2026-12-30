"""Chiusura automatica dell'inserimento indisponibilità.

Il mese M si chiude il giorno ``close_day`` del mese precedente alle 00:00
(ora italiana): con il default 21, dicembre si chiude il 21 novembre alle 00:00
e l'ultimo giorno utile è il 20 novembre. I mesi successivi restano aperti.
``close_day`` 0 = chiusura automatica disattivata; 29-31 nei mesi più corti =
ultimo giorno del mese.

``open_until`` = riapertura manuale dell'admin: fino a quell'istante sono aperti
anche i mesi che si erano già chiusi (o che si chiuderebbero prima); poi torna a
valere da sola la regola automatica.
"""
from __future__ import annotations

from calendar import monthrange
from datetime import date, datetime, timedelta
from zoneinfo import ZoneInfo

LOCAL_TZ = ZoneInfo("Europe/Rome")
DEFAULT_CLOSE_DAY = 21


def normalize_close_day(value) -> int:
    """0 = disattivata, altrimenti 1..31."""
    try:
        day = int(value)
    except (TypeError, ValueError):
        return DEFAULT_CLOSE_DAY
    if day <= 0:
        return 0
    return min(day, 31)


def _closing_in(year: int, month: int, day: int) -> datetime:
    """La chiusura che cade nel mese ``year/month``."""
    return datetime(year, month, min(day, monthrange(year, month)[1]), tzinfo=LOCAL_TZ)


def month_deadline(year: int, month: int, close_day, open_until: datetime | None = None) -> datetime | None:
    """Istante (ora italiana) in cui si chiude il mese ``year/month``."""
    day = normalize_close_day(close_day)
    if not day:
        return None
    prev = date(year, month, 1) - timedelta(days=1)
    deadline = _closing_in(prev.year, prev.month, day)
    return max(deadline, open_until) if open_until else deadline


def manual_open_until(now: datetime, close_day, current: datetime | None = None) -> datetime | None:
    """Fine di una riapertura manuale: la chiusura del mese prossimo.

    ``current`` = riapertura già in corso: resta nel suo mese, così salvare altre
    impostazioni non la allunga. None = nessuna chiusura automatica da scavalcare.
    """
    day = normalize_close_day(close_day)
    if not day:
        return None
    local = _local(now)
    if current and current > local:
        kept = _closing_in(current.year, current.month, day)
        if kept > local:
            return kept
    nxt = local.replace(day=1) + timedelta(days=32)
    return _closing_in(nxt.year, nxt.month, day)


def parse_open_until(value) -> datetime | None:
    if isinstance(value, str):
        try:
            value = datetime.fromisoformat(value.strip())
        except ValueError:
            return None
    return _local(value) if isinstance(value, datetime) else None


def _local(now: datetime) -> datetime:
    return now.astimezone(LOCAL_TZ) if now.tzinfo else now.replace(tzinfo=LOCAL_TZ)


def month_is_open(year: int, month: int, now: datetime, close_day, open_until: datetime | None = None) -> bool:
    deadline = month_deadline(year, month, close_day, open_until)
    return deadline is None or _local(now) < deadline


def first_open_month(now: datetime, close_day, open_until: datetime | None = None) -> tuple[int, int]:
    """Primo mese, dal successivo in poi, ancora modificabile."""
    local = _local(now)
    y, m = local.year, local.month
    for _ in range(3):
        y, m = (y + 1, 1) if m == 12 else (y, m + 1)
        if month_is_open(y, m, local, close_day, open_until):
            break
    return y, m


def now_local() -> datetime:
    return datetime.now(LOCAL_TZ)
