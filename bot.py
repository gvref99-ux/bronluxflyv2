import json
import os
import re
import sqlite3
import tempfile
from datetime import datetime, timezone, timedelta
from pathlib import Path
from typing import Any

import aiohttp
import discord
from discord import app_commands
from discord.ext import commands, tasks
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

TOKEN = os.getenv("DISCORD_TOKEN")
GUILD_ID_RAW = os.getenv("GUILD_ID")
BOOKING_CHANNEL_ID_RAW = os.getenv("BOOKING_CHANNEL_ID")

# Optional FS Airlines integration.
# If these are not set, the bot still works for manual Discord bookings.
FSA_API_KEY = os.getenv("FSA_API_KEY")
FSA_VA_ID_RAW = os.getenv("FSA_VA_ID")
FSA_VA_ID = int(FSA_VA_ID_RAW) if FSA_VA_ID_RAW else None
FSA_BASE_URL = os.getenv("FSA_BASE_URL", "https://www.fsairlines.net/va_interface2.php")

if not TOKEN:
    raise RuntimeError("DISCORD_TOKEN не задан.")
if not GUILD_ID_RAW:
    raise RuntimeError("GUILD_ID не задан.")
if not BOOKING_CHANNEL_ID_RAW:
    raise RuntimeError("BOOKING_CHANNEL_ID не задан.")

GUILD_ID = int(GUILD_ID_RAW)
BOOKING_CHANNEL_ID = int(BOOKING_CHANNEL_ID_RAW)

DB_PATH = os.getenv("DB_PATH", "bookings.db")
ROUTES_PATH = os.getenv("ROUTES_PATH", "routes.json")

# User input may still be MM-DD HH:MM, but the DB now stores full dates.
LEGACY_DATETIME_FORMAT = "%m-%d %H:%M"
INPUT_DATETIME_FORMAT = "%Y-%m-%d %H:%M"
DB_DATETIME_FORMAT = "%Y-%m-%d %H:%M"
DB_DATETIME_FULL_FORMAT = "%Y-%m-%d %H:%M:%S"
TIMEZONE_LABEL = "UTC"

ALLOWED_CANCEL_ROLES = {"CEO", "COO", "COO executive"}
ALLOWED_ROUTE_ROLES = {"CEO", "COO", "COO executive"}

# Flight phase logic.
PREPARING_WINDOW_MINUTES = 15
NO_SHOW_GRACE_MINUTES = 60
FS_AUTO_DEPARTURE_OFFSET_MINUTES = 60
FS_AUTO_ARRIVAL_DAYS = 1
FS_POLL_INTERVAL_MINUTES = 2
FS_DISAPPEARED_CANCEL_GRACE_MINUTES = 10
FS_DISCORD_MATCH_LOOKAHEAD_HOURS = 48
FS_DISCORD_MATCH_LOOKBEHIND_HOURS = 8

PHASE_BOOKED = "booked"
PHASE_PREPARING = "preparing"
PHASE_IN_FLIGHT = "in_flight"
PHASE_ARRIVED = "arrived"
PHASE_CANCELLED = "cancelled"
PHASE_NO_SHOW = "no_show"
PHASE_FS_BOOKED = "fs_booked"
PHASE_FS_CANCELLED = "fs_cancelled"

PHASE_TEXT = {
    PHASE_BOOKED: "Забронирован",
    PHASE_PREPARING: "Запускается / ожидает вылета",
    PHASE_IN_FLIGHT: "В полёте",
    PHASE_ARRIVED: "Прибыл",
    PHASE_CANCELLED: "Отменён",
    PHASE_NO_SHOW: "Отменён: не вылетел",
    PHASE_FS_BOOKED: "Забронирован в FS Airlines",
    PHASE_FS_CANCELLED: "Отменён в FS Airlines",
}

STATUS_TEXT = {
    "active": "Активна",
    "returned": "Прибыл/завершён",
    "cancelled": "Отменена",
}


def utc_now() -> datetime:
    return datetime.now(timezone.utc).replace(second=0, microsecond=0)


def normalize_code(value: str) -> str:
    return value.strip().upper()


def parse_absolute_datetime(value: str) -> datetime:
    """Accepts YYYY-MM-DD HH:MM or legacy MM-DD HH:MM in UTC."""
    cleaned = value.strip()
    try:
        dt = datetime.strptime(cleaned, INPUT_DATETIME_FORMAT)
        return dt.replace(tzinfo=timezone.utc)
    except ValueError:
        current_year_utc = utc_now().year
        dt = datetime.strptime(f"{current_year_utc}-{cleaned}", INPUT_DATETIME_FORMAT)
        return dt.replace(tzinfo=timezone.utc)


def parse_db_datetime(value: str) -> datetime:
    """Reads new full DB timestamps and old MM-DD HH:MM timestamps."""
    cleaned = str(value).strip()
    for fmt in (DB_DATETIME_FULL_FORMAT, DB_DATETIME_FORMAT):
        try:
            return datetime.strptime(cleaned, fmt).replace(tzinfo=timezone.utc)
        except ValueError:
            pass

    current_year_utc = utc_now().year
    dt = datetime.strptime(f"{current_year_utc}-{cleaned}", INPUT_DATETIME_FORMAT)
    return dt.replace(tzinfo=timezone.utc)


def format_db_datetime(value: datetime) -> str:
    return value.astimezone(timezone.utc).strftime(DB_DATETIME_FORMAT)


def format_db_datetime_full(value: datetime) -> str:
    return value.astimezone(timezone.utc).strftime(DB_DATETIME_FULL_FORMAT)


def format_display_datetime(value: datetime | str) -> str:
    if isinstance(value, str):
        try:
            value = parse_db_datetime(value)
        except Exception:
            return value
    return value.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M")


def parse_departure_input(value: str) -> datetime:
    """
    Supports:
    - YYYY-MM-DD HH:MM
    - MM-DD HH:MM
    - +45, +45m, +1h, +1h30, +1h30m, +1ч30м
    - now / сейчас
    """
    cleaned = value.strip().lower().replace(" ", "")

    if cleaned in {"now", "сейчас"}:
        return utc_now()

    if cleaned.startswith("+"):
        raw = cleaned[1:]

        if raw.isdigit():
            return utc_now() + timedelta(minutes=int(raw))

        match = re.fullmatch(r"(?:(\d+)h)?(?:(\d+)m?)?", raw)
        if match and (match.group(1) or match.group(2)):
            hours = int(match.group(1) or 0)
            minutes = int(match.group(2) or 0)
            return utc_now() + timedelta(hours=hours, minutes=minutes)

        match_ru = re.fullmatch(r"(?:(\d+)ч)?(?:(\d+)м)?", raw)
        if match_ru and (match_ru.group(1) or match_ru.group(2)):
            hours = int(match_ru.group(1) or 0)
            minutes = int(match_ru.group(2) or 0)
            return utc_now() + timedelta(hours=hours, minutes=minutes)

    return parse_absolute_datetime(value)


def parse_duration_minutes(value: str) -> int:
    """Supports 90, +90, 1:30, 1h30, 1ч30м."""
    cleaned = value.strip().lower().replace(" ", "")
    if cleaned.startswith("+"):
        cleaned = cleaned[1:]

    if cleaned.isdigit():
        minutes = int(cleaned)
        if minutes <= 0:
            raise ValueError("Duration must be positive")
        return minutes

    match_colon = re.fullmatch(r"(\d{1,2}):(\d{1,2})", cleaned)
    if match_colon:
        hours = int(match_colon.group(1))
        minutes = int(match_colon.group(2))
        total = hours * 60 + minutes
        if total <= 0:
            raise ValueError("Duration must be positive")
        return total

    match = re.fullmatch(r"(?:(\d+)h)?(?:(\d+)m?)?", cleaned)
    if match and (match.group(1) or match.group(2)):
        hours = int(match.group(1) or 0)
        minutes = int(match.group(2) or 0)
        total = hours * 60 + minutes
        if total <= 0:
            raise ValueError("Duration must be positive")
        return total

    match_ru = re.fullmatch(r"(?:(\d+)ч)?(?:(\d+)м)?", cleaned)
    if match_ru and (match_ru.group(1) or match_ru.group(2)):
        hours = int(match_ru.group(1) or 0)
        minutes = int(match_ru.group(2) or 0)
        total = hours * 60 + minutes
        if total <= 0:
            raise ValueError("Duration must be positive")
        return total

    raise ValueError("Invalid duration format")


def parse_arrival_input(value: str, departure_dt: datetime) -> datetime:
    """
    Supports:
    - YYYY-MM-DD HH:MM
    - MM-DD HH:MM
    - HH:MM. If HH:MM is not after departure, it is treated as next day.
    - +90 / 90 / 1:30 / 1h30 as duration from departure.
    """
    cleaned_original = value.strip()
    cleaned = cleaned_original.lower().replace(" ", "")

    if re.fullmatch(r"\d{1,2}:\d{2}", cleaned_original):
        hour, minute = map(int, cleaned_original.split(":"))
        arrival = departure_dt.replace(hour=hour, minute=minute, second=0, microsecond=0)
        if arrival <= departure_dt:
            arrival += timedelta(days=1)
        return arrival

    # Convenience: if user enters duration by mistake, accept it.
    try:
        duration = parse_duration_minutes(cleaned_original)
        return departure_dt + timedelta(minutes=duration)
    except ValueError:
        pass

    arrival = parse_absolute_datetime(cleaned_original)
    if arrival <= departure_dt:
        raise ValueError("Arrival must be after departure")
    return arrival


def ensure_column(conn: sqlite3.Connection, table_name: str, column_name: str, column_sql: str) -> None:
    existing = conn.execute(f"PRAGMA table_info({table_name})").fetchall()
    existing_names = {row[1] for row in existing}
    if column_name not in existing_names:
        conn.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_sql}")


def init_routes_file() -> None:
    path = Path(ROUTES_PATH)
    if not path.exists():
        path.write_text("{}\n", encoding="utf-8")


def load_routes() -> dict[str, dict[str, Any]]:
    init_routes_file()
    with open(ROUTES_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    normalized: dict[str, dict[str, Any]] = {}
    for k, v in data.items():
        item = {
            "dep_icao": str(v["dep_icao"]).upper(),
            "arr_icao": str(v["arr_icao"]).upper(),
        }
        if v.get("fsa_route_id"):
            item["fsa_route_id"] = str(v["fsa_route_id"])
        normalized[str(k).upper()] = item
    return normalized


def save_routes(routes: dict[str, dict[str, Any]]) -> None:
    normalized: dict[str, dict[str, Any]] = {}
    for flight_number, route in routes.items():
        item = {
            "dep_icao": str(route["dep_icao"]).upper(),
            "arr_icao": str(route["arr_icao"]).upper(),
        }
        if route.get("fsa_route_id"):
            item["fsa_route_id"] = str(route["fsa_route_id"])
        normalized[str(flight_number).upper()] = item

    with open(ROUTES_PATH, "w", encoding="utf-8") as f:
        json.dump(normalized, f, ensure_ascii=False, indent=2)


def get_route_by_flight(flight_number: str):
    return load_routes().get(flight_number.upper())


def upsert_route(flight_number: str, dep_icao: str, arr_icao: str, fsa_route_id: str | None = None) -> None:
    routes = load_routes()
    item = {
        "dep_icao": dep_icao.upper(),
        "arr_icao": arr_icao.upper(),
    }
    if fsa_route_id:
        item["fsa_route_id"] = str(fsa_route_id)
    elif routes.get(flight_number.upper(), {}).get("fsa_route_id"):
        item["fsa_route_id"] = routes[flight_number.upper()]["fsa_route_id"]
    routes[flight_number.upper()] = item
    save_routes(routes)


def search_routes(flight_number: str, dep_icao: str, arr_icao: str):
    routes = load_routes()
    results = []

    flight_number = flight_number.strip().upper()
    dep_icao = dep_icao.strip().upper()
    arr_icao = arr_icao.strip().upper()

    for fn, route in sorted(routes.items()):
        if flight_number != "-" and fn != flight_number:
            continue
        if dep_icao != "-" and route["dep_icao"].upper() != dep_icao:
            continue
        if arr_icao != "-" and route["arr_icao"].upper() != arr_icao:
            continue
        results.append((fn, route["dep_icao"].upper(), route["arr_icao"].upper()))
    return results


def build_routes_txt() -> str:
    routes = load_routes()
    output_path = os.path.join(tempfile.gettempdir(), "all_routes.txt")

    lines = ["ВСЕ МАРШРУТЫ", ""]
    for flight_number, route in sorted(routes.items()):
        extra = f" | FSA route_id: {route['fsa_route_id']}" if route.get("fsa_route_id") else ""
        lines.append(f"{flight_number} | {route['dep_icao'].upper()} -> {route['arr_icao'].upper()}{extra}")

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return output_path


def build_search_routes_txt(results, flight_number: str, dep_icao: str, arr_icao: str) -> str:
    output_path = os.path.join(tempfile.gettempdir(), "search_routes.txt")
    lines = [
        "РЕЗУЛЬТАТ ПОИСКА МАРШРУТОВ",
        f"Номер рейса: {flight_number}",
        f"Вылет: {dep_icao}",
        f"Прилёт: {arr_icao}",
        "",
    ]
    for fn, dep, arr in results:
        lines.append(f"{fn} | {dep} -> {arr}")

    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    return output_path


def init_db() -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS bookings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                username TEXT NOT NULL,
                pilot_id TEXT NOT NULL DEFAULT '',
                flight_number TEXT NOT NULL,
                board_number TEXT NOT NULL,
                dep_icao TEXT NOT NULL,
                arr_icao TEXT NOT NULL,
                departure_time TEXT NOT NULL,
                estimated_arrival_time TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'active',
                created_at TEXT NOT NULL,
                action_time TEXT,
                return_confirmed_by INTEGER,
                booking_message_id INTEGER
            )
        """)

        ensure_column(conn, "bookings", "cancelled_by_user_id", "cancelled_by_user_id INTEGER")
        ensure_column(conn, "bookings", "cancelled_by_name", "cancelled_by_name TEXT")
        ensure_column(conn, "bookings", "returned_by_name", "returned_by_name TEXT")
        ensure_column(conn, "bookings", "creator_display_name", "creator_display_name TEXT")
        ensure_column(conn, "bookings", "cancel_reason", "cancel_reason TEXT")
        ensure_column(conn, "bookings", "estimated_arrival_time", "estimated_arrival_time TEXT")
        ensure_column(conn, "bookings", "action_time", "action_time TEXT")
        ensure_column(conn, "bookings", "pilot_id", "pilot_id TEXT NOT NULL DEFAULT ''")
        ensure_column(conn, "bookings", "flight_phase", "flight_phase TEXT NOT NULL DEFAULT 'booked'")
        ensure_column(conn, "bookings", "source", "source TEXT NOT NULL DEFAULT 'discord'")
        ensure_column(conn, "bookings", "departure_confirmed_at", "departure_confirmed_at TEXT")
        ensure_column(conn, "bookings", "departure_confirmed_by_name", "departure_confirmed_by_name TEXT")
        ensure_column(conn, "bookings", "fsa_route_id", "fsa_route_id TEXT")
        ensure_column(conn, "bookings", "fsa_ac_id", "fsa_ac_id TEXT")
        ensure_column(conn, "bookings", "fsa_user_id", "fsa_user_id TEXT")
        ensure_column(conn, "bookings", "fsa_flightstate", "fsa_flightstate TEXT")
        ensure_column(conn, "bookings", "fsa_lat", "fsa_lat TEXT")
        ensure_column(conn, "bookings", "fsa_lon", "fsa_lon TEXT")
        ensure_column(conn, "bookings", "fsa_altitude", "fsa_altitude TEXT")
        ensure_column(conn, "bookings", "fsa_last_seen_at", "fsa_last_seen_at TEXT")
        ensure_column(conn, "bookings", "fsa_linked_at", "fsa_linked_at TEXT")
        ensure_column(conn, "bookings", "fsa_booked_seen_at", "fsa_booked_seen_at TEXT")
        ensure_column(conn, "bookings", "fsa_missing_since", "fsa_missing_since TEXT")
        ensure_column(conn, "bookings", "fsa_report_seen_at", "fsa_report_seen_at TEXT")
        ensure_column(conn, "bookings", "fsa_report_id", "fsa_report_id TEXT")
        ensure_column(conn, "bookings", "last_message_edit_at", "last_message_edit_at TEXT")

        conn.commit()


def create_booking(
    user_id: int,
    username: str,
    creator_display_name: str,
    pilot_id: str,
    flight_number: str,
    board_number: str,
    dep_icao: str,
    arr_icao: str,
    departure_time: datetime,
    estimated_arrival_time: datetime,
    source: str = "discord",
    flight_phase: str = PHASE_BOOKED,
    fsa_route_id: str | None = None,
    fsa_ac_id: str | None = None,
    fsa_user_id: str | None = None,
) -> int:
    with sqlite3.connect(DB_PATH) as conn:
        cur = conn.execute("""
            INSERT INTO bookings (
                user_id,
                username,
                creator_display_name,
                pilot_id,
                flight_number,
                board_number,
                dep_icao,
                arr_icao,
                departure_time,
                estimated_arrival_time,
                status,
                created_at,
                flight_phase,
                source,
                fsa_route_id,
                fsa_ac_id,
                fsa_user_id
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'active', ?, ?, ?, ?, ?, ?)
        """, (
            user_id,
            username,
            creator_display_name,
            pilot_id,
            flight_number,
            board_number,
            dep_icao,
            arr_icao,
            format_db_datetime(departure_time),
            format_db_datetime(estimated_arrival_time),
            format_db_datetime_full(utc_now()),
            flight_phase,
            source,
            fsa_route_id,
            fsa_ac_id,
            fsa_user_id,
        ))
        conn.commit()
        return int(cur.lastrowid)


def get_booking_by_id(booking_id: int):
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute(
            "SELECT * FROM bookings WHERE id = ? LIMIT 1",
            (booking_id,)
        ).fetchone()


def get_user_bookings(user_id: int):
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            WHERE user_id = ?
            ORDER BY created_at DESC, departure_time DESC
            LIMIT 10
        """, (user_id,)).fetchall()


def get_active_bookings():
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            WHERE status = 'active'
            ORDER BY departure_time ASC
        """).fetchall()


def get_all_bookings_history():
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            ORDER BY created_at DESC, departure_time DESC
        """).fetchall()


def set_booking_message_id(booking_id: int, message_id: int) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            "UPDATE bookings SET booking_message_id = ? WHERE id = ?",
            (message_id, booking_id)
        )
        conn.commit()


def set_booking_phase(booking_id: int, phase: str) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            "UPDATE bookings SET flight_phase = ? WHERE id = ?",
            (phase, booking_id),
        )
        conn.commit()


def mark_booking_departed(
    booking_id: int,
    confirmed_by_name: str,
    action_time: datetime | None = None,
) -> None:
    actual_time = action_time or utc_now()
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            UPDATE bookings
            SET flight_phase = 'in_flight',
                departure_confirmed_at = ?,
                departure_confirmed_by_name = ?
            WHERE id = ?
        """, (
            format_db_datetime_full(actual_time),
            confirmed_by_name,
            booking_id,
        ))
        conn.commit()


def mark_booking_arrived(
    booking_id: int,
    confirmed_by_user_id: int | None,
    confirmed_by_name: str,
    action_time: datetime | None = None,
) -> None:
    actual_time = action_time or utc_now()
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            UPDATE bookings
            SET status = 'returned',
                flight_phase = 'arrived',
                action_time = ?,
                return_confirmed_by = ?,
                returned_by_name = ?
            WHERE id = ?
        """, (
            format_db_datetime_full(actual_time),
            confirmed_by_user_id,
            confirmed_by_name,
            booking_id,
        ))
        conn.commit()


def cancel_booking(
    booking_id: int,
    cancelled_by_user_id: int | None,
    cancelled_by_name: str,
    cancel_reason: str,
    action_time: datetime | None = None,
    phase: str = PHASE_CANCELLED,
) -> None:
    actual_time = action_time or utc_now()
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            UPDATE bookings
            SET status = 'cancelled',
                flight_phase = ?,
                action_time = ?,
                cancelled_by_user_id = ?,
                cancelled_by_name = ?,
                cancel_reason = ?
            WHERE id = ?
        """, (
            phase,
            format_db_datetime_full(actual_time),
            cancelled_by_user_id,
            cancelled_by_name,
            cancel_reason,
            booking_id,
        ))
        conn.commit()


def update_fsa_live_data(booking_id: int, active_row: dict[str, Any]) -> None:
    altitude = first_present(active_row, "altitude", "alt", "alt_ft", "altitude_ft")
    lat = first_present(active_row, "lat", "latitude")
    lon = first_present(active_row, "lon", "lng", "longitude")
    flightstate = first_present(active_row, "flightstate", "state", "status")

    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            UPDATE bookings
            SET fsa_flightstate = ?,
                fsa_lat = ?,
                fsa_lon = ?,
                fsa_altitude = ?,
                fsa_last_seen_at = ?
            WHERE id = ?
        """, (
            str(flightstate or ""),
            str(lat or ""),
            str(lon or ""),
            str(altitude or ""),
            format_db_datetime_full(utc_now()),
            booking_id,
        ))
        conn.commit()


def normalize_optional(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def extract_fsa_flight_info(fs_row: dict[str, Any]) -> dict[str, str]:
    """Normalizes the field names returned by different FS Airlines endpoints."""
    flight_number = normalize_optional(first_present(fs_row, "number", "flight_number", "flight")).upper()
    dep_icao = normalize_optional(first_present(fs_row, "departure", "dep", "from")).upper()
    arr_icao = normalize_optional(first_present(fs_row, "arrival", "arr", "to")).upper()
    fsa_user_id = normalize_optional(first_present(fs_row, "user_id", "pilot_id", "pilotid"))
    fsa_ac_id = normalize_optional(first_present(fs_row, "ac_id", "aircraft_id", "aircraftid"))
    fsa_route_id = normalize_optional(first_present(fs_row, "route_id", "route", "id_route"))
    report_id = normalize_optional(first_present(fs_row, "report_id", "flightreport_id", "id"))
    board_number = normalize_optional(first_present(fs_row, "registration", "reg", "aircraft", "aircraft_registration")).upper()

    return {
        "flight_number": flight_number,
        "dep_icao": dep_icao,
        "arr_icao": arr_icao,
        "fsa_user_id": fsa_user_id,
        "fsa_ac_id": fsa_ac_id,
        "fsa_route_id": fsa_route_id,
        "fsa_report_id": report_id,
        "board_number": board_number,
    }


def fsa_key_from_info(info: dict[str, str]) -> tuple[str, str, str]:
    return info["fsa_user_id"], info["fsa_ac_id"], info["flight_number"]


def update_fsa_booked_data(booking_id: int, fs_row: dict[str, Any], phase: str = PHASE_FS_BOOKED) -> None:
    info = extract_fsa_flight_info(fs_row)
    now_text = format_db_datetime_full(utc_now())

    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            UPDATE bookings
            SET fsa_user_id = COALESCE(NULLIF(fsa_user_id, ''), ?),
                fsa_ac_id = COALESCE(NULLIF(fsa_ac_id, ''), ?),
                fsa_route_id = COALESCE(NULLIF(fsa_route_id, ''), ?),
                fsa_flightstate = ?,
                fsa_last_seen_at = ?,
                fsa_booked_seen_at = ?,
                fsa_linked_at = COALESCE(fsa_linked_at, ?),
                fsa_missing_since = NULL,
                flight_phase = CASE
                    WHEN departure_confirmed_at IS NULL THEN ?
                    ELSE flight_phase
                END
            WHERE id = ?
        """, (
            info["fsa_user_id"],
            info["fsa_ac_id"],
            info["fsa_route_id"],
            "BOOKED",
            now_text,
            now_text,
            now_text,
            phase,
            booking_id,
        ))
        conn.commit()


def update_fsa_report_data(booking_id: int, fs_row: dict[str, Any]) -> None:
    info = extract_fsa_flight_info(fs_row)
    now_text = format_db_datetime_full(utc_now())
    flightstate = normalize_optional(first_present(fs_row, "flightstate", "state", "status")) or "REPORT"

    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            UPDATE bookings
            SET fsa_user_id = COALESCE(NULLIF(fsa_user_id, ''), ?),
                fsa_ac_id = COALESCE(NULLIF(fsa_ac_id, ''), ?),
                fsa_route_id = COALESCE(NULLIF(fsa_route_id, ''), ?),
                fsa_report_id = COALESCE(NULLIF(fsa_report_id, ''), ?),
                fsa_report_seen_at = ?,
                fsa_last_seen_at = ?,
                fsa_flightstate = ?,
                fsa_missing_since = NULL
            WHERE id = ?
        """, (
            info["fsa_user_id"],
            info["fsa_ac_id"],
            info["fsa_route_id"],
            info["fsa_report_id"],
            now_text,
            now_text,
            flightstate,
            booking_id,
        ))
        conn.commit()


def clear_fsa_missing(booking_id: int) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("UPDATE bookings SET fsa_missing_since = NULL WHERE id = ?", (booking_id,))
        conn.commit()


def set_fsa_missing_if_empty(booking_id: int, missing_since: datetime) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            UPDATE bookings
            SET fsa_missing_since = COALESCE(fsa_missing_since, ?)
            WHERE id = ?
        """, (format_db_datetime_full(missing_since), booking_id))
        conn.commit()


def get_active_linked_fsa_bookings():
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            WHERE status = 'active'
              AND COALESCE(fsa_user_id, '') != ''
              AND COALESCE(fsa_ac_id, '') != ''
        """).fetchall()


def find_matching_discord_booking_for_fs(fs_row: dict[str, Any], allow_departed: bool = False):
    """Finds one safe Discord-created booking for an FS Airlines booked/active/report row.

    Priority:
    1. Same flight + route + exact aircraft id/registration in board_number.
    2. Same flight + route + exact Pilot ID matching FS user_id.
    3. Same flight + route, but only if there is exactly one reasonable candidate.
    """
    info = extract_fsa_flight_info(fs_row)
    if not info["flight_number"] or not info["dep_icao"] or not info["arr_icao"]:
        return None

    now_utc = utc_now()
    window_start = now_utc - timedelta(hours=FS_DISCORD_MATCH_LOOKBEHIND_HOURS)
    window_end = now_utc + timedelta(hours=FS_DISCORD_MATCH_LOOKAHEAD_HOURS)

    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute("""
            SELECT *
            FROM bookings
            WHERE status = 'active'
              AND COALESCE(source, 'discord') = 'discord'
              AND COALESCE(fsa_user_id, '') = ''
              AND COALESCE(fsa_ac_id, '') = ''
              AND UPPER(flight_number) = UPPER(?)
              AND UPPER(dep_icao) = UPPER(?)
              AND UPPER(arr_icao) = UPPER(?)
            ORDER BY departure_time ASC
        """, (info["flight_number"], info["dep_icao"], info["arr_icao"])).fetchall()

    candidates = []
    for row in rows:
        try:
            departure = parse_db_datetime(row["departure_time"])
            arrival = parse_db_datetime(row["estimated_arrival_time"])
        except Exception:
            continue

        if arrival < window_start or departure > window_end:
            continue
        if not allow_departed and row["departure_confirmed_at"]:
            continue
        candidates.append(row)

    if not candidates:
        return None

    board_matches = []
    if info["fsa_ac_id"] or info["board_number"]:
        accepted_board_values = {
            info["fsa_ac_id"].upper(),
            f"FSA-{info['fsa_ac_id']}".upper() if info["fsa_ac_id"] else "",
            info["board_number"].upper(),
        }
        accepted_board_values.discard("")
        board_matches = [
            row for row in candidates
            if str(row["board_number"]).strip().upper() in accepted_board_values
        ]
        if len(board_matches) == 1:
            return board_matches[0]

    pilot_matches = []
    if info["fsa_user_id"]:
        accepted_pilot_values = {
            info["fsa_user_id"].upper(),
            f"FSA-{info['fsa_user_id']}".upper(),
        }
        pilot_matches = [
            row for row in candidates
            if str(row["pilot_id"]).strip().upper() in accepted_pilot_values
        ]
        if len(pilot_matches) == 1:
            return pilot_matches[0]

    if len(candidates) == 1:
        return candidates[0]

    return None


def parse_fsa_datetime_value(value: Any) -> datetime | None:
    """Best-effort parsing for FS Airlines report timestamps."""
    raw = normalize_optional(value)
    if not raw:
        return None

    # Unix timestamp in seconds or milliseconds.
    if raw.isdigit():
        try:
            number = int(raw)
            if number > 10_000_000_000:
                number = number // 1000
            return datetime.fromtimestamp(number, tz=timezone.utc).replace(second=0, microsecond=0)
        except Exception:
            return None

    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
        "%m-%d %H:%M",
    ):
        try:
            parsed = datetime.strptime(raw, fmt)
            if fmt == "%m-%d %H:%M":
                parsed = parsed.replace(year=utc_now().year)
            return parsed.replace(tzinfo=timezone.utc)
        except ValueError:
            pass

    return None


def fsa_report_matches_booking(fs_row: dict[str, Any], booking_row) -> bool:
    """Protects current bookings from being closed by an old FS Airlines report."""
    info = extract_fsa_flight_info(fs_row)

    if info["flight_number"] and info["flight_number"].upper() != str(booking_row["flight_number"]).upper():
        return False
    if info["dep_icao"] and info["dep_icao"].upper() != str(booking_row["dep_icao"]).upper():
        return False
    if info["arr_icao"] and info["arr_icao"].upper() != str(booking_row["arr_icao"]).upper():
        return False

    booking_departure = parse_db_datetime(booking_row["departure_time"])
    booking_arrival = parse_db_datetime(booking_row["estimated_arrival_time"])

    report_departure = parse_fsa_datetime_value(first_present(fs_row, "deptime", "departure_time", "start_time", "timestamp"))
    report_arrival = parse_fsa_datetime_value(first_present(fs_row, "arrtime", "arrival_time", "end_time", "timestamp"))

    # If the report contains times, require it to be near the booked interval.
    report_times = [dt for dt in [report_departure, report_arrival] if dt is not None]
    if report_times:
        lower = booking_departure - timedelta(hours=FS_DISCORD_MATCH_LOOKBEHIND_HOURS)
        upper = booking_arrival + timedelta(hours=FS_DISCORD_MATCH_LOOKAHEAD_HOURS)
        return any(lower <= dt <= upper for dt in report_times)

    # If there are no report times, only accept it for a flight we have already seen as active.
    return bool(booking_row["departure_confirmed_at"])


def set_last_message_edit_at(booking_id: int) -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            "UPDATE bookings SET last_message_edit_at = ? WHERE id = ?",
            (format_db_datetime_full(utc_now()), booking_id),
        )
        conn.commit()


def find_conflict(board_number: str, new_departure: datetime, new_arrival: datetime):
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        rows = conn.execute("""
            SELECT *
            FROM bookings
            WHERE UPPER(board_number) = UPPER(?)
              AND status = 'active'
            ORDER BY departure_time ASC
        """, (board_number,)).fetchall()

    for row in rows:
        existing_departure = parse_db_datetime(row["departure_time"])
        existing_arrival = parse_db_datetime(row["estimated_arrival_time"])
        overlaps = new_departure < existing_arrival and new_arrival > existing_departure
        if overlaps:
            return row
    return None


def get_active_booking_by_board(board_number: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            WHERE UPPER(board_number) = UPPER(?)
              AND status = 'active'
            ORDER BY departure_time ASC
            LIMIT 1
        """, (board_number,)).fetchone()


def get_booking_for_cancel(board_number: str, departure_time: datetime):
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            WHERE UPPER(board_number) = UPPER(?)
              AND departure_time = ?
              AND status = 'active'
            LIMIT 1
        """, (
            board_number,
            format_db_datetime(departure_time),
        )).fetchone()


def get_active_fsa_booking(fsa_user_id: str, fsa_ac_id: str, flight_number: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            WHERE source = 'fsairlines'
              AND fsa_user_id = ?
              AND fsa_ac_id = ?
              AND UPPER(flight_number) = UPPER(?)
              AND status = 'active'
            LIMIT 1
        """, (fsa_user_id, fsa_ac_id, flight_number)).fetchone()


def get_active_booking_by_fsa_ids(fsa_user_id: str, fsa_ac_id: str, flight_number: str):
    with sqlite3.connect(DB_PATH) as conn:
        conn.row_factory = sqlite3.Row
        return conn.execute("""
            SELECT *
            FROM bookings
            WHERE fsa_user_id = ?
              AND fsa_ac_id = ?
              AND UPPER(flight_number) = UPPER(?)
              AND status = 'active'
            LIMIT 1
        """, (fsa_user_id, fsa_ac_id, flight_number)).fetchone()


def first_present(data: dict[str, Any], *keys: str):
    for key in keys:
        if key in data and data[key] not in (None, ""):
            return data[key]
    return None


def calculate_scheduled_phase(row, now_utc: datetime) -> str:
    if row["status"] == "cancelled":
        return row["flight_phase"] or PHASE_CANCELLED
    if row["status"] == "returned":
        return PHASE_ARRIVED

    if row["departure_confirmed_at"]:
        return PHASE_IN_FLIGHT

    departure = parse_db_datetime(row["departure_time"])
    preparing_start = departure - timedelta(minutes=PREPARING_WINDOW_MINUTES)
    no_show_deadline = departure + timedelta(minutes=NO_SHOW_GRACE_MINUTES)

    if now_utc >= no_show_deadline:
        return PHASE_NO_SHOW
    if now_utc >= preparing_start:
        return PHASE_PREPARING
    if row["fsa_user_id"] and row["fsa_ac_id"]:
        return PHASE_FS_BOOKED
    return PHASE_BOOKED


def build_booking_embed(row) -> discord.Embed:
    creator_name = row["creator_display_name"] or row["username"]
    phase = row["flight_phase"] or PHASE_BOOKED
    status = row["status"] or "active"
    source = row["source"] or "discord"

    title = "Активная бронь борта"
    if status == "cancelled":
        title = "Бронь отменена"
    elif status == "returned":
        title = "Рейс завершён"

    embed = discord.Embed(
        title=title,
        description=f"Всё время указано в {TIMEZONE_LABEL}.",
        timestamp=utc_now(),
    )

    embed.add_field(name="Статус", value=PHASE_TEXT.get(phase, phase), inline=True)
    if source == "fsairlines":
        source_text = "FS Airlines"
    elif row["fsa_user_id"] and row["fsa_ac_id"]:
        source_text = "Discord + FS Airlines"
    else:
        source_text = "Discord"
    embed.add_field(name="Источник", value=source_text, inline=True)
    embed.add_field(name="Pilot ID", value=row["pilot_id"] or "-", inline=True)
    embed.add_field(name="Рейс", value=row["flight_number"], inline=True)
    embed.add_field(name="Номер борта", value=row["board_number"], inline=True)
    embed.add_field(name="Маршрут", value=f"{row['dep_icao']} → {row['arr_icao']}", inline=True)
    embed.add_field(name=f"Вылет ({TIMEZONE_LABEL})", value=format_display_datetime(row["departure_time"]), inline=False)
    embed.add_field(name=f"Расчётное прибытие ({TIMEZONE_LABEL})", value=format_display_datetime(row["estimated_arrival_time"]), inline=False)

    if row["departure_confirmed_at"]:
        confirmed_by = row["departure_confirmed_by_name"] or "-"
        embed.add_field(name="Факт вылета", value=f"{row['departure_confirmed_at']} / подтвердил: {confirmed_by}", inline=False)

    if row["fsa_flightstate"]:
        embed.add_field(name="FS Airlines state", value=str(row["fsa_flightstate"]), inline=True)

    if row["fsa_altitude"]:
        embed.add_field(name="Высота", value=str(row["fsa_altitude"]), inline=True)
    elif source == "fsairlines" and phase == PHASE_IN_FLIGHT:
        embed.add_field(name="Высота", value="Недоступно через API", inline=True)

    if row["fsa_lat"] or row["fsa_lon"]:
        embed.add_field(name="Координаты", value=f"{row['fsa_lat'] or '-'}, {row['fsa_lon'] or '-'}", inline=False)

    if row["fsa_user_id"] or row["fsa_ac_id"]:
        embed.add_field(
            name="FS Airlines link",
            value=f"pilot/user: {row['fsa_user_id'] or '-'} | aircraft: {row['fsa_ac_id'] or '-'}",
            inline=False,
        )

    if row["fsa_last_seen_at"]:
        embed.add_field(name="FS last seen", value=str(row["fsa_last_seen_at"]), inline=False)

    if row["cancel_reason"]:
        embed.add_field(name="Причина отмены", value=row["cancel_reason"], inline=False)

    embed.add_field(name="Кто забронировал", value=creator_name, inline=False)
    embed.set_footer(text=f"ID брони: {row['id']}")
    return embed


def build_history_xlsx() -> str:
    rows = get_all_bookings_history()
    created_at_utc = utc_now()
    timestamp = created_at_utc.strftime("%Y-%m-%d_%H-%M-%S")
    output_path = os.path.join(tempfile.gettempdir(), f"booking_history_{timestamp}_UTC.xlsx")

    wb = Workbook()
    ws = wb.active
    ws.title = "История"
    ws.freeze_panes = "A2"

    headers = [
        "Статус",
        "Этап",
        "Источник",
        "Борт",
        "Рейс",
        "Pilot ID",
        "Маршрут",
        "Вылет UTC",
        "План. прибытие UTC",
        "Факт вылета UTC",
        "Создал",
        "Вылет подтвердил",
        "Завершил/отменил",
        "Время действия UTC",
        "Причина отмены",
        "FSA user_id",
        "FSA ac_id",
        "FSA state",
        "FSA altitude",
        "FSA last seen UTC",
        "FSA linked UTC",
        "FSA booked seen UTC",
        "FSA missing since UTC",
        "FSA report seen UTC",
        "FSA report ID",
    ]
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="D9EAF7")
    header_font = Font(bold=True)
    thin = Side(style="thin", color="BFBFBF")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in rows:
        actor_name = "-"
        if row["status"] == "returned":
            actor_name = row["returned_by_name"] or "-"
        elif row["status"] == "cancelled":
            actor_name = row["cancelled_by_name"] or "-"

        ws.append([
            STATUS_TEXT.get(str(row["status"]), str(row["status"])),
            PHASE_TEXT.get(str(row["flight_phase"] or ""), str(row["flight_phase"] or "-")),
            str(row["source"] or "discord"),
            str(row["board_number"]),
            str(row["flight_number"]),
            str(row["pilot_id"] or "-"),
            f"{row['dep_icao']}-{row['arr_icao']}",
            str(row["departure_time"]),
            str(row["estimated_arrival_time"]),
            str(row["departure_confirmed_at"] or "-"),
            str(row["creator_display_name"] or row["username"]),
            str(row["departure_confirmed_by_name"] or "-"),
            actor_name,
            str(row["action_time"] or "-"),
            str(row["cancel_reason"] or "-"),
            str(row["fsa_user_id"] or "-"),
            str(row["fsa_ac_id"] or "-"),
            str(row["fsa_flightstate"] or "-"),
            str(row["fsa_altitude"] or "-"),
            str(row["fsa_last_seen_at"] or "-"),
            str(row["fsa_linked_at"] or "-"),
            str(row["fsa_booked_seen_at"] or "-"),
            str(row["fsa_missing_since"] or "-"),
            str(row["fsa_report_seen_at"] or "-"),
            str(row["fsa_report_id"] or "-"),
        ])

    widths = {
        1: 18, 2: 26, 3: 14, 4: 14, 5: 14, 6: 16, 7: 16, 8: 18, 9: 20,
        10: 20, 11: 20, 12: 22, 13: 22, 14: 20, 15: 36, 16: 16, 17: 16, 18: 18, 19: 16, 20: 22,
        21: 22, 22: 22, 23: 24, 24: 22, 25: 18,
    }
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    for sheet in [ws]:
        for row_cells in sheet.iter_rows(min_row=2, max_row=sheet.max_row):
            for cell in row_cells:
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws.row_dimensions[1].height = 30

    info_sheet = wb.create_sheet("Маршруты")
    info_sheet["A1"] = "Сформировано UTC"
    info_sheet["B1"] = format_db_datetime_full(created_at_utc)
    info_sheet["A3"] = "Номер рейса"
    info_sheet["B3"] = "Аэропорт вылета"
    info_sheet["C3"] = "Аэропорт прибытия"
    info_sheet["D3"] = "FSA route_id"
    for cell in [info_sheet["A3"], info_sheet["B3"], info_sheet["C3"], info_sheet["D3"]]:
        cell.font = Font(bold=True)

    routes = load_routes()
    row_idx = 4
    for flight_number, route in sorted(routes.items()):
        info_sheet[f"A{row_idx}"] = flight_number
        info_sheet[f"B{row_idx}"] = route["dep_icao"]
        info_sheet[f"C{row_idx}"] = route["arr_icao"]
        info_sheet[f"D{row_idx}"] = route.get("fsa_route_id", "-")
        row_idx += 1

    for col in ["A", "B", "C", "D"]:
        info_sheet.column_dimensions[col].width = 22

    wb.save(output_path)
    return output_path


intents = discord.Intents.default()
intents.message_content = True
bot = commands.Bot(command_prefix="!", intents=intents)


def get_member_display_name(member: discord.abc.User | discord.Member) -> str:
    if isinstance(member, discord.Member):
        return member.display_name
    return getattr(member, "display_name", str(member))


def has_cancel_role(member: discord.Member) -> bool:
    member_role_names = {role.name for role in member.roles}
    return any(role_name in member_role_names for role_name in ALLOWED_CANCEL_ROLES)


def has_route_role(member: discord.Member) -> bool:
    member_role_names = {role.name for role in member.roles}
    return any(role_name in member_role_names for role_name in ALLOWED_ROUTE_ROLES)


async def get_booking_channel():
    channel = bot.get_channel(BOOKING_CHANNEL_ID)
    if channel is None:
        channel = await bot.fetch_channel(BOOKING_CHANNEL_ID)
    return channel


async def send_booking_message(booking_row) -> None:
    channel = await get_booking_channel()
    message = await channel.send(embed=build_booking_embed(booking_row))
    set_booking_message_id(booking_row["id"], message.id)


async def update_booking_message(booking_row) -> None:
    message_id = booking_row["booking_message_id"]
    if not message_id:
        return

    try:
        channel = await get_booking_channel()
        message = await channel.fetch_message(int(message_id))
        await message.edit(embed=build_booking_embed(booking_row))
        set_last_message_edit_at(booking_row["id"])
    except Exception as e:
        print(f"Не удалось обновить сообщение брони {booking_row['id']}: {e}")


async def delete_booking_message(message_id: int | None) -> None:
    if not message_id:
        return
    try:
        channel = await get_booking_channel()
        message = await channel.fetch_message(int(message_id))
        await message.delete()
    except Exception:
        pass


async def fsa_call(function_name: str, **params):
    if not FSA_API_KEY or not FSA_VA_ID:
        raise RuntimeError("FSA_API_KEY или FSA_VA_ID не заданы.")

    query = {
        "function": function_name,
        "va_id": FSA_VA_ID,
        "format": "json",
        "apikey": FSA_API_KEY,
        **params,
    }

    async with aiohttp.ClientSession() as session:
        async with session.get(FSA_BASE_URL, params=query, timeout=20) as response:
            response.raise_for_status()
            data = await response.json(content_type=None)

    if data.get("status") == "NOT FOUND":
        return []

    if data.get("status") != "SUCCESS":
        raise RuntimeError(f"FS Airlines API error: {data.get('status')}")

    result = data.get("data")
    if result is None:
        return []
    if isinstance(result, list):
        return result
    return [result]


def booked_key(fs_row: dict[str, Any]) -> tuple[str, str, str]:
    return fsa_key_from_info(extract_fsa_flight_info(fs_row))


async def create_fs_auto_booking_if_missing(fs_row: dict[str, Any]) -> None:
    flight_number = str(first_present(fs_row, "number", "flight_number") or "").strip().upper()
    dep_icao = str(first_present(fs_row, "departure", "dep") or "").strip().upper()
    arr_icao = str(first_present(fs_row, "arrival", "arr") or "").strip().upper()
    fsa_user_id = str(first_present(fs_row, "user_id", "pilot_id") or "").strip()
    fsa_ac_id = str(first_present(fs_row, "ac_id", "aircraft_id") or "").strip()

    if not flight_number or not dep_icao or not arr_icao or not fsa_user_id or not fsa_ac_id:
        return

    existing = get_active_fsa_booking(fsa_user_id, fsa_ac_id, flight_number)
    if existing:
        return

    # If a matching Discord booking exists, link it instead of creating a duplicate FS booking.
    discord_match = find_matching_discord_booking_for_fs(fs_row)
    if discord_match:
        update_fsa_booked_data(discord_match["id"], fs_row, phase=PHASE_FS_BOOKED)
        refreshed = get_booking_by_id(discord_match["id"])
        if refreshed:
            await update_booking_message(refreshed)
        return

    departure_dt = utc_now() + timedelta(minutes=FS_AUTO_DEPARTURE_OFFSET_MINUTES)
    arrival_dt = departure_dt + timedelta(days=FS_AUTO_ARRIVAL_DAYS)
    board_number = f"FSA-{fsa_ac_id}"
    pilot_id = f"FSA-{fsa_user_id}"

    route = get_route_by_flight(flight_number)
    fsa_route_id = route.get("fsa_route_id") if route else None

    booking_id = create_booking(
        user_id=0,
        username="FS Airlines",
        creator_display_name="Сам через FS Airlines",
        pilot_id=pilot_id,
        flight_number=flight_number,
        board_number=board_number,
        dep_icao=dep_icao,
        arr_icao=arr_icao,
        departure_time=departure_dt,
        estimated_arrival_time=arrival_dt,
        source="fsairlines",
        flight_phase=PHASE_FS_BOOKED,
        fsa_route_id=fsa_route_id,
        fsa_ac_id=fsa_ac_id,
        fsa_user_id=fsa_user_id,
    )

    update_fsa_booked_data(booking_id, fs_row, phase=PHASE_FS_BOOKED)
    booking = get_booking_by_id(booking_id)
    if booking:
        await send_booking_message(booking)


async def sync_fs_booked_flights(booked_flights: list[dict[str, Any]]) -> set[tuple[str, str, str]]:
    seen_keys: set[tuple[str, str, str]] = set()

    for fs_row in booked_flights:
        info = extract_fsa_flight_info(fs_row)
        key = fsa_key_from_info(info)
        if not all(key):
            continue

        seen_keys.add(key)

        booking = get_active_booking_by_fsa_ids(info["fsa_user_id"], info["fsa_ac_id"], info["flight_number"])
        if booking:
            update_fsa_booked_data(booking["id"], fs_row, phase=PHASE_FS_BOOKED)
            refreshed = get_booking_by_id(booking["id"])
            if refreshed:
                await update_booking_message(refreshed)
            continue

        discord_match = find_matching_discord_booking_for_fs(fs_row)
        if discord_match:
            update_fsa_booked_data(discord_match["id"], fs_row, phase=PHASE_FS_BOOKED)
            refreshed = get_booking_by_id(discord_match["id"])
            if refreshed:
                await update_booking_message(refreshed)
            continue

        await create_fs_auto_booking_if_missing(fs_row)

    return seen_keys


async def create_or_link_active_fs_flight(fs_row: dict[str, Any]):
    info = extract_fsa_flight_info(fs_row)
    if not info["flight_number"] or not info["fsa_user_id"] or not info["fsa_ac_id"]:
        return None

    booking = get_active_booking_by_fsa_ids(info["fsa_user_id"], info["fsa_ac_id"], info["flight_number"])
    if booking:
        return booking

    discord_match = find_matching_discord_booking_for_fs(fs_row, allow_departed=True)
    if discord_match:
        update_fsa_booked_data(discord_match["id"], fs_row, phase=PHASE_IN_FLIGHT)
        return get_booking_by_id(discord_match["id"])

    dep_icao = info["dep_icao"] or "----"
    arr_icao = info["arr_icao"] or "----"
    departure_dt = utc_now()
    arrival_dt = departure_dt + timedelta(days=FS_AUTO_ARRIVAL_DAYS)
    route = get_route_by_flight(info["flight_number"])
    if route:
        dep_icao = route["dep_icao"]
        arr_icao = route["arr_icao"]

    booking_id = create_booking(
        user_id=0,
        username="FS Airlines",
        creator_display_name="Сам через FS Airlines",
        pilot_id=f"FSA-{info['fsa_user_id']}",
        flight_number=info["flight_number"],
        board_number=f"FSA-{info['fsa_ac_id']}",
        dep_icao=dep_icao,
        arr_icao=arr_icao,
        departure_time=departure_dt,
        estimated_arrival_time=arrival_dt,
        source="fsairlines",
        flight_phase=PHASE_IN_FLIGHT,
        fsa_route_id=route.get("fsa_route_id") if route else info["fsa_route_id"],
        fsa_ac_id=info["fsa_ac_id"],
        fsa_user_id=info["fsa_user_id"],
    )
    booking = get_booking_by_id(booking_id)
    if booking:
        await send_booking_message(booking)
    return booking


async def sync_fs_active_flights(active_flights: list[dict[str, Any]]) -> set[tuple[str, str, str]]:
    seen_keys: set[tuple[str, str, str]] = set()

    for fs_row in active_flights:
        info = extract_fsa_flight_info(fs_row)
        key = fsa_key_from_info(info)
        if not all(key):
            continue

        seen_keys.add(key)

        booking = await create_or_link_active_fs_flight(fs_row)
        if not booking:
            continue

        update_fsa_live_data(booking["id"], fs_row)
        clear_fsa_missing(booking["id"])

        if not booking["departure_confirmed_at"]:
            mark_booking_departed(booking["id"], confirmed_by_name="FS Airlines active flight", action_time=utc_now())

        refreshed = get_booking_by_id(booking["id"])
        if refreshed:
            await update_booking_message(refreshed)

    return seen_keys


async def sync_fs_flight_reports(flight_reports: list[dict[str, Any]]) -> set[tuple[str, str, str]]:
    seen_keys: set[tuple[str, str, str]] = set()

    for fs_row in flight_reports:
        info = extract_fsa_flight_info(fs_row)
        key = fsa_key_from_info(info)
        if not info["flight_number"]:
            continue

        booking = None
        if info["fsa_user_id"] and info["fsa_ac_id"]:
            booking = get_active_booking_by_fsa_ids(info["fsa_user_id"], info["fsa_ac_id"], info["flight_number"])

        if not booking:
            booking = find_matching_discord_booking_for_fs(fs_row, allow_departed=True)

        if not booking:
            continue

        if not fsa_report_matches_booking(fs_row, booking):
            continue

        if all(key):
            seen_keys.add(key)

        update_fsa_report_data(booking["id"], fs_row)

        if not booking["departure_confirmed_at"]:
            mark_booking_departed(booking["id"], confirmed_by_name="FS Airlines report", action_time=utc_now())

        refreshed = get_booking_by_id(booking["id"])
        if refreshed and refreshed["status"] == "active":
            mark_booking_arrived(
                refreshed["id"],
                confirmed_by_user_id=None,
                confirmed_by_name="FS Airlines report",
                action_time=utc_now(),
            )

        refreshed = get_booking_by_id(booking["id"])
        if refreshed:
            await update_booking_message(refreshed)

    return seen_keys


async def cancel_disappeared_fs_bookings(
    booked_seen: set[tuple[str, str, str]],
    active_seen: set[tuple[str, str, str]],
    report_seen: set[tuple[str, str, str]],
) -> None:
    now_utc = utc_now()
    seen = booked_seen | active_seen | report_seen

    for row in get_active_linked_fsa_bookings():
        key = (str(row["fsa_user_id"]), str(row["fsa_ac_id"]), str(row["flight_number"]).upper())

        if key in seen:
            if row["fsa_missing_since"]:
                clear_fsa_missing(row["id"])
            continue

        # If it already departed, absence from booked/active may just mean the flight ended;
        # reports can lag, so do not cancel departed flights here.
        if row["departure_confirmed_at"]:
            continue

        if not row["fsa_booked_seen_at"]:
            continue

        if not row["fsa_missing_since"]:
            set_fsa_missing_if_empty(row["id"], now_utc)
            continue

        try:
            missing_since = parse_db_datetime(row["fsa_missing_since"])
        except Exception:
            missing_since = now_utc

        if now_utc - missing_since < timedelta(minutes=FS_DISAPPEARED_CANCEL_GRACE_MINUTES):
            continue

        cancel_booking(
            row["id"],
            cancelled_by_user_id=None,
            cancelled_by_name="FS Airlines sync",
            cancel_reason=(
                "Бронь была привязана к FS Airlines, но исчезла из booked flights "
                "и не появилась в active flights или flight reports."
            ),
            action_time=now_utc,
            phase=PHASE_FS_CANCELLED,
        )

        refreshed = get_booking_by_id(row["id"])
        if refreshed:
            await update_booking_message(refreshed)


@tasks.loop(minutes=1)
async def booking_status_loop():
    now_utc = utc_now()
    rows = get_active_bookings()

    for row in rows:
        departure = parse_db_datetime(row["departure_time"])
        arrival = parse_db_datetime(row["estimated_arrival_time"])
        current_phase = row["flight_phase"] or PHASE_BOOKED
        new_phase = calculate_scheduled_phase(row, now_utc)

        if new_phase == PHASE_NO_SHOW:
            reason = (
                f"NO SHOW: рейс не был подтверждён как вылетевший в течение "
                f"{NO_SHOW_GRACE_MINUTES} минут после планового вылета."
            )
            cancel_booking(
                row["id"],
                cancelled_by_user_id=None,
                cancelled_by_name="AUTO NO SHOW",
                cancel_reason=reason,
                action_time=now_utc,
                phase=PHASE_NO_SHOW,
            )
            refreshed = get_booking_by_id(row["id"])
            if refreshed:
                await update_booking_message(refreshed)
            await delete_booking_message(row["booking_message_id"])
            continue

        if row["departure_confirmed_at"] and now_utc >= arrival:
            mark_booking_arrived(
                row["id"],
                confirmed_by_user_id=None,
                confirmed_by_name="AUTO UTC ARRIVAL",
                action_time=now_utc,
            )
            refreshed = get_booking_by_id(row["id"])
            if refreshed:
                await update_booking_message(refreshed)
            await delete_booking_message(row["booking_message_id"])
            continue

        if current_phase != new_phase:
            set_booking_phase(row["id"], new_phase)
            refreshed = get_booking_by_id(row["id"])
            if refreshed:
                await update_booking_message(refreshed)
            continue

        # Keep active FS messages refreshed while in flight.
        if current_phase == PHASE_IN_FLIGHT and row["source"] == "fsairlines":
            await update_booking_message(row)


@booking_status_loop.before_loop
async def before_booking_status_loop():
    await bot.wait_until_ready()


@tasks.loop(minutes=FS_POLL_INTERVAL_MINUTES)
async def fsa_sync_loop():
    if not FSA_API_KEY or not FSA_VA_ID:
        return

    try:
        booked_flights = await fsa_call("getBookedFlights")
        booked_seen = await sync_fs_booked_flights(booked_flights)

        active_flights = await fsa_call("getActiveFlights")
        active_seen = await sync_fs_active_flights(active_flights)

        try:
            flight_reports = await fsa_call("getFlightReports")
        except Exception as report_error:
            print("FS Airlines report sync error:", report_error)
            flight_reports = []

        report_seen = await sync_fs_flight_reports(flight_reports)
        await cancel_disappeared_fs_bookings(booked_seen, active_seen, report_seen)
    except Exception as e:
        print("FS Airlines sync error:", e)


@fsa_sync_loop.before_loop
async def before_fsa_sync_loop():
    await bot.wait_until_ready()


@bot.event
async def on_ready():
    print(f"Бот запущен как {bot.user}")
    try:
        guild = discord.Object(id=GUILD_ID)
        synced = await bot.tree.sync(guild=guild)
        print(f"Команды синхронизированы: {len(synced)}")
    except Exception as e:
        print("Ошибка синхронизации команд:", e)

    if not booking_status_loop.is_running():
        booking_status_loop.start()

    if FSA_API_KEY and FSA_VA_ID and not fsa_sync_loop.is_running():
        fsa_sync_loop.start()


@bot.event
async def on_message(message: discord.Message):
    if bot.user and message.channel.id == BOOKING_CHANNEL_ID and message.author.id != bot.user.id:
        try:
            await message.delete()
        except Exception:
            pass
    await bot.process_commands(message)


@bot.tree.command(
    name="create_route",
    description="Создать или обновить маршрут рейса",
    guild=discord.Object(id=GUILD_ID),
)
@app_commands.describe(
    flight_number="Номер рейса",
    dep_icao="Аэропорт вылета ICAO",
    arr_icao="Аэропорт прибытия ICAO",
)
async def create_route(interaction: discord.Interaction, flight_number: str, dep_icao: str, arr_icao: str):
    if not isinstance(interaction.user, discord.Member) or not has_route_role(interaction.user):
        await interaction.response.send_message(
            "Создавать маршруты могут только роли CEO / COO / COO executive.",
            ephemeral=True,
        )
        return

    flight_number = normalize_code(flight_number)
    dep_icao = normalize_code(dep_icao)
    arr_icao = normalize_code(arr_icao)

    if len(dep_icao) != 4 or len(arr_icao) != 4:
        await interaction.response.send_message(
            "ICAO коды должны быть по 4 символа. Пример: UUEE, ULLI.",
            ephemeral=True,
        )
        return

    upsert_route(flight_number, dep_icao, arr_icao)
    await interaction.response.send_message(
        f"Маршрут для рейса {flight_number} сохранён: {dep_icao} → {arr_icao}.",
        ephemeral=True,
    )


@bot.tree.command(
    name="show_route",
    description="Отправить txt-файл со всеми маршрутами",
    guild=discord.Object(id=GUILD_ID),
)
async def show_route(interaction: discord.Interaction):
    await interaction.response.defer(ephemeral=True)
    txt_path = build_routes_txt()
    filename = os.path.basename(txt_path)
    file = discord.File(txt_path, filename=filename)

    await interaction.followup.send(
        content="Готово. Вот txt-файл со всеми маршрутами.",
        file=file,
        ephemeral=True,
    )

    try:
        os.remove(txt_path)
    except Exception:
        pass


@bot.tree.command(
    name="search_route",
    description="Поиск маршрута по номеру рейса, вылету и прилёту",
    guild=discord.Object(id=GUILD_ID),
)
@app_commands.describe(
    flight_number='Номер рейса или "-"',
    dep_icao='ICAO вылета или "-"',
    arr_icao='ICAO прилёта или "-"',
)
async def search_route(interaction: discord.Interaction, flight_number: str, dep_icao: str, arr_icao: str):
    flight_number = flight_number.strip().upper()
    dep_icao = dep_icao.strip().upper()
    arr_icao = arr_icao.strip().upper()

    results = search_routes(flight_number, dep_icao, arr_icao)

    if not results:
        await interaction.response.send_message(
            "Маршруты по такому запросу не найдены.",
            ephemeral=True,
        )
        return

    if len(results) <= 25:
        embed = discord.Embed(title="Результаты поиска маршрутов")
        for fn, dep, arr in results:
            embed.add_field(name=fn, value=f"{dep} → {arr}", inline=False)
        embed.set_footer(text=f"Найдено: {len(results)}")
        await interaction.response.send_message(embed=embed, ephemeral=True)
        return

    await interaction.response.defer(ephemeral=True)
    txt_path = build_search_routes_txt(results, flight_number, dep_icao, arr_icao)
    filename = os.path.basename(txt_path)
    file = discord.File(txt_path, filename=filename)

    await interaction.followup.send(
        content=f"Найдено маршрутов: {len(results)}. Отправляю txt-файл.",
        file=file,
        ephemeral=True,
    )

    try:
        os.remove(txt_path)
    except Exception:
        pass


@bot.tree.command(
    name="sync_fs_routes",
    description="Синхронизировать маршруты из FS Airlines",
    guild=discord.Object(id=GUILD_ID),
)
async def sync_fs_routes(interaction: discord.Interaction):
    if not isinstance(interaction.user, discord.Member) or not has_route_role(interaction.user):
        await interaction.response.send_message(
            "Синхронизировать маршруты могут только роли CEO / COO / COO executive.",
            ephemeral=True,
        )
        return

    await interaction.response.defer(ephemeral=True)

    try:
        fs_routes = await fsa_call("getRouteList")
    except Exception as e:
        await interaction.followup.send(f"Ошибка FS Airlines API: {e}", ephemeral=True)
        return

    routes = load_routes()
    added = 0
    updated = 0

    for route in fs_routes:
        flight_number = str(first_present(route, "number", "flight_number") or "").strip().upper()
        dep = str(first_present(route, "dep", "departure") or "").strip().upper()
        arr = str(first_present(route, "arr", "arrival") or "").strip().upper()
        fsa_route_id = str(first_present(route, "id", "route_id") or "").strip()

        if not flight_number or len(dep) != 4 or len(arr) != 4:
            continue

        existed = flight_number in routes
        routes[flight_number] = {
            "dep_icao": dep,
            "arr_icao": arr,
            "fsa_route_id": fsa_route_id,
        }

        if existed:
            updated += 1
        else:
            added += 1

    save_routes(routes)

    await interaction.followup.send(
        f"Маршруты FS Airlines синхронизированы.\n"
        f"Добавлено: {added}\n"
        f"Обновлено: {updated}",
        ephemeral=True,
    )


@bot.tree.command(
    name="booking_flight",
    description="Создать бронь борта по номеру рейса",
    guild=discord.Object(id=GUILD_ID),
)
@app_commands.describe(
    pilot_id="Pilot ID",
    flight_number="Номер рейса",
    board_number="Номер борта",
    departure_time=f"Вылет: YYYY-MM-DD HH:MM, MM-DD HH:MM или +45 / +1h30 ({TIMEZONE_LABEL})",
    arrival_time=f"Прибытие: YYYY-MM-DD HH:MM, MM-DD HH:MM, HH:MM или длительность 1:30 ({TIMEZONE_LABEL})",
)
async def booking_flight(
    interaction: discord.Interaction,
    pilot_id: str,
    flight_number: str,
    board_number: str,
    departure_time: str,
    arrival_time: str,
):
    await interaction.response.defer(ephemeral=True)

    pilot_id = pilot_id.strip()
    flight_number = normalize_code(flight_number)
    board_number = normalize_code(board_number)
    creator_display_name = get_member_display_name(interaction.user)

    route = get_route_by_flight(flight_number)
    if not route:
        await interaction.followup.send(
            f"Маршрут для рейса {flight_number} не найден. Сначала создай его через /create_route или /sync_fs_routes.",
            ephemeral=True,
        )
        return

    dep_icao = normalize_code(route["dep_icao"])
    arr_icao = normalize_code(route["arr_icao"])

    try:
        departure_dt = parse_departure_input(departure_time)
        arrival_dt = parse_arrival_input(arrival_time, departure_dt)
    except ValueError:
        await interaction.followup.send(
            "Неверный формат времени.\n"
            "Вылет: YYYY-MM-DD HH:MM, MM-DD HH:MM или +45 / +1h30.\n"
            "Прибытие: YYYY-MM-DD HH:MM, MM-DD HH:MM, HH:MM или длительность 1:30.",
            ephemeral=True,
        )
        return

    if arrival_dt <= departure_dt:
        await interaction.followup.send(
            "Расчётное прибытие должно быть позже времени вылета.",
            ephemeral=True,
        )
        return

    conflict = find_conflict(board_number, departure_dt, arrival_dt)
    if conflict:
        await interaction.followup.send(
            "Этот борт уже занят на пересекающееся время.\n"
            f"Текущая бронь: рейс {conflict['flight_number']}, Pilot ID {conflict['pilot_id']}.\n"
            f"Интервал ({TIMEZONE_LABEL}): {conflict['departure_time']} — {conflict['estimated_arrival_time']}\n"
            "Можно бронировать этот же борт только на непересекающееся время.",
            ephemeral=True,
        )
        return

    booking_id = create_booking(
        user_id=interaction.user.id,
        username=str(interaction.user),
        creator_display_name=creator_display_name,
        pilot_id=pilot_id,
        flight_number=flight_number,
        board_number=board_number,
        dep_icao=dep_icao,
        arr_icao=arr_icao,
        departure_time=departure_dt,
        estimated_arrival_time=arrival_dt,
        source="discord",
        flight_phase=PHASE_BOOKED,
        fsa_route_id=route.get("fsa_route_id"),
    )

    booking = get_booking_by_id(booking_id)
    if booking:
        await send_booking_message(booking)

    await interaction.followup.send(
        "Бронь создана. Чтобы рейс не отменился как NO SHOW, подтверди вылет командой /depart_flight после запуска рейса.\n"
        f"Pilot ID: {pilot_id}\n"
        f"Рейс: {flight_number}\n"
        f"Борт: {board_number}\n"
        f"Маршрут: {dep_icao} → {arr_icao}\n"
        f"Вылет ({TIMEZONE_LABEL}): {format_display_datetime(departure_dt)}\n"
        f"Расчётное прибытие ({TIMEZONE_LABEL}): {format_display_datetime(arrival_dt)}\n"
        f"Создал: {creator_display_name}",
        ephemeral=True,
    )


@bot.tree.command(
    name="depart_flight",
    description="Подтвердить фактический вылет борта",
    guild=discord.Object(id=GUILD_ID),
)
@app_commands.describe(board_number="Номер борта")
async def depart_flight(interaction: discord.Interaction, board_number: str):
    await interaction.response.defer(ephemeral=True)

    board_number = normalize_code(board_number)
    booking = get_active_booking_by_board(board_number)

    if not booking:
        await interaction.followup.send(
            f"Для борта {board_number} нет активной брони.",
            ephemeral=True,
        )
        return

    if booking["user_id"] != interaction.user.id:
        await interaction.followup.send(
            "Подтвердить вылет может только тот, кто создал эту бронь.",
            ephemeral=True,
        )
        return

    now = utc_now()
    departure = parse_db_datetime(booking["departure_time"])
    if now < departure - timedelta(minutes=PREPARING_WINDOW_MINUTES):
        await interaction.followup.send(
            f"Пока рано подтверждать вылет. Можно примерно за {PREPARING_WINDOW_MINUTES} минут до планового времени.",
            ephemeral=True,
        )
        return

    if now > departure + timedelta(minutes=NO_SHOW_GRACE_MINUTES):
        await interaction.followup.send(
            "Время подтверждения вылета уже прошло. Рейс будет/уже был отменён как NO SHOW.",
            ephemeral=True,
        )
        return

    actor_name = get_member_display_name(interaction.user)
    mark_booking_departed(booking["id"], confirmed_by_name=actor_name, action_time=now)
    refreshed = get_booking_by_id(booking["id"])
    if refreshed:
        await update_booking_message(refreshed)

    await interaction.followup.send(
        f"Вылет борта {board_number} подтверждён. Статус обновлён: В полёте.",
        ephemeral=True,
    )


@bot.tree.command(
    name="return_flight",
    description="Подтвердить завершение рейса по борту",
    guild=discord.Object(id=GUILD_ID),
)
@app_commands.describe(board_number="Номер борта")
async def return_flight(interaction: discord.Interaction, board_number: str):
    await interaction.response.defer(ephemeral=True)

    board_number = normalize_code(board_number)
    booking = get_active_booking_by_board(board_number)

    if not booking:
        await interaction.followup.send(
            f"Для борта {board_number} нет активного рейса для завершения.",
            ephemeral=True,
        )
        return

    if booking["user_id"] != interaction.user.id:
        await interaction.followup.send(
            "Завершить рейс может только тот, кто создал эту бронь.",
            ephemeral=True,
        )
        return

    if not booking["departure_confirmed_at"]:
        await interaction.followup.send(
            "Сначала нужно подтвердить вылет через /depart_flight.",
            ephemeral=True,
        )
        return

    actor_name = get_member_display_name(interaction.user)
    mark_booking_arrived(
        booking["id"],
        confirmed_by_user_id=interaction.user.id,
        confirmed_by_name=actor_name,
        action_time=utc_now(),
    )
    refreshed = get_booking_by_id(booking["id"])
    if refreshed:
        await update_booking_message(refreshed)
    await delete_booking_message(booking["booking_message_id"])

    await interaction.followup.send(
        f"Рейс борта {board_number} завершён. Борт снова доступен для бронирования.",
        ephemeral=True,
    )


@bot.tree.command(
    name="cancel_flight",
    description="Отменить бронь по борту и времени вылета",
    guild=discord.Object(id=GUILD_ID),
)
@app_commands.describe(
    board_number="Номер борта",
    departure_time=f"Время вылета: YYYY-MM-DD HH:MM, MM-DD HH:MM или +45 ({TIMEZONE_LABEL})",
    reason="Причина отмены",
)
async def cancel_flight(interaction: discord.Interaction, board_number: str, departure_time: str, reason: str):
    await interaction.response.defer(ephemeral=True)

    board_number = normalize_code(board_number)
    reason = reason.strip()

    if not reason:
        await interaction.followup.send("Нужно указать причину отмены.", ephemeral=True)
        return

    try:
        departure_dt = parse_departure_input(departure_time)
    except ValueError:
        await interaction.followup.send(
            f"Неверный формат даты. Используй YYYY-MM-DD HH:MM, MM-DD HH:MM или +45. Всё время вводится в {TIMEZONE_LABEL}.",
            ephemeral=True,
        )
        return

    booking = get_booking_for_cancel(board_number, departure_dt)
    if not booking:
        await interaction.followup.send(
            f"Активная бронь для борта {board_number} с вылетом {format_display_datetime(departure_dt)} {TIMEZONE_LABEL} не найдена.",
            ephemeral=True,
        )
        return

    member = interaction.user
    is_creator = booking["user_id"] == interaction.user.id
    has_role_permission = isinstance(member, discord.Member) and has_cancel_role(member)

    if not is_creator and not has_role_permission:
        await interaction.followup.send(
            "Отменить бронь может только создатель или пользователь с ролью CEO / COO / COO executive.",
            ephemeral=True,
        )
        return

    actor_name = get_member_display_name(interaction.user)
    cancel_booking(
        booking["id"],
        cancelled_by_user_id=interaction.user.id,
        cancelled_by_name=actor_name,
        cancel_reason=reason,
        action_time=utc_now(),
        phase=PHASE_CANCELLED,
    )
    refreshed = get_booking_by_id(booking["id"])
    if refreshed:
        await update_booking_message(refreshed)
    await delete_booking_message(booking["booking_message_id"])

    await interaction.followup.send(
        f"Бронь борта {board_number} с вылетом {format_display_datetime(departure_dt)} {TIMEZONE_LABEL} отменена.\n"
        f"Причина: {reason}",
        ephemeral=True,
    )


@bot.tree.command(
    name="check_booking",
    description="Показать активные брони только тебе",
    guild=discord.Object(id=GUILD_ID),
)
async def check_booking(interaction: discord.Interaction):
    rows = get_active_bookings()

    if not rows:
        await interaction.response.send_message(
            f"Сейчас нет активных броней. Всё время отображается в {TIMEZONE_LABEL}.",
            ephemeral=True,
        )
        return

    embed = discord.Embed(title=f"Активные брони ({TIMEZONE_LABEL})")
    for row in rows[:25]:
        creator_name = row["creator_display_name"] or row["username"]
        phase = row["flight_phase"] or PHASE_BOOKED
        embed.add_field(
            name=f"{row['board_number']} | {row['flight_number']}",
            value=(
                f"Статус: {PHASE_TEXT.get(phase, phase)}\n"
                f"Источник: {row['source'] or 'discord'}\n"
                f"Pilot ID: {row['pilot_id']}\n"
                f"Маршрут: {row['dep_icao']} → {row['arr_icao']}\n"
                f"Вылет: {format_display_datetime(row['departure_time'])}\n"
                f"Прибытие: {format_display_datetime(row['estimated_arrival_time'])}\n"
                f"Создал: {creator_name}"
            ),
            inline=False,
        )

    if len(rows) > 25:
        embed.set_footer(text=f"Показаны первые 25 из {len(rows)} активных броней")

    await interaction.response.send_message(embed=embed, ephemeral=True)


@bot.tree.command(
    name="history_booking",
    description="Отправить Excel с историей всех броней",
    guild=discord.Object(id=GUILD_ID),
)
async def history_booking(interaction: discord.Interaction):
    await interaction.response.defer(ephemeral=True)
    xlsx_path = build_history_xlsx()
    filename = os.path.basename(xlsx_path)
    file = discord.File(xlsx_path, filename=filename)

    await interaction.followup.send(
        content="Готово. Вот Excel с историей всех броней, NO SHOW, статусами и маршрутами.",
        file=file,
        ephemeral=True,
    )

    try:
        os.remove(xlsx_path)
    except Exception:
        pass


@bot.tree.command(
    name="help",
    description="Показать все команды и возможности бота",
    guild=discord.Object(id=GUILD_ID),
)
async def help_command(interaction: discord.Interaction):
    embed = discord.Embed(
        title="Справка по боту бронирования",
        description=(
            f"Бот работает со временем в {TIMEZONE_LABEL}.\n"
            "Вылет можно вводить как YYYY-MM-DD HH:MM, MM-DD HH:MM или +45.\n"
            "Прибытие можно вводить как YYYY-MM-DD HH:MM, MM-DD HH:MM, HH:MM или длительность 1:30.\n"
            f"Если вылет не подтверждён через /depart_flight за {NO_SHOW_GRACE_MINUTES} минут после планового вылета, бронь отменяется как NO SHOW."
        ),
    )
    embed.add_field(name="/create_route", value="Создаёт или обновляет маршрут. Доступно только CEO / COO / COO executive.", inline=False)
    embed.add_field(name="/sync_fs_routes", value="Синхронизирует маршруты из FS Airlines, если задан FSA_API_KEY и FSA_VA_ID.", inline=False)
    embed.add_field(name="FS sync", value="Discord-бронь автоматически привяжется к FS Airlines, если пилот сам забронирует такой же рейс на сайте.", inline=False)
    embed.add_field(name="/show_route", value="Отправляет txt-файл со всеми маршрутами.", inline=False)
    embed.add_field(name="/search_route", value='Ищет маршруты. Если параметр не нужен, ставь "-".', inline=False)
    embed.add_field(name="/booking_flight", value="Создаёт бронь по Pilot ID, номеру рейса, борту, времени вылета и времени прибытия.", inline=False)
    embed.add_field(name="/depart_flight", value="Подтверждает фактический вылет. Без этого Discord-бронь станет NO SHOW через час после вылета.", inline=False)
    embed.add_field(name="/return_flight", value="Завершает рейс. Может только создатель брони.", inline=False)
    embed.add_field(name="/cancel_flight", value="Отменяет бронь. Нужна причина. Может создатель или роль CEO / COO / COO executive.", inline=False)
    embed.add_field(name="/check_booking", value="Показывает активные брони только тебе.", inline=False)
    embed.add_field(name="/history_booking", value="Отправляет Excel со всей историей броней, NO SHOW и маршрутами.", inline=False)
    embed.add_field(name="/my_brons", value="Показывает твои последние брони и их статусы.", inline=False)

    await interaction.response.send_message(embed=embed, ephemeral=True)


@bot.tree.command(
    name="my_brons",
    description="Показать мои последние брони",
    guild=discord.Object(id=GUILD_ID),
)
async def my_brons(interaction: discord.Interaction):
    rows = get_user_bookings(interaction.user.id)

    if not rows:
        await interaction.response.send_message("У тебя пока нет броней.", ephemeral=True)
        return

    embed = discord.Embed(title=f"Мои брони ({TIMEZONE_LABEL})")

    for row in rows:
        phase = row["flight_phase"] or PHASE_BOOKED
        actor_line = ""

        if row["status"] == "returned" and row["returned_by_name"]:
            actor_line = f"\nЗавершил: {row['returned_by_name']}"
        elif row["status"] == "cancelled" and row["cancelled_by_name"]:
            actor_line = f"\nОтменил: {row['cancelled_by_name']}"

        action_line = ""
        if row["action_time"]:
            action_line = f"\nВремя действия: {row['action_time']} UTC"

        cancel_reason_line = ""
        if row["status"] == "cancelled" and row["cancel_reason"]:
            cancel_reason_line = f"\nПричина отмены: {row['cancel_reason']}"

        embed.add_field(
            name=f"ID {row['id']} | {row['flight_number']} | {row['board_number']}",
            value=(
                f"Pilot ID: {row['pilot_id']}\n"
                f"Маршрут: {row['dep_icao']} → {row['arr_icao']}\n"
                f"Вылет: {format_display_datetime(row['departure_time'])}\n"
                f"Расчётное прибытие: {format_display_datetime(row['estimated_arrival_time'])}\n"
                f"Статус: {STATUS_TEXT.get(row['status'], row['status'])}\n"
                f"Этап: {PHASE_TEXT.get(phase, phase)}"
                f"{action_line}{actor_line}{cancel_reason_line}"
            ),
            inline=False,
        )

    await interaction.response.send_message(embed=embed, ephemeral=True)


if __name__ == "__main__":
    init_routes_file()
    init_db()
    bot.run(TOKEN)
