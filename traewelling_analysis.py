import json
import os
import sys
import traceback
import hashlib
from dotenv import load_dotenv

load_dotenv()
import sqlite3
import math
from pathlib import Path
try:
    from google import genai
    from google.genai import types
except ImportError:
    genai = None
    types = None
from zoneinfo import ZoneInfo
import numpy as np
import pandas as pd
import requests
import bisect
from time import sleep, time
from datetime import datetime, timedelta, timezone
from collections import Counter, defaultdict
from timezonefinder import TimezoneFinder
import reverse_geocoder as rgeo
import pycountry
import babel
import re
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import threading
from contextlib import contextmanager

# ==========================================
# GLOBALE VARIABLEN & THREAD-LOKALER KONTEXT
# ==========================================
tf = None
_USER_CTX = threading.local()
_INTERACTIVE_FILTER_CTX = threading.local()


def get_auth_user() -> str:
    return getattr(_USER_CTX, 'auth_user', "") or ""


def set_auth_user(val: str) -> None:
    _USER_CTX.auth_user = str(val or "").strip()


def get_followed_users() -> set:
    val = getattr(_USER_CTX, 'followed_users', None)
    return set(val) if val is not None else set()


def set_followed_users(val) -> None:
    _USER_CTX.followed_users = set(val) if val else set()


def get_followers_users() -> set:
    val = getattr(_USER_CTX, 'followers_users', None)
    return set(val) if val is not None else set()


def set_followers_users(val) -> None:
    _USER_CTX.followers_users = set(val) if val else set()


def get_trusted_users() -> set:
    val = getattr(_USER_CTX, 'trusted_users', None)
    return set(val) if val is not None else set()


def set_trusted_users(val) -> None:
    _USER_CTX.trusted_users = set(val) if val else set()


def get_remaining() -> str:
    val = getattr(_USER_CTX, 'remaining', None)
    return "Unbekannt" if val is None else str(val)


def set_remaining(val) -> None:
    _USER_CTX.remaining = "Unbekannt" if val is None else str(val)


def clear_user_context() -> None:
    _USER_CTX.auth_user = ""
    _USER_CTX.followed_users = set()
    _USER_CTX.followers_users = set()
    _USER_CTX.trusted_users = set()
    _USER_CTX.remaining = "Unbekannt"


@contextmanager
def user_auth_context(auth_user: str = "", followed=None, followers=None, trusted=None, remaining=None):
    prev_auth = getattr(_USER_CTX, 'auth_user', "")
    prev_followed = getattr(_USER_CTX, 'followed_users', None)
    prev_followers = getattr(_USER_CTX, 'followers_users', None)
    prev_trusted = getattr(_USER_CTX, 'trusted_users', None)
    prev_remaining = getattr(_USER_CTX, 'remaining', "Unbekannt")
    try:
        set_auth_user(auth_user)
        set_followed_users(followed)
        set_followers_users(followers)
        set_trusted_users(trusted)
        if remaining is not None:
            set_remaining(remaining)
        yield
    finally:
        _USER_CTX.auth_user = prev_auth
        _USER_CTX.followed_users = prev_followed
        _USER_CTX.followers_users = prev_followers
        _USER_CTX.trusted_users = prev_trusted
        _USER_CTX.remaining = prev_remaining


@contextmanager
def user_auth_context_from_db(conn: sqlite3.Connection, creator: str):
    followed = set()
    trusted = set()
    followers = set()
    if creator:
        cur = conn.cursor()
        cur.execute("SELECT followed_users, trusted_users, followers FROM user_login_data WHERE owner = ?", (creator,))
        row = cur.fetchone()
        if row:
            try:
                followed = set(json.loads(row[0])) if row[0] else set()
            except Exception:
                followed = set()
            try:
                trusted = set(json.loads(row[1])) if row[1] else set()
            except Exception:
                trusted = set()
            try:
                followers = set(json.loads(row[2])) if row[2] else set()
            except Exception:
                followers = set()
    with user_auth_context(auth_user=creator, followed=followed, followers=followers, trusted=trusted):
        yield


def get_export_dir(folder_type: str, creator_username: str | None = None) -> Path:
    safe_folder = os.path.basename(folder_type)
    owner = (creator_username or get_auth_user() or "").strip()
    if owner:
        safe_owner = os.path.basename(owner)
        path = Path('finished_exports') / safe_owner / safe_folder
    else:
        path = Path('finished_exports') / safe_folder
    path.mkdir(parents=True, exist_ok=True)
    return path


def __getattr__(name: str):
    if name == 'AUTH_USER':
        return get_auth_user()
    if name == 'FOLLOWED_USERS':
        return get_followed_users()
    if name == 'FOLLOWERS_USERS':
        return get_followers_users()
    if name == 'TRUSTED_USERS':
        return get_trusted_users()
    if name == 'remaining':
        return get_remaining()
    raise AttributeError(f"module '{__name__}' has no attribute '{name}'")


class _TraewellingAnalysisModule(sys.modules[__name__].__class__):
    def __getattr__(self, name):
        if name == 'AUTH_USER':
            return get_auth_user()
        if name == 'FOLLOWED_USERS':
            return get_followed_users()
        if name == 'FOLLOWERS_USERS':
            return get_followers_users()
        if name == 'TRUSTED_USERS':
            return get_trusted_users()
        if name == 'remaining':
            return get_remaining()
        raise AttributeError(f"module '{__name__}' has no attribute '{name}'")

    def __setattr__(self, name, value):
        if name == 'AUTH_USER':
            set_auth_user(value)
        elif name == 'FOLLOWED_USERS':
            set_followed_users(value)
        elif name == 'FOLLOWERS_USERS':
            set_followers_users(value)
        elif name == 'TRUSTED_USERS':
            set_trusted_users(value)
        elif name == 'remaining':
            set_remaining(value)
        else:
            super().__setattr__(name, value)


sys.modules[__name__].__class__ = _TraewellingAnalysisModule



TOKEN_REFRESH_LOCK = threading.Lock()
OAUTH_TOKEN_URL = 'https://traewelling.de/oauth/token'

class StopTaskException(Exception):
    """Spezifische Exception um einen laufenden Thread sicher abzubrechen, ohne die DB zu zerstören."""
    pass


def refresh_oauth_token(conn: sqlite3.Connection | None, username: str, force: bool = False) -> str | None:
    if not username:
        return None
    with TOKEN_REFRESH_LOCK:
        needs_close = False
        db_conn = conn
        if db_conn is None:
            db_conn = init_db()
            needs_close = True
        try:
            cur = db_conn.cursor()
            cur.execute("SELECT access_token, refresh_token, expires_at FROM user_login_data WHERE owner = ?", (username,))
            row = cur.fetchone()
            if not row:
                return None
            cur_access, cur_refresh, cur_expires = row[0], row[1], row[2]

            # Double-Check innerhalb des Locks:
            # Falls nicht force und expires_at vorhanden und expires_at - time() > 300,
            # wurde der Token bereits durch einen anderen Thread erneuert!
            if not force and cur_expires is not None:
                try:
                    if (float(cur_expires) - time()) > 300:
                        return cur_access
                except (ValueError, TypeError):
                    pass

            if not cur_refresh or not str(cur_refresh).strip():
                return None

            load_dotenv()
            client_id = os.getenv('CLIENT_ID')
            client_secret = os.getenv('CLIENT_SECRET')
            if not client_id or not client_secret:
                log_error_to_db(
                    username=username,
                    error_type="OAUTH_CONFIG_MISSING",
                    error_message="CLIENT_ID oder CLIENT_SECRET fehlt in der Umgebung (.env)",
                    context="refresh_oauth_token",
                    conn=db_conn
                )
                return None

            data = {
                'grant_type': 'refresh_token',
                'refresh_token': cur_refresh,
                'client_id': client_id,
                'client_secret': client_secret
            }
            headers = {
                'Accept': 'application/json',
                'User-Agent': 'TraewellingAnalysis_v11 tee_beutel'
            }

            try:
                resp = requests.post(OAUTH_TOKEN_URL, data=data, headers=headers, timeout=20)
            except Exception as e:
                log_error_to_db(
                    username=username,
                    error=e,
                    error_type="OAUTH_REFRESH_NETWORK_ERROR",
                    error_message=f"Netzwerkfehler beim Token-Refresh: {e}",
                    context="refresh_oauth_token",
                    conn=db_conn
                )
                return None

            if resp.status_code == 200:
                token_json = resp.json()
                new_access_token = token_json.get('access_token')
                new_refresh_token = token_json.get('refresh_token') or cur_refresh
                expires_in = token_json.get('expires_in')
                new_expires_at = (time() + float(expires_in)) if expires_in else None

                cur.execute("""
                    UPDATE user_login_data 
                    SET access_token = ?, refresh_token = ?, expires_at = ? 
                    WHERE owner = ?
                """, (new_access_token, new_refresh_token, new_expires_at, username))
                db_conn.commit()
                return new_access_token
            else:
                log_error_to_db(
                    username=username,
                    error_type=f"OAUTH_REFRESH_{resp.status_code}",
                    error_message=f"Token-Refresh fehlgeschlagen: {resp.text}",
                    context="refresh_oauth_token",
                    conn=db_conn
                )
                if resp.status_code in (400, 401):
                    cur.execute("UPDATE user_login_data SET refresh_token = NULL WHERE owner = ?", (username,))
                    db_conn.commit()
                return None
        finally:
            if needs_close:
                db_conn.close()


def get_valid_access_token(conn: sqlite3.Connection | None, username: str, min_validity_sec: int = 600) -> str | None:
    if not username:
        return None
    needs_close = False
    db_conn = conn
    if db_conn is None:
        db_conn = init_db()
        needs_close = True
    try:
        cur = db_conn.cursor()
        cur.execute("SELECT access_token, refresh_token, expires_at FROM user_login_data WHERE owner = ?", (username,))
        row = cur.fetchone()
        if not row:
            return None
        access_token, refresh_token, expires_at = row[0], row[1], row[2]

        if refresh_token and expires_at is not None:
            try:
                exp_ts = float(expires_at)
                if time() + min_validity_sec >= exp_ts:
                    refreshed = refresh_oauth_token(db_conn, username)
                    if refreshed:
                        return refreshed
                    if time() < exp_ts:
                        return access_token
                    return None
            except (ValueError, TypeError):
                pass
        return access_token or None
    finally:
        if needs_close:
            db_conn.close()


def traewelling_api_get(url: str, api_token: str, conn: sqlite3.Connection | None = None,
                        username: str | None = None, timeout: int = 20) -> tuple[requests.Response, str]:
    headers = {
        'accept': 'application/json',
        'Authorization': f'Bearer {api_token}',
        'User-Agent': 'TraewellingAnalysis_v11 tee_beutel'
    }
    resp = requests.get(url, headers=headers, timeout=timeout)
    if resp.status_code == 401:
        target_owner = username or get_auth_user()
        if target_owner:
            new_token = refresh_oauth_token(conn, target_owner, force=True)
            if new_token:
                headers['Authorization'] = f'Bearer {new_token}'
                retry_resp = requests.get(url, headers=headers, timeout=timeout)
                return retry_resp, new_token
    return resp, api_token


def _extract_stopover_fields(stopover: dict | None) -> tuple[int | None, int | None, str | None]:
    """Gibt (station_id, stopover_id, stop_name) für eine Träwelling StopoverResource zurück.
    Unterstützt sowohl das neue Format (mit verschachteltem 'station'-Objekt) als auch
    Legacy-Payloads und interne Hint-Dicts (ohne 'station'-Objekt)."""
    if not isinstance(stopover, dict):
        return None, None, None
    station = stopover.get('station') if isinstance(stopover.get('station'), dict) else None
    if station:
        station_id = station.get('id')
        stopover_id = stopover.get('stopoverId') or stopover.get('id')
        stop_name = station.get('name') or stopover.get('name')
    else:
        station_id = stopover.get('id')
        stopover_id = stopover.get('stopoverId')
        stop_name = stopover.get('name')
    return station_id, stopover_id, stop_name


#Debug-Funktionen
def reload_single_status(conn: sqlite3.Connection, api_token: str, status_id: int) -> tuple[bool, dict]:
    """Lädt einen einzelnen Status neu, berechnet alle Werte, korrigiert DB
    und gibt alle geänderten Spalten und Werte für das Popup zurück."""
    cursor = conn.cursor()

    # 1. Vorherige Werte für alle Spalten auslesen
    cursor.execute("PRAGMA table_info(journeys)")
    columns = [col[1] for col in cursor.fetchall()]

    cursor.execute(f"SELECT {', '.join(columns)} FROM journeys WHERE statusId = ?", (status_id,))
    old_row = cursor.fetchone()
    old_values = dict(zip(columns, old_row)) if old_row else {}

    # 2. Status von API laden
    resp, api_token = traewelling_api_get(f'https://traewelling.de/api/v1/status/{status_id}', api_token, conn=conn)
    if resp.status_code != 200:
        log_error_to_db(error_type=f"HTTP_{resp.status_code}", error_message=f"Status {status_id} lieferte HTTP {resp.status_code}", context=f"reload_single_status (status_id: {status_id})")
        return False, {}

    data = resp.json().get('data', {})
    if not data:
        return False, {}

    username = data.get('user', {}).get('username')
    user_id = data.get('user', {}).get('id')
    trip_id = data.get('checkin', {}).get('trip')

    # 3. Zwischenhalte laden & speichern
    inter_stations = {}
    if trip_id:
        inter_resp, api_token = traewelling_api_get(f"https://traewelling.de/api/v1/stopovers/{trip_id}", api_token, conn=conn)
        if inter_resp.status_code == 200:
            inter_data = inter_resp.json().get('data', {})
            if isinstance(inter_data, dict):
                inter_stations = inter_data
            elif isinstance(inter_data, list) and inter_data:
                inter_stations = {str(trip_id): inter_data}
            if inter_stations:
                save_trip_stopovers(conn, inter_stations)

    # 4. Polyline löschen (wichtig: nur gelöscht, nicht neu geladen)
    cursor.execute("DELETE FROM polylines WHERE statusId = ?", (status_id,))
    conn.commit()

    # 5. Haltestellen prüfen/laden (primär aus eingebetteten Station-Objekten)
    train_data = data.get('checkin') or {}
    origin = train_data.get('origin') or {}
    destination = train_data.get('destination') or {}
    origin_id, origin_stopover_id, origin_name_hint = _extract_stopover_fields(origin)
    destination_id, destination_stopover_id, dest_name_hint = _extract_stopover_fields(destination)

    embedded_station_objs = []
    for side_obj in (origin, destination):
        s_id, _, s_name = _extract_stopover_fields(side_obj)
        st_sub = side_obj.get('station')
        if isinstance(st_sub, dict) and s_id is not None:
            st_copy = dict(st_sub)
            st_copy['id'] = s_id
            if not st_copy.get('name') and s_name:
                st_copy['name'] = s_name
            embedded_station_objs.append(st_copy)
    if embedded_station_objs:
        upsert_stops_from_station_objects(conn, embedded_station_objs)

    origin_timezone, origin_name, origin_lat, origin_lon = get_or_fetch_stop_info(
        conn, api_token, origin_id, origin_name_hint
    )
    destination_timezone, destination_name, destination_lat, destination_lon = get_or_fetch_stop_info(
        conn, api_token, destination_id, dest_name_hint
    )

    # 6. Werte berechnen
    train_type_to_readable_dict = {
        'regional': 'Regionalzug', 'bus': 'Bus', 'ferry': 'Fähre',
        'national': 'Regionalzug', 'regionalExp': 'Fernverkehr',
        'nationalExpress': 'Fernverkehr', 'suburban': 'S-Bahn', 'subway': 'U-Bahn',
        'taxi': 'Taxi', 'tram': 'Tram', 'plane': 'Igitt ein Flugzeug'
    }

    body = data.get('body', '').replace('\n', ' ')
    body_mentions = json.dumps(data.get('bodyMentions', []), ensure_ascii=False)

    business = ''
    match data.get('business', ''):
        case 0:
            business = 'Privat'
        case 1:
            business = 'Geschäftlich'
        case 2:
            business = 'Arbeitsweg'

    visibility = data.get('visibility', '')
    likes = data.get('likes', 0)
    is_likeable = data.get('isLikable', False)
    hide_body = data.get('hide_body', '')
    moderation_notes = data.get('moderation_notes', '')
    lock_visibility = data.get('lock_visibility', '')
    created_at = data.get('createdAt', '')
    hafas_id = data.get('checkin', {}).get('hafasId')

    line_name = re.sub(r'\s*\(\d+\)', '', train_data.get('lineName', 'Unknown Line')).strip()
    operator_name = (train_data.get('operator') or {}).get('name', 'Unknown Operator')
    operator_id = (train_data.get('operator') or {}).get('id', None)
    client_name = (data.get('client') or {}).get('name', 'Unknown Client')
    client_id = (data.get('client') or {}).get('id', 0)

    journey_distance = train_data.get('distance', 0)
    line_number = train_data.get('number')
    route_color = train_data.get('routeColor')
    route_text_color = train_data.get('routeTextColor')

    given_train_type = train_type_to_readable_dict.get(train_data.get('category', None),
                                                       train_data.get('category', None))
    if re.match(r"^(REX|RE|RB|Stoptrein|FEX|Sprinter)", line_name) and given_train_type != 'Bus':
        train_type = 'Regionalzug'
    elif re.match(r"^(RS)", line_name):
        train_type = 'S-Bahn'
    else:
        train_type = given_train_type

    journey_points = train_data.get('points', 0)
    journey_number = train_data.get('journeyNumber')

    dist_straight_line = calculate_haversine(origin_lat, origin_lon, destination_lat, destination_lon)

    # Eigene Distanz zur Vorfahrt berechnen
    departure_planned = origin.get('departurePlanned', None)
    departure_from_realtime = origin.get('departureReal', None)
    departure_manual = train_data.get('manualDeparture', None)
    arrival_planned = destination.get('arrivalPlanned', None)
    arrival_from_realtime = destination.get('arrivalReal', None)
    arrival_manual = train_data.get('manualArrival', None)

    departure_final = (departure_manual or departure_from_realtime or departure_planned)
    arrival_final = (arrival_manual or arrival_from_realtime or arrival_planned)

    cursor.execute(
        "SELECT destinationId FROM journeys WHERE username = ? AND departureFinal < ? ORDER BY departureFinal DESC LIMIT 1",
        (username, departure_final or created_at))
    prev_row = cursor.fetchone()
    dist_to_prev = 0
    if prev_row:
        prev_dest_id = prev_row[0]
        cursor.execute("SELECT latitude, longitude FROM stops WHERE id = ?", (prev_dest_id,))
        p_lat_lon = cursor.fetchone()
        if p_lat_lon:
            dist_to_prev = calculate_haversine(p_lat_lon[0], p_lat_lon[1], origin_lat, origin_lon)

    realtime_availability = bool(departure_manual or arrival_manual or departure_from_realtime or arrival_from_realtime)
    realtime_from_dataprovider = bool(departure_from_realtime or arrival_from_realtime)

    dp_dt = datetime.fromisoformat(departure_planned) if departure_planned else None
    df_dt = datetime.fromisoformat(departure_final) if departure_final else None
    ap_dt = datetime.fromisoformat(arrival_planned) if arrival_planned else None
    af_dt = datetime.fromisoformat(arrival_final) if arrival_final else None

    departure_delay = int((df_dt - dp_dt).total_seconds() / 60) if df_dt and dp_dt else 0
    arrival_delay = int((af_dt - ap_dt).total_seconds() / 60) if af_dt and ap_dt else 0
    duration_planned = int((ap_dt - dp_dt).total_seconds() / 60) if ap_dt and dp_dt else 0
    duration_real = int((af_dt - df_dt).total_seconds() / 60) if af_dt and df_dt else 0
    time_delta = duration_real - duration_planned

    if not realtime_availability:
        departure_final = arrival_final = None

    event = (json.dumps(data.get('event'), ensure_ascii=False) if data.get('event') else None)

    # Tags verarbeiten
    vehicle_number = locomotive_class = wagon_class = price = travel_class = ticket = None
    passenger_rights = role = seat = social_status = train_utilization = wagon = None

    tags = data.get('tags', None)
    if tags:
        for tag in tags:
            match tag.get('key', None):
                case 'trwl:vehicle_number':
                    vehicle_number = tag.get('value', 'N/A')
                case 'trwl:journey_number':
                    journey_number = tag.get('value', 'N/A')
                case 'trwl:locomotive_class':
                    locomotive_class = tag.get('value', 'N/A')
                case 'trwl:ticket':
                    ticket = tag.get('value', 'N/A')
                case 'trwl:wagon_class':
                    wagon_class = tag.get('value', 'N/A')
                case "trwl:price":
                    price = tag.get('value', 'N/A')
                case "trwl:travel_class":
                    travel_class = tag.get('value', 'N/A')
                case 'trwl:passenger_rights':
                    passenger_rights = tag.get('value', 'N/A')
                case 'trwl:role':
                    role = tag.get('value', 'N/A')
                case 'trwl:seat':
                    seat = tag.get('value', 'N/A')
                case 'trwl:social_status':
                    social_status = tag.get('value', 'N/A')
                case 'trwl:train_utilization':
                    train_utilization = tag.get('value', 'N/A')
                case 'trwl:wagon':
                    wagon = tag.get('value', 'N/A')

        tracked_keys = {'trwl:vehicle_number', 'trwl:journey_number', 'trwl:locomotive_class',
                        'trwl:ticket', 'trwl:wagon_class', 'trwl:price', 'trwl:travel_class',
                        'trwl:passenger_rights', 'trwl:role', 'trwl:seat', 'trwl:social_status',
                        'trwl:train_utilization', 'trwl:wagon'}
        tags = [tag for tag in tags if tag.get('key') not in tracked_keys]
        tags = (json.dumps(tags, ensure_ascii=False) if tags else None)
    else:
        tags = None

    origin_platform_planned = origin.get('departurePlatformPlanned') or origin.get('arrivalPlatformPlanned')
    origin_platform_real = origin.get('departurePlatformReal') or origin.get('platform') or origin.get('arrivalPlatformReal')
    destination_platform_planned = destination.get('arrivalPlatformPlanned') or destination.get('departurePlatformPlanned')
    destination_platform_real = destination.get('arrivalPlatformReal') or destination.get('platform') or destination.get('departurePlatformReal')
    origin_cancelled = 1 if origin.get('cancelled') else 0
    destination_cancelled = 1 if destination.get('cancelled') else 0

    stopovers_norm = []
    if trip_id is not None:
        raw_trip_stops = inter_stations.get(str(trip_id)) or inter_stations.get(trip_id)
        if raw_trip_stops:
            stopovers_norm = _normalize_api_stopovers(raw_trip_stops)
        else:
            stopovers_norm = _load_trip_stopovers_normalized(cursor, int(trip_id))

    origin_stop_index, destination_stop_index, inter_stops, inter_stops_number = _resolve_stop_indices_and_inter_stops(
        stopovers_norm, origin, destination
    )

    # In Datenbank speichern
    cursor.execute(
        '''REPLACE INTO journeys(statusId, userId, username, body, bodyMentions, business, visibility, likes,
                                 isLikable, tripId, hafasId, lineName, operatorName, operatorId, distance,
                                 distanceStraightLine, distanceToPrevJourney, routeColor, routeTextColor, category,
                                 points, journeyNumber, clientId, clientName, originId, destinationId,
                                 originStopoverId, destinationStopoverId, originStopIndex, destinationStopIndex,
                                 originPlatformPlanned, originPlatformReal, destinationPlatformPlanned, destinationPlatformReal,
                                 originCancelled, destinationCancelled,
                                 lineNumber, moderationNotes, lockVisibility, hideBody, createdAt, departurePlanned,
                                 departureFromRealtime, departureManual, departureFinal, arrivalPlanned,
                                 arrivalFromRealtime, arrivalManual, arrivalFinal, realtimeAvailability,
                                 realtimeFromDataprovider, departureDelay, arrivalDelay, durationPlanned,
                                 durationReal, timeDelta, locomotiveClass, vehicleNumber, wagonClass, price,
                                 travelClass, ticket, passengerRights, role, seat, socialStatus, trainUtilization,
                                 wagon, tags, event, interStops, interStopsNumber)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                   ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                   ?, ?, ?, ?, ?, ?, ?, ?)''',
        (status_id, user_id, username, body, body_mentions, business, visibility, likes, is_likeable, trip_id,
         hafas_id, line_name, operator_name, operator_id, journey_distance, dist_straight_line, dist_to_prev,
         route_color, route_text_color, train_type, journey_points, journey_number, client_id, client_name,
         origin_id, destination_id,
         origin_stopover_id, destination_stopover_id, origin_stop_index, destination_stop_index,
         origin_platform_planned, origin_platform_real, destination_platform_planned, destination_platform_real,
         origin_cancelled, destination_cancelled,
         line_number, moderation_notes, lock_visibility, hide_body, created_at,
         departure_planned, departure_from_realtime, departure_manual, departure_final, arrival_planned,
         arrival_from_realtime, arrival_manual, arrival_final, realtime_availability, realtime_from_dataprovider,
         departure_delay, arrival_delay, duration_planned, duration_real, time_delta, locomotive_class,
         vehicle_number, wagon_class, price, travel_class, ticket, passenger_rights, role, seat, social_status,
         train_utilization, wagon, tags, event, inter_stops, inter_stops_number))

    # Folgefahrt aktualisieren
    cursor.execute(
        "SELECT statusId, originId FROM journeys WHERE username = ? AND departureFinal > ? ORDER BY departureFinal ASC LIMIT 1",
        (username, departure_final or created_at))
    next_row = cursor.fetchone()
    if next_row:
        next_status_id, next_origin_id = next_row[0], next_row[1]
        cursor.execute("SELECT latitude, longitude FROM stops WHERE id = ?", (next_origin_id,))
        n_lat_lon = cursor.fetchone()
        if n_lat_lon:
            new_dist_to_prev = calculate_haversine(destination_lat, destination_lon, n_lat_lon[0], n_lat_lon[1])
            cursor.execute("UPDATE journeys SET distanceToPrevJourney = ? WHERE statusId = ?",
                           (new_dist_to_prev, next_status_id))

    conn.commit()

    # 7. Alle neuen Werte auslesen und mit alten Werten vergleichen
    cursor.execute(f"SELECT {', '.join(columns)} FROM journeys WHERE statusId = ?", (status_id,))
    new_row = cursor.fetchone()
    new_values = dict(zip(columns, new_row)) if new_row else {}

    differences = {}
    for col in columns:
        old_val = old_values.get(col)
        new_val = new_values.get(col)
        if old_val != new_val:
            differences[col] = {'old': old_val, 'new': new_val}

    return True, differences

def get_date_suffix(start_date: str = '', end_date: str = '') -> str:
    """Generiert einen sauberen Dateinamen-Suffix abhängig vom gewählten Zeitraum."""
    s = start_date.strip().split('T')[0] if start_date else ''
    e = end_date.strip().split('T')[0] if end_date else ''
    if s and e:
        return f"_{s}_bis_{e}"
    if s:
        return f"_ab_{s}"
    if e:
        return f"_bis_{e}"
    return ""


def safe_log(callback, msg: str, replace: bool = False):
    """Ruft das übergebene Logging-Callback sicher auf."""
    if not callback:
        return
    try:
        callback(msg, replace=replace)
    except TypeError:
        callback(msg)


def fetch_paginated_users(api_token: str, start_url: str) -> set:
    users = set()
    url = start_url
    while url:
        try:
            resp, api_token = traewelling_api_get(url, api_token)
            resp.raise_for_status()
            data = resp.json()

            for item in data.get('data', []):
                # Dynamisches Auslesen (egal ob flach oder verschachtelt)
                username = None
                if isinstance(item, dict):
                    if 'username' in item:
                        username = item['username']
                    elif 'user' in item and isinstance(item['user'], dict) and 'username' in item['user']:
                        username = item['user']['username']
                elif isinstance(item, str):
                    username = item

                if username:
                    users.add(username)

            url = data.get('links', {}).get('next')
        except Exception as e:
            if isinstance(e, requests.exceptions.HTTPError) and e.response.status_code == 429:
                print("[API] Rate Limit (429) erreicht. Warte 30 Sekunden...")
                sleep(30)
            else:
                print(f"[API WARNUNG] Fehler beim Abrufen der Liste ({start_url}): {e}")
                log_error_to_db(username=None, error=e, context=f"fetch_paginated_users ({start_url})")
                break
    return users


def log_onto_traewelling(conn: sqlite3.Connection) -> str:
    api_token = os.getenv('TRAEWELLING_API_TOKEN', '').strip()
    if not api_token:
        token_path = Path.cwd() / '.api_token.txt'
        try:
            with open(token_path, 'r', encoding='utf-8') as token_file:
                api_token = token_file.read().strip()
        except FileNotFoundError:
            pass

    if not api_token or api_token == "Bitte hier deinen API-Token eintragen":
        raise ValueError('[FEHLER] Kein API Token in .env (TRAEWELLING_API_TOKEN) oder .api_token.txt gefunden.')

    print("\n" + "=" * 50)
    print("[LOGIN] Verbinde mit Träwelling...")

    repeat_bool = True
    while repeat_bool:
        login_response, api_token = traewelling_api_get('https://traewelling.de/api/v1/auth/user',
                                                        api_token, conn=conn)
        try:
            login_response.raise_for_status()
            login_json = login_response.json()

            set_remaining(login_response.headers.get('x-ratelimit-remaining'))
            username = login_json.get('data', {}).get('username', None)

            if username:
                set_auth_user(username)
                print(f"[LOGIN] ✅ Erfolgreich angemeldet als: {username}")
                print("=" * 50)
            repeat_bool = False
        except Exception as e:
            if isinstance(e, requests.exceptions.HTTPError) and e.response.status_code == 429:
                print('[API] Rate Limit erreicht. Warte 30 Sekunden beim Login...')
                sleep(30)
            else:
                raise PermissionError(
                    f'[FEHLER] Fehler bei der Authentifizierung! Ist der Token noch gültig?\nDetails: {e}')

    auth_u = get_auth_user()
    cursor = conn.cursor()
    cursor.execute("SELECT followed_users, trusted_users, followers, last_updated FROM user_login_data WHERE owner = ?",
                   (auth_u,))
    row = cursor.fetchone()

    needs_update = True
    if row:
        try:
            last_updated_dt = datetime.fromisoformat(row[3])
            if datetime.now() - last_updated_dt < timedelta(hours=24):
                set_followed_users(set(json.loads(row[0])) if row[0] else set())
                set_trusted_users(set(json.loads(row[1])) if row[1] else set())
                set_followers_users(set(json.loads(row[2])) if row[2] else set())
                needs_update = False
                print("[INFO] Sichtbarkeits-Rechte aus lokalem Cache geladen.")
        except Exception:
            pass

    if needs_update:
        print("[INFO] Aktualisiere Sichtbarkeits-Rechte (Follows/Followers/Trusted) von der API...")

        # Die korrekten Endpunkte gemäß API-Dokumentation
        trusted_set = fetch_paginated_users(api_token, 'https://traewelling.de/api/v1/user/self/trusted-by')
        followed_set = fetch_paginated_users(api_token, 'https://traewelling.de/api/v1/user/self/followings')
        followers_set = fetch_paginated_users(api_token, 'https://traewelling.de/api/v1/user/self/followers')
        set_trusted_users(trusted_set)
        set_followed_users(followed_set)
        set_followers_users(followers_set)

        now_iso = datetime.now().isoformat()
        cursor.execute(
            """INSERT INTO user_login_data (owner, followed_users, trusted_users, followers, last_updated, last_online)
               VALUES (?, ?, ?, ?, ?, ?)
               ON CONFLICT(owner) DO UPDATE SET
                   followed_users = excluded.followed_users,
                   trusted_users = excluded.trusted_users,
                   followers = excluded.followers,
                   last_updated = excluded.last_updated,
                   last_online = excluded.last_online""",
            (auth_u, json.dumps(list(get_followed_users())), json.dumps(list(get_trusted_users())),
             json.dumps(list(get_followers_users())), now_iso, now_iso))
        conn.commit()
        print("[INFO] ✅ Rechte erfolgreich aktualisiert.")

    return api_token


# ==========================================
# DATENBANK FUNKTIONEN (SQLITE)
# ==========================================

def init_db() -> sqlite3.Connection:
    path = Path.cwd() / 'traewelling.db'
    conn = sqlite3.connect(path, timeout=15.0)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA busy_timeout = 10000;")
    cursor = conn.cursor()

    cursor.execute('''CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY,
    username TEXT,
    displayname TEXT,
    bio TEXT,
    mastodonUrl TEXT,
    totalDistance INTEGER,
    totalDuration INTEGER,
    profilepicture TEXT,
    lastUpdated TEXT,
    highestPrivilege INTEGER,
    privilegeCheckpoints TEXT)''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS user_login_data (
    owner TEXT PRIMARY KEY,
    followed_users TEXT,
    trusted_users TEXT,
    followers TEXT,
    last_updated TEXT,
    access_token TEXT,
    refresh_token TEXT,
    expires_at REAL,
    last_online TEXT)''')

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN followers TEXT")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN access_token TEXT")
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN refresh_token TEXT")
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN expires_at REAL")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN excel_settings TEXT")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN gemini_api_key TEXT")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN ai_request_count INTEGER DEFAULT 0")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN ai_window_start TEXT")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN last_online TEXT")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE user_login_data ADD COLUMN recap_settings TEXT")
    except sqlite3.OperationalError:
        pass

    try:
        cursor.execute("ALTER TABLE users ADD COLUMN privilegeCheckpoints TEXT")
        cursor.execute("SELECT username, highestPrivilege FROM users")
        for u_name, h_priv in cursor.fetchall():
            if u_name and h_priv is not None:
                cursor.execute("SELECT MAX(statusId) FROM journeys WHERE username = ?", (u_name,))
                max_sid_row = cursor.fetchone()
                max_sid = max_sid_row[0] if max_sid_row and max_sid_row[0] else 0
                checkpoints = {str(lvl): max_sid for lvl in range(int(h_priv) + 1)}
                cursor.execute(
                    "UPDATE users SET privilegeCheckpoints = ? WHERE username = ?",
                    (json.dumps(checkpoints), u_name)
                )
    except sqlite3.OperationalError:
        pass

    cursor.execute('''CREATE TABLE IF NOT EXISTS stops (
                      id INTEGER PRIMARY KEY,
                      stopName TEXT,
                      latitude TEXT,
                      longitude TEXT,
                      timezone TEXT,
                      countryName TEXT,
                      admin1State TEXT,
                      admin2Dist TEXT,
                      city TEXT,
                      officialName TEXT,
                      countryCode TEXT
                      )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS journeys (
                      statusId INTEGER PRIMARY KEY,
                      userId INTEGER,
                      username TEXT,
                      body TEXT,
                      bodyMentions TEXT,
                      business TEXT,
                      visibility INTEGER,
                      likes INTEGER,
                      isLikable BOOLEAN,
                      tripId INTEGER,
                      hafasId TEXT,
                      category TEXT,
                      lineName TEXT,
                      lineNumber Text,
                      routeColor TEXT,
                      routeTextColor TEXT,
                      journeyNumber TEXT,
                      distance INTEGER,
                      distanceStraightLine INTEGER,
                      distanceToPrevJourney INTEGER,
                      departureDelay INTEGER,
                      arrivalDelay INTEGER,
                      durationPlanned INTEGER,
                      durationReal INTEGER,
                      timeDelta INTEGER,
                      points INTEGER,
                      departurePlanned TEXT,
                      departureFromRealtime TEXT,
                      departureManual TEXT,
                      departureFinal TEXT,
                      arrivalPlanned TEXT,
                      arrivalFromRealtime TEXT,
                      arrivalManual TEXT,
                      arrivalFinal TEXT,
                      realtimeAvailability BOOLEAN,
                      realtimeFromDataprovider BOOLEAN,
                      originId INTEGER,
                      destinationId INTEGER,
                      originStopoverId INTEGER,
                      destinationStopoverId INTEGER,
                      originStopIndex INTEGER,
                      destinationStopIndex INTEGER,
                      originPlatformPlanned TEXT,
                      originPlatformReal TEXT,
                      destinationPlatformPlanned TEXT,
                      destinationPlatformReal TEXT,
                      originCancelled BOOLEAN,
                      destinationCancelled BOOLEAN,
                      interStopsNumber INTEGER,
                      interStops TEXT,
                      operatorId INTEGER,
                      operatorName TEXT,
                      clientId INTEGER,
                      clientName TEXT,
                      event TEXT,
                      locomotiveClass TEXT,
                      vehicleNumber TEXT,
                      wagonClass TEXT,
                      price TEXT,
                      travelClass TEXT,
                      ticket TEXT,
                      passengerRights TEXT,
                      role TEXT,
                      seat TEXT,
                      socialStatus TEXT,
                      trainUtilization TEXT,
                      wagon TEXT,
                      tags TEXT,
                      moderationNotes TEXT,
                      lockVisibility BOOLEAN,
                      hideBody BOOLEAN,
                      createdAt TEXT,
                      FOREIGN KEY(userId) REFERENCES users(id),
                      FOREIGN KEY(destinationId) REFERENCES stops(id),
                      FOREIGN KEY(originId) REFERENCES stops(id))''')

    for col_def in (
        "originStopoverId INTEGER",
        "destinationStopoverId INTEGER",
        "originStopIndex INTEGER",
        "destinationStopIndex INTEGER",
        "originPlatformPlanned TEXT",
        "originPlatformReal TEXT",
        "destinationPlatformPlanned TEXT",
        "destinationPlatformReal TEXT",
        "originCancelled BOOLEAN",
        "destinationCancelled BOOLEAN",
    ):
        try:
            cursor.execute(f"ALTER TABLE journeys ADD COLUMN {col_def}")
        except sqlite3.OperationalError:
            pass

    cursor.execute('''CREATE TABLE IF NOT EXISTS trip_stopovers (
                      tripId INTEGER NOT NULL,
                      stopIndex INTEGER NOT NULL,
                      stopoverId INTEGER,
                      stationId INTEGER NOT NULL,
                      arrivalPlanned TEXT,
                      arrivalReal TEXT,
                      arrivalDelay INTEGER,
                      departurePlanned TEXT,
                      departureReal TEXT,
                      departureDelay INTEGER,
                      arrivalPlatformPlanned TEXT,
                      arrivalPlatformReal TEXT,
                      departurePlatformPlanned TEXT,
                      departurePlatformReal TEXT,
                      platform TEXT,
                      cancelled BOOLEAN DEFAULT 0,
                      PRIMARY KEY (tripId, stopIndex)
                      )''')
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_trip_stopovers_stationId ON trip_stopovers(stationId)''')
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_trip_stopovers_stopoverId ON trip_stopovers(stopoverId)''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS synced_trips (
                      tripId INTEGER PRIMARY KEY,
                      status TEXT NOT NULL,
                      stopCount INTEGER DEFAULT 0,
                      syncedAt TEXT NOT NULL
                      )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS polylines (statusId INTEGER PRIMARY KEY, geometry TEXT)''')
    try:
        cursor.execute("ALTER TABLE polylines ADD COLUMN estimatedSegments TEXT")
    except sqlite3.OperationalError:
        pass
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_journeys_username ON journeys(username)''')
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_journeys_dates ON journeys(arrivalFinal, departureFinal)''')
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_journeys_tripId ON journeys(tripId)''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS ai_chats (
        id TEXT PRIMARY KEY,
        owner TEXT,
        title TEXT,
        selected_users TEXT,
        start_date TEXT,
        end_date TEXT,
        created_at TEXT,
        updated_at TEXT
    )''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS ai_messages (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        chat_id TEXT,
        role TEXT,
        content TEXT,
        sql_query TEXT,
        row_count INTEGER,
        sql_result TEXT,
        created_at TEXT,
        FOREIGN KEY(chat_id) REFERENCES ai_chats(id) ON DELETE CASCADE
    )''')

    try:
        cursor.execute("ALTER TABLE ai_messages ADD COLUMN sql_result TEXT")
    except sqlite3.OperationalError:
        pass

    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_ai_chats_owner ON ai_chats(owner)''')
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_ai_messages_chat_id ON ai_messages(chat_id)''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS error_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        timestamp TEXT NOT NULL,
        username TEXT,
        error_type TEXT,
        error_message TEXT,
        traceback TEXT,
        context TEXT
    )''')
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_error_log_username ON error_log(username)''')
    cursor.execute('''CREATE INDEX IF NOT EXISTS idx_error_log_timestamp ON error_log(timestamp)''')

    cursor.execute('''CREATE TABLE IF NOT EXISTS download_telemetry (
        metric_key TEXT PRIMARY KEY,
        avg_sec_per_unit REAL NOT NULL,
        sample_count INTEGER DEFAULT 0,
        last_updated TEXT
    )''')

    conn.commit()
    return conn


def log_error_to_db(username: str | None = None,
                    error: Exception | str | None = None,
                    error_type: str | None = None,
                    error_message: str | None = None,
                    traceback_str: str | None = None,
                    context: str | None = None,
                    conn: sqlite3.Connection | None = None) -> int | None:
    """Protokolliert einen Fehler in die Tabelle 'error_log' in der SQLite-Datenbank.
    Arbeitet thread-sicher und isoliert, sodass ein Logging-Fehler niemals die aufrufende Anwendung crasht."""
    try:
        now_str = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

        # Fallback auf get_auth_user(), falls kein Username übergeben wurde
        if not username:
            username = get_auth_user()

        if isinstance(error, BaseException):
            if not error_type:
                error_type = type(error).__name__
            if not error_message:
                error_message = str(error)
            if not traceback_str:
                traceback_str = traceback.format_exc()
        elif isinstance(error, str):
            if not error_message:
                error_message = error
            if not error_type:
                error_type = "Error"

        if not error_type:
            error_type = "UnknownError"
        if not error_message:
            error_message = "Keine Fehlermeldung angegeben"

        # 1. Option: Falls eine bestehende Verbindung übergeben wurde, nutze diese direkt
        if conn is not None:
            try:
                cur = conn.cursor()
                cur.execute("""
                    CREATE TABLE IF NOT EXISTS error_log (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        timestamp TEXT NOT NULL,
                        username TEXT,
                        error_type TEXT,
                        error_message TEXT,
                        traceback TEXT,
                        context TEXT
                    )
                """)
                cur.execute("""
                    INSERT INTO error_log (timestamp, username, error_type, error_message, traceback, context)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (now_str, username, error_type, error_message, traceback_str, context))
                conn.commit()
                return cur.lastrowid
            except Exception:
                pass  # Fallback auf lokale Verbindung

        # 2. Option: Dedizierte Verbindung mit WAL & busy_timeout
        db_path = Path.cwd() / 'traewelling.db'
        with sqlite3.connect(db_path, timeout=15.0) as local_conn:
            local_conn.execute("PRAGMA journal_mode=WAL;")
            local_conn.execute("PRAGMA busy_timeout = 10000;")
            cur = local_conn.cursor()
            cur.execute("""
                CREATE TABLE IF NOT EXISTS error_log (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    timestamp TEXT NOT NULL,
                    username TEXT,
                    error_type TEXT,
                    error_message TEXT,
                    traceback TEXT,
                    context TEXT
                )
            """)
            cur.execute("""
                INSERT INTO error_log (timestamp, username, error_type, error_message, traceback, context)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (now_str, username, error_type, error_message, traceback_str, context))
            local_conn.commit()
            return cur.lastrowid
    except Exception as log_err:
        print(f"[ERROR_LOG_FAILURE] Fehler beim Schreiben ins Errorlog: {log_err}", file=sys.stderr)
        return None

log_error = log_error_to_db


def get_error_logs(limit: int = 100, username: str | None = None, conn: sqlite3.Connection | None = None) -> list[dict]:
    """Liest die neuesten Fehlereinträge aus der Tabelle error_log aus."""
    close_after = False
    if conn is None:
        db_path = Path.cwd() / 'traewelling.db'
        conn = sqlite3.connect(db_path, timeout=10.0)
        close_after = True

    try:
        cur = conn.cursor()
        query = "SELECT id, timestamp, username, error_type, error_message, traceback, context FROM error_log"
        params = []
        if username:
            query += " WHERE username = ?"
            params.append(username)
        query += " ORDER BY id DESC"
        if limit and limit > 0:
            query += f" LIMIT {int(limit)}"

        cur.execute(query, params)
        rows = cur.fetchall()
        result = []
        for r in rows:
            result.append({
                'id': r[0],
                'timestamp': r[1],
                'username': r[2],
                'error_type': r[3],
                'error_message': r[4],
                'traceback': r[5],
                'context': r[6]
            })
        return result
    except sqlite3.OperationalError:
        return []
    finally:
        if close_after:
            conn.close()


def clear_error_logs(username: str | None = None, conn: sqlite3.Connection | None = None) -> int:
    """Löscht Einträge aus der Tabelle error_log (optional gefiltert nach User)."""
    close_after = False
    if conn is None:
        db_path = Path.cwd() / 'traewelling.db'
        conn = sqlite3.connect(db_path, timeout=10.0)
        close_after = True

    try:
        cur = conn.cursor()
        if username:
            cur.execute("DELETE FROM error_log WHERE username = ?", (username,))
        else:
            cur.execute("DELETE FROM error_log")
        conn.commit()
        return cur.rowcount
    except sqlite3.OperationalError:
        return 0
    finally:
        if close_after:
            conn.close()


def get_privilege_level(username: str) -> int:
    auth_user = get_auth_user()
    if username == auth_user:
        return 3
    if username in get_trusted_users():
        return 2
    if username in get_followed_users():
        return 1
    return 0


def get_visibility_clause(username: str, table_prefix: str = "") -> str:
    auth_user = get_auth_user()
    if username == auth_user:
        return ""
    prefix = f"{table_prefix}." if table_prefix else ""
    allowed_visibilities = [0, 4]
    if username in get_followed_users():
        allowed_visibilities.append(2)
    if username in get_trusted_users():
        allowed_visibilities.append(5)
    return f" AND {prefix}visibility IN ({','.join(map(str, allowed_visibilities))})"


def get_shared_visibility_query(table_prefix: str = "") -> str:
    prefix = f"{table_prefix}." if table_prefix else ""
    auth_user = get_auth_user()
    trusted_users = get_trusted_users()
    followed_users = get_followed_users()
    auth_cond = f"{prefix}username = '{auth_user}'"
    trusted_list = ",".join(f"'{u}'" for u in trusted_users) if trusted_users else "NULL"
    followed_list = ",".join(f"'{u}'" for u in followed_users) if followed_users else "NULL"
    base_vis = f" AND ({auth_cond} OR ({prefix}username IN ({trusted_list}) AND {prefix}visibility IN (0, 4, 2, 5)) OR ({prefix}username IN ({followed_list}) AND {prefix}visibility IN (0, 4, 2)) OR ({prefix}visibility IN (0, 4)))"
    extra_sql = getattr(_INTERACTIVE_FILTER_CTX, 'sql_clause', '')
    if extra_sql:
        if prefix:
            extra_sql = re.sub(r'(?<!\.)\bstatusId\b', f'{prefix}statusId', extra_sql)
        base_vis += extra_sql
    return base_vis


def already_downloaded_in_db(conn: sqlite3.Connection, username: str, max_verified_status_id: int | None = None) -> pd.DataFrame:
    cols = (
        "statusId, tripId, body, visibility, "
        "departurePlanned, departureFromRealtime, departureManual, departureFinal, "
        "arrivalPlanned, arrivalFromRealtime, arrivalManual, arrivalFinal, "
        "originPlatformPlanned, originPlatformReal, "
        "destinationPlatformPlanned, destinationPlatformReal, "
        "originCancelled, destinationCancelled"
    )
    if max_verified_status_id is not None:
        return pd.read_sql(
            f'SELECT {cols} FROM journeys WHERE username = ? AND statusId <= ?',
            conn,
            params=(username, max_verified_status_id)
        )
    return pd.read_sql(f'SELECT {cols} FROM journeys WHERE username = ?', conn, params=(username,))


# ==========================================
# DOWNLOAD TELEMETRIE & RESTZEITSCHÄTZUNG
# ==========================================

DEFAULT_TELEMETRY = {
    'sec_per_stop': 0.45,
    'sec_per_inter_batch': 0.65,
    'sec_per_ride_calc': 0.008,
    'sec_per_polyline_batch': 0.75
}


def get_telemetry_metrics(conn: sqlite3.Connection) -> tuple[dict, int]:
    """Liest historische Telemetrie-Werte und die Gesamtzahl der Samples."""
    cursor = conn.cursor()
    cursor.execute("SELECT metric_key, avg_sec_per_unit, sample_count FROM download_telemetry")
    rows = cursor.fetchall()
    metrics = dict(DEFAULT_TELEMETRY)
    total_samples = 0
    for key, avg_val, count in rows:
        if key in metrics and avg_val and avg_val > 0:
            metrics[key] = float(avg_val)
        if count:
            total_samples += int(count)
    return metrics, total_samples


def update_download_telemetry(conn: sqlite3.Connection, metric_key: str, elapsed_active_sec: float, processed_units: int) -> None:
    """Aktualisiert Telemetrie mit EMA (alpha = 0.3)."""
    if processed_units < 1 or elapsed_active_sec <= 0:
        return
    try:
        observed_sec_per_unit = float(elapsed_active_sec) / float(processed_units)
        cursor = conn.cursor()
        cursor.execute("SELECT avg_sec_per_unit, sample_count FROM download_telemetry WHERE metric_key = ?", (metric_key,))
        row = cursor.fetchone()
        now_iso = datetime.now().isoformat()
        if not row or not row[1]:
            new_avg = observed_sec_per_unit
            new_count = 1
        else:
            old_avg = float(row[0])
            old_count = int(row[1])
            new_avg = (0.7 * old_avg) + (0.3 * observed_sec_per_unit)
            new_count = old_count + 1
        cursor.execute(
            "REPLACE INTO download_telemetry (metric_key, avg_sec_per_unit, sample_count, last_updated) VALUES (?, ?, ?, ?)",
            (metric_key, new_avg, new_count, now_iso)
        )
        conn.commit()
    except Exception as e:
        print(f"[WARNUNG] Fehler beim Aktualisieren von download_telemetry ({metric_key}): {e}")


def get_users_sync_overview(conn: sqlite3.Connection, creator: str, is_admin: bool = False) -> list[dict]:
    """
    Ermittelt für den Creator und all seine Freunde den letzten sichtbaren Status
    gemäß eigener Freigabeklasse (get_shared_visibility_query).
    Normale User (is_admin=False) sehen nur sich selbst und ihre Freunde aus user_login_data.
    Admins (is_admin=True) sehen zusätzlich alle Accounts mit Daten in users oder journeys.
    """
    with user_auth_context_from_db(conn, creator):
        cursor = conn.cursor()
        all_friends = set().union(get_followed_users(), get_trusted_users(), get_followers_users())

        # 2. Wenn Admin: zusätzlich alle Accounts mit Daten in der Datenbank (users und journeys)
        if is_admin:
            cursor.execute("""
                SELECT username FROM users WHERE username IS NOT NULL AND username != ''
                UNION
                SELECT DISTINCT username FROM journeys WHERE username IS NOT NULL AND username != ''
            """)
            for u_row in cursor.fetchall():
                if u_row[0]:
                    all_friends.add(u_row[0])

        all_friends.discard(creator)
        sorted_friends = sorted(list(all_friends), key=lambda s: s.lower())
        all_users = [creator] + sorted_friends

        # 3. Frage für alle diese User aus journeys das Ankunftsdatum des jeweils letzten gespeicherten Status (bis jetzt) ab
        vis_clause = get_shared_visibility_query()
        query = f"""
        SELECT username,
               MAX(CASE
                       WHEN datetime(COALESCE(arrivalFinal, arrivalPlanned, departureFinal, departurePlanned)) <= datetime('now')
                       THEN datetime(COALESCE(arrivalFinal, arrivalPlanned, departureFinal, departurePlanned)) || 'Z'
                       ELSE NULL
                   END) AS last_arrival,
               SUM(CASE
                       WHEN datetime(COALESCE(departureFinal, departurePlanned, arrivalFinal, arrivalPlanned)) > datetime('now')
                       THEN 1 ELSE 0
                   END) AS future_trip_count,
               COUNT(statusId) AS trip_count
        FROM journeys
        WHERE 1=1 {vis_clause}
        GROUP BY username
        """
        cursor.execute(query)
        user_stats = {}
        for uname, last_arr, future_cnt, count in cursor.fetchall():
            user_stats[uname] = {
                'last_arrival': last_arr,
                'future_trip_count': int(future_cnt or 0),
                'trip_count': int(count or 0)
            }

        # 4. & 5. Formatiere Ergebnisliste mit creator an 1. Stelle
        result = []
        for u in all_users:
            stats = user_stats.get(u, {'last_arrival': None, 'future_trip_count': 0, 'trip_count': 0})
            last_arr_raw = stats['last_arrival']
            german_date = None
            if last_arr_raw:
                try:
                    dt_utc = _parse_api_utc_dt(str(last_arr_raw))
                    if dt_utc is not None:
                        german_date = dt_utc.astimezone(ZoneInfo('Europe/Berlin')).strftime('%d.%m.%Y')
                except Exception:
                    german_date = None
                if not german_date:
                    try:
                        date_str = str(last_arr_raw).replace(' ', 'T').split('T')[0]
                        parts = date_str.split('-')
                        if len(parts) == 3:
                            german_date = f"{parts[2]}.{parts[1]}.{parts[0]}"
                    except Exception:
                        german_date = None

            result.append({
                'username': u,
                'is_self': (u == creator),
                'last_arrival_date': german_date,
                'last_arrival_iso': last_arr_raw,
                'trip_count': stats['trip_count'],
                'future_trip_count': stats['future_trip_count']
            })

        return result


# ==========================================
# DATENBESCHAFFUNG MIT HOCHZÄHLERN & COUNTDOWNS
# ==========================================

def _parse_api_utc_dt(iso_str) -> datetime | None:
    if not iso_str or not isinstance(iso_str, str):
        return None
    try:
        dt = datetime.fromisoformat(iso_str.strip().replace('Z', '+00:00'))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(timezone.utc)
    except Exception:
        return None


def _norm_snapshot_str(val) -> str:
    if val is None:
        return ''
    try:
        if pd.isna(val):
            return ''
    except Exception:
        pass
    return str(val)


def _norm_snapshot_ts(val) -> str:
    s = _norm_snapshot_str(val).strip()
    if not s:
        return ''
    dt = _parse_api_utc_dt(s)
    return dt.isoformat() if dt is not None else s


def _has_status_snapshot_changed(item: dict, snap: dict) -> bool:
    checkin = item.get('checkin') or {}
    origin = checkin.get('origin') or {}
    destination = checkin.get('destination') or {}

    new_trip = checkin.get('trip')
    old_trip_raw = snap.get('tripId')
    try:
        old_trip = None if (old_trip_raw is None or pd.isna(old_trip_raw)) else int(old_trip_raw)
    except (ValueError, TypeError):
        old_trip = None
    try:
        new_trip_int = None if new_trip is None else int(new_trip)
    except (ValueError, TypeError):
        new_trip_int = None
    if new_trip_int != old_trip:
        return True

    if (item.get('body') or '').replace('\n', ' ') != _norm_snapshot_str(snap.get('body')):
        return True
    if _norm_snapshot_str(item.get('visibility')) != _norm_snapshot_str(snap.get('visibility')):
        return True

    if _norm_snapshot_ts(origin.get('departurePlanned')) != _norm_snapshot_ts(snap.get('departurePlanned')):
        return True
    if _norm_snapshot_ts(origin.get('departureReal')) != _norm_snapshot_ts(snap.get('departureFromRealtime')):
        return True
    if _norm_snapshot_ts(checkin.get('manualDeparture')) != _norm_snapshot_ts(snap.get('departureManual')):
        return True
    if _norm_snapshot_ts(destination.get('arrivalPlanned')) != _norm_snapshot_ts(snap.get('arrivalPlanned')):
        return True
    if _norm_snapshot_ts(destination.get('arrivalReal')) != _norm_snapshot_ts(snap.get('arrivalFromRealtime')):
        return True
    if _norm_snapshot_ts(checkin.get('manualArrival')) != _norm_snapshot_ts(snap.get('arrivalManual')):
        return True

    orig_plat_plan = origin.get('departurePlatformPlanned') or origin.get('arrivalPlatformPlanned')
    orig_plat_real = origin.get('departurePlatformReal') or origin.get('platform') or origin.get('arrivalPlatformReal')
    dest_plat_plan = destination.get('arrivalPlatformPlanned') or destination.get('departurePlatformPlanned')
    dest_plat_real = destination.get('arrivalPlatformReal') or destination.get('platform') or destination.get('departurePlatformReal')

    if _norm_snapshot_str(orig_plat_plan) != _norm_snapshot_str(snap.get('originPlatformPlanned')):
        return True
    if _norm_snapshot_str(orig_plat_real) != _norm_snapshot_str(snap.get('originPlatformReal')):
        return True
    if _norm_snapshot_str(dest_plat_plan) != _norm_snapshot_str(snap.get('destinationPlatformPlanned')):
        return True
    if _norm_snapshot_str(dest_plat_real) != _norm_snapshot_str(snap.get('destinationPlatformReal')):
        return True

    orig_canc = 1 if origin.get('cancelled') else 0
    dest_canc = 1 if destination.get('cancelled') else 0
    try:
        old_oc = 1 if (snap.get('originCancelled') and not pd.isna(snap.get('originCancelled'))) else 0
    except Exception:
        old_oc = 0
    try:
        old_dc = 1 if (snap.get('destinationCancelled') and not pd.isna(snap.get('destinationCancelled'))) else 0
    except Exception:
        old_dc = 0
    if orig_canc != old_oc or dest_canc != old_dc:
        return True

    return False


def fetch_statuses_from_user(api_token, username, already_downloaded: pd.DataFrame | None = None,
                             log_callback=None, progress_callback=None,
                             on_statuses_callback=None) -> list:
    known_snapshots = {}
    if already_downloaded is None or 'statusId' not in already_downloaded.columns:
        already_ids = set()
    else:
        already_ids = set(already_downloaded['statusId'])
        if len(already_downloaded.columns) > 1:
            for row_dict in already_downloaded.to_dict(orient='records'):
                sid_val = row_dict.get('statusId')
                if sid_val is not None:
                    known_snapshots[sid_val] = row_dict

    current_user_data = []
    seen_collected_ids = set()
    number = 1
    rem_val = 60
    url = f'https://traewelling.de/api/v1/user/{username}/statuses'
    now_utc = datetime.now(timezone.utc)

    msg = f"[API] Hole Statusse für {username}..."
    print(msg)
    safe_log(log_callback, msg)

    while url is not None:
        try:
            travel_response, api_token = traewelling_api_get(url, api_token, username=username)
            rem_hdr = travel_response.headers.get('x-ratelimit-remaining')
            set_remaining(rem_hdr)
            if rem_hdr is not None:
                try:
                    rem_val = int(rem_hdr)
                except ValueError:
                    rem_val = 60
            travel_response.raise_for_status()
            travel_json = travel_response.json()
            travel_data = travel_json.get('data', [])
            if isinstance(travel_data, dict):
                travel_data = [travel_data]
            elif not isinstance(travel_data, list):
                travel_data = []
            url = travel_json.get('links', {}).get('next')

            if not travel_data:
                url = None

            past_ids_on_page = set()
            items_for_snippets = []

            for item in travel_data:
                if not isinstance(item, dict):
                    continue
                sid = item.get('id', None)
                checkin = item.get('checkin') or {}
                origin = checkin.get('origin') or {}
                destination = checkin.get('destination') or {}
                dep_str = (
                    checkin.get('manualDeparture')
                    or origin.get('departureReal')
                    or origin.get('departurePlanned')
                    or item.get('createdAt')
                )
                dep_dt = _parse_api_utc_dt(dep_str)
                is_future = bool(dep_dt is not None and dep_dt > now_utc)

                if not is_future and sid is not None:
                    past_ids_on_page.add(sid)

                if sid is None or sid not in already_ids:
                    if sid is None or sid not in seen_collected_ids:
                        if sid is not None:
                            seen_collected_ids.add(sid)
                        current_user_data.append(item)
                        items_for_snippets.append(item)
                else:
                    snap = known_snapshots.get(sid)
                    if snap is not None and sid not in seen_collected_ids:
                        arr_dt = _parse_api_utc_dt(
                            checkin.get('manualArrival')
                            or destination.get('arrivalReal')
                            or destination.get('arrivalPlanned')
                        ) or _parse_api_utc_dt(snap.get('arrivalFinal') or snap.get('arrivalPlanned'))
                        is_future_or_recent = is_future or (arr_dt is not None and arr_dt > (now_utc - timedelta(hours=2)))
                        if is_future_or_recent and _has_status_snapshot_changed(item, snap):
                            seen_collected_ids.add(sid)
                            current_user_data.append(item)
                            items_for_snippets.append(item)

            if on_statuses_callback and items_for_snippets:
                snippets = []
                for data in items_for_snippets:
                    if not isinstance(data, dict):
                        continue
                    body = (data.get('body') or '').strip()
                    if body:
                        checkin = data.get('checkin') or {}
                        origin = checkin.get('origin') or {}
                        destination = checkin.get('destination') or {}
                        dep_planned = origin.get('departurePlanned')
                        dep_final = checkin.get('manualDeparture') or origin.get('departureReal') or dep_planned
                        arr_planned = destination.get('arrivalPlanned')
                        arr_real = checkin.get('manualArrival') or destination.get('arrivalReal')
                        arr_final = arr_real or arr_planned
                        arrival_delay = None
                        if arr_planned and arr_real:
                            try:
                                t_real = datetime.fromisoformat(arr_real.replace('Z', '+00:00'))
                                t_plan = datetime.fromisoformat(arr_planned.replace('Z', '+00:00'))
                                arrival_delay = int((t_real - t_plan).total_seconds() / 60)
                            except Exception:
                                arrival_delay = None
                        snippets.append({
                            'statusId': data.get('id'),
                            'username': (data.get('user') or {}).get('username') or username,
                            'body': body,
                            'lineName': re.sub(r'\s*\(\d+\)', '', (checkin.get('lineName') or '')).strip(),
                            'category': checkin.get('category') or '',
                            'routeColor': checkin.get('routeColor') or '',
                            'origin': _extract_stopover_fields(origin)[2] or '',
                            'destination': _extract_stopover_fields(destination)[2] or '',
                            'distance_km': round((checkin.get('distance') or 0) / 1000.0, 1),
                            'departure': dep_final or data.get('createdAt') or '',
                            'arrival': arr_final or '',
                            'arrivalDelay': arrival_delay,
                            'likes': data.get('likes') or 0,
                            'liked': bool(data.get('liked', False)),
                            'isLikable': bool(data.get('isLikable', False))
                        })
                if snippets:
                    try:
                        on_statuses_callback(snippets)
                    except Exception as cb_err:
                        print(f"[WARN] on_statuses_callback Fehler: {cb_err}")

            # Erst abbrechen, wenn wir auf der Seite Vergangenheits-Fahrten erreicht haben
            # und alle diese Vergangenheits-Fahrten bereits in der Datenbank bekannt sind.
            if past_ids_on_page and past_ids_on_page.issubset(already_ids):
                url = None

            counter_msg = f'   📥 Statusse werden geladen: Seite {number} (Bisher {len(current_user_data)} geladen, Limit: {get_remaining()})'
            print(counter_msg)
            safe_log(log_callback, counter_msg, replace=(number > 1))

            if progress_callback:
                progress_callback({
                    'step_index': 1,
                    'step_name': 'Statusse sammeln',
                    'step_current': number,
                    'step_total': 0,
                    'step_detail': f"Seite {number} ({len(current_user_data)} Statusse geladen)",
                    'rate_limit_remaining': rem_val,
                    'rate_limit_max': max(500, rem_val),
                    'rate_limit_waiting': False,
                    'rate_limit_sleep_remaining': 0
                })

            number += 1
            
        except Exception as e:
            if isinstance(e, requests.exceptions.HTTPError) and e.response.status_code == 429:
                warn = '[API] Rate Limit (429) erreicht. Warte 30 Sekunden...'
                print(warn)
                safe_log(log_callback, warn)
                for sec_left in range(30, 0, -1):
                    if progress_callback:
                        progress_callback({
                            'step_index': 1,
                            'step_name': 'Statusse sammeln',
                            'step_current': number,
                            'step_total': 0,
                            'step_detail': f"Rate-Limit (HTTP 429) – Pausiere {sec_left} Sekunden...",
                            'rate_limit_remaining': 0,
                            'rate_limit_max': max(500, rem_val),
                            'rate_limit_waiting': True,
                            'rate_limit_sleep_remaining': sec_left
                        })
                    sleep(1)
            else:
                err = f'[FEHLER] Konnte Daten von {username} nicht abrufen: {e}'
                print(err)
                safe_log(log_callback, err)
                log_error_to_db(username=username, error=e, context=f"fetch_statuses_from_user ({username}, Seite {number})")
                url = None
                
    done_msg = f'   ✅ Insgesamt {len(current_user_data)} neue Statusse für {username} geladen.'
    print(done_msg)
    if len(current_user_data) > 0:
        safe_log(log_callback, done_msg)
    return current_user_data


def fetch_information_from_user(conn: sqlite3.Connection, api_token, username: str, highest_privilege: int = 0) -> str:
    user_info = {}
    time_of_download_start = datetime.now().isoformat()
    repeat_bool = True
    
    while repeat_bool:
        user_response, api_token = traewelling_api_get(f'https://traewelling.de/api/v1/user/{username}',
                                                      api_token, conn=conn, username=username)
        try:
            user_response.raise_for_status()
            user_json = user_response.json()
            user_info = user_json.get('data', {})
            username = user_info.get('username', '')
            repeat_bool = False
            set_remaining(user_response.headers.get('x-ratelimit-remaining'))
        except Exception as e:
            if isinstance(e, requests.exceptions.HTTPError) and e.response.status_code == 429:
                print('[API] Rate Limit erreicht. Warte 30 Sekunden...')
                sleep(30)
            else:
                repeat_bool = False
                print(f'[FEHLER] Profil {username} nicht gefunden.')
                log_error_to_db(username=username, error=e, context=f"fetch_information_from_user ({username})")

    user_id = user_info.get('id', None)
    if user_id is not None:
        cursor = conn.cursor()
        cursor.execute("SELECT username FROM users WHERE id = ?", (user_id,))
        existing_user = cursor.fetchone()

        if existing_user and existing_user[0] != username:
            old_username = existing_user[0]
            print(f"[MIGRATION] 🔄 Namensänderung: '{old_username}' -> '{username}'. Aktualisiere Historie...")
            cursor.execute("UPDATE journeys SET username = ? WHERE userId = ?", (username, user_id))
            cursor.execute("UPDATE user_login_data SET owner = ? WHERE owner = ?", (username, old_username))
            conn.commit()

        cursor.execute('''
            INSERT INTO users(id, username, displayName, bio, mastodonUrl, totalDistance, totalDuration, profilePicture, lastUpdated, highestPrivilege)
            VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                username = excluded.username,
                displayName = excluded.displayName,
                bio = excluded.bio,
                mastodonUrl = excluded.mastodonUrl,
                totalDistance = excluded.totalDistance,
                totalDuration = excluded.totalDuration,
                profilePicture = excluded.profilePicture,
                lastUpdated = excluded.lastUpdated,
                highestPrivilege = MAX(COALESCE(users.highestPrivilege, 0), excluded.highestPrivilege)
        ''', (user_id, username, user_info.get('displayName', None), user_info.get('bio', None),
              user_info.get('mastodonUrl', None), user_info.get('totalDistance', None),
              user_info.get('totalDuration', None), user_info.get('profilePicture', None),
              time_of_download_start, highest_privilege))
        conn.commit()

    return username


def _build_stop_geo_metadata_batch(coords: list[tuple[float, float]]) -> list[tuple]:
    global tf
    if not coords:
        return []
    if tf is None:
        tf = TimezoneFinder()
    sprich_deutsch = babel.Locale('de')
    geo_results_list = rgeo.search(coords, mode=1)
    results = []
    for (lat, lon), geo_results in zip(coords, geo_results_list):
        try:
            timezone = tf.timezone_at(lat=lat, lng=lon) or 'Europe/Berlin'
        except Exception:
            timezone = 'Europe/Berlin'

        country_code = geo_results.get('cc') or ''
        country_object = pycountry.countries.get(alpha_2=country_code) if country_code else None
        if country_object:
            country_flag = country_object.flag if hasattr(country_object, 'flag') else ""
            country_name = f'{sprich_deutsch.territories.get(country_object.alpha_2, country_object.name)} {country_flag}'
            admin1 = f'{geo_results.get("admin1")} {country_flag}'
            admin2 = f'{geo_results.get("admin2")} {country_flag}'
            city = geo_results.get('name')
            official_name = f'{getattr(country_object, "official_name", country_name)} {country_flag}'
        else:
            country_name = country_code or 'Unbekannt'
            admin1 = geo_results.get('admin1') or ''
            admin2 = geo_results.get('admin2') or ''
            city = geo_results.get('name')
            official_name = country_name

        results.append((timezone, country_name, admin1, admin2, city, official_name, country_code))
    return results


def upsert_stops_from_station_objects(conn: sqlite3.Connection, station_dicts: list[dict]) -> int:
    if not station_dicts:
        return 0

    unique_stations = {}
    for st in station_dicts:
        if not isinstance(st, dict):
            continue
        s_id = st.get('id')
        lat = st.get('latitude')
        lon = st.get('longitude')
        if s_id is None or lat is None or lon is None:
            continue
        if str(lat).strip().lower() in ('', 'none') or str(lon).strip().lower() in ('', 'none'):
            continue
        try:
            lat_f = float(lat)
            lon_f = float(lon)
            s_id_int = int(s_id)
        except (ValueError, TypeError):
            continue
        stop_name = str(st.get('name') or s_id_int).strip()
        unique_stations[s_id_int] = {
            'id': s_id_int,
            'name': stop_name,
            'latitude': lat,
            'longitude': lon,
            'lat_f': lat_f,
            'lon_f': lon_f,
        }

    if not unique_stations:
        return 0

    cursor = conn.cursor()
    station_ids = list(unique_stations.keys())
    existing_with_coords = set()
    for i in range(0, len(station_ids), 900):
        chunk = station_ids[i:i + 900]
        placeholders = ','.join(['?'] * len(chunk))
        cursor.execute(
            f"""SELECT id FROM stops
                WHERE id IN ({placeholders})
                  AND latitude IS NOT NULL AND longitude IS NOT NULL
                  AND TRIM(CAST(latitude AS TEXT)) NOT IN ('', 'None', 'none')
                  AND TRIM(CAST(longitude AS TEXT)) NOT IN ('', 'None', 'none')""",
            chunk
        )
        existing_with_coords.update(r[0] for r in cursor.fetchall())

    to_upsert = [st for sid, st in unique_stations.items() if sid not in existing_with_coords]
    if not to_upsert:
        return 0

    coords = [(st['lat_f'], st['lon_f']) for st in to_upsert]
    geo_meta_list = _build_stop_geo_metadata_batch(coords)

    rows_to_upsert = []
    for st, (tz, country_name, admin1, admin2, city, official_name, country_code) in zip(to_upsert, geo_meta_list):
        rows_to_upsert.append((
            st['id'], st['name'], st['latitude'], st['longitude'], tz,
            country_name, admin1, admin2, city, official_name, country_code
        ))

    cursor.executemany(
        '''INSERT INTO stops(id, stopName, latitude, longitude, timezone, countryName,
                             admin1State, admin2Dist, city, officialName, countryCode)
           VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
           ON CONFLICT(id) DO UPDATE SET
               stopName = excluded.stopName,
               latitude = excluded.latitude,
               longitude = excluded.longitude,
               timezone = excluded.timezone,
               countryName = excluded.countryName,
               admin1State = excluded.admin1State,
               admin2Dist = excluded.admin2Dist,
               city = excluded.city,
               officialName = excluded.officialName,
               countryCode = excluded.countryCode''',
        rows_to_upsert
    )
    conn.commit()
    return len(rows_to_upsert)


def _calc_delay_minutes(planned_str: str | None, real_str: str | None) -> int | None:
    if not planned_str or not real_str:
        return None
    try:
        p_dt = datetime.fromisoformat(planned_str.replace('Z', '+00:00'))
        r_dt = datetime.fromisoformat(real_str.replace('Z', '+00:00'))
        return int((r_dt - p_dt).total_seconds() / 60)
    except Exception:
        return None


def save_trip_stopovers(conn: sqlite3.Connection, stopovers_by_trip_id: dict,
                        requested_trip_ids: list | set | None = None) -> None:
    if not stopovers_by_trip_id and not requested_trip_ids:
        return

    stopovers_by_trip_id = stopovers_by_trip_id or {}
    cursor = conn.cursor()
    now_iso = datetime.now().isoformat()
    station_dicts = []
    parsed_trips = []
    processed_trip_ids = set()

    for raw_trip_id, raw_stops in stopovers_by_trip_id.items():
        if raw_trip_id is None or str(raw_trip_id).strip().lower() in ('', 'none'):
            continue
        try:
            trip_id = int(raw_trip_id)
        except (ValueError, TypeError):
            continue

        processed_trip_ids.add(trip_id)
        stop_list = raw_stops if isinstance(raw_stops, list) else []
        stopover_rows = []
        for stop_idx, st in enumerate(stop_list):
            if not isinstance(st, dict):
                continue
            station_id, stopover_id, stop_name = _extract_stopover_fields(st)
            if station_id is None:
                continue

            st_station = st.get('station') if isinstance(st.get('station'), dict) else None
            if st_station:
                st_copy = dict(st_station)
                st_copy['id'] = station_id
                if not st_copy.get('name') and stop_name:
                    st_copy['name'] = stop_name
                station_dicts.append(st_copy)
            elif st.get('latitude') is not None and st.get('longitude') is not None:
                station_dicts.append({
                    'id': station_id,
                    'name': stop_name,
                    'latitude': st.get('latitude'),
                    'longitude': st.get('longitude'),
                })

            arr_planned = st.get('arrivalPlanned')
            arr_real = st.get('arrivalReal')
            dep_planned = st.get('departurePlanned')
            dep_real = st.get('departureReal')

            stopover_rows.append((
                trip_id,
                stop_idx,
                stopover_id,
                station_id,
                arr_planned,
                arr_real,
                _calc_delay_minutes(arr_planned, arr_real),
                dep_planned,
                dep_real,
                _calc_delay_minutes(dep_planned, dep_real),
                st.get('arrivalPlatformPlanned'),
                st.get('arrivalPlatformReal'),
                st.get('departurePlatformPlanned'),
                st.get('departurePlatformReal'),
                st.get('platform'),
                1 if st.get('cancelled') else 0
            ))

        parsed_trips.append((trip_id, stopover_rows))

    # FK-Konsistenz: Haltestellen zuerst anlegen/anreichern, bevor trip_stopovers eingefügt wird
    if station_dicts:
        upsert_stops_from_station_objects(conn, station_dicts)

    synced_rows = []
    for trip_id, stopover_rows in parsed_trips:
        cursor.execute("DELETE FROM trip_stopovers WHERE tripId = ?", (trip_id,))
        if stopover_rows:
            cursor.executemany(
                '''INSERT INTO trip_stopovers(
                       tripId, stopIndex, stopoverId, stationId,
                       arrivalPlanned, arrivalReal, arrivalDelay,
                       departurePlanned, departureReal, departureDelay,
                       arrivalPlatformPlanned, arrivalPlatformReal,
                       departurePlatformPlanned, departurePlatformReal,
                       platform, cancelled
                   ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)''',
                stopover_rows
            )

        status_str = 'ok' if stopover_rows else 'empty'
        synced_rows.append((trip_id, status_str, len(stopover_rows), now_iso))

    if requested_trip_ids:
        for raw_req_id in requested_trip_ids:
            if raw_req_id is None or str(raw_req_id).strip().lower() in ('', 'none'):
                continue
            try:
                req_tid = int(raw_req_id)
            except (ValueError, TypeError):
                continue
            if req_tid not in processed_trip_ids:
                processed_trip_ids.add(req_tid)
                synced_rows.append((req_tid, 'empty', 0, now_iso))

    if synced_rows:
        cursor.executemany(
            '''INSERT INTO synced_trips(tripId, status, stopCount, syncedAt)
               VALUES (?, ?, ?, ?)
               ON CONFLICT(tripId) DO UPDATE SET
                   status = excluded.status,
                   stopCount = excluded.stopCount,
                   syncedAt = excluded.syncedAt''',
            synced_rows
        )

    if processed_trip_ids:
        trip_id_list = list(processed_trip_ids)
        for i in range(0, len(trip_id_list), 900):
            chunk = trip_id_list[i:i + 900]
            placeholders = ','.join(['?'] * len(chunk))
            cursor.execute(
                f"UPDATE polylines SET estimatedSegments = NULL WHERE estimatedSegments IS NOT NULL AND statusId IN (SELECT statusId FROM journeys WHERE tripId IN ({placeholders}))",
                chunk
            )

    conn.commit()


def _normalize_api_stopovers(raw_stops: list[dict]) -> list[dict]:
    norm = []
    for idx, st in enumerate(raw_stops or []):
        if not isinstance(st, dict):
            continue
        station_id, stopover_id, stop_name = _extract_stopover_fields(st)
        stop_name = stop_name or (str(station_id) if station_id is not None else '')
        norm.append({
            'stopIndex': idx,
            'stopoverId': stopover_id,
            'stationId': station_id,
            'stopName': stop_name,
            'departurePlanned': st.get('departurePlanned'),
            'arrivalPlanned': st.get('arrivalPlanned'),
        })
    return norm


def _load_trip_stopovers_normalized(cursor: sqlite3.Cursor, trip_id: int) -> list[dict]:
    cursor.execute(
        '''SELECT ts.stopIndex, ts.stopoverId, ts.stationId,
                  COALESCE(s.stopName, CAST(ts.stationId AS TEXT)) AS stopName,
                  ts.departurePlanned, ts.arrivalPlanned
           FROM trip_stopovers ts
           LEFT JOIN stops s ON ts.stationId = s.id
           WHERE ts.tripId = ?
           ORDER BY ts.stopIndex ASC''',
        (trip_id,)
    )
    return [
        {
            'stopIndex': row[0],
            'stopoverId': row[1],
            'stationId': row[2],
            'stopName': row[3],
            'departurePlanned': row[4],
            'arrivalPlanned': row[5],
        }
        for row in cursor.fetchall()
    ]


def _resolve_stop_indices_and_inter_stops(stopovers_norm: list[dict], origin: dict, destination: dict) -> tuple[int | None, int | None, str | None, int | None]:
    if not stopovers_norm:
        return None, None, None, None

    origin_id, origin_stopover_id, _ = _extract_stopover_fields(origin)
    dest_id, dest_stopover_id, _ = _extract_stopover_fields(destination)
    origin_dep_planned = origin.get('departurePlanned')
    origin_arr_planned = origin.get('arrivalPlanned')
    dest_arr_planned = destination.get('arrivalPlanned')
    dest_dep_planned = destination.get('departurePlanned')

    origin_pos = None
    if origin_stopover_id is not None:
        for pos, s in enumerate(stopovers_norm):
            if s.get('stopoverId') == origin_stopover_id:
                origin_pos = pos
                break
    if origin_pos is None and origin_id is not None:
        if origin_dep_planned or origin_arr_planned:
            for pos, s in enumerate(stopovers_norm):
                if s.get('stationId') == origin_id and (
                    (origin_dep_planned and s.get('departurePlanned') == origin_dep_planned)
                    or (origin_arr_planned and s.get('arrivalPlanned') == origin_arr_planned)
                ):
                    origin_pos = pos
                    break
        if origin_pos is None:
            for pos, s in enumerate(stopovers_norm):
                if s.get('stationId') == origin_id:
                    origin_pos = pos
                    break

    start_search = (origin_pos + 1) if origin_pos is not None else 0
    dest_pos = None
    if dest_stopover_id is not None:
        for pos in range(start_search, len(stopovers_norm)):
            if stopovers_norm[pos].get('stopoverId') == dest_stopover_id:
                dest_pos = pos
                break
        if dest_pos is None and origin_pos is not None:
            for pos, s in enumerate(stopovers_norm):
                if s.get('stopoverId') == dest_stopover_id:
                    dest_pos = pos
                    break
    if dest_pos is None and dest_id is not None:
        if dest_arr_planned or dest_dep_planned:
            for pos in range(start_search, len(stopovers_norm)):
                s = stopovers_norm[pos]
                if s.get('stationId') == dest_id and (
                    (dest_arr_planned and s.get('arrivalPlanned') == dest_arr_planned)
                    or (dest_dep_planned and s.get('departurePlanned') == dest_dep_planned)
                ):
                    dest_pos = pos
                    break
        if dest_pos is None:
            for pos in range(start_search, len(stopovers_norm)):
                if stopovers_norm[pos].get('stationId') == dest_id:
                    dest_pos = pos
                    break

    origin_stop_index = stopovers_norm[origin_pos]['stopIndex'] if origin_pos is not None else None
    dest_stop_index = stopovers_norm[dest_pos]['stopIndex'] if dest_pos is not None else None

    if origin_pos is not None and dest_pos is not None and dest_pos > origin_pos:
        inter_stops_number = dest_pos - origin_pos - 1
        inter_stops = json.dumps(
            [s['stopName'] for s in stopovers_norm[origin_pos + 1:dest_pos]],
            ensure_ascii=False
        )
    else:
        inter_stops_number = None
        inter_stops = None

    return origin_stop_index, dest_stop_index, inter_stops, inter_stops_number


def _parse_iso_dt_safe(val: str | None) -> datetime | None:
    if not val or not isinstance(val, str):
        return None
    try:
        return datetime.fromisoformat(val.replace('Z', '+00:00'))
    except Exception:
        return None


def sync_journeys_from_trip_stopovers(conn: sqlite3.Connection, trip_ids: list[int]) -> int:
    if not trip_ids:
        return 0

    unique_trip_ids = []
    seen_tids = set()
    for raw_tid in trip_ids:
        if raw_tid is None:
            continue
        try:
            tid_int = int(raw_tid)
        except (ValueError, TypeError):
            continue
        if tid_int not in seen_tids:
            seen_tids.add(tid_int)
            unique_trip_ids.append(tid_int)

    if not unique_trip_ids:
        return 0

    cursor = conn.cursor()
    updated_count = 0

    for tid in unique_trip_ids:
        cursor.execute(
            '''SELECT ts.stopIndex, ts.stopoverId, ts.stationId,
                      COALESCE(s.stopName, CAST(ts.stationId AS TEXT)) AS stopName,
                      ts.arrivalPlanned, ts.arrivalReal,
                      ts.departurePlanned, ts.departureReal,
                      ts.arrivalPlatformPlanned, ts.arrivalPlatformReal,
                      ts.departurePlatformPlanned, ts.departurePlatformReal,
                      ts.platform, ts.cancelled
               FROM trip_stopovers ts
               LEFT JOIN stops s ON ts.stationId = s.id
               WHERE ts.tripId = ?
               ORDER BY ts.stopIndex ASC''',
            (tid,)
        )
        so_rows = cursor.fetchall()
        if not so_rows:
            continue

        stopovers_norm = []
        stopover_by_idx = {}
        for r in so_rows:
            so_dict = {
                'stopIndex': r[0],
                'stopoverId': r[1],
                'stationId': r[2],
                'stopName': r[3],
                'arrivalPlanned': r[4],
                'arrivalReal': r[5],
                'departurePlanned': r[6],
                'departureReal': r[7],
                'arrivalPlatformPlanned': r[8],
                'arrivalPlatformReal': r[9],
                'departurePlatformPlanned': r[10],
                'departurePlatformReal': r[11],
                'platform': r[12],
                'cancelled': r[13],
            }
            stopovers_norm.append(so_dict)
            stopover_by_idx[r[0]] = so_dict

        cursor.execute(
            '''SELECT statusId, originId, destinationId,
                      originStopoverId, destinationStopoverId,
                      originStopIndex, destinationStopIndex,
                      originPlatformPlanned, originPlatformReal,
                      destinationPlatformPlanned, destinationPlatformReal,
                      originCancelled, destinationCancelled,
                      interStops, interStopsNumber,
                      departurePlanned, departureFromRealtime, departureManual,
                      arrivalPlanned, arrivalFromRealtime, arrivalManual
               FROM journeys
               WHERE tripId = ?''',
            (tid,)
        )
        j_rows = cursor.fetchall()
        for jr in j_rows:
            (status_id, origin_id, dest_id,
             orig_so_id, dest_so_id,
             old_orig_idx, old_dest_idx,
             old_op_plan, old_op_real,
             old_dp_plan, old_dp_real,
             old_o_can, old_d_can,
             old_inter_stops, old_inter_num,
             dep_planned, old_dep_rt, dep_manual,
             arr_planned, old_arr_rt, arr_manual) = jr

            origin_hint = {
                'id': origin_id,
                'stopoverId': orig_so_id,
                'departurePlanned': dep_planned,
            }
            dest_hint = {
                'id': dest_id,
                'stopoverId': dest_so_id,
                'arrivalPlanned': arr_planned,
            }

            orig_idx, dest_idx, inter_stops, inter_stops_num = _resolve_stop_indices_and_inter_stops(
                stopovers_norm, origin_hint, dest_hint
            )

            if orig_idx is None and old_orig_idx in stopover_by_idx:
                orig_idx = old_orig_idx
            if dest_idx is None and old_dest_idx in stopover_by_idx:
                dest_idx = old_dest_idx

            if (inter_stops is None and orig_idx is not None and dest_idx is not None
                    and dest_idx > orig_idx):
                pos_by_idx = {s['stopIndex']: pos for pos, s in enumerate(stopovers_norm)}
                if orig_idx in pos_by_idx and dest_idx in pos_by_idx:
                    p0, p1 = pos_by_idx[orig_idx], pos_by_idx[dest_idx]
                    if p1 > p0:
                        inter_stops_num = p1 - p0 - 1
                        inter_stops = json.dumps(
                            [s['stopName'] for s in stopovers_norm[p0 + 1:p1]],
                            ensure_ascii=False
                        )

            origin_so = stopover_by_idx.get(orig_idx)
            dest_so = stopover_by_idx.get(dest_idx)

            if origin_so is not None:
                new_orig_so_id = origin_so['stopoverId'] if origin_so['stopoverId'] is not None else orig_so_id
                new_op_plan = origin_so['departurePlatformPlanned'] or origin_so['arrivalPlatformPlanned']
                new_op_real = origin_so['departurePlatformReal'] or origin_so['platform'] or origin_so['arrivalPlatformReal']
                new_o_can = 1 if origin_so['cancelled'] else 0
                new_dep_rt = origin_so['departureReal']
            else:
                new_orig_so_id = orig_so_id
                new_op_plan = old_op_plan
                new_op_real = old_op_real
                new_o_can = old_o_can
                new_dep_rt = old_dep_rt

            if dest_so is not None:
                new_dest_so_id = dest_so['stopoverId'] if dest_so['stopoverId'] is not None else dest_so_id
                new_dp_plan = dest_so['arrivalPlatformPlanned'] or dest_so['departurePlatformPlanned']
                new_dp_real = dest_so['arrivalPlatformReal'] or dest_so['platform'] or dest_so['departurePlatformReal']
                new_d_can = 1 if dest_so['cancelled'] else 0
                new_arr_rt = dest_so['arrivalReal']
            else:
                new_dest_so_id = dest_so_id
                new_dp_plan = old_dp_plan
                new_dp_real = old_dp_real
                new_d_can = old_d_can
                new_arr_rt = old_arr_rt

            if inter_stops is None:
                inter_stops = old_inter_stops
                inter_stops_num = old_inter_num

            departure_final = (dep_manual or new_dep_rt or dep_planned)
            arrival_final = (arr_manual or new_arr_rt or arr_planned)
            realtime_availability = bool(dep_manual or arr_manual or new_dep_rt or new_arr_rt)
            realtime_from_dataprovider = bool(new_dep_rt or new_arr_rt)

            dp_dt = _parse_iso_dt_safe(dep_planned)
            df_dt = _parse_iso_dt_safe(departure_final)
            ap_dt = _parse_iso_dt_safe(arr_planned)
            af_dt = _parse_iso_dt_safe(arrival_final)

            departure_delay = int((df_dt - dp_dt).total_seconds() / 60) if df_dt and dp_dt else 0
            arrival_delay = int((af_dt - ap_dt).total_seconds() / 60) if af_dt and ap_dt else 0
            duration_planned = int((ap_dt - dp_dt).total_seconds() / 60) if ap_dt and dp_dt else 0
            duration_real = int((af_dt - df_dt).total_seconds() / 60) if af_dt and df_dt else 0
            time_delta = duration_real - duration_planned

            if not realtime_availability:
                departure_final = None
                arrival_final = None

            cursor.execute(
                '''UPDATE journeys
                   SET originStopoverId = ?,
                       destinationStopoverId = ?,
                       originStopIndex = ?,
                       destinationStopIndex = ?,
                       originPlatformPlanned = ?,
                       originPlatformReal = ?,
                       destinationPlatformPlanned = ?,
                       destinationPlatformReal = ?,
                       originCancelled = ?,
                       destinationCancelled = ?,
                       interStops = ?,
                       interStopsNumber = ?,
                       departureFromRealtime = ?,
                       arrivalFromRealtime = ?,
                       departureFinal = ?,
                       arrivalFinal = ?,
                       realtimeAvailability = ?,
                       realtimeFromDataprovider = ?,
                       departureDelay = ?,
                       arrivalDelay = ?,
                       durationReal = ?,
                       timeDelta = ?
                   WHERE statusId = ?''',
                (
                    new_orig_so_id, new_dest_so_id,
                    orig_idx, dest_idx,
                    new_op_plan, new_op_real,
                    new_dp_plan, new_dp_real,
                    new_o_can, new_d_can,
                    inter_stops, inter_stops_num,
                    new_dep_rt, new_arr_rt,
                    departure_final, arrival_final,
                    realtime_availability, realtime_from_dataprovider,
                    departure_delay, arrival_delay,
                    duration_real, time_delta,
                    status_id,
                )
            )
            updated_count += 1

    conn.commit()
    return updated_count


def refresh_recent_trip_stopovers(conn: sqlite3.Connection | None = None, window_minutes: int = 15) -> dict:
    own_conn = False
    if conn is None:
        conn = init_db()
        own_conn = True

    updated_trips = 0
    updated_journeys = 0
    trip_ids: list[int] = []

    try:
        cursor = conn.cursor()
        window_param = f"-{max(1, int(window_minutes))} minutes"
        cursor.execute(
            '''SELECT tripId FROM trip_stopovers
               GROUP BY tripId
               HAVING MAX(datetime(COALESCE(arrivalReal, arrivalPlanned, departureReal, departurePlanned)))
                      >= datetime('now', ?)
                  AND MIN(datetime(COALESCE(departureReal, departurePlanned, arrivalReal, arrivalPlanned)))
                      <= datetime('now', '+2 hours')
               UNION
               SELECT DISTINCT tripId FROM journeys
               WHERE tripId IS NOT NULL
                 AND datetime(COALESCE(arrivalFinal, arrivalPlanned, departureFinal, departurePlanned))
                     >= datetime('now', ?)
                 AND datetime(COALESCE(departureFinal, departurePlanned, arrivalFinal, arrivalPlanned))
                     <= datetime('now', '+2 hours')''',
            (window_param, window_param)
        )
        seen = set()
        for row in cursor.fetchall():
            raw_tid = row[0]
            if raw_tid is None:
                continue
            try:
                tid_int = int(raw_tid)
            except (ValueError, TypeError):
                continue
            if tid_int not in seen:
                seen.add(tid_int)
                trip_ids.append(tid_int)

        headers = {
            'Accept': 'application/json',
            'User-Agent': 'TraewellingAnalysis_v11 tee_beutel'
        }

        for i in range(0, len(trip_ids), 50):
            batch = trip_ids[i:i + 50]
            joined_ids = "%2C".join(str(tid) for tid in batch)
            url = f"https://traewelling.de/api/v1/stopovers/{joined_ids}"

            try:
                resp = requests.get(url, headers=headers, timeout=20)
                if resp.status_code == 429:
                    print(f"[WARNUNG] refresh_recent_trip_stopovers: HTTP 429 Rate Limit bei Batch {i // 50 + 1} – breche aktuellen Durchlauf ab.")
                    break
                resp.raise_for_status()

                if 'x-ratelimit-remaining' in resp.headers:
                    set_remaining(resp.headers.get('x-ratelimit-remaining'))

                raw_data = resp.json().get('data', {})
                if isinstance(raw_data, list) and len(batch) == 1:
                    fetched_stopovers = {str(batch[0]): raw_data}
                elif isinstance(raw_data, dict):
                    fetched_stopovers = raw_data
                else:
                    fetched_stopovers = {}

                if fetched_stopovers:
                    save_trip_stopovers(conn, fetched_stopovers)
                    batch_updated_tids = []
                    for k in fetched_stopovers.keys():
                        try:
                            batch_updated_tids.append(int(k))
                        except (ValueError, TypeError):
                            pass
                    updated_trips += len(batch_updated_tids)
                    updated_journeys += sync_journeys_from_trip_stopovers(conn, batch_updated_tids)
            except Exception as batch_err:
                log_error_to_db(
                    username=None,
                    error=batch_err,
                    context="refresh_recent_trip_stopovers",
                    conn=conn
                )
                continue
    finally:
        if own_conn:
            try:
                conn.close()
            except Exception:
                pass

    return {
        'checked_trips': len(trip_ids),
        'updated_trips': updated_trips,
        'updated_journeys': updated_journeys,
    }


def get_or_fetch_stop_info(conn: sqlite3.Connection, api_token, stop_id: int, stop_name: str = None,
                           on_download=None, rate_limit_callback=None, force_refresh: bool = False) -> tuple:
    if stop_id is None or str(stop_id).strip().lower() in ('', 'none'):
        return 'Europe/Berlin', stop_name or 'Unbekannt', None, None

    cursor = conn.cursor()
    cursor.execute('SELECT timezone, stopName, latitude, longitude FROM stops WHERE id=?', (stop_id,))
    row = cursor.fetchone()

    has_coords = bool(
        row is not None
        and row[2] is not None and row[3] is not None
        and str(row[2]).strip().lower() not in ('', 'none')
        and str(row[3]).strip().lower() not in ('', 'none')
    )

    if row is None or not has_coords or force_refresh:
        if not stop_name:
            stop_name = (row[1] if row and row[1] else str(stop_id))
        timezone = (row[0] if row and row[0] else 'Europe/Berlin')
        latitude = row[2] if row else None
        longitude = row[3] if row else None
        repeat_bool = True
        server_error_count = 0

        while repeat_bool:
            try:
                station_response, api_token = traewelling_api_get(f'https://traewelling.de/api/v1/stations/{stop_id}',
                                                                  api_token, conn=conn)
                station_response.raise_for_status()

                set_remaining(station_response.headers.get('x-ratelimit-remaining'))
                station_json = station_response.json().get('data', {})
                stop_name = station_json['name']
                latitude = station_json['latitude']
                longitude = station_json['longitude']

                geo_meta = _build_stop_geo_metadata_batch([(float(latitude), float(longitude))])[0]
                timezone, country_name, admin1, admin2, city, official_name, country_code = geo_meta

                cursor.execute(
                    '''INSERT INTO stops(id, stopName, latitude, longitude, timezone, countryName,
                                         admin1State, admin2Dist, city, officialName, countryCode)
                       VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                       ON CONFLICT(id) DO UPDATE SET
                           stopName = excluded.stopName,
                           latitude = excluded.latitude,
                           longitude = excluded.longitude,
                           timezone = excluded.timezone,
                           countryName = excluded.countryName,
                           admin1State = excluded.admin1State,
                           admin2Dist = excluded.admin2Dist,
                           city = excluded.city,
                           officialName = excluded.officialName,
                           countryCode = excluded.countryCode''',
                    (station_json.get('id') or stop_id, stop_name, latitude, longitude, timezone, country_name, admin1, admin2, city, official_name, country_code))
                conn.commit()

                if on_download:
                    on_download(stop_name)
                repeat_bool = False

            except requests.exceptions.HTTPError as e:
                status = e.response.status_code
                if status == 429:
                    print('[API] Rate Limit erreicht (429). Warte 30 Sekunden...')
                    if rate_limit_callback:
                        rate_limit_callback(30)
                    else:
                        sleep(30)
                elif status in (500, 502, 503, 504):
                    server_error_count += 1
                    print(f'[API] Server überlastet ({status}) bei Haltestelle {stop_id}. Versuch {server_error_count}/3')
                    if server_error_count >= 3:
                        msg = f"[API WARNUNG] Haltestelle '{stop_name}' (ID: {stop_id}) konnte nach 3 Versuchen wegen Serverüberlastung ({status}) nicht geladen werden. Verwende Fallback-Werte."
                        print(f"\n{msg}")
                        log_error_to_db(error=e, error_type=f"HTTP_{status}", error_message=msg, context=f"get_or_fetch_stop_info (ID: {stop_id})", conn=conn)
                        if row is not None:
                            return (row[0] or 'Europe/Berlin', row[1] or stop_name, row[2], row[3])
                        return 'Europe/Berlin', stop_name, None, None
                    print('Warte 30 Sekunden...')
                    if rate_limit_callback:
                        rate_limit_callback(30)
                    else:
                        sleep(30)
                elif status == 404:
                    msg = f"[API WARNUNG] Haltestelle '{stop_name}' (ID: {stop_id}) nicht gefunden (404). Verwende Fallback-Werte."
                    print(f"\n{msg}")
                    log_error_to_db(error=e, error_type=f"HTTP_{status}", error_message=msg, context=f"get_or_fetch_stop_info (ID: {stop_id})", conn=conn)
                    if row is not None:
                        return (row[0] or 'Europe/Berlin', row[1] or stop_name, row[2], row[3])
                    return 'Europe/Berlin', stop_name, None, None
                else:
                    print(f"\n[API FEHLER] Unerwarteter HTTP-Fehler {status} bei '{stop_name}' (ID: {stop_id}).")
                    log_error_to_db(error=e, error_type=f"HTTP_{status}", context=f"get_or_fetch_stop_info (ID: {stop_id})", conn=conn)
                    raise e
            except (requests.exceptions.ConnectionError, requests.exceptions.Timeout) as e:
                print(f"\n[VERBINDUNGSFEHLER] Timeout/Abbruch bei Haltestelle '{stop_name}' (ID: {stop_id}). Warte 30 Sekunden...")
                if rate_limit_callback:
                    rate_limit_callback(30)
                else:
                    sleep(30)
            except KeyboardInterrupt:
                conn.commit()
                conn.close()
                raise SystemExit(0)
            except Exception as e:
                print(f"\n[API FEHLER] Allgemeiner Fehler bei '{stop_name}': {e}")
                log_error_to_db(error=e, context=f"get_or_fetch_stop_info (ID: {stop_id})", conn=conn)
                raise e

        return timezone, stop_name, latitude, longitude
    else:
        return row


def repair_orphaned_journey_from_stopovers(conn: sqlite3.Connection, status_id: int) -> bool:
    """Repariert eine verwaiste Fahrt (z. B. wenn originId/destinationId fälschlich Stopover-IDs sind)
    anhand der zugehörigen Einträge in trip_stopovers und aktualisiert journeys."""
    cursor = conn.cursor()
    cursor.execute(
        """SELECT tripId, originId, destinationId,
                  originStopoverId, destinationStopoverId,
                  originStopIndex, destinationStopIndex,
                  departurePlanned, arrivalPlanned
           FROM journeys
           WHERE statusId = ?""",
        (status_id,)
    )
    j_row = cursor.fetchone()
    if not j_row:
        return False

    (trip_id, old_origin_id, old_dest_id,
     old_orig_so_id, old_dest_so_id,
     old_orig_idx, old_dest_idx,
     dep_planned, arr_planned) = j_row

    if trip_id is None:
        return False

    try:
        trip_id_int = int(trip_id)
    except (ValueError, TypeError):
        return False

    cursor.execute(
        """SELECT ts.stopIndex, ts.stopoverId, ts.stationId,
                  COALESCE(s.stopName, CAST(ts.stationId AS TEXT)) AS stopName,
                  ts.departurePlanned, ts.arrivalPlanned,
                  s.id, s.latitude, s.longitude
           FROM trip_stopovers ts
           LEFT JOIN stops s ON ts.stationId = s.id
           WHERE ts.tripId = ?
           ORDER BY ts.stopIndex ASC""",
        (trip_id_int,)
    )
    so_rows = cursor.fetchall()
    if not so_rows:
        return False

    stopovers = []
    for pos, r in enumerate(so_rows):
        stopovers.append({
            'pos': pos,
            'stopIndex': r[0],
            'stopoverId': r[1],
            'stationId': r[2],
            'stopName': r[3],
            'departurePlanned': r[4],
            'arrivalPlanned': r[5],
            'stop_exists': r[6] is not None,
            'lat': r[7],
            'lon': r[8],
        })

    def _get_valid_stop(stop_id_val):
        if stop_id_val is None:
            return None
        cursor.execute("SELECT id, latitude, longitude FROM stops WHERE id = ?", (stop_id_val,))
        return cursor.fetchone()

    old_orig_stop = _get_valid_stop(old_origin_id)
    old_dest_stop = _get_valid_stop(old_dest_id)

    # 1. Start-Stopover zuordnen
    origin_so = None
    if old_orig_so_id is not None:
        for s in stopovers:
            if s['stopoverId'] == old_orig_so_id:
                origin_so = s
                break
    if origin_so is None and old_orig_stop is None and old_origin_id is not None:
        for s in stopovers:
            if s['stopoverId'] == old_origin_id:
                origin_so = s
                break
    if origin_so is None:
        dep_dt = _parse_api_utc_dt(dep_planned)
        if dep_dt is not None:
            candidates = [
                s for s in stopovers
                if _parse_api_utc_dt(s['departurePlanned']) == dep_dt
            ]
            if old_orig_stop is not None:
                exact_station = [s for s in candidates if s['stationId'] == old_origin_id]
                if exact_station:
                    candidates = exact_station
            if candidates:
                origin_so = candidates[0]
    if origin_so is None and old_orig_stop is not None:
        for s in stopovers:
            if s['stationId'] == old_origin_id:
                origin_so = s
                break

    origin_stop_index_ref = origin_so['stopIndex'] if origin_so is not None else old_orig_idx

    def _after_origin(s):
        return origin_stop_index_ref is None or s['stopIndex'] > origin_stop_index_ref

    # 2. Ziel-Stopover zuordnen
    dest_so = None
    if old_dest_so_id is not None:
        for s in stopovers:
            if s['stopoverId'] == old_dest_so_id and _after_origin(s):
                dest_so = s
                break
        if dest_so is None:
            for s in stopovers:
                if s['stopoverId'] == old_dest_so_id:
                    dest_so = s
                    break
    if dest_so is None and old_dest_stop is None and old_dest_id is not None:
        for s in stopovers:
            if s['stopoverId'] == old_dest_id and _after_origin(s):
                dest_so = s
                break
        if dest_so is None:
            for s in stopovers:
                if s['stopoverId'] == old_dest_id:
                    dest_so = s
                    break
    if dest_so is None:
        arr_dt = _parse_api_utc_dt(arr_planned)
        if arr_dt is not None:
            candidates = [
                s for s in stopovers
                if _after_origin(s) and _parse_api_utc_dt(s['arrivalPlanned']) == arr_dt
            ]
            if old_dest_stop is not None:
                exact_station = [s for s in candidates if s['stationId'] == old_dest_id]
                if exact_station:
                    candidates = exact_station
            if candidates:
                dest_so = candidates[0]
    if dest_so is None and old_dest_stop is not None:
        for s in stopovers:
            if s['stationId'] == old_dest_id and _after_origin(s):
                dest_so = s
                break

    # 3. Gültige stationIds ermitteln (bestehende gültige beibehalten, sonst aus stopovers)
    if old_orig_stop is not None:
        new_origin_id = old_origin_id
        orig_lat, orig_lon = old_orig_stop[1], old_orig_stop[2]
    elif origin_so is not None and origin_so['stop_exists']:
        new_origin_id = origin_so['stationId']
        orig_lat, orig_lon = origin_so['lat'], origin_so['lon']
    else:
        return False

    if old_dest_stop is not None:
        new_dest_id = old_dest_id
        dest_lat, dest_lon = old_dest_stop[1], old_dest_stop[2]
    elif dest_so is not None and dest_so['stop_exists']:
        new_dest_id = dest_so['stationId']
        dest_lat, dest_lon = dest_so['lat'], dest_so['lon']
    else:
        return False

    # 4. Stopover-IDs sichern, falls noch NULL
    if old_orig_so_id is not None:
        new_orig_so_id = old_orig_so_id
    elif origin_so is not None and origin_so['stopoverId'] is not None:
        new_orig_so_id = origin_so['stopoverId']
    elif old_orig_stop is None and old_origin_id is not None:
        new_orig_so_id = old_origin_id
    else:
        new_orig_so_id = None

    if old_dest_so_id is not None:
        new_dest_so_id = old_dest_so_id
    elif dest_so is not None and dest_so['stopoverId'] is not None:
        new_dest_so_id = dest_so['stopoverId']
    elif old_dest_stop is None and old_dest_id is not None:
        new_dest_so_id = old_dest_id
    else:
        new_dest_so_id = None

    # 5. Stop-Indizes, Zwischenhalte und Luftlinie berechnen
    new_orig_idx = origin_so['stopIndex'] if origin_so is not None else old_orig_idx
    new_dest_idx = dest_so['stopIndex'] if dest_so is not None else old_dest_idx

    inter_stops = None
    inter_stops_number = None
    pos_by_idx = {s['stopIndex']: s['pos'] for s in stopovers}
    if new_orig_idx in pos_by_idx and new_dest_idx in pos_by_idx:
        p0, p1 = pos_by_idx[new_orig_idx], pos_by_idx[new_dest_idx]
        if p1 > p0:
            inter_stops_number = p1 - p0 - 1
            inter_stops = json.dumps(
                [s['stopName'] for s in stopovers[p0 + 1:p1]],
                ensure_ascii=False
            )

    dist_straight_line = calculate_haversine(orig_lat, orig_lon, dest_lat, dest_lon)

    cursor.execute(
        """UPDATE journeys
           SET originId = ?,
               destinationId = ?,
               originStopoverId = COALESCE(originStopoverId, ?),
               destinationStopoverId = COALESCE(destinationStopoverId, ?),
               originStopIndex = ?,
               destinationStopIndex = ?,
               interStops = ?,
               interStopsNumber = ?,
               distanceStraightLine = ?
           WHERE statusId = ?""",
        (
            new_origin_id, new_dest_id,
            new_orig_so_id, new_dest_so_id,
            new_orig_idx, new_dest_idx,
            inter_stops, inter_stops_number,
            dist_straight_line,
            status_id,
        )
    )
    conn.commit()
    return True


def get_inter_stops_for_journeys(api_token, statuses_dicts: list, log_callback=None,
                                 progress_callback=None, rate_limit_callback=None) -> dict:
    statuses = [data['checkin']['trip'] for data in statuses_dicts]
    intermediate_data = {}
    current_index = 0
    total = len(statuses)

    if statuses:
        start_msg = f"[API] Hole Zwischenhalte für {total} Fahrten..."
        print(start_msg)
        safe_log(log_callback, start_msg)

    while total > current_index:
        joined_ids = "%2C".join(str(trip_id) for trip_id in statuses[current_index:current_index + 50])
        url = f"https://traewelling.de/api/v1/stopovers/{joined_ids}"

        repeat_bool = True
        while repeat_bool:
            try:
                intermediate_response, api_token = traewelling_api_get(url, api_token)
                intermediate_response.raise_for_status()
                set_remaining(intermediate_response.headers.get('x-ratelimit-remaining'))
                intermediate_data.update(intermediate_response.json().get('data', {}))

                repeat_bool = False
                current_index += 50
                noch_zu_laden = max(0, total - current_index)
                cd_msg = f"   🚉 Zwischenhalte-Countdown: Noch {noch_zu_laden} von {total} Fahrten verbleibend... (Limit: {get_remaining()})"
                print(cd_msg)
                safe_log(log_callback, cd_msg, replace=(current_index > 50))

                if progress_callback:
                    batches_done = math.ceil(min(current_index, total) / 50.0)
                    total_batches = math.ceil(total / 50.0)
                    progress_callback(batches_done, total_batches, min(current_index, total), total)
            except Exception as e:
                if isinstance(e, requests.exceptions.HTTPError) and e.response.status_code == 429:
                    if rate_limit_callback:
                        rate_limit_callback(30)
                    else:
                        sleep(30)
                else:
                    log_error_to_db(username=None, error=e, context=f"get_inter_stops_for_journeys ({url})")
                    repeat_bool = False
                    current_index = total

    if statuses:
        safe_log(log_callback, f"   ✅ Zwischenhalte für alle {total} Fahrten vollständig synchronisiert.")
    return intermediate_data


def calculate_haversine(lat1, lon1, lat2, lon2) -> int:
    if lat1 is None or lon1 is None or lat2 is None or lon2 is None:
        return 0
    try:
        lat1, lon1, lat2, lon2 = float(lat1), float(lon1), float(lat2), float(lon2)
    except ValueError:
        return 0
    
    R = 6371000
    phi1, phi2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlambda = math.radians(lon2 - lon1)
    
    a = math.sin(dphi / 2.0)**2 + math.cos(phi1) * math.cos(phi2) * math.sin(dlambda / 2.0)**2
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))
    return int(R * c)


def calculate_and_insert(api_token, conn, user_data: list, all_inter_stations: dict,
                         log_callback=None, progress_callback=None) -> None:
    cursor = conn.cursor()

    train_type_to_readable_dict = {
        'regional': 'Regionalzug', 'bus': 'Bus', 'ferry': 'Fähre',
        'national': 'Regionalzug', 'regionalExp': 'Fernverkehr',
        'nationalExpress': 'Fernverkehr', 'suburban': 'S-Bahn', 'subway': 'U-Bahn',
        'taxi': 'Taxi', 'tram': 'Tram', 'plane': 'Igitt ein Flugzeug'
    }

    def _item_dep_sort_key(d: dict) -> tuple:
        ch = d.get('checkin') or {}
        org = ch.get('origin') or {}
        dep_s = ch.get('manualDeparture') or org.get('departureReal') or org.get('departurePlanned') or d.get('createdAt')
        dt = _parse_api_utc_dt(dep_s) or datetime.min.replace(tzinfo=timezone.utc)
        try:
            sid_i = int(d.get('id') or 0)
        except (ValueError, TypeError):
            sid_i = 0
        return (dt, sid_i)

    stop_coords_cache = {}
    def _get_stop_coords(stop_id_val):
        if not stop_id_val:
            return None, None
        if stop_id_val in stop_coords_cache:
            return stop_coords_cache[stop_id_val]
        cursor.execute("SELECT latitude, longitude FROM stops WHERE id = ?", (stop_id_val,))
        r = cursor.fetchone()
        coords = (r[0], r[1]) if (r and r[0] is not None and r[1] is not None) else (None, None)
        stop_coords_cache[stop_id_val] = coords
        return coords

    sorted_user_data = sorted(user_data, key=_item_dep_sort_key) if user_data else []
    batch_status_ids = {d.get('id') for d in sorted_user_data if d.get('id') is not None}

    existing_rides = []
    existing_keys = []
    if sorted_user_data:
        username_query = sorted_user_data[0]['user']['username']
        cursor.execute(
            """SELECT statusId, originId, destinationId,
                      COALESCE(departureFinal, departurePlanned, createdAt) AS dep_ts
               FROM journeys WHERE username = ?""",
            (username_query,)
        )
        for ex_sid, ex_orig, ex_dest, ex_dep_ts in cursor.fetchall():
            if ex_sid in batch_status_ids:
                continue
            ex_dt = _parse_api_utc_dt(ex_dep_ts) or datetime.min.replace(tzinfo=timezone.utc)
            try:
                ex_sid_i = int(ex_sid or 0)
            except (ValueError, TypeError):
                ex_sid_i = 0
            existing_rides.append(((ex_dt, ex_sid_i), ex_sid, ex_orig, ex_dest))
        existing_rides.sort(key=lambda x: x[0])
        existing_keys = [x[0] for x in existing_rides]

    # Sicherheits-Check: Falls ausnahmsweise noch unbekannte Haltestellen fehlen
    all_stop_ids = set()
    missing_stops_dict = {}
    embedded_stations = {}
    for d in sorted_user_data:
        t = d.get('checkin') or {}
        for side in ('origin', 'destination'):
            side_obj = t.get(side) or {}
            s_id, _, s_name = _extract_stopover_fields(side_obj)
            if s_id:
                all_stop_ids.add(s_id)
                missing_stops_dict[s_id] = s_name
                st_sub = side_obj.get('station')
                if isinstance(st_sub, dict) and st_sub.get('latitude') is not None and st_sub.get('longitude') is not None:
                    st_copy = dict(st_sub)
                    st_copy['id'] = s_id
                    if not st_copy.get('name') and s_name:
                        st_copy['name'] = s_name
                    embedded_stations[s_id] = st_copy

    missing_stop_ids = []
    if all_stop_ids:
        placeholders = ','.join(['?'] * len(all_stop_ids))
        cursor.execute(
            f"""SELECT id FROM stops
                WHERE id IN ({placeholders})
                  AND latitude IS NOT NULL AND longitude IS NOT NULL
                  AND TRIM(CAST(latitude AS TEXT)) NOT IN ('', 'None', 'none')
                  AND TRIM(CAST(longitude AS TEXT)) NOT IN ('', 'None', 'none')""",
            list(all_stop_ids)
        )
        existing_ids = {r[0] for r in cursor.fetchall()}
        missing_stop_ids = list(all_stop_ids - existing_ids)

    embedded_to_upsert = [embedded_stations[s_id] for s_id in missing_stop_ids if s_id in embedded_stations]
    if embedded_to_upsert:
        upsert_stops_from_station_objects(conn, embedded_to_upsert)
    api_missing_stop_ids = [s_id for s_id in missing_stop_ids if s_id not in embedded_stations]

    for s_id in api_missing_stop_ids:
        get_or_fetch_stop_info(conn, api_token, s_id, missing_stops_dict.get(s_id))

    trip_stopovers_cache = {}
    total_rides = len(sorted_user_data)
    current_ride = 0
    prev_batch_entry = None
    inserted_timeline_entries = []

    for data in sorted_user_data:
        current_ride += 1
        if progress_callback:
            progress_callback(current_ride, total_rides)

        if current_ride % 100 == 0 or current_ride == total_rides:
            rem_rides = total_rides - current_ride
            ride_msg = f"   ⚙️ Fahrten-Verarbeitung: Noch {rem_rides} von {total_rides} Fahrten zu berechnen..."
            print(ride_msg)
            safe_log(log_callback, ride_msg, replace=(current_ride > 10))

        status_id = data['id']
        user_id = data['user']['id']
        user_name = data['user']['username']
        body = data.get('body', '').replace('\n', ' ')
        body_mentions = json.dumps(data.get('bodyMentions', []), ensure_ascii=False)

        business = ''
        match data.get('business', ''):
            case 0:
                business = 'Privat'
            case 1:
                business = 'Geschäftlich'
            case 2:
                business = 'Arbeitsweg'

        visibility = data.get('visibility', '')
        likes = data.get('likes', 0)
        is_likeable = data.get('isLikable', False)
        hide_body = data.get('hide_body', '')
        moderation_notes = data.get('moderation_notes', '')
        lock_visibility = data.get('lock_visibility', '')
        created_at = data.get('createdAt', '')
        trip_id = data.get('checkin', {}).get('trip')
        hafas_id = data.get('checkin', {}).get('hafasId')

        train_data = data.get('checkin', {})
        line_name = re.sub(r'\s*\(\d+\)', '', train_data.get('lineName', 'Unknown Line')).strip()
        operator_name = (train_data.get('operator') or {}).get('name', 'Unknown Operator')
        operator_id = (train_data.get('operator') or {}).get('id', None)
        client_name = (data.get('client') or {}).get('name', 'Unknown Client')
        client_id = (data.get('client') or {}).get('id', 0)

        journey_distance = train_data.get('distance', 0)
        line_number = train_data.get('number')
        route_color = train_data.get('routeColor')
        route_text_color = train_data.get('routeTextColor')

        given_train_type = train_type_to_readable_dict.get(train_data.get('category', None),
                                                           train_data.get('category', None))
        if re.match(r"^(REX|RE|RB|Stoptrein|FEX|Sprinter)", line_name) and given_train_type != 'Bus':
            train_type = 'Regionalzug'
        elif re.match(r"^(RS)", line_name):
            train_type = 'S-Bahn'
        else:
            train_type = given_train_type

        journey_points = train_data.get('points', 0)
        journey_number = train_data.get('journeyNumber')

        origin, destination = train_data.get('origin') or {}, train_data.get('destination') or {}
        origin_id, origin_stopover_id, origin_name_hint = _extract_stopover_fields(origin)
        destination_id, destination_stopover_id, dest_name_hint = _extract_stopover_fields(destination)

        origin_timezone, origin_name, origin_lat, origin_lon = get_or_fetch_stop_info(
            conn, api_token, origin_id, origin_name_hint
        )
        destination_timezone, destination_name, destination_lat, destination_lon = get_or_fetch_stop_info(
            conn, api_token, destination_id, dest_name_hint
        )

        dist_straight_line = calculate_haversine(origin_lat, origin_lon, destination_lat, destination_lon)
        curr_sort_key = _item_dep_sort_key(data)
        prev_dest_lat, prev_dest_lon = None, None
        db_prev_idx = bisect.bisect_left(existing_keys, curr_sort_key) - 1
        db_prev_entry = existing_rides[db_prev_idx] if db_prev_idx >= 0 else None
        if db_prev_entry is not None and (prev_batch_entry is None or db_prev_entry[0] > prev_batch_entry[0]):
            prev_dest_lat, prev_dest_lon = _get_stop_coords(db_prev_entry[3])
        elif prev_batch_entry is not None:
            prev_dest_lat, prev_dest_lon = prev_batch_entry[1], prev_batch_entry[2]

        dist_to_prev = calculate_haversine(prev_dest_lat, prev_dest_lon, origin_lat,
                                           origin_lon) if (prev_dest_lat is not None and origin_lat is not None) else 0
        prev_batch_entry = (curr_sort_key, destination_lat, destination_lon)
        inserted_timeline_entries.append((curr_sort_key, status_id, origin_id, destination_id, destination_lat, destination_lon))

        departure_planned = origin.get('departurePlanned', None)
        departure_from_realtime = origin.get('departureReal', None)
        departure_manual = train_data.get('manualDeparture', None)
        arrival_planned = destination.get('arrivalPlanned', None)
        arrival_from_realtime = destination.get('arrivalReal', None)
        arrival_manual = train_data.get('manualArrival', None)

        departure_final = (departure_manual or departure_from_realtime or departure_planned)
        arrival_final = (arrival_manual or arrival_from_realtime or arrival_planned)
        realtime_availability = bool(
            departure_manual or arrival_manual or departure_from_realtime or arrival_from_realtime)
        realtime_from_dataprovider = bool(departure_from_realtime or arrival_from_realtime)

        dp_dt = datetime.fromisoformat(departure_planned) if departure_planned else None
        df_dt = datetime.fromisoformat(departure_final) if departure_final else None
        ap_dt = datetime.fromisoformat(arrival_planned) if arrival_planned else None
        af_dt = datetime.fromisoformat(arrival_final) if arrival_final else None

        departure_delay = int((df_dt - dp_dt).total_seconds() / 60) if df_dt and dp_dt else 0
        arrival_delay = int((af_dt - ap_dt).total_seconds() / 60) if af_dt and ap_dt else 0
        duration_planned = int((ap_dt - dp_dt).total_seconds() / 60) if ap_dt and dp_dt else 0
        duration_real = int((af_dt - df_dt).total_seconds() / 60) if af_dt and df_dt else 0
        time_delta = duration_real - duration_planned

        if not realtime_availability:
            departure_final = arrival_final = None

        event = (json.dumps(data.get('event'), ensure_ascii=False) if data.get('event') else None)

        # Variablen initialisieren
        vehicle_number = locomotive_class = wagon_class = price = travel_class = ticket = None
        passenger_rights = role = seat = social_status = train_utilization = wagon = None

        tags = data.get('tags', None)
        if tags:
            for tag in tags:
                match tag.get('key', None):
                    case 'trwl:vehicle_number':
                        vehicle_number = tag.get('value', 'N/A')
                    case 'trwl:journey_number':
                        journey_number = tag.get('value', 'N/A')
                    case 'trwl:locomotive_class':
                        locomotive_class = tag.get('value', 'N/A')
                    case 'trwl:ticket':
                        ticket = tag.get('value', 'N/A')
                    case 'trwl:wagon_class':
                        wagon_class = tag.get('value', 'N/A')
                    case "trwl:price":
                        price = tag.get('value', 'N/A')
                    case "trwl:travel_class":
                        travel_class = tag.get('value', 'N/A')
                    # Neu hinzugefügte Tags
                    case 'trwl:passenger_rights':
                        passenger_rights = tag.get('value', 'N/A')
                    case 'trwl:role':
                        role = tag.get('value', 'N/A')
                    case 'trwl:seat':
                        seat = tag.get('value', 'N/A')
                    case 'trwl:social_status':
                        social_status = tag.get('value', 'N/A')
                    case 'trwl:train_utilization':
                        train_utilization = tag.get('value', 'N/A')
                    case 'trwl:wagon':
                        wagon = tag.get('value', 'N/A')

            tracked_keys = {'trwl:vehicle_number', 'trwl:journey_number', 'trwl:locomotive_class',
                            'trwl:ticket', 'trwl:wagon_class', 'trwl:price', 'trwl:travel_class',
                            'trwl:passenger_rights', 'trwl:role', 'trwl:seat', 'trwl:social_status',
                            'trwl:train_utilization', 'trwl:wagon'}
            tags = [tag for tag in tags if tag.get('key') not in tracked_keys]
            tags = (json.dumps(tags, ensure_ascii=False) if tags else None)
        else:
            tags = None

        origin_platform_planned = origin.get('departurePlatformPlanned') or origin.get('arrivalPlatformPlanned')
        origin_platform_real = origin.get('departurePlatformReal') or origin.get('platform') or origin.get('arrivalPlatformReal')
        destination_platform_planned = destination.get('arrivalPlatformPlanned') or destination.get('departurePlatformPlanned')
        destination_platform_real = destination.get('arrivalPlatformReal') or destination.get('platform') or destination.get('departurePlatformReal')
        origin_cancelled = 1 if origin.get('cancelled') else 0
        destination_cancelled = 1 if destination.get('cancelled') else 0

        stopovers_norm = []
        if trip_id is not None:
            raw_trip_stops = (all_inter_stations.get(str(trip_id)) or all_inter_stations.get(trip_id)) if all_inter_stations else None
            if raw_trip_stops:
                stopovers_norm = _normalize_api_stopovers(raw_trip_stops)
            else:
                trip_id_int = int(trip_id)
                if trip_id_int not in trip_stopovers_cache:
                    trip_stopovers_cache[trip_id_int] = _load_trip_stopovers_normalized(cursor, trip_id_int)
                stopovers_norm = trip_stopovers_cache[trip_id_int]

        origin_stop_index, destination_stop_index, inter_stops, inter_stops_number = _resolve_stop_indices_and_inter_stops(
            stopovers_norm, origin, destination
        )

        if inter_stops is None and trip_id:
            cursor.execute(
                "SELECT interStops, interStopsNumber FROM journeys WHERE tripId = ? AND originId = ? AND destinationId = ? AND interStops IS NOT NULL LIMIT 1",
                (trip_id, origin_id, destination_id)
            )
            cached_inter = cursor.fetchone()
            if not cached_inter:
                cursor.execute(
                    "SELECT interStops, interStopsNumber FROM journeys WHERE tripId = ? AND interStops IS NOT NULL LIMIT 1",
                    (trip_id,)
                )
                cached_inter = cursor.fetchone()
            if cached_inter:
                inter_stops, inter_stops_number = cached_inter[0], cached_inter[1]

        cursor.execute(
            '''REPLACE INTO journeys(statusId, userId, username, body, bodyMentions, business, visibility, likes,
                                     isLikable, tripId, hafasId, lineName, operatorName, operatorId, distance,
                                     distanceStraightLine, distanceToPrevJourney, routeColor, routeTextColor, category,
                                     points, journeyNumber, clientId, clientName, originId, destinationId,
                                     originStopoverId, destinationStopoverId, originStopIndex, destinationStopIndex,
                                     originPlatformPlanned, originPlatformReal, destinationPlatformPlanned, destinationPlatformReal,
                                     originCancelled, destinationCancelled,
                                     lineNumber, moderationNotes, lockVisibility, hideBody, createdAt, departurePlanned,
                                     departureFromRealtime, departureManual, departureFinal, arrivalPlanned,
                                     arrivalFromRealtime, arrivalManual, arrivalFinal, realtimeAvailability,
                                     realtimeFromDataprovider, departureDelay, arrivalDelay, durationPlanned,
                                     durationReal, timeDelta, locomotiveClass, vehicleNumber, wagonClass, price,
                                     travelClass, ticket, passengerRights, role, seat, socialStatus, trainUtilization,
                                     wagon, tags, event, interStops, interStopsNumber)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                       ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,
                       ?, ?, ?, ?, ?, ?, ?, ?)''',
            (status_id, user_id, user_name, body, body_mentions, business, visibility, likes, is_likeable, trip_id,
             hafas_id, line_name, operator_name, operator_id, journey_distance, dist_straight_line, dist_to_prev,
             route_color, route_text_color, train_type, journey_points, journey_number, client_id, client_name,
             origin_id, destination_id,
             origin_stopover_id, destination_stopover_id, origin_stop_index, destination_stop_index,
             origin_platform_planned, origin_platform_real, destination_platform_planned, destination_platform_real,
             origin_cancelled, destination_cancelled,
             line_number, moderation_notes, lock_visibility, hide_body, created_at,
             departure_planned, departure_from_realtime, departure_manual, departure_final, arrival_planned,
             arrival_from_realtime, arrival_manual, arrival_final, realtime_availability, realtime_from_dataprovider,
             departure_delay, arrival_delay, duration_planned, duration_real, time_delta, locomotive_class,
             vehicle_number, wagon_class, price, travel_class, ticket, passenger_rights, role, seat, social_status,
             train_utilization, wagon, tags, event, inter_stops, inter_stops_number))

    # Folgefahrten nach der Schleife aktualisieren (falls durch eingefügte Fahrten neue direkte Vorfahrten entstanden sind)
    if inserted_timeline_entries and existing_rides:
        combined_timeline = []
        for ex_key, ex_sid, ex_orig, ex_dest in existing_rides:
            combined_timeline.append((ex_key, False, ex_sid, ex_orig, None, None))
        for ins_key, ins_sid, ins_orig, ins_dest, ins_d_lat, ins_d_lon in inserted_timeline_entries:
            combined_timeline.append((ins_key, True, ins_sid, ins_orig, ins_d_lat, ins_d_lon))
        combined_timeline.sort(key=lambda x: x[0])

        for i in range(1, len(combined_timeline)):
            prev_item = combined_timeline[i - 1]
            curr_item = combined_timeline[i]
            if prev_item[1] and not curr_item[1]:
                p_lat, p_lon = prev_item[4], prev_item[5]
                if p_lat is not None and p_lon is not None:
                    c_lat, c_lon = _get_stop_coords(curr_item[3])
                    if c_lat is not None and c_lon is not None:
                        new_dist_to_prev = calculate_haversine(p_lat, p_lon, c_lat, c_lon)
                        cursor.execute(
                            "UPDATE journeys SET distanceToPrevJourney = ? WHERE statusId = ?",
                            (new_dist_to_prev, curr_item[2])
                        )

    conn.commit()
    if sorted_user_data:
        safe_log(log_callback, f"   ✅ Alle {total_rides} Fahrten berechnet und gespeichert.")


def fetch_data_to_db(username: str, reload_all: bool = False, conn: sqlite3.Connection | None = None,
                     api_token: str | None = None, log_callback=None, update_db: bool = True,
                     progress_callback=None, on_statuses_callback=None) -> sqlite3.Connection:
    if conn is None:
        conn = init_db()
    if api_token is None:
        api_token = log_onto_traewelling(conn)

    current_privilege = get_privilege_level(username)
    cursor = conn.cursor()
    cursor.execute("SELECT highestPrivilege, privilegeCheckpoints FROM users WHERE username = ?", (username,))
    row = cursor.fetchone()

    highest_privilege = row[0] if (row and row[0] is not None) else 0
    raw_checkpoints = row[1] if (row and len(row) > 1 and row[1]) else None
    checkpoints = {}
    if raw_checkpoints:
        try:
            checkpoints = json.loads(raw_checkpoints)
        except Exception:
            checkpoints = {}

    # Fallback für Altdaten ohne Checkpoints
    if not checkpoints and highest_privilege > 0:
        cursor.execute("SELECT MAX(statusId) FROM journeys WHERE username = ?", (username,))
        max_sid_row = cursor.fetchone()
        max_sid = max_sid_row[0] if max_sid_row and max_sid_row[0] else 0
        checkpoints = {str(lvl): max_sid for lvl in range(int(highest_privilege) + 1)}

    max_verified_id = int(checkpoints.get(str(current_privilege), 0) or 0) if not reload_all else 0

    # Profil des Users immer updaten/prüfen
    username = fetch_information_from_user(conn, api_token, username, max(highest_privilege, current_privilege))

    # Helper für Fortschrittsmeldung
    def report_progress(step_index, step_name, step_current, step_total, step_detail,
                        rate_limit_waiting=False, rate_limit_sleep_remaining=0,
                        eta_seconds=None, eta_based_on_history=False, eta_sample_count=0):
        if progress_callback:
            rem_val = 60
            try:
                rem_val = int(get_remaining())
            except Exception:
                rem_val = 60
            progress_callback({
                'step_index': step_index,
                'step_count': 3,
                'step_name': step_name,
                'step_current': step_current,
                'step_total': step_total,
                'step_detail': step_detail,
                'rate_limit_remaining': rem_val,
                'rate_limit_max': max(500, rem_val),
                'rate_limit_waiting': rate_limit_waiting,
                'rate_limit_sleep_remaining': rate_limit_sleep_remaining,
                'eta_seconds': eta_seconds,
                'eta_based_on_history': eta_based_on_history,
                'eta_sample_count': eta_sample_count
            })

    # Abbrechen, falls keine neuen Statusse geladen werden sollen
    if not update_db:
        msg = f"[INFO] Update der Statusse übersprungen: Nutze bestehende Daten für {username}."
        print(msg)
        safe_log(log_callback, msg)
        report_progress(1, 'Statusse sammeln', 0, 0, "Update übersprungen")
        report_progress(2, 'Zwischenhalte laden', 0, 0, "Update übersprungen")
        report_progress(3, 'Fahrten berechnen', 0, 0, "Update übersprungen")
        return conn

    downloaded_frame = pd.DataFrame() if (reload_all or max_verified_id == 0) else already_downloaded_in_db(conn, username, max_verified_status_id=max_verified_id)

    # ==========================================
    # SCHRITT 1: Statusse sammeln
    # ==========================================
    report_progress(1, 'Statusse sammeln', 0, 0, f"Hole Statusse für {username}...")
    user_statuses = fetch_statuses_from_user(api_token, username, downloaded_frame,
                                             log_callback=log_callback,
                                             progress_callback=progress_callback,
                                             on_statuses_callback=on_statuses_callback)
    report_progress(1, 'Statusse sammeln', 1, 1, f"{len(user_statuses)} Statusse gefunden")

    if not user_statuses:
        msg = f"[INFO] Keine neuen Fahrten für {username} gefunden. System ist up-to-date."
        print(msg)
        safe_log(log_callback, msg)
        report_progress(2, 'Zwischenhalte laden', 0, 0, "Keine neuen Zwischenhalte nötig (up-to-date)")
        report_progress(3, 'Fahrten berechnen', 0, 0, "Alle Fahrten aktuell (up-to-date)")
    else:
        # Historische Telemetrie für ETA laden
        telemetry_metrics, telemetry_samples = get_telemetry_metrics(conn)
        hist_sec_per_stop = telemetry_metrics.get('sec_per_stop', 0.45)
        hist_sec_per_inter_batch = telemetry_metrics.get('sec_per_inter_batch', 0.65)
        hist_sec_per_ride_calc = telemetry_metrics.get('sec_per_ride_calc', 0.008)

        # Mengengerüste ermitteln
        all_stop_ids = set()
        missing_stops_dict = {}
        embedded_stations = {}
        for d in user_statuses:
            t = d.get('checkin') or {}
            for side in ('origin', 'destination'):
                side_obj = t.get(side) or {}
                s_id, _, s_name = _extract_stopover_fields(side_obj)
                if s_id:
                    all_stop_ids.add(s_id)
                    missing_stops_dict[s_id] = s_name
                    st_sub = side_obj.get('station')
                    if isinstance(st_sub, dict) and st_sub.get('latitude') is not None and st_sub.get('longitude') is not None:
                        st_copy = dict(st_sub)
                        st_copy['id'] = s_id
                        if not st_copy.get('name') and s_name:
                            st_copy['name'] = s_name
                        embedded_stations[s_id] = st_copy

        missing_stop_ids = []
        if all_stop_ids:
            all_stop_ids_list = list(all_stop_ids)
            existing_ids = set()
            for i in range(0, len(all_stop_ids_list), 900):
                chunk = all_stop_ids_list[i:i + 900]
                placeholders = ','.join(['?'] * len(chunk))
                cursor.execute(
                    f"""SELECT id FROM stops
                        WHERE id IN ({placeholders})
                          AND latitude IS NOT NULL AND longitude IS NOT NULL
                          AND TRIM(CAST(latitude AS TEXT)) NOT IN ('', 'None', 'none')
                          AND TRIM(CAST(longitude AS TEXT)) NOT IN ('', 'None', 'none')""",
                    chunk
                )
                existing_ids.update(r[0] for r in cursor.fetchall())
            missing_stop_ids = list(all_stop_ids - existing_ids)

        embedded_to_upsert = [embedded_stations[s_id] for s_id in missing_stop_ids if s_id in embedded_stations]
        api_missing_stop_ids = [s_id for s_id in missing_stop_ids if s_id not in embedded_stations]

        cursor.execute("SELECT tripId FROM synced_trips")
        known_trip_ids = {r[0] for r in cursor.fetchall()}
        seen_trips_to_fetch = set()
        statuses_needing_inter = []
        for s in user_statuses:
            t_id = (s.get('checkin') or {}).get('trip')
            if t_id is not None and t_id not in known_trip_ids and t_id not in seen_trips_to_fetch:
                seen_trips_to_fetch.add(t_id)
                statuses_needing_inter.append(s)
        total_inter_trips = len(statuses_needing_inter)
        total_inter_batches = math.ceil(total_inter_trips / 50.0)
        total_rides = len(user_statuses)

        # ETA-Berechnungsfunktion (3 Schritte: 1=Statusse, 2=Zwischenhalte, 3=Fahrten berechnen)
        def compute_eta(step_idx, current_done, step_active_time, waiting_sleep_sec=0):
            rem_int = 60
            try:
                rem_int = int(get_remaining())
            except Exception:
                rem_int = 60

            if step_idx == 2:
                rem_batches = max(0, total_inter_batches - current_done)
                if current_done >= 3 and step_active_time > 0:
                    live_rate = step_active_time / float(current_done)
                    eff_batch_rate = 0.5 * hist_sec_per_inter_batch + 0.5 * live_rate
                else:
                    eff_batch_rate = hist_sec_per_inter_batch
                work_eta = (rem_batches * eff_batch_rate) + (total_rides * hist_sec_per_ride_calc)
                rem_api_calls = rem_batches

            elif step_idx == 3:
                rem_rides = max(0, total_rides - current_done)
                if current_done >= 3 and step_active_time > 0:
                    live_rate = step_active_time / float(current_done)
                    eff_ride_rate = 0.5 * hist_sec_per_ride_calc + 0.5 * live_rate
                else:
                    eff_ride_rate = hist_sec_per_ride_calc
                work_eta = rem_rides * eff_ride_rate
                rem_api_calls = 0
            else:
                return None

            if rem_api_calls > rem_int:
                expected_waits = math.ceil((rem_api_calls - rem_int) / 60.0)
                work_eta += expected_waits * 30.0

            if waiting_sleep_sec > 0:
                work_eta += waiting_sleep_sec

            return max(0, int(round(work_eta)))

        # ==========================================
        # VORBEREITUNG (still): Haltestellen lokal aus Payload anreichern
        # ==========================================
        if embedded_to_upsert:
            upserted_local = upsert_stops_from_station_objects(conn, embedded_to_upsert)
            local_msg = f"   📍 {upserted_local} Haltestellen lokal aus API-Koordinaten angereichert (0 API-Requests)."
            print(local_msg)
            safe_log(log_callback, local_msg)

        # ==========================================
        # SCHRITT 2: Zwischenhalte laden
        # ==========================================
        if total_inter_trips == 0:
            report_progress(2, 'Zwischenhalte laden', 0, 0, "Keine neuen Zwischenhalte nötig",
                            eta_seconds=compute_eta(2, 0, 0),
                            eta_based_on_history=(telemetry_samples > 0),
                            eta_sample_count=telemetry_samples)
            inter_stations = {}
        else:
            t0_step2 = time()
            sleep_deduction_step2 = 0.0

            def on_inter_rate_limit(secs=30):
                nonlocal sleep_deduction_step2
                t_sl_start = time()
                for sl_left in range(secs, 0, -1):
                    act_sec = (time() - t0_step2) - sleep_deduction_step2
                    eta_val = compute_eta(2, 0, act_sec, waiting_sleep_sec=sl_left)
                    report_progress(2, 'Zwischenhalte laden', 0, total_inter_trips,
                                    f"Rate-Limit (HTTP 429) – Pausiere {sl_left} Sekunden...",
                                    rate_limit_waiting=True, rate_limit_sleep_remaining=sl_left,
                                    eta_seconds=eta_val, eta_based_on_history=(telemetry_samples > 0),
                                    eta_sample_count=telemetry_samples)
                    sleep(1)
                sleep_deduction_step2 += (time() - t_sl_start)

            def on_inter_progress(batches_done, total_b, journeys_done, journeys_tot):
                act_sec = (time() - t0_step2) - sleep_deduction_step2
                eta_val = compute_eta(2, batches_done, act_sec)
                report_progress(2, 'Zwischenhalte laden', journeys_done, journeys_tot,
                                f"Zwischenhalte: {journeys_done}/{journeys_tot} Fahrten",
                                eta_seconds=eta_val, eta_based_on_history=(telemetry_samples > 0),
                                eta_sample_count=telemetry_samples)

            inter_stations = get_inter_stops_for_journeys(api_token, statuses_needing_inter,
                                                          log_callback=log_callback,
                                                          progress_callback=on_inter_progress,
                                                          rate_limit_callback=on_inter_rate_limit)
            requested_trip_ids = [
                s.get('checkin', {}).get('trip')
                for s in statuses_needing_inter
                if s.get('checkin', {}).get('trip') is not None
            ]
            save_trip_stopovers(conn, inter_stations, requested_trip_ids=requested_trip_ids)
            active_sec_step2 = (time() - t0_step2) - sleep_deduction_step2
            update_download_telemetry(conn, 'sec_per_inter_batch', active_sec_step2, total_inter_batches)

        # ==========================================
        # NACHBEREITUNG (still): Seltener API-Fallback für verbliebene fehlende Haltestellen
        # ==========================================
        if api_missing_stop_ids:
            existing_after_step2 = set()
            for i in range(0, len(api_missing_stop_ids), 900):
                chunk = api_missing_stop_ids[i:i + 900]
                placeholders = ','.join(['?'] * len(chunk))
                cursor.execute(
                    f"""SELECT id FROM stops
                        WHERE id IN ({placeholders})
                          AND latitude IS NOT NULL AND longitude IS NOT NULL
                          AND TRIM(CAST(latitude AS TEXT)) NOT IN ('', 'None', 'none')
                          AND TRIM(CAST(longitude AS TEXT)) NOT IN ('', 'None', 'none')""",
                    chunk
                )
                existing_after_step2.update(r[0] for r in cursor.fetchall())
            api_missing_stop_ids = [s_id for s_id in api_missing_stop_ids if s_id not in existing_after_step2]

        total_missing_stops = len(api_missing_stop_ids)
        if total_missing_stops > 0:
            init_s_msg = f"   🚏 Haltestellen-Fallback: Lade {total_missing_stops} Haltestellen ohne Payload-Koordinaten per API... (Limit: {get_remaining()})"
            print(init_s_msg)
            safe_log(log_callback, init_s_msg)

            t0_stop_fb = time()
            sleep_deduction_stop_fb = 0.0
            stops_downloaded = 0

            def on_stop_rate_limit(secs=30):
                nonlocal sleep_deduction_stop_fb
                t_sl_start = time()
                for sl_left in range(secs, 0, -1):
                    report_progress(2, 'Zwischenhalte laden', total_inter_trips, total_inter_trips,
                                    f"Rate-Limit (HTTP 429) – Pausiere {sl_left} Sekunden...",
                                    rate_limit_waiting=True, rate_limit_sleep_remaining=sl_left,
                                    eta_seconds=compute_eta(2, total_inter_batches, 0, waiting_sleep_sec=sl_left),
                                    eta_based_on_history=(telemetry_samples > 0),
                                    eta_sample_count=telemetry_samples)
                    sleep(1)
                sleep_deduction_stop_fb += (time() - t_sl_start)

            for idx, s_id in enumerate(api_missing_stop_ids):
                s_name_guess = missing_stops_dict.get(s_id)
                tz, fetched_name, lat, lon = get_or_fetch_stop_info(conn, api_token, s_id, s_name_guess,
                                                                    rate_limit_callback=on_stop_rate_limit)
                stops_downloaded += 1
                rem = max(0, total_missing_stops - stops_downloaded)
                s_msg = f"   🚏 Lade Haltestelle (Fallback): {fetched_name} | Noch {rem} von {total_missing_stops} übrig (Limit: {get_remaining()})"
                print(s_msg)
                safe_log(log_callback, s_msg, replace=(stops_downloaded > 1))

            active_sec_stop_fb = (time() - t0_stop_fb) - sleep_deduction_stop_fb
            update_download_telemetry(conn, 'sec_per_stop', active_sec_stop_fb, total_missing_stops)

        # ==========================================
        # SCHRITT 3: Fahrten berechnen
        # ==========================================
        t0_step3 = time()

        def on_ride_calc_progress(current_ride, total_r):
            act_sec = time() - t0_step3
            eta_val = compute_eta(3, current_ride, act_sec)
            report_progress(3, 'Fahrten berechnen', current_ride, total_r,
                            f"Berechne Fahrt {current_ride}/{total_r}",
                            eta_seconds=eta_val, eta_based_on_history=(telemetry_samples > 0),
                            eta_sample_count=telemetry_samples)

        calculate_and_insert(api_token, conn, user_statuses, inter_stations,
                             log_callback=log_callback,
                             progress_callback=on_ride_calc_progress)

        active_sec_step3 = time() - t0_step3
        update_download_telemetry(conn, 'sec_per_ride_calc', active_sec_step3, total_rides)

    cursor.execute("SELECT MAX(statusId) FROM journeys WHERE username = ?", (username,))
    new_max_row = cursor.fetchone()
    new_max_sid = new_max_row[0] if new_max_row and new_max_row[0] else 0
    for lvl in range(current_privilege + 1):
        prev_lvl_sid = int(checkpoints.get(str(lvl), 0) or 0)
        if new_max_sid > prev_lvl_sid:
            checkpoints[str(lvl)] = new_max_sid

    cursor.execute(
        "UPDATE users SET highestPrivilege = ?, privilegeCheckpoints = ? WHERE username = ?",
        (max(highest_privilege, current_privilege), json.dumps(checkpoints), username)
    )
    conn.commit()
    return conn

# ==========================================
# DATENAUSWERTUNG / PANDAS DATAFRAMES
# ==========================================

def format_utc_to_datatime(utc: str, tz: str) -> datetime | None:
    if not utc or pd.isna(utc) or not isinstance(utc, str):
        return None
    if not tz or pd.isna(tz) or not isinstance(tz, str):
        tz = 'Europe/Berlin'
    try:
        dt_utc = datetime.fromisoformat(utc.replace('Z', '+00:00'))
        dt_local = dt_utc.astimezone(ZoneInfo(tz))
        return dt_local.replace(tzinfo=None)
    except Exception as e:
        print(f"[WARNUNG] Fehler beim Parsen des Zeitstempels '{utc}' (Zeitzone: '{tz}'): {e}")
        log_error_to_db(
            error=e,
            context=f"format_utc_to_datatime (utc={utc!r}, tz={tz!r})"
        )
        return None


def params_and_date_query(username: str | list[str] | tuple[str, ...], start_date: str = '', end_date: str = '', table_prefix: str = "") -> tuple:
    prefix = f"{table_prefix}." if table_prefix else ""
    if isinstance(username, (list, tuple, set)):
        user_list = [u for u in username if u]
    elif username:
        user_list = [username]
    else:
        user_list = []

    if len(user_list) <= 1:
        single_user = user_list[0] if user_list else ""
        date_query = f"WHERE {prefix}username = ?"
        params = [single_user]
        
        if start_date:
            date_query += f" AND {prefix}arrivalFinal > ?"
            params.append(start_date)
        if end_date:
            date_query += f" AND {prefix}departureFinal < ?"
            if len(end_date) == 10:
                end_date += 'T23:59:59'
            params.append(end_date)
            
        date_query += get_visibility_clause(single_user, table_prefix)
        extra_sql = getattr(_INTERACTIVE_FILTER_CTX, 'sql_clause', '')
        if extra_sql:
            date_query += extra_sql
        return params, date_query
    else:
        placeholders = ','.join(['?'] * len(user_list))
        date_query = f"WHERE {prefix}username IN ({placeholders})"
        params = list(user_list)
        
        if start_date:
            date_query += f" AND {prefix}arrivalFinal > ?"
            params.append(start_date)
        if end_date:
            date_query += f" AND {prefix}departureFinal < ?"
            if len(end_date) == 10:
                end_date += 'T23:59:59'
            params.append(end_date)
            
        date_query += get_shared_visibility_query(table_prefix)
        return params, date_query


def create_journeys_dataframe(conn: sqlite3.Connection, username: str | list[str] | tuple[str, ...], start_date: str = '',
                              end_date: str = '') -> pd.DataFrame:
    params, date_query = params_and_date_query(username, start_date, end_date, "j")
    is_multi = isinstance(username, (list, tuple, set)) and len([u for u in username if u]) > 1
    user_col = "j.username AS 'User',\n        " if is_multi else ""
    query = f"""
    select 
        {user_col}j.lineName AS 'Linie',
        j.category AS 'Kategorie',
        j.journeyNumber AS 'Fahrtnummer',
        j.operatorName AS 'Betreiber',
        j.business AS 'Grund',
        j.vehicleNumber AS 'Fahrzeugnummer',
        origin.stopName AS 'Abfahrtshaltestelle',
        origin.timezone AS 'origin_tz',
        j.departurePlanned AS 'Abfahrt geplant',
        j.departureFinal AS 'Abfahrt real',
        j.departureDelay AS 'Abw ab',
        j.interStopsNumber AS 'Zwischenhaltestellen',
        destination.stopName AS 'Zielstation',
        destination.timezone AS 'destination_tz',
        j.arrivalPlanned AS 'Ankunft geplant',
        j.arrivalFinal AS 'Ankunft real',
        j.arrivalDelay AS 'Abw an',
        j.durationPlanned AS 'Reisezeit plan (min)',
        j.durationReal AS 'Reisezeit (min)',
        j.timeDelta AS 'Delta',
        j.distance AS 'Entfernung (m)',
        j.distanceStraightLine AS 'Luftlinie Fahrt (m)',
        j.distanceToPrevJourney AS 'Luftlinie zur Vorfahrt (m)',
        j.points AS 'Punkte',
        j.likes AS 'Likes',
        j.body AS 'Statustext',
        origin.countryName || ' -> ' || destination.countryName AS 'Besuchte Länder',
        '=HYPERLINK("https://traewelling.de/status/'||j.statusId||'", "https://traewelling.de/status/'||j.statusId||'")' AS 'Link'
    from journeys j
    LEFT JOIN stops origin ON j.originId = origin.id
    LEFT JOIN stops destination ON j.destinationId = destination.id {date_query}
    """
    df = pd.read_sql_query(query, conn, params=params)

    df['Abfahrt geplant'] = [format_utc_to_datatime(dt, tz) for dt, tz in zip(df['Abfahrt geplant'], df['origin_tz'])]
    df['Abfahrt real'] = [format_utc_to_datatime(dt, tz) for dt, tz in zip(df['Abfahrt real'], df['origin_tz'])]
    df['Ankunft geplant'] = [format_utc_to_datatime(dt, tz) for dt, tz in zip(df['Ankunft geplant'], df['destination_tz'])]
    df['Ankunft real'] = [format_utc_to_datatime(dt, tz) for dt, tz in zip(df['Ankunft real'], df['destination_tz'])]

    duration_real_hh_mm = df['Reisezeit (min)'].apply(lambda x: f'{int(x) // 60:02}:{x % 60:02}' if pd.notna(x) else None)
    df.insert(loc=int(df.columns.get_loc('Reisezeit (min)') + 1), column='Reisezeit (hh:mm)', value=duration_real_hh_mm)

    for col in ['Entfernung (m)', 'Luftlinie Fahrt (m)', 'Luftlinie zur Vorfahrt (m)', 'Reisezeit (min)', 'Delta', 'Reisezeit plan (min)']:
        df[col] = pd.to_numeric(df[col], errors='coerce')

    df.insert(loc=int(df.columns.get_loc('Entfernung (m)') + 1), column='Entfernung (km)', value=(df['Entfernung (m)'] / 1000).round(2))
    df.insert(loc=int(df.columns.get_loc('Entfernung (km)') + 1), column='Luftlinie Fahrt (km)', value=(df['Luftlinie Fahrt (m)'] / 1000).round(2))
    df.insert(loc=int(df.columns.get_loc('Luftlinie Fahrt (km)') + 1), column='Luftlinie zur Vorfahrt (km)', value=(df['Luftlinie zur Vorfahrt (m)'] / 1000).round(2))

    temp_umweg = (df['Entfernung (m)'] / df['Luftlinie Fahrt (m)'].replace(0, np.nan)).round(2)
    df.insert(loc=int(df.columns.get_loc('Luftlinie zur Vorfahrt (km)') + 1), column='Umweg Faktor', value=np.where(df['Luftlinie Fahrt (m)'] == 0, "∞", temp_umweg))

    temp_geschwindigkeit = ((df['Entfernung (m)'] / df['Reisezeit (min)'].replace(0, np.nan)) * 0.06).round(2)
    df.insert(loc=int(df.columns.get_loc('Umweg Faktor') + 1), column='Geschwindigkeit (km/h)', value=np.where(df['Reisezeit (min)'] == 0, "∞", temp_geschwindigkeit))
    df.insert(loc=int(df.columns.get_loc('Delta') + 1), column='Delta pro Planzeit', value=((df['Delta'] / df['Reisezeit plan (min)']) * 100).round(2))

    df.drop(columns=['origin_tz', 'destination_tz', 'Luftlinie Fahrt (m)', 'Luftlinie zur Vorfahrt (m)'], inplace=True)
    return df


def create_user_meta_dataframe(conn: sqlite3.Connection, username: str | list[str] | tuple[str, ...]) -> pd.DataFrame:
    cursor = conn.cursor()
    if isinstance(username, (list, tuple, set)):
        user_list = [u for u in username if u]
    elif username:
        user_list = [username]
    else:
        user_list = []

    if len(user_list) > 1:
        placeholders = ','.join(['?'] * len(user_list))
        cursor.execute(f"SELECT MAX(lastUpdated), GROUP_CONCAT(displayname, ', '), SUM(totalDistance), SUM(totalDuration) FROM users WHERE username IN ({placeholders})", user_list)
        row = cursor.fetchone()
        if row:
            lastUpdated, displayname, totalDist, totalDur = row
            totalDur = totalDur or 0
            totalDist = totalDist or 0
            return pd.DataFrame({
                "Label": ["Datenstand", "Anzeigename", "Profilbild", "Mastodonlink", "Bio", "Gesamtdistanz", "Gesamtzeit", "Programmversion"],
                "Wert": [
                    lastUpdated or "N/A",
                    displayname or ", ".join(user_list),
                    'N/A',
                    'N/A',
                    f'Gemeinsame Auswertung für {len(user_list)} Nutzer',
                    f"{(totalDist / 1000):.2f} km" if totalDist else "0 km",
                    f"{int(totalDur // 60)}:{int(totalDur % 60):02d}",
                    "traewelling_analysis_v11.py"
                ]
            })
        return pd.DataFrame()

    single_user = user_list[0] if user_list else ""
    cursor.execute("SELECT lastUpdated, displayname, profilepicture, mastodonUrl, bio, totalDistance, totalDuration FROM users WHERE username = ?", (single_user,))
    row = cursor.fetchone()
    if row:
        lastUpdated, displayname, profilepicture, mastodon, bio, totalDist, totalDur = row
        totalDur = totalDur or 0
        totalDist = totalDist or 0
        return pd.DataFrame({
            "Label": ["Datenstand", "Anzeigename", "Profilbild", "Mastodonlink", "Bio", "Gesamtdistanz", "Gesamtzeit", "Programmversion"],
            "Wert": [
                lastUpdated, 
                displayname or 'N/A', 
                f'=HYPERLINK("{profilepicture}", "{profilepicture}")' if profilepicture else 'Kein Link',
                f'=HYPERLINK("{mastodon}", "{mastodon}")' if mastodon else 'Kein Link',
                bio or 'N/A',
                f"{totalDist / 1000} km",
                f"{int(totalDur/60)}:{totalDur%60:02d}",
                "traewelling_analysis_v11.py"
            ]
        })
    return pd.DataFrame()


def create_shared_meta_dataframe(conn: sqlite3.Connection, usernames: list[str], start_date: str = '',
                                 end_date: str = '') -> pd.DataFrame:
    users_with_journeys = []
    users_without_journeys = []

    # Prüfen, ob der jeweilige User im angegebenen Zeitraum Fahrten hat
    for u in usernames:
        if check_for_user_journeys(conn, u, start_date, end_date):
            users_with_journeys.append(u)
        else:
            users_without_journeys.append(u)

    return pd.DataFrame({
        "Label": [
            "Datenstand (Export)",
            "Programmversion",
            "Startdatum des Exports",
            "Enddatum des Exports",
            "Anzahl berücksichtigter User",
            "User mit Fahrten",
            "User ohne Fahrten"
        ],
        "Wert": [
            datetime.now().strftime("%d.%m.%Y %H:%M:%S"),
            "traewelling_analysis_v11.py",
            start_date if start_date else "Kein Startdatum (Alle)",
            end_date if end_date else "Kein Enddatum (Alle)",
            f'{len(usernames)}',
            ", ".join(users_with_journeys) if users_with_journeys else "-",
            ", ".join(users_without_journeys) if users_without_journeys else "-"
        ]
    })


# ==========================================
# EXCEL-BAUKASTEN: PARAMETER & DEFAULT CONFIG
# ==========================================
AVAILABLE_GROUP_COLUMNS = {
    # Fahrzeug & Betrieb
    'category': {'sql': 'j.category', 'label': 'Kategorie', 'category': 'Fahrzeug & Betrieb'},
    'operatorName': {'sql': 'j.operatorName', 'label': 'Betreiber', 'category': 'Fahrzeug & Betrieb'},
    'lineName': {'sql': 'j.lineName', 'label': 'Linie', 'category': 'Fahrzeug & Betrieb'},
    'lineNumber': {'sql': 'j.lineNumber', 'label': 'Liniennummer', 'category': 'Fahrzeug & Betrieb'},
    'journeyNumber': {'sql': 'j.journeyNumber', 'label': 'Fahrtnummer', 'category': 'Fahrzeug & Betrieb'},
    'locomotiveClass': {'sql': 'j.locomotiveClass', 'label': 'Baureihe', 'category': 'Fahrzeug & Betrieb'},
    'vehicleNumber': {'sql': 'j.vehicleNumber', 'label': 'Fahrzeugnummer', 'category': 'Fahrzeug & Betrieb'},
    'wagonClass': {'sql': 'j.wagonClass', 'label': 'Wagenbauart', 'category': 'Fahrzeug & Betrieb'},
    'wagon': {'sql': 'j.wagon', 'label': 'Wagennummer', 'category': 'Fahrzeug & Betrieb'},
    'seat': {'sql': 'j.seat', 'label': 'Sitzplatz', 'category': 'Fahrzeug & Betrieb'},
    # Tarif, Komfort & Träwelling-Tags
    'business': {'sql': 'j.business', 'label': 'Fahrtgrund', 'category': 'Tarif & Träwelling-Tags'},
    'ticket': {'sql': 'j.ticket', 'label': 'Ticket', 'category': 'Tarif & Träwelling-Tags'},
    'travelClass': {'sql': 'j.travelClass', 'label': 'Reiseklasse', 'category': 'Tarif & Träwelling-Tags'},
    'price': {'sql': 'j.price', 'label': 'Fahrpreis', 'category': 'Tarif & Träwelling-Tags'},
    'trainUtilization': {'sql': 'j.trainUtilization', 'label': 'Auslastung', 'category': 'Tarif & Träwelling-Tags'},
    'role': {'sql': 'j.role', 'label': 'Rolle', 'category': 'Tarif & Träwelling-Tags'},
    'passengerRights': {'sql': 'j.passengerRights', 'label': 'Fahrgastrechte', 'category': 'Tarif & Träwelling-Tags'},
    'socialStatus': {'sql': 'j.socialStatus', 'label': 'Sozialstatus', 'category': 'Tarif & Träwelling-Tags'},
    'event': {'sql': 'j.event', 'label': 'Event', 'category': 'Tarif & Träwelling-Tags'},
    # Haltestellen & Geografie (Start / Ziel)
    'origin.stopName': {'sql': 'origin.stopName', 'label': 'Starthaltestelle', 'category': 'Haltestellen & Geografie'},
    'destination.stopName': {'sql': 'destination.stopName', 'label': 'Zielhaltestelle', 'category': 'Haltestellen & Geografie'},
    'origin.city': {'sql': 'origin.city', 'label': 'Start-Stadt', 'category': 'Haltestellen & Geografie'},
    'destination.city': {'sql': 'destination.city', 'label': 'Ziel-Stadt', 'category': 'Haltestellen & Geografie'},
    'origin.admin2Dist': {'sql': 'origin.admin2Dist', 'label': 'Start-Bezirk/Kreis', 'category': 'Haltestellen & Geografie'},
    'destination.admin2Dist': {'sql': 'destination.admin2Dist', 'label': 'Ziel-Bezirk/Kreis', 'category': 'Haltestellen & Geografie'},
    'origin.admin1State': {'sql': 'origin.admin1State', 'label': 'Start-Bundesland/Region', 'category': 'Haltestellen & Geografie'},
    'destination.admin1State': {'sql': 'destination.admin1State', 'label': 'Ziel-Bundesland/Region', 'category': 'Haltestellen & Geografie'},
    'origin.countryName': {'sql': 'origin.countryName', 'label': 'Start-Land', 'category': 'Haltestellen & Geografie'},
    'destination.countryName': {'sql': 'destination.countryName', 'label': 'Ziel-Land', 'category': 'Haltestellen & Geografie'},
    'originPlatformReal': {'sql': 'j.originPlatformReal', 'label': 'Start-Gleis/Steig', 'category': 'Haltestellen & Geografie'},
    'destinationPlatformReal': {'sql': 'j.destinationPlatformReal', 'label': 'Ziel-Gleis/Steig', 'category': 'Haltestellen & Geografie'},
    'origin.timezone': {'sql': 'origin.timezone', 'label': 'Start-Zeitzone', 'category': 'Haltestellen & Geografie'},
    'destination.timezone': {'sql': 'destination.timezone', 'label': 'Ziel-Zeitzone', 'category': 'Haltestellen & Geografie'},
    # System & Zeit-Ableitungen
    'clientName': {'sql': 'j.clientName', 'label': 'Check-In-Tool', 'category': 'System & Zeit'},
    'visibility': {'sql': 'j.visibility', 'label': 'Sichtbarkeit', 'category': 'System & Zeit'},
    'realtimeAvailability': {'sql': 'j.realtimeAvailability', 'label': 'Echtzeit verfügbar', 'category': 'System & Zeit'},
    'realtimeFromDataprovider': {'sql': 'j.realtimeFromDataprovider', 'label': 'Echtzeit (Anbieter)', 'category': 'System & Zeit'},
    'hafasId': {'sql': 'j.hafasId', 'label': 'HAFAS-ID', 'category': 'System & Zeit'},
    'year_planned': {'sql': "strftime('%Y', j.departurePlanned)", 'label': 'Jahr (Plan)', 'category': 'System & Zeit'},
    'month_year_planned': {'sql': "strftime('%Y-%m', j.departurePlanned)", 'label': 'Monat (JJJJ-MM)', 'category': 'System & Zeit'},
    'month_planned': {'sql': "strftime('%m', j.departurePlanned)", 'label': 'Kalendermonat', 'category': 'System & Zeit'},
    'date_planned': {'sql': "date(j.departurePlanned)", 'label': 'Kalendertag', 'category': 'System & Zeit'},
}

AVAILABLE_TEMPORAL_TYPES = {
    'time_of_day': 'Tageszeiten (30-Min-Fenster)',
    'weekday': 'Wochentage',
    'month': 'Monat (01–12)',
    'month_year': 'Monate im Jahr (JJJJ-MM)',
    'date': 'Tag (Datum)',
    'year': 'Jahr'
}

AVAILABLE_GEO_COLUMNS = {
    'countryName': 'Länder',
    'city': 'Städte',
    'admin1State': 'Regionen / Bundesländer',
    'admin2Dist': 'Bezirke / Kreise',
    'officialName': 'Offizielle Ländernamen',
    'countryCode': 'Ländercodes (ISO)',
    'timezone': 'Zeitzonen'
}

SHEET_METRICS_SCHEMA = {
    'meta': {
        'mode': 'rows',
        'key_col': 'Label',
        'label': 'Zeilen im Meta-Tabellenblatt',
        'items': [
            'Datenstand', 'Anzeigename', 'Profilbild', 'Mastodonlink',
            'Bio', 'Gesamtdistanz', 'Gesamtzeit', 'Programmversion'
        ]
    },
    'journeys': {
        'mode': 'columns',
        'fixed_cols': ['User'],
        'label': 'Spalten in der Fahrtenliste',
        'items': [
            'User', 'Linie', 'Kategorie', 'Fahrtnummer', 'Betreiber', 'Grund', 'Fahrzeugnummer',
            'Abfahrtshaltestelle', 'Abfahrt geplant', 'Abfahrt real', 'Abw ab',
            'Zwischenhaltestellen', 'Zielstation', 'Ankunft geplant', 'Ankunft real', 'Abw an',
            'Reisezeit plan (min)', 'Reisezeit (min)', 'Reisezeit (hh:mm)', 'Delta', 'Delta pro Planzeit',
            'Entfernung (m)', 'Entfernung (km)', 'Luftlinie Fahrt (km)', 'Luftlinie zur Vorfahrt (km)',
            'Umweg Faktor', 'Geschwindigkeit (km/h)', 'Punkte', 'Likes', 'Statustext',
            'Besuchte Länder', 'Link'
        ]
    },
    'stats': {
        'mode': 'rows',
        'key_col': 'Metrik',
        'label': 'Statistik-Metriken (Zeilen)',
        'items': [
            'Fahrten', 'Tage', 'Linien', 'Betreiber', 'Haltestellen',
            'Abfahrtsverspätung', 'Ankunftsverspätung', 'Zeit (min)', 'Zeit (hh:mm)',
            'Distanz (m)', 'Distanz (km)', 'Luftlinie Fahrten (km)', 'Luftlinie zwischen Fahrten (km)',
            'Punkte', 'Likes', 'Tracking-Lücke', 'Umweg Faktor', 'Geschwindigkeit',
            'Echtzeitquote', 'Verfrüht', 'Pünktlich', '3 Minuten oder mehr verspätet',
            '6 Minuten oder mehr verspätet', '15 Minuten oder mehr verspätet',
            '60 Minuten oder mehr verspätet', 'Ø Zwischenhalte'
        ]
    },
    'stops': {
        'mode': 'columns',
        'fixed_cols': 1,
        'label': 'Metrik-Spalten (Haltestellen ohne Via)',
        'items': ['Besuche', 'Hub-Distanz-Wert', 'Letzter Besuch']
    },
    'stops_via': {
        'mode': 'columns',
        'fixed_cols': 1,
        'label': 'Metrik-Spalten (Haltestellen mit Via)',
        'items': ['Ohne Via', 'Nur Via', 'insgesamt', 'Umsteigequote (%)', 'realative Umsteigequote (%)', 'Hub-Distanz-Wert', 'Letzter Besuch']
    },
    'extended_stats': {
        'mode': 'rows',
        'key_col': 'Beschreibung',
        'label': 'Metriken der erweiterten Statistik (Zeilen)',
        'items': [
            'Aktionsradius (km)', 'RMSE der Abweichung von Realtimeanbieter',
            'Sigma Ankunftsverspätung (σ)', 'Nördlichste Haltestelle',
            'Östlichste Haltestelle', 'Südlichste Haltestelle',
            'Westlichste Haltestelle', 'Größte Distanz zum Hub'
        ]
    },
    'grouped': {
        'mode': 'columns',
        'fixed_cols': 'dynamic_args',
        'label': 'Berechnete Statistik-Spalten (Gruppierung)',
        'default_items': [
            'Fahrten', 'Distanz (km)', 'Anteil an Gesamtdistanz (%)', 'Umweg Faktor',
            'Zeit (min)', 'Anteil an Gesamtzeit (%)', '∅ Geschwindigkeit', '∅ Verspätung (min)',
            '3 Minuten und mehr (%)', '6 Minuten und mehr (%)', '15 Minuten und mehr (%)',
            'Punkte', '∅ Zwischenhalte'
        ],
        'items': [
            'Fahrten', 'Tage', 'Linien', 'Betreiber', 'Haltestellen',
            'Distanz (km)', 'Distanz (m)', 'Anteil an Gesamtdistanz (%)',
            'Luftlinie Fahrten (km)', 'Luftlinie zwischen Fahrten (km)', 'Tracking-Lücke (%)', 'Umweg Faktor',
            'Zeit (min)', 'Zeit (hh:mm)', 'Anteil an Gesamtzeit (%)',
            '∅ Geschwindigkeit', 'Abfahrtsverspätung (min)', 'Ankunftsverspätung (min)',
            '∅ Abfahrtsverspätung (min)', '∅ Verspätung (min)',
            'Echtzeitquote (%)', 'Verfrüht (%)', 'Pünktlich (%)',
            '3 Minuten und mehr (%)', '6 Minuten und mehr (%)',
            '15 Minuten und mehr (%)', '60 Minuten und mehr (%)',
            'Punkte', 'Likes', '∅ Zwischenhalte'
        ]
    },
    'temporal': {
        'mode': 'columns',
        'fixed_cols': 1,
        'label': 'Berechnete Statistik-Spalten (Zeitreihen)',
        'default_items': [
            'Fahrten', 'Zeit (min)', 'Anteil Zeit (%)', 'Distanz (km)',
            'Anteil Distanz (%)', '∅ Geschwindigkeit (km/h)', '∅ Ankunftsverspätung (min)',
            '∅ Minuten pro aktivem Tag', '∅ Distanz pro aktivem Tag (km)'
        ],
        'items': [
            'Fahrten', 'Tage', 'Linien', 'Betreiber', 'Haltestellen',
            'Zeit (min)', 'Zeit (hh:mm)', 'Anteil Zeit (%)',
            'Distanz (km)', 'Distanz (m)', 'Anteil Distanz (%)',
            'Luftlinie Fahrten (km)', 'Luftlinie zwischen Fahrten (km)',
            'Tracking-Lücke (%)', 'Umweg Faktor',
            '∅ Geschwindigkeit (km/h)', '∅ Minuten pro aktivem Tag', '∅ Distanz pro aktivem Tag (km)',
            'Abfahrtsverspätung (min)', 'Ankunftsverspätung (min)',
            '∅ Abfahrtsverspätung (min)', '∅ Ankunftsverspätung (min)',
            'Echtzeitquote (%)', 'Verfrüht (%)', 'Pünktlich (%)',
            '3 Minuten und mehr (%)', '6 Minuten und mehr (%)',
            '15 Minuten und mehr (%)', '60 Minuten und mehr (%)',
            'Punkte', 'Likes', '∅ Zwischenhalte'
        ]
    },
    'geo': {
        'mode': 'columns',
        'fixed_cols': 1,
        'label': 'Spalten (Geografie-Ranking)',
        'items': ['Besuche']
    },
    'shared_meta': {
        'mode': 'rows',
        'key_col': 'Label',
        'label': 'Zeilen im Team-Meta-Blatt',
        'items': [
            'Datenstand (Export)', 'Programmversion', 'Startdatum des Exports',
            'Enddatum des Exports', 'Anzahl berücksichtigter User',
            'User mit Fahrten', 'User ohne Fahrten'
        ]
    },
    'shared_stats': {
        'mode': 'columns',
        'fixed_cols': ['User'],
        'label': 'Vergleichs-Metriken im Team-Statistik-Blatt (Spalten)',
        'items': [
            'Fahrten', 'Tage', 'Fahrten pro Tag', 'Linien', 'Betreiber', 'Haltestellen',
            'Zeit (min)', 'Zeit (hh:mm)', 'Distanz (km)', 'Luftlinie Fahrten (km)',
            'Luftlinie zwischen Fahrten (km)', 'Tracking-Lücke (%)', 'Umweg Faktor',
            'Abfahrtsverspätung (min)', 'Ankunftsverspätung (min)', 'Punkte', 'Likes',
            'Echtzeitquote (%)', 'Verfrüht (%)', 'Pünktlich (%)',
            '3 Minuten oder mehr verspätet (%)', '6 Minuten oder mehr verspätet (%)',
            '15 Minuten oder mehr verspätet (%)', '60 Minuten oder mehr verspätet (%)',
            '∅ Zwischenhalte'
        ]
    },
    'shared_stops': {
        'mode': 'columns',
        'fixed_cols': ['Haltestelle', 'User'],
        'label': 'Metrik-Spalten (Gemeinsame Haltestellen)',
        'items': ['Besuche insgesamt', 'Ohne Via', 'Nur Via', 'Umstiegquote (%)']
    },
    'shared_journeys': {
        'mode': 'columns',
        'fixed_cols': [],
        'label': 'Spalten (Gemeinsame Fahrten)',
        'items': [
            'Kategorie', 'Linie', 'User', 'Starthaltestelle',
            'Abfahrtszeit (plan)', 'Abfahrtszeit (ist)', 'Zielhaltestelle',
            'Ankunftszeit (plan)', 'Ankunftszeit (ist)', 'Entfernung (km)',
            'Punkte', 'Link'
        ]
    },
    'shared_grouped': {
        'mode': 'columns',
        'fixed_cols': 'dynamic_shared_args',
        'label': 'Vergleichs-Spalten (Gruppierter Team-Vergleich)',
        'default_items': [
            'Fahrten', 'Distanz (km)', 'Umweg Faktor', 'Zeit (hh:mm)',
            'Zeit (min)', 'Geschwindigkeit (km/h)', '∅ Verspätung (min)'
        ],
        'items': [
            'Fahrten', 'Tage', 'Linien', 'Betreiber', 'Haltestellen',
            'Distanz (km)', 'Distanz (m)', 'Luftlinie Fahrten (km)', 'Luftlinie zwischen Fahrten (km)',
            'Tracking-Lücke (%)', 'Umweg Faktor', 'Zeit (hh:mm)', 'Zeit (min)',
            'Geschwindigkeit (km/h)', 'Abfahrtsverspätung (min)', 'Ankunftsverspätung (min)',
            '∅ Abfahrtsverspätung (min)', '∅ Verspätung (min)',
            'Echtzeitquote (%)', 'Verfrüht (%)', 'Pünktlich (%)',
            '3 Minuten und mehr (%)', '6 Minuten und mehr (%)',
            '15 Minuten und mehr (%)', '60 Minuten und mehr (%)',
            'Punkte', 'Likes', '∅ Zwischenhalte'
        ]
    }
}


def apply_sheet_metrics(df: pd.DataFrame, sheet_type: str, selected_metrics: list | None, num_group_args: int = 1) -> pd.DataFrame:
    """Filtert und sortiert die Spalten bzw. Zeilen eines DataFrames anhand der vom User gewählten Metrik-Liste."""
    if df is None or df.empty or sheet_type not in SHEET_METRICS_SCHEMA:
        return df

    schema = SHEET_METRICS_SCHEMA[sheet_type]
    if not selected_metrics:
        selected_metrics = schema.get('default_items')
    if not selected_metrics:
        return df

    mode = schema.get('mode')

    if mode == 'rows':
        key_col = schema['key_col']
        existing_keys = set(df[key_col].tolist())
        valid_metrics = [m for m in selected_metrics if m in existing_keys]
        if not valid_metrics:
            return df
        df_filtered = df[df[key_col].isin(valid_metrics)].copy()
        df_filtered['__sort_order__'] = pd.Categorical(df_filtered[key_col], categories=valid_metrics, ordered=True)
        df_filtered = df_filtered.sort_values('__sort_order__').drop(columns=['__sort_order__']).reset_index(drop=True)
        return df_filtered

    elif mode == 'columns':
        fixed_spec = schema.get('fixed_cols', [])
        all_cols = list(df.columns)

        if isinstance(fixed_spec, int):
            prefix_cols = all_cols[:fixed_spec]
        elif fixed_spec == 'dynamic_args':
            prefix_cols = all_cols[:max(1, num_group_args)]
        elif fixed_spec == 'dynamic_shared_args':
            # Gruppierungsspalten + 'User'-Spalte bleiben vorne fixiert
            prefix_cols = all_cols[:max(1, num_group_args) + 1]
        elif isinstance(fixed_spec, list):
            prefix_cols = [c for c in fixed_spec if c in all_cols]
        else:
            prefix_cols = []

        metric_cols = [m for m in selected_metrics if m in all_cols and m not in prefix_cols]
        if not metric_cols and not prefix_cols:
            return df

        final_cols = prefix_cols + metric_cols
        return df[final_cols]

    return df


def resolve_filtered_status_ids(conn: sqlite3.Connection, usernames: list[str], start_date: str = '', end_date: str = '', extra_filters: list[dict] = None) -> list[int]:
    if not extra_filters:
        return []
    if isinstance(usernames, str):
        usernames = [usernames]
    placeholders = ','.join(['?'] * len(usernames))
    conds = [f"j_flt.username IN ({placeholders})"]
    params = list(usernames)

    if start_date:
        conds.append("COALESCE(j_flt.arrivalFinal, j_flt.arrivalPlanned) > ?")
        params.append(start_date)
    if end_date:
        e_val = end_date + 'T23:59:59' if len(end_date) == 10 else end_date
        conds.append("COALESCE(j_flt.departureFinal, j_flt.departurePlanned) < ?")
        params.append(e_val)

    temporal_filters = []
    for flt in extra_filters:
        col = flt.get('col', '')
        val = flt.get('val')
        if not col or val is None:
            continue
        # Aggregat- und Prozent-Spalten ignorieren
        if any(col.endswith(sfx) for sfx in ('(%)', '(km)', '(min)', '(km/h)')) or col in ('Umweg Faktor', 'Fahrten'):
            continue

        if col.startswith('temporal_'):
            t_type = col.replace('temporal_', '')
            t_val = str(val).strip()
            # Validierung, um fehlerhafte Werte (wie z. B. '4.25' bei month_year) abzufangen
            if t_type == 'time_of_day' and (':' not in t_val or '-' not in t_val):
                continue
            if t_type == 'weekday' and t_val not in ('Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag'):
                continue
            if t_type == 'month' and not re.match(r'^(0?[1-9]|1[0-2])$', t_val):
                continue
            if t_type == 'month_year' and not re.match(r'^\d{4}-(0[1-9]|1[0-2])$', t_val):
                continue
            if t_type == 'date' and not re.match(r'^\d{4}-\d{2}-\d{2}$', t_val):
                continue
            if t_type == 'year' and not re.match(r'^\d{4}$', t_val):
                continue
            temporal_filters.append((t_type, t_val))
        elif col == 'visibility':
            v_str = str(val).lower()
            vis_map = {
                '0': '0', 'öffentlich': '0',
                '1': '1', 'nicht gelistet': '1', 'unlisted': '1',
                '2': '2', 'nur follower': '2', 'follower': '2',
                '3': '3', 'privat': '3', 'private': '3',
                '4': '4', 'angemeldete nutzer': '4', 'authenticated': '4',
                '5': '5', 'enge freunde': '5'
            }
            clean_v = ''.join(c for c in v_str if c.isalnum() or c.isspace()).strip()
            target_code = vis_map.get(clean_v, vis_map.get(str(val).strip(), str(val).strip()))
            conds.append("CAST(j_flt.visibility AS TEXT) = ?")
            params.append(target_code)
        elif col in ('realtimeAvailability', 'realtimeFromDataprovider'):
            v_str = str(val).lower()
            b_val = 1 if ('ja' in v_str or '1' in v_str or 'true' in v_str) else 0
            conds.append(f"j_flt.{col} = ?")
            params.append(b_val)
        elif col in ('username', 'User'):
            conds.append("j_flt.username = ?")
            params.append(str(val))
        elif col in AVAILABLE_GROUP_COLUMNS:
            sql_expr = AVAILABLE_GROUP_COLUMNS[col]['sql'].replace('j.', 'j_flt.')
            if val is None or str(val) == '' or str(val) == 'None':
                conds.append(f"({sql_expr} IS NULL OR CAST({sql_expr} AS TEXT) = '')")
            else:
                conds.append(f"CAST({sql_expr} AS TEXT) = ?")
                params.append(str(val))
        elif col == 'any_stop':
            conds.append("(origin.stopName = ? OR destination.stopName = ?)")
            params.extend([str(val), str(val)])
        elif col == 'any_stop_via':
            conds.append("""(origin.stopName = ? OR destination.stopName = ? OR j_flt.interStops LIKE ? OR EXISTS (
                SELECT 1 FROM trip_stopovers ts
                JOIN stops s_via ON ts.stationId = s_via.id
                WHERE ts.tripId = j_flt.tripId
                  AND j_flt.originStopIndex IS NOT NULL
                  AND j_flt.destinationStopIndex IS NOT NULL
                  AND ts.stopIndex > j_flt.originStopIndex
                  AND ts.stopIndex < j_flt.destinationStopIndex
                  AND COALESCE(ts.cancelled, 0) = 0
                  AND s_via.stopName = ?
            ))""")
            params.extend([str(val), str(val), f'%"{val}"%', str(val)])
        elif col == 'stop_via':
            conds.append("""(j_flt.interStops LIKE ? OR EXISTS (
                SELECT 1 FROM trip_stopovers ts
                JOIN stops s_via ON ts.stationId = s_via.id
                WHERE ts.tripId = j_flt.tripId
                  AND j_flt.originStopIndex IS NOT NULL
                  AND j_flt.destinationStopIndex IS NOT NULL
                  AND ts.stopIndex > j_flt.originStopIndex
                  AND ts.stopIndex < j_flt.destinationStopIndex
                  AND COALESCE(ts.cancelled, 0) = 0
                  AND s_via.stopName = ?
            ))""")
            params.extend([f'%"{val}"%', str(val)])
        elif col in ('delay', 'arrivalDelay', 'departureDelay'):
            target_field = 'j_flt.departureDelay' if col == 'departureDelay' else 'j_flt.arrivalDelay'
            op = flt.get('op', '=')
            if op not in ('>', '>=', '=', '<=', '<'):
                op = '='
            try:
                num_val = int(round(float(val)))
                conds.append(f"(j_flt.realtimeAvailability = 1 AND {target_field} {op} ?)")
                params.append(num_val)
            except (ValueError, TypeError):
                pass
        elif col.startswith('geo_via_') or col.startswith('geo_'):
            is_geo_via = col.startswith('geo_via_')
            g_col = col.replace('geo_via_', '', 1) if is_geo_via else col.replace('geo_', '', 1)
            include_inter_geo = is_geo_via or bool(flt.get('include_inter', False))
            if g_col in AVAILABLE_GEO_COLUMNS:
                if include_inter_geo:
                    conds.append(f"""(origin.{g_col} = ? OR destination.{g_col} = ? OR EXISTS (
                        SELECT 1 FROM trip_stopovers ts
                        JOIN stops s_via ON ts.stationId = s_via.id
                        WHERE ts.tripId = j_flt.tripId
                          AND j_flt.originStopIndex IS NOT NULL
                          AND j_flt.destinationStopIndex IS NOT NULL
                          AND ts.stopIndex > j_flt.originStopIndex
                          AND ts.stopIndex < j_flt.destinationStopIndex
                          AND COALESCE(ts.cancelled, 0) = 0
                          AND s_via.{g_col} = ?
                    ))""")
                    params.extend([str(val), str(val), str(val)])
                else:
                    conds.append(f"(origin.{g_col} = ? OR destination.{g_col} = ?)")
                    params.extend([str(val), str(val)])
        elif col == 'delay_bucket':
            if val == 'early':
                conds.append("(j_flt.arrivalDelay < 0 AND j_flt.realtimeAvailability = 1)")
            elif val == 'ontime':
                conds.append("(j_flt.arrivalDelay = 0 AND j_flt.realtimeAvailability = 1)")
            elif val == 'del_3':
                conds.append("(j_flt.arrivalDelay >= 3)")
            elif val == 'del_6':
                conds.append("(j_flt.arrivalDelay >= 6)")
            elif val == 'del_15':
                conds.append("(j_flt.arrivalDelay >= 15)")
            elif val == 'del_60':
                conds.append("(j_flt.arrivalDelay >= 60)")

    query = f"""
        SELECT j_flt.statusId, j_flt.departureFinal, origin.timezone AS origin_tz, j_flt.durationReal
        FROM journeys j_flt
        LEFT JOIN stops origin ON j_flt.originId = origin.id
        LEFT JOIN stops destination ON j_flt.destinationId = destination.id
        WHERE {' AND '.join(conds)}
    """
    cursor = conn.cursor()
    cursor.execute(query, params)
    rows = cursor.fetchall()

    if not temporal_filters:
        return [r[0] for r in rows]

    # Zeitliche Bucket-Filterung unter Berücksichtigung lokaler Zeitzonen
    matched_ids = []
    weekdays = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag']
    for sid, dep_utc, tz, dur in rows:
        if not dep_utc:
            continue
        loc_dt = format_utc_to_datatime(dep_utc, tz or 'Europe/Berlin')
        if not loc_dt:
            continue
        duration = int(dur) if dur and dur > 0 else 1
        # Prüfe alle 30-Min-Fragmente der Fahrt
        rem = duration
        cur = loc_dt
        buckets_for_trip = defaultdict(set)
        while rem > 0:
            start_m = (cur.minute // 30) * 30
            end_t = cur.replace(minute=start_m, second=0) + timedelta(minutes=30)
            buckets_for_trip['time_of_day'].add(f"{cur.hour:02d}:{start_m:02d} - {end_t.hour % 24:02d}:{end_t.minute:02d}")
            buckets_for_trip['weekday'].add(weekdays[cur.weekday()])
            buckets_for_trip['date'].add(cur.strftime('%Y-%m-%d'))
            buckets_for_trip['month_year'].add(cur.strftime('%Y-%m'))
            buckets_for_trip['month'].add(cur.strftime('%m'))
            buckets_for_trip['year'].add(cur.strftime('%Y'))
            step = min(rem, 30 - (cur.minute % 30))
            rem -= step
            cur += timedelta(minutes=step)

        if all(target_val in buckets_for_trip[t_type] for t_type, target_val in temporal_filters):
            matched_ids.append(sid)

    return matched_ids


@contextmanager
def interactive_filter_context(conn: sqlite3.Connection, usernames: list[str], start_date: str = '', end_date: str = '', extra_filters: list[dict] = None):
    prev_clause = getattr(_INTERACTIVE_FILTER_CTX, 'sql_clause', '')
    prev_stop_clause = getattr(_INTERACTIVE_FILTER_CTX, 'stop_clause', '')
    prev_stop_params = getattr(_INTERACTIVE_FILTER_CTX, 'stop_params', [])
    try:
        stop_conds = []
        stop_params = []
        if extra_filters:
            sids = resolve_filtered_status_ids(conn, usernames, start_date, end_date, extra_filters)
            if sids:
                sids_csv = ",".join(str(int(i)) for i in sids)
                _INTERACTIVE_FILTER_CTX.sql_clause = f" AND statusId IN ({sids_csv})"
            else:
                _INTERACTIVE_FILTER_CTX.sql_clause = " AND 1=0"

            for flt in extra_filters:
                col = flt.get('col', '')
                val = flt.get('val')
                if col.startswith('geo_via_') or col.startswith('geo_'):
                    g_col = col.replace('geo_via_', '', 1) if col.startswith('geo_via_') else col.replace('geo_', '', 1)
                    if g_col in AVAILABLE_GEO_COLUMNS and val is not None:
                        stop_conds.append(f"s.{g_col} = ?")
                        stop_params.append(str(val))
        else:
            _INTERACTIVE_FILTER_CTX.sql_clause = ""

        _INTERACTIVE_FILTER_CTX.stop_clause = (" AND " + " AND ".join(stop_conds)) if stop_conds else ""
        _INTERACTIVE_FILTER_CTX.stop_params = stop_params
        yield
    finally:
        _INTERACTIVE_FILTER_CTX.sql_clause = prev_clause
        _INTERACTIVE_FILTER_CTX.stop_clause = prev_stop_clause
        _INTERACTIVE_FILTER_CTX.stop_params = prev_stop_params


DEFAULT_EXCEL_SETTINGS = {
    'user_sheets': [
        {'sheet_name': 'Meta', 'type': 'meta', 'index': False, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'Fahrtenliste', 'type': 'journeys', 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Statistiken', 'type': 'stats', 'index': False, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'Haltestelle', 'type': 'stops', 'index': True, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'Haltestellen (mit Via)', 'type': 'stops_via', 'index': True, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'erweiterte Statistik', 'type': 'extended_stats', 'index': False, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'Kategorie', 'type': 'grouped', 'args': ['category'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Betreiber', 'type': 'grouped', 'args': ['operatorName'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Fahrtgrund', 'type': 'grouped', 'args': ['business'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Linien', 'type': 'grouped', 'args': ['operatorName', 'lineName'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 2, 'enabled': True},
        {'sheet_name': 'Verbindungen', 'type': 'grouped', 'args': ['origin.stopName', 'destination.stopName'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 2, 'enabled': True},
        {'sheet_name': 'Baureihe', 'type': 'grouped', 'args': ['locomotiveClass'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Fahrzeugnummer', 'type': 'grouped', 'args': ['vehicleNumber'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Check-In-Tool', 'type': 'grouped', 'args': ['clientName'], 'sort_by_distance': True, 'exclude_empty': False, 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Tageszeiten', 'type': 'temporal', 'grouping_type': 'time_of_day', 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Wochentage', 'type': 'temporal', 'grouping_type': 'weekday', 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Monat', 'type': 'temporal', 'grouping_type': 'month', 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Monate im Jahr', 'type': 'temporal', 'grouping_type': 'month_year', 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Tag', 'type': 'temporal', 'grouping_type': 'date', 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Jahr', 'type': 'temporal', 'grouping_type': 'year', 'index': False, 'freeze_rows': 1, 'enabled': True},
        {'sheet_name': 'Länder', 'type': 'geo', 'geo_column': 'countryName', 'index': True, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'Städte', 'type': 'geo', 'geo_column': 'city', 'index': True, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'Regionen_Bundesländer', 'type': 'geo', 'geo_column': 'admin1State', 'index': True, 'freeze_rows': 0, 'enabled': True},
        {'sheet_name': 'Bezirke_Kreise', 'type': 'geo', 'geo_column': 'admin2Dist', 'index': True, 'freeze_rows': 0, 'enabled': True},
    ],
    'shared_sheets': [
        {'sheet_name': 'Meta', 'type': 'shared_meta', 'freeze_cols': 0, 'enabled': True},
        {'sheet_name': 'Statistik', 'type': 'shared_stats', 'freeze_cols': 1, 'enabled': True},
        {'sheet_name': 'Haltestellen', 'type': 'shared_stops', 'freeze_cols': 2, 'enabled': True},
        {'sheet_name': 'Haltestellen (filterbar)', 'type': 'shared_stops_filterable', 'freeze_cols': 1, 'enabled': True},
        {'sheet_name': 'Gemeinsame Fahrten', 'type': 'shared_journeys', 'freeze_cols': 3, 'enabled': True},
        {'sheet_name': 'Kategorie', 'type': 'shared_grouped', 'args': ['category'], 'min_users': 2, 'sort_by_distance': True, 'exclude_empty': False, 'freeze_cols': 2, 'enabled': True},
        {'sheet_name': 'Betreiber', 'type': 'shared_grouped', 'args': ['operatorName'], 'min_users': 2, 'sort_by_distance': True, 'exclude_empty': False, 'freeze_cols': 2, 'enabled': True},
        {'sheet_name': 'Linie', 'type': 'shared_grouped', 'args': ['lineName'], 'min_users': 2, 'sort_by_distance': True, 'exclude_empty': False, 'freeze_cols': 2, 'enabled': True},
        {'sheet_name': 'Fahrzeugnummer', 'type': 'shared_grouped', 'args': ['vehicleNumber'], 'min_users': 2, 'sort_by_distance': True, 'exclude_empty': False, 'freeze_cols': 2, 'enabled': True},
        {'sheet_name': 'Baureihe', 'type': 'shared_grouped', 'args': ['locomotiveClass'], 'min_users': 2, 'sort_by_distance': True, 'exclude_empty': False, 'freeze_cols': 2, 'enabled': True},
        {'sheet_name': 'Check-In-Tool', 'type': 'shared_grouped', 'args': ['clientName'], 'min_users': 2, 'sort_by_distance': True, 'exclude_empty': False, 'freeze_cols': 2, 'enabled': True},
    ]
}


def get_default_excel_settings() -> dict:
    return json.loads(json.dumps(DEFAULT_EXCEL_SETTINGS))


def get_user_excel_settings(conn: sqlite3.Connection, username: str) -> dict:
    if not username:
        return get_default_excel_settings()
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT excel_settings FROM user_login_data WHERE owner = ?", (username,))
        row = cursor.fetchone()
    except sqlite3.OperationalError:
        return get_default_excel_settings()
    if row and row[0]:
        try:
            parsed = json.loads(row[0])
            if isinstance(parsed, dict):
                defaults = get_default_excel_settings()
                if 'user_sheets' not in parsed or not isinstance(parsed['user_sheets'], list):
                    parsed['user_sheets'] = defaults['user_sheets']
                if 'shared_sheets' not in parsed or not isinstance(parsed['shared_sheets'], list):
                    parsed['shared_sheets'] = defaults['shared_sheets']
                legacy_ril_cols = {'origin.rilIdentifier', 'destination.rilIdentifier'}
                for list_key in ('user_sheets', 'shared_sheets'):
                    for sheet in parsed[list_key]:
                        if not isinstance(sheet, dict):
                            continue
                        args = sheet.get('args')
                        if isinstance(args, list) and any(col in legacy_ril_cols for col in args):
                            cleaned_args = [col for col in args if col not in legacy_ril_cols]
                            if cleaned_args:
                                sheet['args'] = cleaned_args
                            elif sheet.get('type') in ('grouped', 'shared_grouped'):
                                sheet['args'] = ['category']
                                sheet['enabled'] = False
                            else:
                                sheet['args'] = cleaned_args
                return parsed
        except Exception:
            pass
    return get_default_excel_settings()


def save_user_excel_settings(conn: sqlite3.Connection, username: str, settings_dict: dict) -> None:
    cursor = conn.cursor()
    settings_json = json.dumps(settings_dict, ensure_ascii=True)
    cursor.execute(
        """INSERT INTO user_login_data (owner, excel_settings, last_updated)
           VALUES (?, ?, ?)
           ON CONFLICT(owner) DO UPDATE SET
               excel_settings = excluded.excel_settings""",
        (username, settings_json, datetime.now().isoformat())
    )
    conn.commit()


def sanitize_sheet_name(raw_name: str, used_names: set) -> str:
    """Stellt sicher, dass Excel-Tabellenblattnamen <= 31 Zeichen, gültig und eindeutig sind."""
    clean = re.sub(r'[\[\]\:\*\?\/\\]', '_', str(raw_name or 'Sheet')).strip()
    if not clean:
        clean = 'Sheet'
    base = clean[:31]
    candidate = base
    counter = 2
    while candidate.lower() in used_names:
        suffix = f"_{counter}"
        candidate = base[:31 - len(suffix)] + suffix
        counter += 1
    used_names.add(candidate.lower())
    return candidate


def _build_stop_visits_cte(date_query: str, include_inter: bool = False, include_username: bool = False, include_visit_time: bool = False) -> str:
    """Erzeugt eine gemeinsame SQL-CTE (`filtered_journeys`, `all_visits`) für direkte Halte und optional Zwischenhalte aus `trip_stopovers`."""
    fj_cols = ["originId", "destinationId"]
    if include_username:
        fj_cols.append("username")
    if include_visit_time or include_inter:
        fj_cols.append("departurePlanned")
    if include_visit_time:
        fj_cols.append("arrivalPlanned")
    if include_inter:
        fj_cols.extend(["tripId", "originStopIndex", "destinationStopIndex"])

    o_sel = ["originId AS stopId"]
    d_sel = ["destinationId AS stopId"]
    v_sel = ["ts.stationId AS stopId"]
    if include_username:
        o_sel.insert(0, "username")
        d_sel.insert(0, "username")
        v_sel.insert(0, "fj.username")
    if include_visit_time:
        o_sel.append("departurePlanned AS visitTime")
        d_sel.append("arrivalPlanned AS visitTime")
        v_sel.append("COALESCE(ts.departurePlanned, ts.arrivalPlanned, fj.departurePlanned) AS visitTime")
    o_sel.append("0 AS is_via")
    d_sel.append("0 AS is_via")
    v_sel.append("1 AS is_via")

    branches = [
        f"SELECT {', '.join(o_sel)} FROM filtered_journeys",
        f"SELECT {', '.join(d_sel)} FROM filtered_journeys",
    ]
    if include_inter:
        branches.append(f"""SELECT {', '.join(v_sel)}
        FROM filtered_journeys fj
        JOIN trip_stopovers ts ON fj.tripId = ts.tripId
        WHERE fj.originStopIndex IS NOT NULL
          AND fj.destinationStopIndex IS NOT NULL
          AND ts.stopIndex > fj.originStopIndex
          AND ts.stopIndex < fj.destinationStopIndex
          AND COALESCE(ts.cancelled, 0) = 0""")

    union_sql = "\n        UNION ALL\n        ".join(branches)
    return f"""WITH filtered_journeys AS (
        SELECT {', '.join(fj_cols)}
        FROM journeys {date_query}
    ),
    all_visits AS (
        {union_sql}
    )"""


def create_geo_dataframe(conn: sqlite3.Connection, username: str, geo_column: str, start_date: str = '', end_date: str = '', include_inter: bool = False) -> pd.DataFrame:
    if geo_column not in AVAILABLE_GEO_COLUMNS:
        geo_column = 'countryName'
    params, date_query = params_and_date_query(username, start_date, end_date)
    beautiful_name = AVAILABLE_GEO_COLUMNS.get(geo_column, geo_column)
    stop_clause = getattr(_INTERACTIVE_FILTER_CTX, 'stop_clause', '')
    stop_params = getattr(_INTERACTIVE_FILTER_CTX, 'stop_params', [])
    cte_sql = _build_stop_visits_cte(date_query, include_inter=bool(include_inter))

    query = f"""
    {cte_sql}
    SELECT s.{geo_column} AS '{beautiful_name}', COUNT(*) AS Besuche
    FROM all_visits v
    JOIN stops s ON v.stopId = s.id
    WHERE s.{geo_column} IS NOT NULL AND s.{geo_column} != '' {stop_clause}
    GROUP BY s.{geo_column}
    ORDER BY Besuche DESC
    """
    df = pd.read_sql_query(query, conn, params=params + stop_params)
    if not df.empty:
        df.index = df['Besuche'].rank(method='min', ascending=False).astype(int)
    df = df.rename(columns={beautiful_name: f'{beautiful_name} ({len(df)})'})
    df.index.name = 'Platz'
    return df


def create_user_stats_dataframe(conn: sqlite3.Connection, username: str, start_date: str = '',
                                end_date: str = '') -> pd.DataFrame:
    cursor = conn.cursor()
    params, date_query = params_and_date_query(username, start_date, end_date)

    cursor.execute(f"SELECT DISTINCT date(arrivalFinal) FROM journeys {date_query} ORDER BY date(arrivalFinal)", params)
    dates = [datetime.strptime(row[0], '%Y-%m-%d').date() for row in cursor.fetchall() if row[0]]

    if dates:
        first_day, last_day = dates[0], dates[-1]
        gaps = ((d2 - d1).days - 1 for d1, d2 in zip(dates[:-1], dates[1:]))
        total_time_skipped = sum(gap if gap > 30 else 0 for gap in gaps)
        active_days = (last_day - first_day).days + 1 - total_time_skipped
    else:
        active_days = 1

    query_main = f"""
    SELECT 
        COUNT(statusId) as total_journeys,
        SUM(distance) as total_distance,
        SUM(durationReal) as total_duration,
        SUM(points) as total_points,
        SUM(likes) as total_likes,
        SUM(CASE WHEN realtimeAvailability = 1 THEN departureDelay ELSE 0 END) as total_dep_delay,
        SUM(CASE WHEN realtimeAvailability = 1 THEN arrivalDelay ELSE 0 END) as total_arr_delay,
        COUNT(DISTINCT operatorName || lineName) as unique_lines,
        COUNT(DISTINCT operatorName) as unique_operators,
        SUM(CASE WHEN arrivalDelay >= 3 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_3,
        SUM(CASE WHEN arrivalDelay >= 6 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_6,
        SUM(CASE WHEN arrivalDelay >= 15 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_15,
        SUM(CASE WHEN arrivalDelay >= 60 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_60,
        SUM(CASE WHEN arrivalDelay < 0 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as early,
        SUM(CASE WHEN realtimeAvailability = 1 THEN 1 ELSE 0 END) as realtime_count,
        AVG(interStopsNumber) as avg_inter_stops,
        SUM(CASE WHEN arrivalDelay = 0 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as on_time,
        SUM(distanceStraightLine) as total_straight_dist,
        SUM(distanceToPrevJourney) as total_prev_dist
    FROM journeys {date_query}
    """
    cursor.execute(query_main, params)
    res = cursor.fetchone()

    total_journeys = res[0] or 0
    total_distance = res[1] or 0
    total_duration = res[2] or 0
    total_points = res[3] or 0
    total_likes = res[4] or 0
    rt_dep_delay = res[5] or 0
    rt_arr_delay = res[6] or 0
    unique_lines = res[7] or 0
    unique_operators = res[8] or 0
    del_3, del_6, del_15, del_60 = res[9] or 0, res[10] or 0, res[11] or 0, res[12] or 0
    early, realtime_count = res[13] or 0, res[14] or 0
    avg_inter_stops = res[15] or 0.0
    on_time = res[16] or 0
    total_straight_dist = res[17] or 0
    total_prev_dist = res[18] or 0

    params_stations = params + params
    date_query_j = re.sub(r'(?<!\.)\busername\b', 'j.username', date_query)
    query_stations = f"""
    SELECT COUNT(DISTINCT stopName) FROM (
        SELECT s.stopName FROM journeys j JOIN stops s ON j.originId = s.id {date_query_j}
        UNION
        SELECT s.stopName FROM journeys j JOIN stops s ON j.destinationId = s.id {date_query_j}
    )
    """
    cursor.execute(query_stations, params_stations)
    unique_stations = cursor.fetchone()[0] or 0

    j_div = total_journeys if total_journeys > 0 else 1
    d_div = active_days
    rt_div = realtime_count if realtime_count > 0 else 1

    total_dep_delay = (rt_dep_delay / rt_div) * j_div
    total_arr_delay = (rt_arr_delay / rt_div) * j_div

    total_hours, total_minutes = divmod(total_duration, 60)
    per_day_hours, per_day_minutes = divmod(total_duration / d_div, 60)
    per_journey_hours, per_journey_minutes = divmod(total_duration / j_div, 60)

    dist_between_ratio = (total_prev_dist / total_distance * 100) if total_distance > 0 else 0

    stats_data = [
        ['Fahrten', f'{total_journeys} Fahrten', f'{total_journeys / d_div:.3f} Fahrten', f'{total_journeys / j_div:.3f} Fahrten'],
        ['Tage', f'{active_days} Tage', f'{active_days / d_div:.3f} Tage', f'{active_days / j_div:.3f} Tage'],
        ['Linien', f'{unique_lines} verschiedene Linien', f'{unique_lines / d_div:.3f} verschiedene Linien', f'{unique_lines / j_div:.3f} verschiedene Linien'],
        ['Betreiber', f'{unique_operators} verschiedene Betreiber', f'{unique_operators / d_div:.3f} verschiedene Betreiber', f'{unique_operators / j_div:.3f} verschiedene Betreiber'],
        ['Haltestellen', f'{unique_stations} einmalige Haltestellen', f'{unique_stations / d_div:.3f} einmalige Haltestellen', f'{unique_stations / j_div:.3f} einmalige Haltestellen'],
        ['Abfahrtsverspätung', f'{total_dep_delay:.0f} Minuten', f'{total_dep_delay / d_div:.3f} Minuten', f'{total_dep_delay / j_div:.3f} Minuten'],
        ['Ankunftsverspätung', f'{total_arr_delay:.0f} Minuten', f'{total_arr_delay / d_div:.3f} Minuten', f'{total_arr_delay / j_div:.3f} Minuten'],
        ['Zeit (min)', f'{total_duration:.0f} Minuten', f'{total_duration / d_div:.3f} Minuten', f'{total_duration / j_div:.3f} Minuten'],
        ['Zeit (hh:mm)', f"{total_hours:02.0f}:{int(round(total_minutes, 0)):02}", f"{per_day_hours:02.0f}:{round(per_day_minutes, 0):02.0f}", f"{per_journey_hours:02.0f}:{round(per_journey_minutes, 0):02.0f}"],
        ['Distanz (m)', f'{total_distance} Meter', f'{total_distance / d_div:.3f} Meter', f'{total_distance / j_div:.3f} Meter'],
        ['Distanz (km)', f'{total_distance / 1000:.2f} Kilometer', f'{total_distance / 1000 / d_div:.2f} Kilometer', f'{total_distance / 1000 / j_div:.2f} Kilometer'],
        ['Luftlinie Fahrten (km)', f'{total_straight_dist / 1000:.2f} Kilometer', f'{total_straight_dist / 1000 / d_div:.2f} Kilometer', f'{total_straight_dist / 1000 / j_div:.2f} Kilometer'],
        ['Luftlinie zwischen Fahrten (km)', f'{total_prev_dist / 1000:.2f} Kilometer', f'{total_prev_dist / 1000 / d_div:.2f} Kilometer', f'{total_prev_dist / 1000 / j_div:.2f} Kilometer'],
        ['Punkte', f'{total_points} Punkte', f'{total_points / d_div:.3f} Punkte', f'{total_points / j_div:.3f} Punkte'],
        ['Likes', f'{total_likes} Likes', f'{total_likes / d_div:.3f} Likes', f'{total_likes / j_div:.3f} Likes'],
        ['Tracking-Lücke', f'{dist_between_ratio:.2f}%', '', ''],
        ['Umweg Faktor', f'{(total_distance / total_straight_dist):.2f}' if total_straight_dist else '0', '', ''],
        ['Geschwindigkeit', f'{total_distance / (total_duration / 60 * 1000):.2f} km/h' if total_duration else '0 km/h', '', ''],
        ['Echtzeitquote', f'{(realtime_count / j_div) * 100:.2f}%', '', ''],
        ['Verfrüht', f'{(early / rt_div) * 100:.2f}%', '', ''],
        ['Pünktlich', f'{(on_time / rt_div) * 100:.2f}%', '', ''],
        ['3 Minuten oder mehr verspätet', f'{(del_3 / rt_div) * 100:.2f}%', '', ''],
        ['6 Minuten oder mehr verspätet', f'{(del_6 / rt_div) * 100:.2f}%', '', ''],
        ['15 Minuten oder mehr verspätet', f'{(del_15 / rt_div) * 100:.2f}%', '', ''],
        ['60 Minuten oder mehr verspätet', f'{(del_60 / rt_div) * 100:.2f}%', '', ''],
        ['Ø Zwischenhalte', f'{avg_inter_stops:.3f} Zwischenhalte', '', '']
    ]

    return pd.DataFrame(stats_data, columns=['Metrik', 'Gesamtwert', 'Durchschnitt pro Tag', 'Durchschnitt pro Fahrt'])


def create_user_stops_dataframe(conn: sqlite3.Connection, username: str, start_date: str = '',
                                end_date: str = '') -> pd.DataFrame:
    params, date_query = params_and_date_query(username, start_date, end_date)
    stop_clause = getattr(_INTERACTIVE_FILTER_CTX, 'stop_clause', '')
    stop_params = getattr(_INTERACTIVE_FILTER_CTX, 'stop_params', [])
    query = f"""
            WITH filtered_journeys AS (
                SELECT originId, destinationId, departurePlanned, arrivalPlanned
                FROM journeys {date_query}
            ),
            all_visits AS (
                SELECT originId AS stopId, departurePlanned AS visitTime FROM filtered_journeys
                UNION ALL
                SELECT destinationId AS stopId, arrivalPlanned AS visitTime FROM filtered_journeys
            )
            SELECT s.stopName, s.latitude, s.longitude, COUNT(*) AS Besuche,
                   MAX(CASE WHEN datetime(v.visitTime) <= datetime('now')
                            THEN datetime(v.visitTime) || 'Z'
                            ELSE NULL END) AS Letzter_Besuch
            FROM all_visits v
            JOIN stops s ON v.stopId = s.id
            WHERE 1=1 {stop_clause}
            GROUP BY s.stopName
            ORDER BY Besuche DESC
        """
    df = pd.read_sql_query(query, conn, params=params + stop_params)

    if not df.empty:
        # Als echtes datetime-Objekt belassen (ohne Zeitzone, damit Excel es als Datum versteht)
        # und erst dann mit 'Nie' auffüllen.
        df['Letzter Besuch'] = pd.to_datetime(df['Letzter_Besuch'], utc=True, errors='coerce').dt.tz_convert(
            'Europe/Berlin').dt.tz_localize(None).fillna('Nie')

        lat_most, lon_most = float(df.iloc[0]['latitude']), float(df.iloc[0]['longitude'])
        lat = pd.to_numeric(df['latitude'], errors='coerce')
        lon = pd.to_numeric(df['longitude'], errors='coerce')

        lat1_rad, lon1_rad = np.radians(lat_most), np.radians(lon_most)
        lat2_rad, lon2_rad = np.radians(lat), np.radians(lon)

        dlat = lat2_rad - lat1_rad
        dlon = lon2_rad - lon1_rad

        a = np.sin(dlat / 2.0) ** 2 + np.cos(lat1_rad) * np.cos(lat2_rad) * np.sin(dlon / 2.0) ** 2
        dist = 6371000 * (2 * np.arctan2(np.sqrt(a), np.sqrt(1 - a)))

        relevance = (df['Besuche'] * np.sqrt(dist) / 1000).round(3).astype(object)
        relevance.iloc[0] = "∞"
        df['Hub-Distanz-Wert'] = relevance

        # Unnötige Spalten entfernen
        df = df.drop(columns=['latitude', 'longitude', 'Letzter_Besuch'])

        # 'Letzter Besuch' hinter 'Hub-Distanz-Wert' schieben
        cols = list(df.columns)
        cols.remove('Letzter Besuch')
        cols.append('Letzter Besuch')
        df = df[cols]

    df.index = df['Besuche'].rank(method='min', ascending=False).astype(int)
    df = df.rename(columns={'stopName': f'Haltestelle ({len(df)})'})
    df.index.name = 'Platz'
    return df


def create_user_stops_dataframe_with_inter(conn: sqlite3.Connection, username: str, start_date: str = '',
                                           end_date: str = '', base_dataframe: pd.DataFrame = None) -> pd.DataFrame:
    base_df = base_dataframe.copy() if base_dataframe is not None and not base_dataframe.empty else create_user_stops_dataframe(
        conn, username, start_date, end_date)

    # "Letzter Besuch (Ohne Via)" soll nicht in die neue Liste übernommen werden
    base_df.drop(columns=['Hub-Distanz-Wert', 'Letzter Besuch'], inplace=True, errors='ignore')
    cursor = conn.cursor()
    base_df = base_df.rename(columns={base_df.columns[0]: 'Haltestelle', 'Besuche': 'Ohne Via'}, copy=True)

    stop_clause = getattr(_INTERACTIVE_FILTER_CTX, 'stop_clause', '')
    stop_params = getattr(_INTERACTIVE_FILTER_CTX, 'stop_params', [])

    params_j, date_query_j = params_and_date_query(username, start_date, end_date, "j")
    date_query_j = re.sub(r'(?<!\.)\bstatusId\b', 'j.statusId', date_query_j)

    inter_counts = Counter()
    inter_last_dt = {}
    inter_last_raw = {}
    coord_lookup = {}

    # 1. Primärquelle: trip_stopovers JOIN stops für Fahrten mit gültigen Stop-Indizes
    ts_query = f"""
        SELECT s.stopName,
               MAX(s.latitude) AS latitude,
               MAX(s.longitude) AS longitude,
               COUNT(*) AS via_cnt,
               MAX(CASE WHEN datetime(COALESCE(ts.departurePlanned, ts.arrivalPlanned, j.departurePlanned)) <= datetime('now')
                        THEN datetime(COALESCE(ts.departurePlanned, ts.arrivalPlanned, j.departurePlanned)) || 'Z'
                        ELSE NULL END) AS last_via_utc
        FROM journeys j
        JOIN trip_stopovers ts ON j.tripId = ts.tripId
        JOIN stops s ON ts.stationId = s.id
        {date_query_j}
          AND j.originStopIndex IS NOT NULL
          AND j.destinationStopIndex IS NOT NULL
          AND ts.stopIndex > j.originStopIndex
          AND ts.stopIndex < j.destinationStopIndex
          AND COALESCE(ts.cancelled, 0) = 0
          {stop_clause}
        GROUP BY s.stopName
    """
    cursor.execute(ts_query, params_j + stop_params)
    for stop_name, lat_val, lon_val, via_cnt, last_via_utc in cursor.fetchall():
        if not stop_name:
            continue
        inter_counts[stop_name] += int(via_cnt or 0)
        if lat_val is not None and lon_val is not None and stop_name not in coord_lookup:
            try:
                coord_lookup[stop_name] = (float(lat_val), float(lon_val))
            except (TypeError, ValueError):
                pass
        if last_via_utc:
            dt_val = _parse_api_utc_dt(last_via_utc)
            if dt_val is not None:
                prev_dt = inter_last_dt.get(stop_name)
                if prev_dt is None or dt_val > prev_dt:
                    inter_last_dt[stop_name] = dt_val
                    inter_last_raw[stop_name] = last_via_utc

    # 2. Fallback: Legacy-Fahrten ohne originStopIndex/destinationStopIndex oder ohne trip_stopovers-Einträge über interStops-JSON
    params, date_query = params_and_date_query(username, start_date, end_date)
    cursor.execute(
        f"""SELECT departurePlanned, interStops FROM journeys {date_query}
            AND (
                originStopIndex IS NULL
                OR destinationStopIndex IS NULL
                OR tripId IS NULL
                OR NOT EXISTS (SELECT 1 FROM trip_stopovers ts WHERE ts.tripId = journeys.tripId)
            )""",
        params
    )
    legacy_rows = cursor.fetchall()

    now_utc = datetime.now(timezone.utc)
    allowed_stop_names = None
    if stop_clause:
        cursor.execute(f"SELECT stopName FROM stops s WHERE 1=1 {stop_clause}", stop_params)
        allowed_stop_names = {r[0] for r in cursor.fetchall() if r[0]}
        if not base_df.empty and 'Haltestelle' in base_df.columns:
            base_df = base_df[base_df['Haltestelle'].isin(allowed_stop_names)]

    for dep_time, inter_json in legacy_rows:
        if not inter_json:
            continue
        dep_dt = _parse_api_utc_dt(dep_time)
        is_past_or_now = (dep_dt is not None and dep_dt <= now_utc)
        try:
            stops_list = json.loads(inter_json)
            if not isinstance(stops_list, list):
                continue
            for stop_name in stops_list:
                if not stop_name:
                    continue
                if allowed_stop_names is not None and stop_name not in allowed_stop_names:
                    continue
                inter_counts[stop_name] += 1
                if is_past_or_now:
                    prev_dt = inter_last_dt.get(stop_name)
                    if prev_dt is None or dep_dt > prev_dt:
                        inter_last_dt[stop_name] = dep_dt
                        inter_last_raw[stop_name] = dep_time
        except (json.decoder.JSONDecodeError, TypeError):
            continue

    inter_df_data = []
    for stop_name, count in inter_counts.items():
        inter_df_data.append({
            'Haltestelle': stop_name,
            'Nur Via': count,
            'Letzter_Besuch_Via': inter_last_raw.get(stop_name)
        })

    inter_df = pd.DataFrame(inter_df_data)
    if not inter_df.empty:
        # Als echtes datetime-Objekt (ohne Zeitzone) belassen
        inter_df['Letzter Besuch'] = pd.to_datetime(
            inter_df['Letzter_Besuch_Via'], utc=True, errors='coerce'
        ).dt.tz_convert('Europe/Berlin').dt.tz_localize(None)
        inter_df.drop(columns=['Letzter_Besuch_Via'], inplace=True)
    else:
        inter_df = pd.DataFrame(columns=['Haltestelle', 'Nur Via', 'Letzter Besuch'])

    merged_df = pd.merge(base_df, inter_df, on='Haltestelle', how='outer')

    merged_df['Nur Via'] = pd.to_numeric(merged_df['Nur Via'], errors='coerce').fillna(0).astype(int)
    merged_df['Ohne Via'] = pd.to_numeric(merged_df['Ohne Via'], errors='coerce').fillna(0).astype(int)

    # Leere Felder bei nie durchfahrenen Haltestellen jetzt mit "Nie" füllen.
    if 'Letzter Besuch' in merged_df.columns:
        merged_df['Letzter Besuch'] = merged_df['Letzter Besuch'].astype(object).fillna('Nie')
    else:
        merged_df['Letzter Besuch'] = pd.Series(['Nie'] * len(merged_df), dtype=object)

    merged_df['insgesamt'] = merged_df['Nur Via'] + merged_df['Ohne Via']
    denom_total = merged_df['insgesamt'].replace(0, 1)
    merged_df['Umsteigequote (%)'] = ((merged_df['Ohne Via'] / denom_total) * 100).astype(float).round(2)
    merged_df['realative Umsteigequote (%)'] = (((merged_df['Ohne Via'] / 2) / (
            merged_df['insgesamt'] - merged_df['Ohne Via']).clip(lower=1)) * 100).astype(float).round(2)

    # Fehlende Koordinaten für alle Haltestellen aus stops nachladen
    cursor.execute("SELECT stopName, latitude, longitude FROM stops WHERE latitude IS NOT NULL AND longitude IS NOT NULL")
    for s_name, lat_val, lon_val in cursor.fetchall():
        if s_name and s_name not in coord_lookup:
            try:
                coord_lookup[s_name] = (float(lat_val), float(lon_val))
            except (TypeError, ValueError):
                pass

    # Erst nach 'insgesamt' absteigend sortieren, bevor Hub und Hub-Distanz-Wert bestimmt werden
    merged_df.sort_values(by=['insgesamt', 'Ohne Via'], ascending=[False, False], inplace=True)
    merged_df = merged_df.reset_index(drop=True)

    merged_df['latitude'] = merged_df['Haltestelle'].map(lambda n: coord_lookup[n][0] if n in coord_lookup else None)
    merged_df['longitude'] = merged_df['Haltestelle'].map(lambda n: coord_lookup[n][1] if n in coord_lookup else None)
    merged_df['latitude'] = pd.to_numeric(merged_df['latitude'], errors='coerce')
    merged_df['longitude'] = pd.to_numeric(merged_df['longitude'], errors='coerce')

    valid_coords_mask = merged_df['latitude'].notna() & merged_df['longitude'].notna()
    hub_dist_col = [None] * len(merged_df)
    if valid_coords_mask.any():
        valid_positions = np.flatnonzero(valid_coords_mask.to_numpy())
        hub_pos = int(valid_positions[0])
        lat_hub = float(merged_df.iloc[hub_pos]['latitude'])
        lon_hub = float(merged_df.iloc[hub_pos]['longitude'])
        lat1_rad, lon1_rad = np.radians(lat_hub), np.radians(lon_hub)
        lat2_rad = np.radians(merged_df.loc[valid_coords_mask, 'latitude'])
        lon2_rad = np.radians(merged_df.loc[valid_coords_mask, 'longitude'])
        dlat = lat2_rad - lat1_rad
        dlon = lon2_rad - lon1_rad
        a = np.sin(dlat / 2.0) ** 2 + np.cos(lat1_rad) * np.cos(lat2_rad) * np.sin(dlon / 2.0) ** 2
        dist = 6371000.0 * (2.0 * np.arctan2(np.sqrt(a), np.sqrt(1.0 - a)))
        rel_series = (merged_df.loc[valid_coords_mask, 'insgesamt'] * np.sqrt(dist) / 1000.0).round(3)
        for idx_pos, val_rel in zip(valid_positions, rel_series.tolist()):
            hub_dist_col[int(idx_pos)] = "∞" if int(idx_pos) == hub_pos else float(val_rel)

    merged_df['Hub-Distanz-Wert'] = pd.Series(hub_dist_col, index=merged_df.index, dtype=object)
    merged_df.drop(columns=['latitude', 'longitude'], inplace=True, errors='ignore')

    # 'Hub-Distanz-Wert' direkt vor 'Letzter Besuch' platzieren und 'Letzter Besuch' ganz rechts halten
    cols = [c for c in merged_df.columns if c not in ('Hub-Distanz-Wert', 'Letzter Besuch')]
    cols.extend(['Hub-Distanz-Wert', 'Letzter Besuch'])
    merged_df = merged_df[cols]

    if not merged_df.empty:
        merged_df.index = merged_df['insgesamt'].rank(method='min', ascending=False).astype(int)
    merged_df = merged_df.rename(columns={'Haltestelle': f'Haltestelle ({len(merged_df)})'})
    merged_df.index.name = 'Platz'
    return merged_df


def create_user_excel_file(conn: sqlite3.Connection, username: str | list[str] | tuple[str, ...], start_date: str = '', end_date: str = '',
                           create_picture: bool = True, custom_settings: dict = None,
                           creator_username: str | None = None) -> str:
    """Erstellt das persönliche Excel-Fahrtenbuch dynamisch anhand der gespeicherten JSON-Konfiguration."""
    kwargs = dict(conn=conn, username=username, start_date=start_date, end_date=end_date)
    first_user = username[0] if isinstance(username, (list, tuple, set)) and username else (username or '')
    user_str = "_".join(username) if isinstance(username, (list, tuple, set)) else str(username)

    if custom_settings is None:
        settings_owner = creator_username or get_auth_user() or first_user
        custom_settings = get_user_excel_settings(conn, settings_owner)

    user_sheets = [s for s in custom_settings.get('user_sheets', []) if s.get('enabled', True) is not False]
    if not user_sheets:
        user_sheets = get_default_excel_settings()['user_sheets']

    needs_stops = any(
        s.get('type') in ('stops', 'stops_via')
        or (s.get('type') == 'extended_stats' and not bool(s.get('include_inter', False)))
        for s in user_sheets
    )
    needs_temporal = any(s.get('type') == 'temporal' for s in user_sheets)

    stop_dataframe = create_user_stops_dataframe(**kwargs) if needs_stops else None
    stops_via_dataframe = None
    temporal_base_df = get_temporal_base_dataframe(**kwargs, create_picture=create_picture) if needs_temporal else None

    all_dataframes = []
    used_sheet_names = set()

    for sheet_cfg in user_sheets:
        stype = sheet_cfg.get('type', 'grouped')
        sname = sanitize_sheet_name(sheet_cfg.get('sheet_name', stype), used_sheet_names)
        use_index = bool(sheet_cfg.get('index', False))
        freeze_rows = int(sheet_cfg.get('freeze_rows', 0) or 0)
        df = None

        if stype == 'meta':
            df = create_user_meta_dataframe(conn, username)
        elif stype == 'journeys':
            df = create_journeys_dataframe(**kwargs)
        elif stype == 'stats':
            df = create_user_stats_dataframe(**kwargs)
        elif stype == 'stops':
            df = stop_dataframe.copy() if stop_dataframe is not None else create_user_stops_dataframe(**kwargs)
        elif stype == 'stops_via':
            if stops_via_dataframe is None:
                stops_via_dataframe = create_user_stops_dataframe_with_inter(**kwargs, base_dataframe=stop_dataframe)
            df = stops_via_dataframe.copy()
        elif stype == 'extended_stats':
            ext_include_inter = bool(sheet_cfg.get('include_inter', False))
            if ext_include_inter:
                if stops_via_dataframe is None:
                    stops_via_dataframe = create_user_stops_dataframe_with_inter(**kwargs, base_dataframe=stop_dataframe)
                df = create_user_extended_stats(**kwargs, base_dataframe=stops_via_dataframe, include_inter=True)
            else:
                df = create_user_extended_stats(**kwargs, base_dataframe=stop_dataframe, include_inter=False)
        elif stype == 'grouped':
            args = [a for a in sheet_cfg.get('args', ['category']) if a]
            if not args:
                args = ['category']
            df = create_user_grouped_frame(
                **kwargs,
                first_argument=args[0],
                second_argument=args[1] if len(args) > 1 else "",
                third_argument=args[2] if len(args) > 2 else "",
                fourth_argument=args[3] if len(args) > 3 else "",
                sort_by_distance=sheet_cfg.get('sort_by_distance', True),
                exclude_empty=sheet_cfg.get('exclude_empty', False)
            )
        elif stype == 'temporal':
            g_type = sheet_cfg.get('grouping_type', 'time_of_day')
            df = create_temporal_stats_dataframe(temporal_base_df, grouping_type=g_type, username=user_str)
        elif stype == 'geo':
            g_col = sheet_cfg.get('geo_column', 'countryName')
            df = create_geo_dataframe(
                conn, username, g_col, start_date, end_date,
                include_inter=bool(sheet_cfg.get('include_inter', False))
            )

        if df is not None:
            num_args = len([a for a in sheet_cfg.get('args', ['category']) if a]) if stype == 'grouped' else 1
            df = apply_sheet_metrics(df, stype, sheet_cfg.get('metrics'), num_group_args=num_args)
            all_dataframes.append((df, sname, use_index, freeze_rows))

    output_dir = get_export_dir('user', creator_username=creator_username)
    
    date_suffix = get_date_suffix(start_date, end_date)
    file_path = output_dir / f"{user_str}{date_suffix}_data.xlsx"
    
    print(f"[EXCEL] Speichere Datei: {file_path.name}")
    
    with pd.ExcelWriter(file_path, engine='xlsxwriter', datetime_format='dd.mm.yyyy hh:mm') as writer:
        for df, sheet_name, index, numb_of_freeze_row in all_dataframes:
            if index and df.index.name is not None:
                df = df.reset_index()
                index = False
                if numb_of_freeze_row == 0:
                    numb_of_freeze_row = 1
            
            df = df.loc[:, ~df.columns.duplicated()]
            df.to_excel(writer, sheet_name=sheet_name, index=index, header=True)
            current_worksheet = writer.sheets[sheet_name]

            if numb_of_freeze_row > 0:
                current_worksheet.freeze_panes(numb_of_freeze_row, 0)
            if not df.empty:
                max_row = len(df)
                max_col = len(df.columns) - 1 + (1 if index else 0)
                current_worksheet.autofilter(0, 0, max_row, max_col)

            for runner, col in enumerate(df.columns):
                series = df.iloc[:, runner].dropna()
                max_length = int(series.map(lambda x: len(str(x))).max()) if not series.empty else 0
                final_width = max(max_length, len(str(col)) + 2) + 2
                col_idx = (1 if index else 0) + runner
                current_worksheet.set_column(col_idx, col_idx, final_width)

    print(f'[ERFOLG] Excel gespeichert: {file_path.name}')
    return file_path.name


def create_user_extended_stats(conn: sqlite3.Connection, username: str, start_date: str = '',
                               end_date: str = '', base_dataframe: pd.DataFrame = None,
                               include_inter: bool = False) -> pd.DataFrame:
    if base_dataframe is not None and not base_dataframe.empty:
        base_df = base_dataframe.copy()
    elif include_inter:
        base_df = create_user_stops_dataframe_with_inter(conn, username, start_date, end_date)
    else:
        base_df = create_user_stops_dataframe(conn, username, start_date, end_date)

    actionradius = 0.0
    visit_col = 'insgesamt' if 'insgesamt' in base_df.columns else ('Besuche' if 'Besuche' in base_df.columns else None)
    if not base_df.empty and len(base_df) > 1 and visit_col and 'Hub-Distanz-Wert' in base_df.columns:
        valid_hub = pd.to_numeric(base_df['Hub-Distanz-Wert'], errors='coerce')
        valid_mask = valid_hub.notna()
        if valid_mask.any():
            besuche_sum = float(pd.to_numeric(base_df.loc[valid_mask, visit_col], errors='coerce').fillna(0).sum())
            if besuche_sum > 0:
                hub_sum = float(valid_hub.loc[valid_mask].sum())
                actionradius = round(((hub_sum / besuche_sum) ** 2) * 1000.0, 3)

    params, date_query = params_and_date_query(username, start_date, end_date)
    query_errors = f"SELECT departureManual, departureFromRealtime, departurePlanned, arrivalManual, arrivalFromRealtime, arrivalPlanned, arrivalDelay FROM journeys {date_query}"
    df_err = pd.read_sql_query(query_errors, conn, params=params)

    for col in ['departureManual', 'departureFromRealtime', 'departurePlanned', 'arrivalManual', 'arrivalFromRealtime', 'arrivalPlanned']:
        df_err[col] = pd.to_datetime(df_err[col], errors='coerce', utc=True)

    dep_diff = (df_err['departureManual'] - df_err['departureFromRealtime']).dt.total_seconds() / 60
    arr_diff = (df_err['arrivalManual'] - df_err['arrivalFromRealtime']).dt.total_seconds() / 60
    all_diffs = pd.concat([dep_diff, arr_diff]).dropna()

    rmse_manual = np.sqrt((all_diffs ** 2).mean()) if not all_diffs.empty else 0.0
    sigma_delay = df_err['arrivalDelay'].std() if df_err['arrivalDelay'].count() > 1 else 0.0

    cte_coords = _build_stop_visits_cte(date_query, include_inter=bool(include_inter))
    stop_clause = getattr(_INTERACTIVE_FILTER_CTX, 'stop_clause', '')
    stop_params = getattr(_INTERACTIVE_FILTER_CTX, 'stop_params', [])
    query_coords = f"""
        {cte_coords}
        SELECT DISTINCT s.stopName, s.latitude, s.longitude
        FROM all_visits v
        JOIN stops s ON v.stopId = s.id
        WHERE s.latitude IS NOT NULL AND s.longitude IS NOT NULL {stop_clause}
    """
    df_coords = pd.read_sql_query(query_coords, conn, params=params + stop_params)

    nord, sued, ost, west = 'N/A', 'N/A', 'N/A', 'N/A'
    max_dist_stop = 'N/A'
    max_dist_val = 0.0

    if not df_coords.empty:
        df_coords['latitude'] = pd.to_numeric(df_coords['latitude'], errors='coerce')
        df_coords['longitude'] = pd.to_numeric(df_coords['longitude'], errors='coerce')
        df_coords = df_coords.dropna(subset=['latitude', 'longitude'])

    if not df_coords.empty:
        nord = df_coords.loc[df_coords['latitude'].idxmax(), 'stopName']
        sued = df_coords.loc[df_coords['latitude'].idxmin(), 'stopName']
        ost = df_coords.loc[df_coords['longitude'].idxmax(), 'stopName']
        west = df_coords.loc[df_coords['longitude'].idxmin(), 'stopName']

        if not base_df.empty:
            hub_row = pd.DataFrame()
            if 'Hub-Distanz-Wert' in base_df.columns:
                inf_rows = base_df[base_df['Hub-Distanz-Wert'] == '∞']
                if not inf_rows.empty:
                    hub_row = df_coords[df_coords['stopName'] == inf_rows.iloc[0, 0]]
            if hub_row.empty:
                hub_name = base_df.iloc[0, 0]
                hub_row = df_coords[df_coords['stopName'] == hub_name]

            if not hub_row.empty:
                hub_lat, hub_lon = hub_row['latitude'].values[0], hub_row['longitude'].values[0]
                lat1, lon1 = np.radians(hub_lat), np.radians(hub_lon)
                lat2, lon2 = np.radians(df_coords['latitude']), np.radians(df_coords['longitude'])

                dlat = lat2 - lat1
                dlon = lon2 - lon1
                a = np.sin(dlat / 2.0) ** 2 + np.cos(lat1) * np.cos(lat2) * np.sin(dlon / 2.0) ** 2
                dist = 6371 * (2 * np.arctan2(np.sqrt(a), np.sqrt(1 - a)))

                max_idx = dist.argmax()
                max_dist_stop = df_coords.iloc[max_idx]['stopName']
                max_dist_val = round(float(dist.iloc[max_idx]), 2)

    return pd.DataFrame({
        'Beschreibung': [
            'Aktionsradius (km)', 'RMSE der Abweichung von Realtimeanbieter', 'Sigma Ankunftsverspätung (σ)',
            'Nördlichste Haltestelle', 'Östlichste Haltestelle', 'Südlichste Haltestelle',
            'Westlichste Haltestelle', 'Größte Distanz zum Hub'
        ],
        'Wert': [
            actionradius, f'{rmse_manual:.2f} Minuten', f'{sigma_delay:.2f} Minuten',
            nord, ost, sued, west, f'{max_dist_stop} ({max_dist_val} km)' if max_dist_stop != 'N/A' else 'N/A'
        ]
    })


def create_user_grouped_frame(conn: sqlite3.Connection, username: str, first_argument: str, second_argument: str = "",
                              third_argument: str = "", fourth_argument: str = "", start_date: str = '',
                              end_date: str = '', sort_by_distance: bool = True, exclude_empty: bool = False) -> pd.DataFrame:
    params, date_query = params_and_date_query(username, start_date, end_date, "j")

    raw_args = [a for a in [first_argument, second_argument, third_argument, fourth_argument] if a]
    valid_args = list(dict.fromkeys(raw_args))
    if not valid_args:
        valid_args = ['category']

    select_parts = []
    group_parts = []
    empty_filters = []
    used_labels = set()

    for arg in valid_args:
        col_meta = AVAILABLE_GROUP_COLUMNS.get(arg, {'sql': f"j.{arg}" if '.' not in arg else arg, 'label': arg})
        sql_expr = col_meta['sql']
        label = col_meta['label']
        while label in used_labels:
            label += "_"
        used_labels.add(label)

        select_parts.append(f"{sql_expr} AS '{label}'")
        group_parts.append(sql_expr)
        if exclude_empty:
            empty_filters.append(f"AND {sql_expr} IS NOT NULL AND CAST({sql_expr} AS TEXT) != '' AND CAST({sql_expr} AS TEXT) != 'N/A'")

    select_query = ",\n".join(select_parts)
    group_query = "GROUP BY " + ", ".join(group_parts)
    extra_where = " ".join(empty_filters)

    query = f""" SELECT {select_query},
        COUNT(j.statusId) AS 'Fahrten',
        COUNT(DISTINCT date(COALESCE(j.arrivalFinal, j.departureFinal, j.departurePlanned))) AS 'Tage',
        COUNT(DISTINCT j.operatorName || j.lineName) AS 'Linien',
        COUNT(DISTINCT j.operatorName) AS 'Betreiber',
        (COUNT(DISTINCT j.originId) + COUNT(DISTINCT CASE WHEN j.destinationId != j.originId THEN j.destinationId END)) AS 'Haltestellen',
        SUM(j.distance) AS 'Distanz (m)',
        ROUND(SUM(j.distance) / 1000.0, 2) AS 'Distanz (km)',
        ROUND(SUM(j.distanceStraightLine) / 1000.0, 2) AS 'Luftlinie Fahrten (km)',
        ROUND(SUM(j.distanceToPrevJourney) / 1000.0, 2) AS 'Luftlinie zwischen Fahrten (km)',
        ROUND(CASE WHEN SUM(j.distance) > 0 THEN (SUM(j.distanceToPrevJourney) * 100.0 / SUM(j.distance)) ELSE 0 END, 2) AS 'Tracking-Lücke (%)',
        ROUND(SUM(j.distance) * 1.0 / NULLIF(SUM(j.distanceStraightLine), 0), 2) AS 'Umweg Faktor',
        SUM(j.durationReal) AS 'Zeit (min)',
        SUM(CASE WHEN j.realtimeAvailability = 1 THEN j.departureDelay ELSE 0 END) AS 'Abfahrtsverspätung (min)',
        SUM(CASE WHEN j.realtimeAvailability = 1 THEN j.arrivalDelay ELSE 0 END) AS 'Ankunftsverspätung (min)',
        ROUND(AVG(j.departureDelay), 2) AS '∅ Abfahrtsverspätung (min)',
        ROUND(AVG(j.arrivalDelay), 2) AS '∅ Verspätung (min)',
        ROUND((SUM(CASE WHEN j.realtimeAvailability = 1 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS 'Echtzeitquote (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay < 0 AND j.realtimeAvailability = 1 THEN 1 ELSE 0 END) * 100.0) / NULLIF(SUM(CASE WHEN j.realtimeAvailability = 1 THEN 1 ELSE 0 END), 0), 2) AS 'Verfrüht (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay = 0 AND j.realtimeAvailability = 1 THEN 1 ELSE 0 END) * 100.0) / NULLIF(SUM(CASE WHEN j.realtimeAvailability = 1 THEN 1 ELSE 0 END), 0), 2) AS 'Pünktlich (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 3 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '3 Minuten und mehr (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 6 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '6 Minuten und mehr (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 15 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '15 Minuten und mehr (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 60 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '60 Minuten und mehr (%)',
        SUM(j.points) AS 'Punkte',
        SUM(j.likes) AS 'Likes',
        ROUND(AVG(j.interStopsNumber), 2) AS '∅ Zwischenhalte'
        FROM journeys j
        LEFT JOIN stops origin ON j.originId = origin.id
        LEFT JOIN stops destination ON j.destinationId = destination.id
        {date_query} {extra_where} {group_query}
        {"ORDER BY [Distanz (km)] DESC, [Fahrten] DESC" if sort_by_distance else "ORDER BY [Fahrten] DESC, [Distanz (km)] DESC"}"""

    df = pd.read_sql_query(query, conn, params=params)
    if df.empty:
        dist_share = pd.Series(dtype='float64')
        zeit_hh_mm = pd.Series(dtype='object')
        time_share = pd.Series(dtype='float64')
        speed_col = pd.Series(dtype='float64')
    else:
        total_distance = df['Distanz (km)'].sum()
        total_time = df['Zeit (min)'].sum()

        dist_share = ((df['Distanz (km)'] / total_distance) * 100).round(2) if total_distance > 0 else 0.0
        time_share = ((df['Zeit (min)'] / total_time) * 100).round(2) if total_time > 0 else 0.0
        speed_col = (df['Distanz (km)'] / (df['Zeit (min)'].replace(0, np.nan) / 60)).round(2)
        zeit_hh_mm = df['Zeit (min)'].apply(lambda x: f"{int(x // 60):02d}:{int(x % 60):02d}" if pd.notna(x) else "00:00")

    if 'Distanz (km)' in df.columns:
        df.insert(loc=df.columns.get_loc('Distanz (km)') + 1, column='Anteil an Gesamtdistanz (%)', value=dist_share)
    else:
        df['Anteil an Gesamtdistanz (%)'] = dist_share

    if 'Zeit (min)' in df.columns:
        df.insert(loc=df.columns.get_loc('Zeit (min)') + 1, column='Zeit (hh:mm)', value=zeit_hh_mm)
    else:
        df['Zeit (hh:mm)'] = zeit_hh_mm

    if 'Zeit (hh:mm)' in df.columns:
        df.insert(loc=df.columns.get_loc('Zeit (hh:mm)') + 1, column='Anteil an Gesamtzeit (%)', value=time_share)
    else:
        df['Anteil an Gesamtzeit (%)'] = time_share

    if 'Anteil an Gesamtzeit (%)' in df.columns:
        df.insert(loc=df.columns.get_loc('Anteil an Gesamtzeit (%)') + 1, column='∅ Geschwindigkeit', value=speed_col)
    else:
        df['∅ Geschwindigkeit'] = speed_col

    return df


def get_temporal_base_dataframe(conn: sqlite3.Connection, username: str, start_date: str = '', end_date: str = '',
                                create_picture: bool = True) -> pd.DataFrame:
    params, date_query = params_and_date_query(username, start_date, end_date, "j")
    query = f"""
    SELECT 
        j.statusId,
        j.departureFinal,
        origin.timezone AS origin_tz,
        j.durationReal,
        j.distance,
        j.distanceStraightLine,
        j.distanceToPrevJourney,
        j.departureDelay,
        j.arrivalDelay,
        j.realtimeAvailability,
        j.operatorName,
        j.lineName,
        j.originId,
        j.destinationId,
        j.points,
        j.likes,
        j.interStopsNumber
    FROM journeys j
    LEFT JOIN stops origin ON j.originId = origin.id
    {date_query} AND j.departureFinal IS NOT NULL AND j.durationReal > 0
    """
    df_raw = pd.read_sql_query(query, conn, params=params)
    if df_raw.empty:
        return pd.DataFrame()
    df_raw['departure_local'] = [format_utc_to_datatime(dt, tz) for dt, tz in zip(df_raw['departureFinal'], df_raw['origin_tz'])]
    return df_raw


def create_temporal_stats_dataframe(df_raw: pd.DataFrame, grouping_type: str, create_picture: bool = False, username: str = 'N/A') -> pd.DataFrame:
    if df_raw is None or df_raw.empty:
        return pd.DataFrame()

    fragments = []
    unique_dates = set()
    trip_meta = {}

    for row in df_raw.itertuples(index=False):
        if pd.isna(row.departure_local):
            continue
        dep = row.departure_local
        duration = int(row.durationReal) if pd.notna(row.durationReal) else 0
        if duration <= 0:
            continue

        status_id = row.statusId
        dist = float(row.distance) if pd.notna(row.distance) else 0.0
        straight_dist = float(getattr(row, 'distanceStraightLine', 0.0)) if pd.notna(getattr(row, 'distanceStraightLine', None)) else 0.0
        prev_dist = float(getattr(row, 'distanceToPrevJourney', 0.0)) if pd.notna(getattr(row, 'distanceToPrevJourney', None)) else 0.0
        dep_delay = float(getattr(row, 'departureDelay', 0.0)) if pd.notna(getattr(row, 'departureDelay', None)) else 0.0
        arr_delay = float(row.arrivalDelay) if pd.notna(row.arrivalDelay) else 0.0
        rt_avail = bool(getattr(row, 'realtimeAvailability', False))
        op_name = str(getattr(row, 'operatorName', '') or '')
        line_name = str(getattr(row, 'lineName', '') or '')
        orig_id = getattr(row, 'originId', None)
        dest_id = getattr(row, 'destinationId', None)
        pts = float(getattr(row, 'points', 0.0)) if pd.notna(getattr(row, 'points', None)) else 0.0
        lks = int(getattr(row, 'likes', 0)) if pd.notna(getattr(row, 'likes', None)) else 0
        inter_stops = float(getattr(row, 'interStopsNumber', np.nan)) if pd.notna(getattr(row, 'interStopsNumber', None)) else np.nan

        trip_meta[status_id] = {
            'dep_delay': dep_delay,
            'arr_delay': arr_delay,
            'rt_avail': rt_avail,
            'op_name': op_name,
            'line_key': f"{op_name}||{line_name}",
            'orig_id': orig_id,
            'dest_id': dest_id,
            'likes': lks,
            'inter_stops': inter_stops
        }

        unique_dates.add(dep.date())
        remaining_duration = duration
        current_time = dep

        while remaining_duration > 0:
            if grouping_type == 'time_of_day':
                mins_to_next_boundary = 30 - (current_time.minute % 30)
                mins_to_allocate = min(remaining_duration, mins_to_next_boundary)
            else:
                mins_left_today = 1440 - (current_time.hour * 60 + current_time.minute)
                mins_to_allocate = min(remaining_duration, mins_left_today)

            share = mins_to_allocate / duration
            fragment = {
                'statusId': status_id,
                'frag_date': current_time.date(),
                'Minuten': mins_to_allocate,
                'Distanz_m': share * dist,
                'Straight_m': share * straight_dist,
                'Prev_m': share * prev_dist,
                'Points_share': share * pts
            }

            if grouping_type == 'time_of_day':
                start_m = (current_time.minute // 30) * 30
                end_time = current_time.replace(minute=start_m, second=0) + timedelta(minutes=30)
                fragment['Bucket'] = f"{current_time.hour:02d}:{start_m:02d} - {end_time.hour % 24:02d}:{end_time.minute:02d}"
            elif grouping_type == 'weekday':
                weekdays = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag']
                fragment['Bucket'] = weekdays[current_time.weekday()]
            elif grouping_type == 'date':
                fragment['Bucket'] = current_time.strftime('%Y-%m-%d')
            elif grouping_type == 'month_year':
                fragment['Bucket'] = current_time.strftime('%Y-%m')
            elif grouping_type == 'month':
                fragment['Bucket'] = current_time.strftime('%m')
            elif grouping_type == 'year':
                fragment['Bucket'] = current_time.strftime('%Y')

            fragments.append(fragment)
            remaining_duration -= mins_to_allocate
            current_time += timedelta(minutes=mins_to_allocate)

    if not fragments:
        return pd.DataFrame()

    df_frag = pd.DataFrame(fragments)
    total_mins_all = df_frag['Minuten'].sum()
    total_dist_all = df_frag['Distanz_m'].sum()
    total_active_days = len(unique_dates) if len(unique_dates) > 0 else 1

    name_mapping = {
        'time_of_day': 'Zeitfenster', 'weekday': 'Wochentag', 'date': 'Datum',
        'month_year': 'Monat (JJJJ-MM)', 'month': 'Monat', 'year': 'Jahr'
    }
    bucket_col_name = name_mapping.get(grouping_type, 'Bucket')

    rows_out = []
    for bucket_val, grp in df_frag.groupby('Bucket'):
        sids = grp['statusId'].unique()
        n_trips = len(sids)
        n_days = grp['frag_date'].nunique()

        mins_sum = grp['Minuten'].sum()
        dist_m_sum = grp['Distanz_m'].sum()
        dist_km_sum = dist_m_sum / 1000.0
        straight_km_sum = grp['Straight_m'].sum() / 1000.0
        prev_km_sum = grp['Prev_m'].sum() / 1000.0
        pts_sum = int(round(grp['Points_share'].sum()))

        lines_set = set()
        ops_set = set()
        stops_set = set()
        rt_count = 0
        dep_delay_rt_sum = 0.0
        arr_delay_rt_sum = 0.0
        dep_delays_all = []
        arr_delays_all = []
        early_cnt = 0
        ontime_cnt = 0
        del3_cnt = 0
        del6_cnt = 0
        del15_cnt = 0
        del60_cnt = 0
        likes_sum = 0
        inter_list = []

        for sid in sids:
            m = trip_meta.get(sid)
            if not m:
                continue
            if m['line_key']:
                lines_set.add(m['line_key'])
            if m['op_name']:
                ops_set.add(m['op_name'])
            if m['orig_id'] is not None:
                stops_set.add(m['orig_id'])
            if m['dest_id'] is not None:
                stops_set.add(m['dest_id'])

            likes_sum += m['likes']
            if pd.notna(m['inter_stops']):
                inter_list.append(m['inter_stops'])

            ad = m['arr_delay']
            dd = m['dep_delay']
            dep_delays_all.append(dd)
            arr_delays_all.append(ad)

            if m['rt_avail']:
                rt_count += 1
                dep_delay_rt_sum += dd
                arr_delay_rt_sum += ad
                if ad < 0:
                    early_cnt += 1
                elif ad == 0:
                    ontime_cnt += 1

            if ad >= 3:
                del3_cnt += 1
            if ad >= 6:
                del6_cnt += 1
            if ad >= 15:
                del15_cnt += 1
            if ad >= 60:
                del60_cnt += 1

        j_div = n_trips if n_trips > 0 else 1
        rt_div = rt_count if rt_count > 0 else 1

        non_zero_arr = [d for d in arr_delays_all if d != 0.0]
        avg_arr_delay = round(float(np.mean(non_zero_arr)), 2) if non_zero_arr else 0.0
        avg_dep_delay = round(float(np.mean(dep_delays_all)), 2) if dep_delays_all else 0.0

        mins_int = int(round(mins_sum))
        zeit_hh_mm = f"{mins_int // 60:02d}:{mins_int % 60:02d}"

        rows_out.append({
            bucket_col_name: bucket_val,
            'Fahrten': n_trips,
            'Tage': n_days,
            'Linien': len(lines_set),
            'Betreiber': len(ops_set),
            'Haltestellen': len(stops_set),
            'Zeit (min)': round(mins_sum, 2),
            'Zeit (hh:mm)': zeit_hh_mm,
            'Anteil Zeit (%)': round((mins_sum / total_mins_all) * 100, 2) if total_mins_all > 0 else 0.0,
            'Distanz (km)': round(dist_km_sum, 2),
            'Distanz (m)': int(round(dist_m_sum)),
            'Anteil Distanz (%)': round((dist_m_sum / total_dist_all) * 100, 2) if total_dist_all > 0 else 0.0,
            'Luftlinie Fahrten (km)': round(straight_km_sum, 2),
            'Luftlinie zwischen Fahrten (km)': round(prev_km_sum, 2),
            'Tracking-Lücke (%)': round((prev_km_sum / dist_km_sum) * 100, 2) if dist_km_sum > 0 else 0.0,
            'Umweg Faktor': round(dist_km_sum / straight_km_sum, 2) if straight_km_sum > 0 else 0.0,
            '∅ Geschwindigkeit (km/h)': round(dist_km_sum / (mins_sum / 60.0), 2) if mins_sum > 0 else 0.0,
            '∅ Minuten pro aktivem Tag': round(mins_sum / total_active_days, 2),
            '∅ Distanz pro aktivem Tag (km)': round(dist_km_sum / total_active_days, 2),
            'Abfahrtsverspätung (min)': int(round(dep_delay_rt_sum)),
            'Ankunftsverspätung (min)': int(round(arr_delay_rt_sum)),
            '∅ Abfahrtsverspätung (min)': avg_dep_delay,
            '∅ Ankunftsverspätung (min)': avg_arr_delay,
            'Echtzeitquote (%)': round((rt_count / j_div) * 100, 2),
            'Verfrüht (%)': round((early_cnt / rt_div) * 100, 2) if rt_count > 0 else 0.0,
            'Pünktlich (%)': round((ontime_cnt / rt_div) * 100, 2) if rt_count > 0 else 0.0,
            '3 Minuten und mehr (%)': round((del3_cnt / j_div) * 100, 2),
            '6 Minuten und mehr (%)': round((del6_cnt / j_div) * 100, 2),
            '15 Minuten und mehr (%)': round((del15_cnt / j_div) * 100, 2),
            '60 Minuten und mehr (%)': round((del60_cnt / j_div) * 100, 2),
            'Punkte': pts_sum,
            'Likes': likes_sum,
            '∅ Zwischenhalte': round(float(np.mean(inter_list)), 2) if inter_list else 0.0
        })

    grouped = pd.DataFrame(rows_out)

    if grouping_type == 'weekday':
        weekdays_order = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag']
        grouped['Wochentag'] = pd.Categorical(grouped['Wochentag'], categories=weekdays_order, ordered=True)
        grouped = grouped.sort_values('Wochentag').reset_index(drop=True)
    else:
        grouped = grouped.sort_values(bucket_col_name).reset_index(drop=True)

    return grouped


# ==========================================
# PLOTS UND KARTEN (VISUALISIERUNGEN)
# ==========================================

def create_ganglinie_plot(username: str | list[str] | tuple[str, ...], grouping_type: str, conn: sqlite3.Connection = None,
                          start_date: str = '', end_date: str = '', given_df: pd.DataFrame = None,
                          creator_username: str | None = None) -> str | None:
    if conn is None:
        conn = init_db()
    if given_df is None or given_df.empty:
        temporal_base_df = get_temporal_base_dataframe(conn=conn, username=username, start_date=start_date, end_date=end_date)
        df = create_temporal_stats_dataframe(temporal_base_df, grouping_type=grouping_type)
    else: 
        df = given_df.copy()

    if df.empty:
        return None

    export_dir = get_export_dir('gang_linien', creator_username=creator_username)

    x_col = df.columns[0]
    num_bars = len(df[x_col])

    fig_width = min(max(16, num_bars * 0.15), 50)
    fig, ax = plt.subplots(figsize=(fig_width, 5))
    x = np.arange(num_bars)
    width = 0.35

    ax.bar(x - width / 2, df['Zeit (min)'], width, label='Zeit (min)', color='#004488')
    ax.bar(x + width / 2, df['Distanz (km)'], width, label='Distanz (km)', color='#e63900')

    step = max(1, num_bars // 40)
    ax.set_xticks(x[::step])
    ax.set_xticklabels(df[x_col].iloc[::step], rotation=45, ha='right')

    ax.legend(loc='center left', bbox_to_anchor=(1, 0.5), frameon=False)
    ax.yaxis.grid(True, linestyle='-', which='major', color='lightgrey', alpha=0.7)
    ax.set_axisbelow(True)
    plt.tight_layout()

    date_suffix = get_date_suffix(start_date, end_date)
    user_str = "_".join(username) if isinstance(username, (list, tuple, set)) else str(username)
    file_path = export_dir / f"{user_str}_{grouping_type}{date_suffix}_ganglinie.png"
    plt.savefig(file_path, dpi=300, bbox_inches='tight')
    plt.close()
    return file_path.name


def create_verspaetungs_verteilungen_plot(username: str | list, conn: sqlite3.Connection = None,
                                          start_date: str = '', end_date: str = '',
                                          creator_username: str | None = None,
                                          combined: bool = False) -> list[str]:
    from scipy.stats import norm, poisson, gaussian_kde
    if conn is None:
        conn = init_db()

    if combined and isinstance(username, (list, tuple, set)) and len(username) > 1:
        user_list = [u for u in username if u]
        params, date_query = params_and_date_query(user_list, start_date, end_date)
        query = f"SELECT arrivalDelay FROM journeys {date_query} AND arrivalDelay IS NOT NULL"
        df = pd.read_sql_query(query, conn, params=params)
        if df.empty:
            return []

        delays = df['arrivalDelay'].dropna()
        if delays.empty:
            return []
        mu, sigma = delays.mean(), delays.std()

        delays_poisson = delays[delays >= 0]
        lambda_val = delays_poisson.mean() if not delays_poisson.empty else 0

        kde = gaussian_kde(delays)
        kde.set_bandwidth(bw_method=0.1)

        export_dir = get_export_dir('verspaetungs_plots', creator_username=creator_username)

        fig, ax = plt.subplots(figsize=(10, 6))
        xlim_min = max(delays.min() - 2, -10)
        xlim_max = min(delays.quantile(0.99) + 5, 60)
        bins = np.arange(xlim_min, xlim_max + 2, 1) - 0.5
        
        ax.hist(delays, bins=bins, density=True, alpha=0.5, color='#004488', edgecolor='black', label='Reale Daten')

        x_cont = np.linspace(xlim_min, xlim_max, 500)
        ax.plot(x_cont, norm.pdf(x_cont, mu, sigma), 'r-', linewidth=2.5, label=f'Gauß (μ={mu:.2f}, σ={sigma:.2f})')

        x_poisson = np.arange(0, int(xlim_max) + 1)
        ax.plot(x_poisson, poisson.pmf(x_poisson, lambda_val), 'g--', linewidth=2.5, label=f'Poisson (λ={lambda_val:.2f})')
        ax.plot(x_cont, kde.evaluate(x_cont), color='purple', linestyle='-', linewidth=2.5, label='KDE')

        ax.axvline(mu, color='red', linestyle='--', linewidth=1.5, label=f'Mittelwert ({mu:.2f} min)')
        ax.axvline(mu + sigma, color='orange', linestyle=':', linewidth=1.5)
        ax.axvline(mu - sigma, color='orange', linestyle=':', linewidth=1.5)

        ax.set_title(f'Ankunftsverspätung: Verteilungs-Vergleich ({", ".join(user_list)})', fontsize=12, fontweight='bold')
        ax.set_xlabel('Verspätung (Minuten)', fontsize=10)
        ax.set_ylabel('Dichte', fontsize=10)
        ax.set_xlim(xlim_min, xlim_max)

        ax.legend(loc='upper right')
        ax.yaxis.grid(True)
        ax.set_axisbelow(True)
        plt.tight_layout()

        date_suffix = get_date_suffix(start_date, end_date)
        file_path = export_dir / f"{'_'.join(user_list)}_verspaetungs_verteilungen_plot{date_suffix}.png"
        plt.savefig(file_path, dpi=300, bbox_inches='tight')
        plt.close()
        return [file_path.name]

    usernames = [username] if isinstance(username, str) else username
    created_files = []

    for user in usernames:
        params, date_query = params_and_date_query(user, start_date, end_date)
        query = f"SELECT arrivalDelay FROM journeys {date_query} AND arrivalDelay IS NOT NULL"
        df = pd.read_sql_query(query, conn, params=params)
        if df.empty:
            continue

        delays = df['arrivalDelay'].dropna()
        mu, sigma = delays.mean(), delays.std()

        delays_poisson = delays[delays >= 0]
        lambda_val = delays_poisson.mean() if not delays_poisson.empty else 0

        kde = gaussian_kde(delays)
        kde.set_bandwidth(bw_method=0.1)

        export_dir = get_export_dir('verspaetungs_plots', creator_username=creator_username)

        fig, ax = plt.subplots(figsize=(10, 6))
        xlim_min = max(delays.min() - 2, -10)
        xlim_max = min(delays.quantile(0.99) + 5, 60)
        bins = np.arange(xlim_min, xlim_max + 2, 1) - 0.5
        
        ax.hist(delays, bins=bins, density=True, alpha=0.5, color='#004488', edgecolor='black', label='Reale Daten')

        x_cont = np.linspace(xlim_min, xlim_max, 500)
        ax.plot(x_cont, norm.pdf(x_cont, mu, sigma), 'r-', linewidth=2.5, label=f'Gauß (μ={mu:.2f}, σ={sigma:.2f})')

        x_poisson = np.arange(0, int(xlim_max) + 1)
        ax.plot(x_poisson, poisson.pmf(x_poisson, lambda_val), 'g--', linewidth=2.5, label=f'Poisson (λ={lambda_val:.2f})')
        ax.plot(x_cont, kde.evaluate(x_cont), color='purple', linestyle='-', linewidth=2.5, label='KDE')

        ax.axvline(mu, color='red', linestyle='--', linewidth=1.5, label=f'Mittelwert ({mu:.2f} min)')
        ax.axvline(mu + sigma, color='orange', linestyle=':', linewidth=1.5)
        ax.axvline(mu - sigma, color='orange', linestyle=':', linewidth=1.5)

        ax.set_title(f'Ankunftsverspätung: Verteilungs-Vergleich ({user})', fontsize=12, fontweight='bold')
        ax.set_xlabel('Verspätung (Minuten)', fontsize=10)
        ax.set_ylabel('Dichte', fontsize=10)
        ax.set_xlim(xlim_min, xlim_max)

        ax.legend(loc='upper right')
        ax.yaxis.grid(True)
        ax.set_axisbelow(True)
        plt.tight_layout()

        date_suffix = get_date_suffix(start_date, end_date)
        file_path = export_dir / f"{user}_verspaetungs_verteilungen_plot{date_suffix}.png"
        plt.savefig(file_path, dpi=300, bbox_inches='tight')
        plt.close()
        created_files.append(file_path.name)

    return created_files


def encode_polyline_coords(coords: list) -> str:
    """Kodiert GeoJSON-Koordinaten [[lon, lat], ...] als Google Encoded Polyline (Precision 5, Faktor 1e5).
    Dekodierung liefert Standard-Google-Polyline-Paare [latE5, lonE5]."""
    if not coords:
        return ""
    out = []
    prev_lat = 0
    prev_lon = 0
    for pt in coords:
        if not pt or len(pt) < 2:
            continue
        lon_e5 = int(round(float(pt[0]) * 1e5))
        lat_e5 = int(round(float(pt[1]) * 1e5))
        for diff in (lat_e5 - prev_lat, lon_e5 - prev_lon):
            v = ~(diff << 1) if diff < 0 else (diff << 1)
            while v >= 0x20:
                out.append(chr((0x20 | (v & 0x1f)) + 63))
                v >>= 5
            out.append(chr(v + 63))
        prev_lat = lat_e5
        prev_lon = lon_e5
    return "".join(out)


def encode_geojson_geometry(geom_str: str | dict | None) -> list[str]:
    """Wandelt eine GeoJSON LineString/MultiLineString-Geometrie in eine Liste von Encoded-Polyline-Strings um."""
    if not geom_str:
        return []
    if isinstance(geom_str, str):
        try:
            geom = json.loads(geom_str)
        except Exception:
            return []
    elif isinstance(geom_str, dict):
        geom = geom_str
    else:
        return []

    if not isinstance(geom, dict):
        return []
    gtype = geom.get("type")
    coords = geom.get("coordinates") or []
    if gtype == "LineString":
        lines = [coords]
    elif gtype == "MultiLineString":
        lines = coords
    else:
        return []

    encoded_lines = []
    for line in lines:
        if isinstance(line, list) and len(line) >= 2:
            enc = encode_polyline_coords(line)
            if enc:
                encoded_lines.append(enc)
    return encoded_lines


ESTIMATED_STOP_MATCH_TOLERANCE_M = 100.0


def _parse_valid_coord(lat_val, lon_val) -> tuple[float, float] | None:
    if lat_val is None or lon_val is None:
        return None
    try:
        lat = float(lat_val)
        lon = float(lon_val)
    except (TypeError, ValueError):
        return None
    if not (math.isfinite(lat) and math.isfinite(lon)):
        return None
    return (lat, lon)


def compute_estimated_segments_for_geometry(
    geom_str_or_dict,
    stop_coords: list[tuple[float, float]],
    tolerance_m: float = ESTIMATED_STOP_MATCH_TOLERANCE_M
) -> list[list[int]]:
    if not geom_str_or_dict or not stop_coords:
        return []

    valid_stops: list[tuple[float, float]] = []
    for item in stop_coords:
        if not item or len(item) < 2:
            continue
        parsed = _parse_valid_coord(item[0], item[1])
        if parsed is not None:
            valid_stops.append(parsed)
    if len(valid_stops) < 2:
        return []

    if isinstance(geom_str_or_dict, str):
        try:
            geom = json.loads(geom_str_or_dict)
        except Exception:
            return []
    elif isinstance(geom_str_or_dict, dict):
        geom = geom_str_or_dict
    else:
        return []

    if not isinstance(geom, dict):
        return []

    gtype = geom.get("type")
    coords = geom.get("coordinates") or []
    if gtype == "LineString":
        lines = [coords]
    elif gtype == "MultiLineString":
        lines = coords
    else:
        return []

    ref_lat = sum(s[0] for s in valid_stops) / len(valid_stops)
    lat_m = 111320.0
    cos_lat = max(1e-6, abs(math.cos(math.radians(ref_lat))))
    lon_m = 111320.0 * cos_lat
    eps_lat = tolerance_m / lat_m
    eps_lon = tolerance_m / lon_m
    tol_sq = tolerance_m * tolerance_m

    result_per_line: list[list[int]] = []
    any_estimated = False

    for line in lines:
        if not isinstance(line, list) or len(line) < 2:
            result_per_line.append([])
            continue

        hits: list[int] = []
        parsed_pts: list[tuple[float, float] | None] = []
        for pt in line:
            if not isinstance(pt, (list, tuple)) or len(pt) < 2:
                hits.append(-1)
                parsed_pts.append(None)
                continue
            try:
                pt_lon = float(pt[0])
                pt_lat = float(pt[1])
            except (TypeError, ValueError):
                hits.append(-1)
                parsed_pts.append(None)
                continue
            if not (math.isfinite(pt_lat) and math.isfinite(pt_lon)):
                hits.append(-1)
                parsed_pts.append(None)
                continue

            parsed_pts.append((pt_lon, pt_lat))
            best_idx = -1
            best_dist_sq = tol_sq + 1.0
            for s_idx, (s_lat, s_lon) in enumerate(valid_stops):
                dlat = abs(pt_lat - s_lat)
                if dlat > eps_lat:
                    continue
                dlon = abs(pt_lon - s_lon)
                if dlon > eps_lon:
                    continue
                dy = dlat * lat_m
                dx = dlon * lon_m
                dist_sq = dx * dx + dy * dy
                if dist_sq <= tol_sq and dist_sq < best_dist_sq:
                    best_dist_sq = dist_sq
                    best_idx = s_idx
            hits.append(best_idx)

        est_indices: list[int] = []
        for k in range(len(line) - 1):
            if hits[k] != -1 and hits[k + 1] != -1 and hits[k] != hits[k + 1]:
                p1 = parsed_pts[k]
                p2 = parsed_pts[k + 1]
                if p1 is not None and p2 is not None:
                    if round(p1[0], 5) != round(p2[0], 5) or round(p1[1], 5) != round(p2[1], 5):
                        est_indices.append(k)

        if est_indices:
            any_estimated = True
        result_per_line.append(est_indices)

    return result_per_line if any_estimated else []


def ensure_estimated_segments_computed(conn: sqlite3.Connection, status_ids: list[int]) -> dict[int, list[list[int]]]:
    if not status_ids:
        return {}

    unique_ids: list[int] = []
    seen_ids: set[int] = set()
    for raw_sid in status_ids:
        try:
            sid_int = int(raw_sid)
        except (TypeError, ValueError):
            continue
        if sid_int not in seen_ids:
            seen_ids.add(sid_int)
            unique_ids.append(sid_int)

    if not unique_ids:
        return {}

    cursor = conn.cursor()
    result: dict[int, list[list[int]]] = {}
    to_compute: dict[int, str] = {}
    updates: list[tuple[str, int]] = []

    chunk_size = 900
    for i in range(0, len(unique_ids), chunk_size):
        chunk = unique_ids[i:i + chunk_size]
        placeholders = ','.join(['?'] * len(chunk))
        cursor.execute(
            f"SELECT statusId, geometry, estimatedSegments FROM polylines WHERE statusId IN ({placeholders})",
            chunk
        )
        for raw_sid, geom_str, est_str in cursor.fetchall():
            sid_int = int(raw_sid)
            if est_str is not None:
                try:
                    parsed = json.loads(est_str)
                    result[sid_int] = parsed if isinstance(parsed, list) else []
                except Exception:
                    result[sid_int] = []
            elif not geom_str or not str(geom_str).strip():
                result[sid_int] = []
                updates.append(("[]", sid_int))
            else:
                to_compute[sid_int] = geom_str

    if to_compute:
        compute_ids = list(to_compute.keys())
        journey_info: dict[int, tuple] = {}
        unique_trip_ids: set[int] = set()

        for i in range(0, len(compute_ids), chunk_size):
            chunk = compute_ids[i:i + chunk_size]
            placeholders = ','.join(['?'] * len(chunk))
            cursor.execute(
                f"""SELECT j.statusId, j.tripId, j.originId, j.destinationId,
                           j.originStopIndex, j.destinationStopIndex, j.interStops,
                           o.latitude, o.longitude, d.latitude, d.longitude
                    FROM journeys j
                    LEFT JOIN stops o ON j.originId = o.id
                    LEFT JOIN stops d ON j.destinationId = d.id
                    WHERE j.statusId IN ({placeholders})""",
                chunk
            )
            for row in cursor.fetchall():
                sid_int = int(row[0])
                trip_id = row[1]
                if trip_id is not None:
                    try:
                        trip_id_int = int(trip_id)
                        unique_trip_ids.add(trip_id_int)
                    except (TypeError, ValueError):
                        trip_id_int = None
                else:
                    trip_id_int = None
                journey_info[sid_int] = (
                    trip_id_int, row[2], row[3], row[4], row[5], row[6],
                    _parse_valid_coord(row[7], row[8]),
                    _parse_valid_coord(row[9], row[10])
                )

        stopovers_by_trip: dict[int, list[tuple[int, tuple[float, float]]]] = defaultdict(list)
        if unique_trip_ids:
            trip_id_list = list(unique_trip_ids)
            for i in range(0, len(trip_id_list), chunk_size):
                chunk = trip_id_list[i:i + chunk_size]
                placeholders = ','.join(['?'] * len(chunk))
                cursor.execute(
                    f"""SELECT ts.tripId, ts.stopIndex, s.latitude, s.longitude
                        FROM trip_stopovers ts
                        JOIN stops s ON ts.stationId = s.id
                        WHERE ts.tripId IN ({placeholders})
                          AND COALESCE(ts.cancelled, 0) = 0
                          AND s.latitude IS NOT NULL AND s.longitude IS NOT NULL
                        ORDER BY ts.tripId, ts.stopIndex""",
                    chunk
                )
                for raw_tid, raw_sidx, lat_val, lon_val in cursor.fetchall():
                    coord = _parse_valid_coord(lat_val, lon_val)
                    if coord is not None and raw_tid is not None:
                        try:
                            tid_int = int(raw_tid)
                            sidx_int = int(raw_sidx) if raw_sidx is not None else 0
                            stopovers_by_trip[tid_int].append((sidx_int, coord))
                        except (TypeError, ValueError):
                            continue

        # Fallback für Altdaten ohne trip_stopovers, aber mit interStops (JSON-Namen)
        needed_stop_names: set[str] = set()
        parsed_inter_names: dict[int, list[str]] = {}
        for sid_int, j_row in journey_info.items():
            trip_id_int = j_row[0]
            inter_raw = j_row[5]
            if (trip_id_int is None or trip_id_int not in stopovers_by_trip) and inter_raw:
                try:
                    names = json.loads(inter_raw) if isinstance(inter_raw, str) else inter_raw
                    if isinstance(names, list) and names:
                        clean_names = [str(n).strip() for n in names if n is not None and str(n).strip()]
                        if clean_names:
                            parsed_inter_names[sid_int] = clean_names
                            needed_stop_names.update(clean_names)
                except Exception:
                    pass

        stop_coords_by_name: dict[str, tuple[float, float]] = {}
        if needed_stop_names:
            name_list = list(needed_stop_names)
            for i in range(0, len(name_list), chunk_size):
                chunk = name_list[i:i + chunk_size]
                placeholders = ','.join(['?'] * len(chunk))
                cursor.execute(
                    f"""SELECT stopName, latitude, longitude
                        FROM stops
                        WHERE stopName IN ({placeholders})
                          AND latitude IS NOT NULL AND longitude IS NOT NULL""",
                    chunk
                )
                for sname, lat_val, lon_val in cursor.fetchall():
                    if sname and sname not in stop_coords_by_name:
                        coord = _parse_valid_coord(lat_val, lon_val)
                        if coord is not None:
                            stop_coords_by_name[sname] = coord

        for sid_int, geom_str in to_compute.items():
            j_row = journey_info.get(sid_int)
            stop_coords: list[tuple[float, float]] = []
            seen_coords: set[tuple[float, float]] = set()

            def _add_coord(c: tuple[float, float] | None) -> None:
                if c is not None and c not in seen_coords:
                    seen_coords.add(c)
                    stop_coords.append(c)

            if j_row is not None:
                trip_id_int, _oid, _did, o_idx_raw, d_idx_raw, _inter, origin_coord, dest_coord = j_row
                _add_coord(origin_coord)

                if trip_id_int is not None and trip_id_int in stopovers_by_trip:
                    trip_stops = stopovers_by_trip[trip_id_int]
                    if o_idx_raw is not None and d_idx_raw is not None:
                        try:
                            o_idx = int(o_idx_raw)
                            d_idx = int(d_idx_raw)
                            for sidx, coord in trip_stops:
                                if o_idx < sidx < d_idx:
                                    _add_coord(coord)
                        except (TypeError, ValueError):
                            for _sidx, coord in trip_stops:
                                _add_coord(coord)
                    else:
                        for _sidx, coord in trip_stops:
                            _add_coord(coord)
                elif sid_int in parsed_inter_names:
                    for sname in parsed_inter_names[sid_int]:
                        _add_coord(stop_coords_by_name.get(sname))

                _add_coord(dest_coord)

            est_list = compute_estimated_segments_for_geometry(geom_str, stop_coords)
            result[sid_int] = est_list
            updates.append((json.dumps(est_list, separators=(',', ':')), sid_int))

    if updates:
        cursor.executemany("UPDATE polylines SET estimatedSegments = ? WHERE statusId = ?", updates)
        conn.commit()

    return result


def fetch_polylines(conn: sqlite3.Connection, api_token: str, status_ids: list, log_callback=None,
                    progress_callback=None, rate_limit_callback=None, check_stop_callback=None,
                    batch_callback=None) -> dict:
    polyline_data = {}
    current_index = 0
    total = len(status_ids)
    cursor = conn.cursor()

    total_batches = math.ceil(total / 50.0) if total > 0 else 0
    telemetry_metrics, telemetry_samples = get_telemetry_metrics(conn)
    hist_sec_per_batch = telemetry_metrics.get('sec_per_polyline_batch', 0.75)
    t0 = time()
    sleep_deduction = 0.0
    batches_done = 0

    def compute_poly_eta(done_batches: int, act_sec: float, waiting_sleep_sec: int = 0) -> int:
        rem_batches = max(0, total_batches - done_batches)
        if done_batches >= 2 and act_sec > 0:
            live_rate = act_sec / float(done_batches)
            eff_rate = 0.5 * hist_sec_per_batch + 0.5 * live_rate
        else:
            eff_rate = hist_sec_per_batch
        work_eta = rem_batches * eff_rate
        try:
            rem_int = int(get_remaining())
        except Exception:
            rem_int = 60
        if rem_batches > rem_int:
            expected_waits = math.ceil((rem_batches - rem_int) / 60.0)
            work_eta += expected_waits * 30.0
        if waiting_sleep_sec > 0:
            work_eta += waiting_sleep_sec
        return max(0, int(round(work_eta)))

    def emit_progress(done_items: int, detail_msg: str, rl_waiting: bool = False,
                      rl_sleep: int = 0, wait_extra: int = 0) -> None:
        if not progress_callback:
            return
        act_sec = max(0.0, (time() - t0) - sleep_deduction)
        eta_val = compute_poly_eta(batches_done, act_sec, waiting_sleep_sec=wait_extra)
        try:
            rem_val = int(get_remaining())
        except Exception:
            rem_val = 60
        step_pct = int(round((done_items / float(total)) * 100)) if total > 0 else 100
        progress_callback({
            'step_index': 1,
            'step_count': 1,
            'step_name': 'Polylines herunterladen',
            'step_current': min(done_items, total),
            'step_total': total,
            'step_percent': step_pct,
            'step_detail': detail_msg,
            'rate_limit_remaining': rem_val,
            'rate_limit_max': max(500, rem_val),
            'rate_limit_waiting': rl_waiting,
            'rate_limit_sleep_remaining': rl_sleep,
            'eta_seconds': eta_val,
            'eta_based_on_history': (telemetry_samples > 0),
            'eta_sample_count': telemetry_samples
        })

    if total > 0:
        emit_progress(0, f"Polylines geladen: 0 / {total} Fahrten")

    while total > current_index:
        if check_stop_callback and check_stop_callback():
            raise StopTaskException("⚠️ Polyline-Download wurde vom Benutzer gestoppt.")

        batch = status_ids[current_index:current_index + 50]
        joined_ids = "%2C".join(str(sid) for sid in batch)
        url = f"https://traewelling.de/api/v1/polyline/{joined_ids}"

        repeat_bool = True
        while repeat_bool:
            if check_stop_callback and check_stop_callback():
                raise StopTaskException("⚠️ Polyline-Download wurde vom Benutzer gestoppt.")
            try:
                response, api_token = traewelling_api_get(url, api_token, conn=conn)
                set_remaining(response.headers.get('x-ratelimit-remaining'))
                response.raise_for_status()

                features = response.json().get('data', {}).get('features', [])

                # Verarbeite und schreibe die Daten direkt in die Datenbank
                batch_geom = {}
                for feature in features:
                    sid = feature.get('properties', {}).get('statusId')
                    geometry = feature.get('geometry')
                    if sid and geometry:
                        try:
                            sid_key = int(sid)
                        except (TypeError, ValueError):
                            sid_key = sid
                        geom_str = json.dumps(geometry, ensure_ascii=False)
                        batch_geom[sid_key] = geom_str
                        polyline_data[sid_key] = geom_str

                for sid in batch:
                    try:
                        sid_key = int(sid)
                    except (TypeError, ValueError):
                        sid_key = sid
                    geom_str = batch_geom.get(sid_key, "")
                    cursor.execute("REPLACE INTO polylines(statusId, geometry) VALUES(?, ?)", (sid_key, geom_str))

                conn.commit()  # Speichert direkt nach jedem 50er-Block ab
                if batch_geom:
                    ensure_estimated_segments_computed(conn, list(batch_geom.keys()))
                if batch_callback:
                    batch_callback(batch_geom)

                repeat_bool = False
                current_index += 50
                batches_done += 1
                done_items = min(current_index, total)
                rem_lines = max(0, total - current_index)
                cd_msg = f'   🗺️ Polylines-Countdown: Noch {rem_lines} von {total} Linien verbleibend... (Limit: {get_remaining()})'
                print(cd_msg)
                safe_log(log_callback, cd_msg, replace=(current_index > 50))
                emit_progress(done_items, f"Polylines geladen: {done_items} / {total} Fahrten")
            except Exception as e:
                if isinstance(e, StopTaskException):
                    raise
                if isinstance(e, requests.exceptions.HTTPError) and e.response is not None and e.response.status_code == 429:
                    t_sl_start = time()
                    if rate_limit_callback:
                        rate_limit_callback(30)
                    else:
                        done_items = min(current_index, total)
                        for sl_left in range(30, 0, -1):
                            if check_stop_callback and check_stop_callback():
                                raise StopTaskException("⚠️ Polyline-Download wurde vom Benutzer gestoppt.")
                            emit_progress(done_items, f"Rate-Limit (HTTP 429) – Pausiere {sl_left} Sekunden...",
                                          rl_waiting=True, rl_sleep=sl_left, wait_extra=sl_left)
                            sleep(1)
                    sleep_deduction += (time() - t_sl_start)
                else:
                    log_error_to_db(username=None, error=e, context=f"fetch_polylines ({url})", conn=conn)
                    repeat_bool = False
                    current_index += 50
                    batches_done += 1
                    done_items = min(current_index, total)

                    # Schreibe auch im Fehlerfall (vermutlich Leerdaten) in die DB,
                    # um endlose Retries bei fehlenden Polylines zu vermeiden.
                    for sid in batch:
                        try:
                            sid_key = int(sid)
                        except (TypeError, ValueError):
                            sid_key = sid
                        cursor.execute("REPLACE INTO polylines(statusId, geometry, estimatedSegments) VALUES(?, ?, ?)", (sid_key, "", "[]"))
                    conn.commit()
                    emit_progress(done_items, f"Polylines geladen: {done_items} / {total} Fahrten")

    if polyline_data:
        ensure_estimated_segments_computed(conn, list(polyline_data.keys()))

    if total > 0:
        if batches_done > 0:
            active_sec = max(0.0, (time() - t0) - sleep_deduction)
            update_download_telemetry(conn, 'sec_per_polyline_batch', active_sec, batches_done)
        safe_log(log_callback, f"   ✅ Alle {total} Streckengrafiken (Polylines) erfolgreich heruntergeladen.")
    return polyline_data

def create_stops_map(conn: sqlite3.Connection, usernames: bool | str | list = True, start_date: str = '',
                     end_date: str = '', log_callback=None, lite_version: bool = False,
                     creator_username: str | None = None, include_inter: bool = False) -> str | None:
    if usernames is True:
        usernames = pd.read_sql('SELECT username FROM users', conn)['username'].tolist()
    elif isinstance(usernames, str):
        usernames = [usernames]

    cursor = conn.cursor()
    version_str = " (Lite-Version)" if lite_version else ""
    msg = f"\n[MAP] Erzeuge interaktive Haltestellenkarte{version_str} für {len(usernames)} User..."
    print(msg)
    safe_log(log_callback, msg)

    colors = [
        '#4363d8', '#3cb44b', '#911eb4', '#42d4f4', '#f032e6',
        '#469990', '#000075', '#9A6324', '#808000', '#800000',
        '#aaffc3', '#ffd8b1', '#a9a9a9', '#e6194B', '#f58231',
        '#ffe119', '#bfef45', '#fabed4', '#dcbeff', '#fffac8'
    ]
    user_color_map = {}
    is_single_user = len(usernames) == 1
    for i, u in enumerate(usernames):
        user_color_map[u] = '#4363d8' if is_single_user else colors[i % len(colors)]

    placeholders = ','.join(['?'] * len(usernames))
    date_query_j = ""
    params_date = []
    if start_date:
        date_query_j += " AND j.arrivalFinal > ?"
        params_date.append(start_date)
    if end_date:
        date_query_j += " AND j.departureFinal < ?"
        end_date_str = end_date + 'T23:59:59' if len(end_date) == 10 else end_date
        params_date.append(end_date_str)

    vis_sql_j = get_shared_visibility_query('j')
    load_via = (not lite_version) or bool(include_inter)
    via_branch = """
        UNION ALL
        SELECT fj.username, ts.stationId AS stopId,
               COALESCE(ts.departurePlanned, ts.arrivalPlanned, fj.departurePlanned) AS visitTime,
               1 AS is_via
        FROM filtered_journeys fj
        JOIN trip_stopovers ts ON fj.tripId = ts.tripId
        WHERE fj.originStopIndex IS NOT NULL
          AND fj.destinationStopIndex IS NOT NULL
          AND ts.stopIndex > fj.originStopIndex
          AND ts.stopIndex < fj.destinationStopIndex
          AND COALESCE(ts.cancelled, 0) = 0
    """ if load_via else ""

    query = f"""
        WITH filtered_journeys AS (
            SELECT j.username, j.originId, j.destinationId, j.departurePlanned, j.arrivalPlanned,
                   j.tripId, j.originStopIndex, j.destinationStopIndex
            FROM journeys j
            WHERE j.username IN ({placeholders}) {date_query_j} {vis_sql_j}
        )
        SELECT username, originId AS stopId, departurePlanned AS visitTime, 0 AS is_via FROM filtered_journeys
        UNION ALL
        SELECT username, destinationId AS stopId, arrivalPlanned AS visitTime, 0 AS is_via FROM filtered_journeys
        {via_branch}
    """
    cursor.execute(query, list(usernames) + params_date)
    visits = cursor.fetchall()

    if not visits:
        return None

    stop_clause = getattr(_INTERACTIVE_FILTER_CTX, 'stop_clause', '')
    stop_params = getattr(_INTERACTIVE_FILTER_CTX, 'stop_params', [])
    cursor.execute(
        f"SELECT s.id, s.stopName, s.latitude, s.longitude, s.timezone FROM stops s WHERE s.latitude IS NOT NULL AND s.longitude IS NOT NULL {stop_clause}",
        stop_params
    )
    stops_dict = {row[0]: {'name': row[1], 'lat': float(row[2]), 'lon': float(row[3]), 'tz': row[4] or 'Europe/Berlin',
                           'visits': []} for row in cursor.fetchall() if row[2] and row[3]}

    all_years = set()
    all_months = set()
    all_users = set()

    for row in visits:
        u, s_id, t, is_via = row
        if s_id in stops_dict:
            if t:
                year = t[:4]
                month = t[5:7]
            else:
                year = 'Unbekannt'
                month = 'Unbekannt'

            stops_dict[s_id]['visits'].append({'u': u, 't': t, 'via': int(is_via or 0)})
            all_years.add(year)
            all_months.add(month)
            all_users.add(u)

    stops_with_visits = {k: v for k, v in stops_dict.items() if len(v['visits']) > 0}
    if not stops_with_visits:
        return None

    export_dir = get_export_dir('polylines', creator_username=creator_username)

    names_joined = "_".join(sorted(usernames)[:6])
    if len(usernames) > 6:
        names_joined += f"_and_{len(usernames) - 6}_more"

    date_suffix = get_date_suffix(start_date, end_date)
    lite_suffix = "_lite" if lite_version else ""
    file_path = export_dir / f"{names_joined}{date_suffix}_stops_map{lite_suffix}.html"

    user_colors_json = json.dumps(user_color_map, ensure_ascii=False)

    if lite_version:
        # MASSIVE DATENKOMPRESSION FÜR LITE-VERSION: Berechnung im Backend
        user_stats = {u: {'hub_id': None, 'max_v': 0, 'h_lat': None, 'h_lon': None} for u in usernames}
        stop_agg = {}

        for s_id, s_data in stops_with_visits.items():
            u_v = Counter()
            u_l = {}
            for v in s_data['visits']:
                u, t = v['u'], v['t']
                u_v[u] += 1
                if u not in u_l or (t and str(t) > str(u_l.get(u, ""))):
                    u_l[u] = t

            stop_agg[s_id] = {
                'lat': s_data['lat'], 'lon': s_data['lon'], 'name': s_data['name'], 'tz': s_data['tz'],
                'u_v': dict(u_v), 'u_l': u_l, 'tot': sum(u_v.values())
            }

            for u, c in u_v.items():
                if c > user_stats[u]['max_v']:
                    user_stats[u]['max_v'] = c
                    user_stats[u]['hub_id'] = s_id

        for u, st in user_stats.items():
            if st['hub_id'] and st['hub_id'] in stop_agg:
                st['h_lat'] = stop_agg[st['hub_id']]['lat']
                st['h_lon'] = stop_agg[st['hub_id']]['lon']

        lite_markers = []
        for s_id, s_data in stop_agg.items():
            pop_users = []
            for u, visits_count in s_data['u_v'].items():
                hub_dist_str = '∞'
                if user_stats[u]['hub_id'] != s_id and user_stats[u]['h_lat'] is not None:
                    d = calculate_haversine(s_data['lat'], s_data['lon'], user_stats[u]['h_lat'],
                                            user_stats[u]['h_lon'])
                    val = visits_count * math.sqrt(d) / 1000
                    hub_dist_str = f"{val:.3f}"

                lvis = s_data['u_l'].get(u)
                if lvis:
                    try:
                        dt = datetime.fromisoformat(lvis.replace('Z', '+00:00')).astimezone(ZoneInfo(s_data['tz']))
                        lvis_str = dt.strftime('%d.%m.%Y, %H:%M Uhr')
                    except Exception:
                        lvis_str = str(lvis)[:16].replace('T', ' ') + ' Uhr'
                else:
                    lvis_str = 'Unbekannt'

                pop_users.append({'u': u, 'v': visits_count, 'hd': hub_dist_str, 'lv': lvis_str})

            pop_users.sort(key=lambda x: x['v'], reverse=True)
            lite_markers.append({
                'lat': s_data['lat'], 'lon': s_data['lon'], 'n': s_data['name'],
                't': s_data['tot'], 'ud': s_data['u_v'], 'pu': pop_users
            })

        lite_json_str = json.dumps(lite_markers, ensure_ascii=False, separators=(',', ':'))

        html_content = f"""<!DOCTYPE html>
<html lang="de">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
    <title>Haltestellen Karte (Lite) - {names_joined}</title>
    <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
    <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
    <style>
        body, html {{ margin: 0; padding: 0; height: 100%; font-family: Arial, sans-serif; }}
        #map {{ width: 100%; height: 100vh; }}
        .info.legend {{ background: white; padding: 10px; border-radius: 5px; box-shadow: 0 0 15px rgba(0,0,0,0.2); max-height: 45vh; display: flex; flex-direction: column; }}
        .legend-header {{ font-weight: bold; cursor: pointer; user-select: none; display: flex; justify-content: space-between; align-items: center; }}
        .legend-content {{ margin-top: 10px; overflow-y: auto; padding-right: 5px; display: block; }}
        .color-box {{ width: 15px; height: 15px; display: inline-block; margin-right: 8px; border-radius: 3px; vertical-align: middle; }}
        .legend-item {{ margin-bottom: 5px; font-size: 13px; }}
    </style>
</head>
<body>
    <div id="map"></div>
    <script>
        var markersData = {lite_json_str};
        var userColors = {user_colors_json};

        var map = L.map('map', {{ preferCanvas: true }}).setView([51.1657, 10.4515], 6);
        L.tileLayer('https://tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{ maxZoom: 19, attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors' }}).addTo(map);

        var controlBox = L.control({{position: 'topright'}});
        controlBox.onAdd = function () {{
            var div = L.DomUtil.create('div');
            if (Object.keys(userColors).length > 0) {{
                var html = '<div class="info legend">';
                html += '<div class="legend-header" id="legend-header" onclick="toggleLegend()">Legende ▼</div>';
                html += '<div class="legend-content" id="legend-content">';
                for (var user in userColors) {{
                    html += '<div class="legend-item"><span class="color-box" style="background:' + userColors[user] + '"></span>' + user + '</div>';
                }}
                html += '</div></div>';
                div.innerHTML = html;
            }}
            L.DomEvent.disableClickPropagation(div);
            return div;
        }};
        controlBox.addTo(map);

        window.toggleLegend = function() {{
            var content = document.getElementById('legend-content');
            var header = document.getElementById('legend-header');
            if (content.style.display === 'none') {{
                content.style.display = 'block'; header.innerHTML = 'Legende ▼';
            }} else {{
                content.style.display = 'none'; header.innerHTML = 'Legende ◀';
            }}
        }};

        var markersLayer = L.layerGroup();

        markersData.forEach(s => {{
            var gradientParts = [];
            var currentP = 0;

            for (var u in s.ud) {{
                var p = (s.ud[u] / s.t) * 100;
                var c = userColors[u] || '#004488';
                if (p > 0) {{
                    gradientParts.push(c + ' ' + currentP + '% ' + (currentP + p) + '%');
                    currentP += p;
                }}
            }}

            var bg = gradientParts.length > 0 ? 'conic-gradient(' + gradientParts.join(', ') + ')' : '#004488';
            var html = '<div style="background: ' + bg + '; border-radius: 50%; width: 30px; height: 30px; display: flex; align-items: center; justify-content: center; box-shadow: 0 0 4px rgba(0,0,0,0.6);">';
            html += '<div style="background: white; color: #333; border-radius: 50%; width: 22px; height: 22px; display: flex; align-items: center; justify-content: center; font-size: 9px; font-weight: bold;">' + s.t + '</div></div>';

            var icon = L.divIcon({{ html: html, className: '', iconSize: [30, 30], iconAnchor: [15, 15] }});
            var marker = L.marker([s.lat, s.lon], {{icon: icon}});

            var popStr = '<b>' + s.n + '</b><br><hr style="margin:5px 0;">';
            popStr += '<div style="max-height: 180px; overflow-y: auto; padding-right: 5px; margin-right: -5px;">';

            s.pu.forEach(function(pu) {{
                var uColor = userColors[pu.u] || '#004488';
                var distText = pu.hd === '∞' ? '∞' : pu.hd + ' km';
                popStr += '<div style="margin-bottom: 6px;"><span style="color:'+uColor+'">&#9608;</span> <b>' + pu.u + '</b>: ' + pu.v + ' Besuche / ' + distText + '<br><span style="font-size:10px; color:#555; margin-left:15px;">Letzter Besuch: ' + pu.lv + '</span></div>';
            }});
            popStr += '</div>';

            marker.bindPopup(popStr);
            markersLayer.addLayer(marker);
        }});

        markersLayer.addTo(map);
    </script>
</body>
</html>"""
    else:
        # Dies ist das Standard-HTML mit Filterfunktionen und allen Rohdaten
        stops_json = json.dumps(stops_with_visits, ensure_ascii=False)
        years_list = json.dumps(sorted(list(all_years), reverse=True))
        months_list = json.dumps(sorted(list(all_months)))
        users_list = json.dumps(sorted(list(all_users)))
        checked_inter_attr = " checked" if include_inter else ""

        html_content = f"""<!DOCTYPE html>
<html lang="de">
<head>
    <meta charset="UTF-8">
    <title>Haltestellen Karte - {names_joined}</title>
    <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
    <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
    <script src="https://unpkg.com/leaflet.heat@0.2.0/dist/leaflet-heat.js"></script>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/choices.js/public/assets/styles/choices.min.css" />
    <script src="https://cdn.jsdelivr.net/npm/choices.js/public/assets/scripts/choices.min.js"></script>
    <style>
        body, html {{ margin: 0; padding: 0; height: 100%; font-family: Arial, sans-serif; }}
        #map {{ width: 100%; height: 100vh; }}
        .info.legend, .filter-box {{ background: white; padding: 10px; border-radius: 5px; box-shadow: 0 0 15px rgba(0,0,0,0.2); max-height: 45vh; display: flex; flex-direction: column; }}
        .filter-box {{ margin-top: 10px; width: 300px; }}
        .filter-header, .legend-header {{ font-weight: bold; cursor: pointer; user-select: none; display: flex; justify-content: space-between; align-items: center; }}
        .filter-content, .legend-content {{ margin-top: 10px; overflow-y: auto; padding-right: 5px; }}
        .filter-content {{ display: block; }}
        .filter-box label {{ font-size: 13px; margin-top: 8px; display: block; font-weight: bold; color: #444; }}
        select {{ width: 100%; padding: 5px; margin-bottom: 10px; border: 1px solid #ccc; border-radius: 3px; font-size: 13px; }}
        .choices {{ margin-bottom: 5px; }}
        .choices__inner {{ min-height: 32px; padding: 2px 4px 0px 4px; font-size: 13px; border-radius: 4px; }}
        .choices__list--multiple .choices__item {{ font-size: 11px; padding: 2px 5px; margin: 2px; border-radius: 3px; }}
        .choices__list--dropdown {{ font-size: 13px; z-index: 9999; }}
        .info.legend {{ line-height: 1.5; color: #333; }}
        .color-box {{ width: 15px; height: 15px; display: inline-block; margin-right: 8px; border-radius: 3px; vertical-align: middle; }}
        .legend-item {{ margin-bottom: 5px; font-size: 13px; }}
    </style>
</head>
<body>
    <div id="map"></div>
    <script>
        var stopsData = {stops_json};
        var years = {years_list};
        var months = {months_list};
        var users = {users_list};
        var userColors = {user_colors_json};

        var map = L.map('map').setView([51.1657, 10.4515], 6);
        L.tileLayer('https://tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{
            maxZoom: 19, attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors'
        }}).addTo(map);

        var markersLayer = L.layerGroup();
        var overlayLayer = L.layerGroup().addTo(map);
        var heatLayer = null;

        var controlBox = L.control({{position: 'topright'}});
        controlBox.onAdd = function () {{
            var div = L.DomUtil.create('div');
            var html = '';

            if (Object.keys(userColors).length > 0) {{
                html += '<div class="info legend" style="margin-bottom:10px;">';
                html += '<div class="legend-header" id="legend-header" onclick="toggleLegend()">Legende ▼</div>';
                html += '<div class="legend-content" id="legend-content">';
                for (var user in userColors) {{
                    html += '<div class="legend-item"><span class="color-box" style="background:' + userColors[user] + '"></span>' + user + '</div>';
                }}
                html += '</div></div>';
            }}

            html += '<div class="filter-box"><div class="filter-header" onclick="toggleFilter()">Karten-Filter ▼</div>';
            html += '<div class="filter-content" id="filter-content">';
            html += '<label>Darstellung</label><select id="mapType" onchange="renderMap()"><option value="pins">Pins mit Zahlen</option><option value="heatmap">Heatmap</option></select>';
            html += '<label>Wert</label><select id="valType" onchange="renderMap()"><option value="visits">Anzahl Besuche</option><option value="hub">Hub-Distanz-Wert</option></select>';
            html += '<label>Zusatz-Ebenen</label>';
            html += '<label style="font-weight:normal; margin-top: 2px;"><input type="checkbox" id="includeInterStops"{checked_inter_attr} onchange="renderMap()"> Zwischenhaltestellen einschließen</label>';
            html += '<label style="font-weight:normal; margin-top: 2px;"><input type="checkbox" id="showHubs" checked onchange="renderMap()"> Haupthaltestellen umkreisen</label>';
            html += '<label style="font-weight:normal; margin-top: 2px;"><input type="checkbox" id="showRadii" checked onchange="renderMap()"> Aktionsradius einzeichnen</label>';
            html += '<label style="font-weight:normal; margin-top: 2px;"><input type="checkbox" id="showBounds" checked onchange="renderMap()"> Extrema-Box einzeichnen</label>';
            html += '<label>User</label><select id="filterUser" multiple>';
            users.forEach(u => html += '<option value="'+u+'">'+u+'</option>');
            html += '</select>';
            html += '<label>Jahr</label><select id="filterYear" multiple>';
            years.forEach(y => html += '<option value="'+y+'">'+y+'</option>');
            html += '</select>';
            html += '<label>Monat</label><select id="filterMonth" multiple>';
            months.forEach(m => html += '<option value="'+m+'">'+m+'</option>');
            html += '</select>';
            html += '</div></div>';
            div.innerHTML = html;
            L.DomEvent.disableClickPropagation(div);
            return div;
        }};
        controlBox.addTo(map);

        window.toggleFilter = function() {{
            var content = document.getElementById('filter-content');
            content.style.display = content.style.display === 'none' ? 'block' : 'none';
        }};

        window.toggleLegend = function() {{
            var content = document.getElementById('legend-content');
            var header = document.getElementById('legend-header');
            if (content.style.display === 'none') {{
                content.style.display = 'block'; header.innerHTML = 'Legende ▼';
            }} else {{
                content.style.display = 'none'; header.innerHTML = 'Legende ◀';
            }}
        }};

        document.querySelectorAll('.filter-box select[multiple]').forEach(el => {{
            new Choices(el, {{ removeItemButton: true, searchEnabled: true, placeholderValue: 'Alle (Klicken zum Filtern)', shouldSort: false }});
            el.addEventListener('change', renderMap);
        }});

        function getSelected(id) {{
            var el = document.getElementById(id);
            if(!el || el.selectedOptions.length === 0) return ['all'];
            return Array.from(el.selectedOptions).map(o => o.value);
        }}

        function getDist(lat1, lon1, lat2, lon2) {{
            var R = 6371000;
            var dLat = (lat2-lat1)*Math.PI/180;
            var dLon = (lon2-lon1)*Math.PI/180;
            var a = Math.sin(dLat/2)*Math.sin(dLat/2) + Math.cos(lat1*Math.PI/180)*Math.cos(lat2*Math.PI/180)*Math.sin(dLon/2)*Math.sin(dLon/2);
            return R * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1-a));
        }}

        function renderMap() {{
            var uF = getSelected('filterUser');
            var yF = getSelected('filterYear');
            var mF = getSelected('filterMonth');
            var typeF = document.getElementById('mapType').value;
            var valF = document.getElementById('valType').value;

            var includeInterEl = document.getElementById('includeInterStops');
            var includeInter = includeInterEl ? includeInterEl.checked : false;
            var showHubs = document.getElementById('showHubs').checked;
            var showRadii = document.getElementById('showRadii').checked;
            var showBounds = document.getElementById('showBounds').checked;

            markersLayer.clearLayers();
            overlayLayer.clearLayers();
            if(heatLayer) {{ map.removeLayer(heatLayer); }}

            var userStats = {{}};
            users.forEach(u => {{
                if (uF.includes('all') || uF.includes(u)) {{
                    userStats[u] = {{
                        visitsByStop: {{}}, totalVisits: 0, uniqueStops: 0,
                        minLat: 90, maxLat: -90, minLon: 180, maxLon: -180,
                        minLatId: null, maxLatId: null, minLonId: null, maxLonId: null,
                        hubId: null, maxVisits: 0, actionRadius: 0, maxDistId: null, maxDistVal: 0
                    }};
                }}
            }});

            var processedStops = [];
            for (var id in stopsData) {{
                var stop = stopsData[id];
                var stopUserVisits = {{}};
                var stopUserLast = {{}};
                var stopTotal = 0;

                stop.visits.forEach(v => {{
                    if (!includeInter && v.via === 1) return;
                    if (userStats[v.u]) {{
                        var year = v.t ? v.t.substring(0,4) : 'Unbekannt';
                        var month = v.t ? v.t.substring(5,7) : 'Unbekannt';
                        if((yF.includes('all') || yF.includes(year)) && (mF.includes('all') || mF.includes(month))) {{
                            stopUserVisits[v.u] = (stopUserVisits[v.u] || 0) + 1;
                            stopTotal++;
                            userStats[v.u].totalVisits++;

                            if (stop.lat < userStats[v.u].minLat) {{ userStats[v.u].minLat = stop.lat; userStats[v.u].minLatId = id; }}
                            if (stop.lat > userStats[v.u].maxLat) {{ userStats[v.u].maxLat = stop.lat; userStats[v.u].maxLatId = id; }}
                            if (stop.lon < userStats[v.u].minLon) {{ userStats[v.u].minLon = stop.lon; userStats[v.u].minLonId = id; }}
                            if (stop.lon > userStats[v.u].maxLon) {{ userStats[v.u].maxLon = stop.lon; userStats[v.u].maxLonId = id; }}

                            if(!stopUserLast[v.u] || (v.t && v.t > stopUserLast[v.u])) {{
                                stopUserLast[v.u] = v.t;
                            }}
                        }}
                    }}
                }});

                if (stopTotal > 0) {{
                    processedStops.push({{ 
                        id: id, name: stop.name, lat: stop.lat, lon: stop.lon, tz: stop.tz, 
                        total: stopTotal, userVisits: stopUserVisits, userLast: stopUserLast 
                    }});

                    for (var u in stopUserVisits) {{
                        userStats[u].visitsByStop[id] = stopUserVisits[u];
                        userStats[u].uniqueStops++;
                        if (stopUserVisits[u] > userStats[u].maxVisits) {{
                            userStats[u].maxVisits = stopUserVisits[u];
                            userStats[u].hubId = id;
                        }}
                    }}
                }}
            }}

            for (var u in userStats) {{
                var stats = userStats[u];
                if (stats.hubId) {{
                    var hubStop = stopsData[stats.hubId];
                    stats.hubLat = hubStop.lat;
                    stats.hubLon = hubStop.lon;
                    var relevanceSum = 0;
                    var totalVisitsForRadius = 0;
                    stats.maxDistVal = 0;
                    stats.maxDistId = null;

                    for (var id in stats.visitsByStop) {{
                        if (id !== stats.hubId) {{
                            var v = stats.visitsByStop[id];
                            var d = getDist(hubStop.lat, hubStop.lon, stopsData[id].lat, stopsData[id].lon);
                            relevanceSum += v * Math.sqrt(d) / 1000;
                            totalVisitsForRadius += v;
                            if (d > stats.maxDistVal) {{ stats.maxDistVal = d; stats.maxDistId = id; }}
                        }}
                    }}

                    if (totalVisitsForRadius > 0) {{
                        var r = relevanceSum / totalVisitsForRadius;
                        stats.actionRadius = (r * r) * 1000000;
                    }} else {{
                        stats.actionRadius = 0;
                    }}
                }}
            }}

            var legendContent = document.getElementById('legend-content');
            if (legendContent) {{
                var newLegendHtml = '';
                var sortedLegendUsers = Object.keys(userStats).filter(function(u) {{ return userStats[u].totalVisits > 0; }});
                sortedLegendUsers.sort(function(a, b) {{ return userStats[b].uniqueStops - userStats[a].uniqueStops; }});

                sortedLegendUsers.forEach(function(u) {{
                    var ar = (userStats[u].actionRadius / 1000).toFixed(2);
                    var us = userStats[u].uniqueStops;
                    newLegendHtml += '<div class="legend-item" style="margin-bottom:8px;"><span class="color-box" style="background:' + (userColors[u]||'#004488') + '"></span>' + u + ' <br><span style="font-size:10px; color:#555; margin-left:23px;">' + us + ' Haltestellen | AR: ' + ar + ' km</span></div>';
                }});
                legendContent.innerHTML = newLegendHtml;
            }}

            var heatData = [];
            var maxPlotVal = 0;
            var drawnHubsCount = {{}};

            processedStops.forEach(s => {{
                var totalDisp = 0;
                var userDisp = {{}};
                var isHubForSomeone = false;

                for (var u in s.userVisits) {{
                    if (userStats[u].hubId === s.id) isHubForSomeone = true;
                    var uVal = s.userVisits[u];
                    if (valF === 'hub') {{
                        if (userStats[u].hubId === s.id) {{
                            uVal = 0;
                        }} else {{
                            var d = getDist(s.lat, s.lon, userStats[u].hubLat, userStats[u].hubLon);
                            uVal = s.userVisits[u] * Math.sqrt(d) / 1000;
                        }}
                    }}
                    userDisp[u] = uVal;
                    totalDisp += uVal;
                }}

                if (totalDisp > maxPlotVal) maxPlotVal = totalDisp;

                if (typeF === 'heatmap') {{
                    heatData.push([s.lat, s.lon, totalDisp]);
                }} else {{
                    var gradientParts = [];
                    var currentP = 0;
                    var displayStr = valF === 'hub' ? totalDisp.toFixed(1) : s.total;
                    if (valF === 'hub' && isHubForSomeone) displayStr = '∞';
                    var totalForColor = 0;
                    for (var u in s.userVisits) {{
                        var cv = s.userVisits[u];
                        if (valF === 'hub' && userStats[u].hubId !== s.id) cv = userDisp[u];
                        totalForColor += cv;
                    }}

                    for (var u in s.userVisits) {{
                        var cv = s.userVisits[u];
                        if (valF === 'hub' && userStats[u].hubId !== s.id) cv = userDisp[u];
                        var p = (cv / (totalForColor || 1)) * 100;
                        var c = userColors[u] || '#004488';
                        if (p > 0) {{
                            gradientParts.push(c + ' ' + currentP + '% ' + (currentP + p) + '%');
                            currentP += p;
                        }}
                    }}

                    var bg = gradientParts.length > 0 ? 'conic-gradient(' + gradientParts.join(', ') + ')' : '#004488';
                    var html = '<div style="background: ' + bg + '; border-radius: 50%; width: 30px; height: 30px; display: flex; align-items: center; justify-content: center; box-shadow: 0 0 4px rgba(0,0,0,0.6);">';
                    html += '<div style="background: white; color: #333; border-radius: 50%; width: 22px; height: 22px; display: flex; align-items: center; justify-content: center; font-size: 9px; font-weight: bold;">' + displayStr + '</div></div>';

                    var icon = L.divIcon({{ html: html, className: '', iconSize: [30, 30], iconAnchor: [15, 15] }});
                    var marker = L.marker([s.lat, s.lon], {{icon: icon}});

                    var popupUsers = [];
                    for (var u in s.userVisits) {{
                        var visits = s.userVisits[u];
                        var hubDistRaw = '∞';
                        if (userStats[u].hubId !== s.id) {{
                            var currentD = getDist(s.lat, s.lon, userStats[u].hubLat, userStats[u].hubLon);
                            hubDistRaw = visits * Math.sqrt(currentD) / 1000;
                        }}

                        var hubDistStr = hubDistRaw === '∞' ? '∞' : hubDistRaw.toFixed(3);
                        var sortVal = valF === 'hub' ? (hubDistRaw === '∞' ? Infinity : hubDistRaw) : visits;
                        var lVisRaw = s.userLast[u];
                        var lVisFormatted = 'Unbekannt';
                        if (lVisRaw) {{
                            try {{
                                var d_date = new Date(lVisRaw);
                                lVisFormatted = d_date.toLocaleString('de-DE', {{ timeZone: s.tz || 'Europe/Berlin', day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }}) + ' Uhr';
                            }} catch(e) {{
                                lVisFormatted = lVisRaw.replace('T', ' ').substring(0, 16) + ' Uhr';
                            }}
                        }}

                        var extrema = [];
                        if (userStats[u].maxLatId === s.id) extrema.push("Nördlichste");
                        if (userStats[u].minLatId === s.id) extrema.push("Südlichste");
                        if (userStats[u].maxLonId === s.id) extrema.push("Östlichste");
                        if (userStats[u].minLonId === s.id) extrema.push("Westlichste");

                        var extStr = "";
                        if (extrema.length > 0) extStr += extrema.join('/') + " Hst.";
                        if (userStats[u].hubId === s.id) {{
                            if (extStr !== "") extStr += " | ";
                            extStr += "Haupthaltestelle";
                        }}
                        if (userStats[u].maxDistId === s.id) {{
                            if (extStr !== "") extStr += " | ";
                            extStr += "Weiteste Entfernung (" + (userStats[u].maxDistVal/1000).toFixed(1) + " km)";
                        }}

                        popupUsers.push({{ u: u, visits: visits, hubDistStr: hubDistStr, sortVal: sortVal, lVisFormatted: lVisFormatted, extStr: extStr }});
                    }}

                    popupUsers.sort(function(a, b) {{ return b.sortVal - a.sortVal; }});

                    var popStr = '<b>' + s.name + '</b><br><hr style="margin:5px 0;">';
                    popStr += '<div style="max-height: 180px; overflow-y: auto; padding-right: 5px; margin-right: -5px;">';

                    popupUsers.forEach(function(pu) {{
                        var uColor = userColors[pu.u] || '#004488';
                        var valStr = valF === 'hub' ? pu.hubDistStr + (pu.hubDistStr === '∞' ? '' : ' km') + ' / ' + pu.visits + ' Besuche' : pu.visits + ' Besuche / ' + pu.hubDistStr + (pu.hubDistStr === '∞' ? '' : ' km');

                        popStr += '<div style="margin-bottom: 6px;"><span style="color:'+uColor+'">&#9608;</span> <b>' + pu.u + '</b>: ' + valStr + '<br><span style="font-size:10px; color:#555; margin-left:15px;">Letzter Besuch: ' + pu.lVisFormatted + '</span>';
                        if (pu.extStr) {{
                            popStr += '<br><span style="font-size:10px; color:#c0392b; margin-left:15px; font-weight:bold;">' + pu.extStr + '</span>';
                        }}
                        popStr += '</div>';
                    }});
                    popStr += '</div>';

                    marker.bindPopup(popStr);
                    markersLayer.addLayer(marker);
                }}
            }});

            if (typeF === 'heatmap') {{
                heatLayer = L.heatLayer(heatData, {{radius: 25, max: maxPlotVal, blur: 15}}).addTo(map);
            }} else {{
                markersLayer.addTo(map);
            }}

            for (var u in userStats) {{
                var stats = userStats[u];
                var color = userColors[u]||'#4363d8';

                if (stats.totalVisits > 0) {{
                    if (showHubs && stats.hubLat && stats.hubLon) {{
                        var hCount = drawnHubsCount[stats.hubId] || 0;
                        var dynRadius = 20 + (hCount * 6);
                        drawnHubsCount[stats.hubId] = hCount + 1;

                        L.circleMarker([stats.hubLat, stats.hubLon], {{
                            color: color, weight: 4, fillOpacity: 0, radius: dynRadius
                        }}).addTo(overlayLayer).bindPopup('<b>Haupthaltestelle von ' + u + '</b>');
                    }}

                    if (showRadii && stats.actionRadius > 0) {{
                        L.circle([stats.hubLat, stats.hubLon], {{
                            color: color, weight: 2, fillOpacity: 0.1, radius: stats.actionRadius, dashArray: '5, 5'
                        }}).addTo(overlayLayer).bindPopup('<b>Aktionsradius von ' + u + '</b><br>' + (stats.actionRadius/1000).toFixed(2) + ' km');
                    }}

                    if (showBounds && stats.minLat <= 90 && stats.maxLat >= -90) {{
                        var bounds = [[stats.minLat, stats.minLon], [stats.maxLat, stats.maxLon]];
                        L.rectangle(bounds, {{
                            color: color, weight: 2, fillOpacity: 0.05, dashArray: '10, 10'
                        }}).addTo(overlayLayer).bindPopup('<b>Extrema von ' + u + '</b>');
                    }}
                }}
            }}
        }}

        renderMap();
    </script>
</body>
</html>"""

    with open(file_path, 'w', encoding='utf-8') as f:
        f.write(html_content)

    print(f"[ERFOLG] Interaktive Haltestellenkarte exportiert: {file_path.name}")
    return file_path.name


def create_polyline(conn: sqlite3.Connection, api_token: str, usernames: bool | str | list = True, start_date: str = '',
                    end_date: str = '', log_callback=None, lite_version: bool = False,
                    creator_username: str | None = None, progress_callback=None,
                    check_stop_callback=None, hide_estimated: bool = False) -> str | None:
    if usernames is True:
        usernames = pd.read_sql('SELECT username FROM users', conn)['username'].tolist()
    elif isinstance(usernames, str):
        usernames = [usernames]

    cursor = conn.cursor()
    version_str = " (Lite-Version)" if lite_version else ""
    msg = f"\n[MAP] Erzeuge interaktive Streckenkarte{version_str} für {len(usernames)} User..."
    print(msg)
    safe_log(log_callback, msg)

    colors = [
        '#4363d8', '#3cb44b', '#911eb4', '#42d4f4', '#f032e6',
        '#469990', '#000075', '#9A6324', '#808000', '#800000',
        '#aaffc3', '#ffd8b1', '#a9a9a9', '#e6194B', '#f58231',
        '#ffe119', '#bfef45', '#fabed4', '#dcbeff', '#fffac8'
    ]
    business_map = {0: 'Privat', 1: 'Geschäftlich', 2: 'Arbeitsweg'}

    user_relevant_ids = {}
    all_relevant_ids = set()
    status_to_line, status_to_color, status_to_category = {}, {}, {}
    status_to_operator, status_to_business, status_to_year = {}, {}, {}
    status_to_weekday, status_to_tod, status_to_delay, status_to_loco = {}, {}, {}, {}

    for username in usernames:
        params, date_query = params_and_date_query(username, start_date, end_date)
        query = f"SELECT statusId, lineName, routeColor, category, operatorName, business, departurePlanned, arrivalDelay, locomotiveClass FROM journeys {date_query} AND distance > 0"
        cursor.execute(query, params)

        user_ids = []
        for row in cursor.fetchall():
            sid, line_name, route_color, category, operator = row[0], row[1] or "Unbekannt", row[2], row[
                3] or "Unbekannt", row[4] or "Unbekannt"
            business, dep_str, delay, loco = business_map.get(row[5], 'Privat'), row[6], row[7], row[8] or "Unbekannt"

            if dep_str:
                year = dep_str[:4]
                try:
                    dt = datetime.fromisoformat(dep_str.replace('Z', '+00:00')).astimezone(ZoneInfo('Europe/Berlin'))
                    weekdays = ['1. Montag', '2. Dienstag', '3. Mittwoch', '4. Donnerstag', '5. Freitag', '6. Samstag',
                                '7. Sonntag']
                    weekday = weekdays[dt.weekday()]
                    if 5 <= dt.hour < 11:
                        tod = "1. Morgens (05-11 Uhr)"
                    elif 11 <= dt.hour < 15:
                        tod = "2. Mittags (11-15 Uhr)"
                    elif 15 <= dt.hour < 21:
                        tod = "3. Abends (15-21 Uhr)"
                    else:
                        tod = "4. Nachts (21-05 Uhr)"
                except ValueError:
                    weekday, tod = "Unbekannt", "Unbekannt"
            else:
                year, weekday, tod = "Unbekannt", "Unbekannt", "Unbekannt"

            if delay is None:
                delay_cat = "Unbekannt"
            elif delay < 3:
                delay_cat = "1. Pünktlich (< 3 Min)"
            elif delay < 15:
                delay_cat = "2. Leicht verspätet (3-14 Min)"
            elif delay < 60:
                delay_cat = "3. Verspätet (15-59 Min)"
            else:
                delay_cat = "4. Stark verspätet (>= 60 Min)"

            user_ids.append(sid)
            all_relevant_ids.add(sid)
            status_to_line[sid] = line_name
            status_to_color[sid] = route_color
            status_to_category[sid] = category
            status_to_operator[sid] = operator
            status_to_business[sid] = business
            status_to_year[sid] = year
            status_to_weekday[sid] = weekday
            status_to_tod[sid] = tod
            status_to_delay[sid] = delay_cat
            status_to_loco[sid] = loco

        if user_ids:
            user_relevant_ids[username] = user_ids

    if not all_relevant_ids:
        return None

    all_relevant_ids_list = list(all_relevant_ids)
    chunk_size = 900
    existing_geometries = {}

    for j in range(0, len(all_relevant_ids_list), chunk_size):
        chunk = all_relevant_ids_list[j:j + chunk_size]
        placeholders = ','.join(['?'] * len(chunk))
        cursor.execute(f"SELECT statusId, geometry FROM polylines WHERE statusId IN ({placeholders})", chunk)
        for sid, geom in cursor.fetchall():
            existing_geometries[sid] = geom

    missing_ids = list(all_relevant_ids - set(existing_geometries.keys()))
    if missing_ids:
        new_polylines = fetch_polylines(
            conn, api_token, missing_ids,
            log_callback=log_callback,
            progress_callback=progress_callback,
            check_stop_callback=check_stop_callback
        )
        for sid in missing_ids:
            existing_geometries[sid] = new_polylines.get(sid, "")

    estimated_map = ensure_estimated_segments_computed(conn, all_relevant_ids_list)

    export_features = []
    user_color_map = {}
    segment_to_trips = defaultdict(list)
    is_single_user = len(usernames) == 1

    for i, username in enumerate(usernames):
        if username not in user_relevant_ids:
            continue
        legend_color = '#4363d8' if is_single_user else colors[i % len(colors)]
        user_color_map[username] = legend_color
        relevant_ids = user_relevant_ids[username]

        for sid in relevant_ids:
            geom_str = existing_geometries.get(sid)
            if not geom_str:
                continue
            try:
                geom = json.loads(geom_str)
            except json.JSONDecodeError:
                continue

            coords = geom.get("coordinates", [])
            if geom.get("type") == "LineString":
                lines = [coords]
            elif geom.get("type") == "MultiLineString":
                lines = coords
            else:
                continue

            if is_single_user:
                db_color = status_to_color.get(sid)
                if db_color and str(db_color).strip() and str(db_color).strip() != 'None':
                    trip_color = str(db_color).strip()
                    if not trip_color.startswith('#'):
                        trip_color = '#' + trip_color
                else:
                    trip_color = '#4363d8'
            else:
                trip_color = legend_color

            trip_info = {
                "statusId": sid, "username": username, "color": trip_color,
                "lineName": status_to_line.get(sid, "Unbekannt"),
                "category": status_to_category.get(sid, "Unbekannt"),
                "operator": status_to_operator.get(sid, "Unbekannt"),
                "business": status_to_business.get(sid, "Privat"), "year": status_to_year.get(sid, "Unbekannt"),
                "weekday": status_to_weekday.get(sid, "Unbekannt"), "tod": status_to_tod.get(sid, "Unbekannt"),
                "delay": status_to_delay.get(sid, "Unbekannt"), "loco": status_to_loco.get(sid, "Unbekannt")
            }

            est_lists = estimated_map.get(sid) or []
            for line_idx, line in enumerate(lines):
                est_set = set(est_lists[line_idx]) if line_idx < len(est_lists) else set()
                for j in range(len(line) - 1):
                    p1, p2 = (round(line[j][0], 5), round(line[j][1], 5)), (round(line[j + 1][0], 5),
                                                                            round(line[j + 1][1], 5))
                    if p1 == p2:
                        continue
                    is_est = (j in est_set)
                    seg = tuple(sorted((p1, p2)))
                    seg_key = (seg, is_est)
                    if trip_info not in segment_to_trips[seg_key]:
                        segment_to_trips[seg_key].append(trip_info)

    trip_combo_to_segments = defaultdict(list)
    trip_combo_to_info = {}

    for (seg, is_est), trips in segment_to_trips.items():
        trips_sorted = sorted(trips, key=lambda x: x["statusId"])
        combo_key = (tuple(t["statusId"] for t in trips_sorted), is_est)
        trip_combo_to_segments[combo_key].append(seg)
        if combo_key not in trip_combo_to_info:
            trip_combo_to_info[combo_key] = trips_sorted

    segment_id_counter = 0
    for combo_key, segments in trip_combo_to_segments.items():
        segment_id_counter += 1
        _trip_ids_tuple, is_est = combo_key
        trips = trip_combo_to_info[combo_key]
        all_segment_trips = []
        color_counts = {}
        for trip in trips:
            all_segment_trips.append({
                "statusId": trip['statusId'], "username": trip['username'], "color": trip['color'],
                "lineName": trip['lineName'], "category": trip['category'], "operator": trip['operator'],
                "business": trip['business'], "year": trip['year'], "weekday": trip['weekday'],
                "tod": trip['tod'], "delay": trip['delay'], "loco": trip['loco']
            })
            grouping_key = f"{trip['username']}_{trip['color']}"
            if grouping_key not in color_counts:
                color_counts[grouping_key] = {
                    "count": 0, "color": trip['color'], "statusIds": [], "username": trip['username'],
                    "categories": set(), "operators": set(), "businesses": set(), "years": set(),
                    "weekdays": set(), "tods": set(), "delays": set(), "locos": set()
                }
            color_counts[grouping_key]["count"] += 1
            color_counts[grouping_key]["statusIds"].append(trip['statusId'])
            color_counts[grouping_key]["categories"].add(trip['category'])
            color_counts[grouping_key]["operators"].add(trip['operator'])
            color_counts[grouping_key]["businesses"].add(trip['business'])
            color_counts[grouping_key]["years"].add(trip['year'])
            color_counts[grouping_key]["weekdays"].add(trip['weekday'])
            color_counts[grouping_key]["tods"].add(trip['tod'])
            color_counts[grouping_key]["delays"].add(trip['delay'])
            color_counts[grouping_key]["locos"].add(trip['loco'])

        multiline_coords = [[list(p1), list(p2)] for p1, p2 in segments]
        line_weight = 5 if len(color_counts) == 1 else 7

        for group_key, data in color_counts.items():
            props = {
                "sid": segment_id_counter,
                "c": data["count"],
                "sw": line_weight,
                "str": data["color"]
            }

            if lite_version:
                lite_trips = []
                for t in all_segment_trips:
                    if t['username'] == data['username'] and t['color'] == data['color']:
                        lite_trips.append({'u': t['username'], 'id': t['statusId'], 'l': t['lineName']})
                props['tr'] = lite_trips
                if is_est:
                    props['est'] = 1
            else:
                props.update({
                    "stroke": data["color"],
                    "stroke-width": line_weight,
                    "stroke-opacity": 0.9,
                    "segmentId": segment_id_counter,
                    "count": data["count"],
                    "isEstimated": is_est,
                    "tripDetails": all_segment_trips,
                    "statusIds": data["statusIds"],
                    "username": data["username"],
                    "categories": list(data["categories"]),
                    "operators": list(data["operators"]),
                    "businesses": list(data["businesses"]),
                    "years": list(data["years"]),
                    "weekdays": list(data["weekdays"]),
                    "tods": list(data["tods"]),
                    "delays": list(data["delays"]),
                    "locos": list(data["locos"])
                })

            export_features.append({
                "type": "Feature",
                "geometry": {"type": "MultiLineString", "coordinates": multiline_coords},
                "properties": props
            })

    if export_features:
        feature_collection = {"type": "FeatureCollection", "features": export_features}
        export_dir = get_export_dir('polylines', creator_username=creator_username)

        names_joined = "_".join(sorted(usernames)[:6])
        if len(usernames) > 6:
            names_joined += f"_and_{len(usernames) - 6}_more"

        date_suffix = get_date_suffix(start_date, end_date)
        lite_suffix = "_lite" if lite_version else ""
        file_path = export_dir / f"{names_joined}{date_suffix}_map{lite_suffix}.html"
        geojson_string = json.dumps(feature_collection, ensure_ascii=False, separators=(',', ':'))
        user_colors_json = json.dumps(user_color_map if not is_single_user else {}, ensure_ascii=False)
        checked_attr = ' checked' if hide_estimated else ''

        if lite_version:
            html_content = f"""<!DOCTYPE html>
<html lang="de">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
    <title>Traewelling Karte (Lite) - {names_joined}</title>
    <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
    <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
    <style>
        body, html {{ margin: 0; padding: 0; height: 100%; font-family: Arial, sans-serif; }}
        #map {{ width: 100%; height: 100vh; }}
        .info.legend {{ background: white; padding: 10px; border-radius: 5px; box-shadow: 0 0 15px rgba(0,0,0,0.2); line-height: 1.5; color: #333; }}
        .legend-header {{ font-weight: bold; cursor: pointer; user-select: none; display: flex; justify-content: space-between; align-items: center; }}
        .legend-content {{ margin-top: 10px; display: block; }}
        .color-box {{ width: 15px; height: 15px; display: inline-block; margin-right: 8px; border-radius: 3px; vertical-align: middle; }}
        .legend-item {{ margin-bottom: 5px; font-size: 13px; }}
    </style>
</head>
<body>
    <div id="map"></div>
    <script>
        var map = L.map('map', {{ preferCanvas: true }}).setView([51.1657, 10.4515], 6);

        L.tileLayer('https://tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{
            maxZoom: 19, attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors'
        }}).addTo(map);

        var geojsonData = {geojson_string};
        var userColors = {user_colors_json};

        var segments = {{}};
        geojsonData.features.forEach(function(f) {{
            var sid = f.properties.sid;
            if (!segments[sid]) segments[sid] = [];
            segments[sid].push(f);
        }});

        var cycleLength = 50.0;
        for (var sid in segments) {{
            var feats = segments[sid];
            var totalTrips = 0;
            feats.forEach(function(f) {{ totalTrips += f.properties.c; }});
            var currentOffset = 0.0;
            feats.forEach(function(f) {{
                if (feats.length === 1) {{
                    f.properties.dynamicDashArray = null;
                    f.properties.dynamicDashOffset = null;
                }} else {{
                    var proportion = f.properties.c / totalTrips;
                    var lineLen = (proportion * cycleLength).toFixed(2);
                    var gapLen = (cycleLength - lineLen).toFixed(2);
                    f.properties.dynamicDashArray = lineLen + ", " + gapLen;
                    f.properties.dynamicDashOffset = "-" + currentOffset;
                    currentOffset += parseFloat(lineLen);
                }}
            }});
        }}

        var realFeatures = geojsonData.features.filter(function(f) {{ return !f.properties.est; }});
        var estimatedFeatures = geojsonData.features.filter(function(f) {{ return !!f.properties.est; }});

        var styleFn = function (feature) {{
            return {{
                color: feature.properties.str, weight: feature.properties.sw,
                opacity: 0.9, dashArray: feature.properties.dynamicDashArray,
                dashOffset: feature.properties.dynamicDashOffset
            }};
        }};

        var onEachFn = function (feature, layer) {{
            if (feature.properties && feature.properties.tr) {{
                var popupHtml = "<div style='font-family: Arial, sans-serif; min-width: 220px;'>";
                popupHtml += "<b style='font-size: 14px;'>" + feature.properties.tr.length + " Fahrt(en) auf dem Abschnitt</b><br>";
                popupHtml += "<div style='max-height: 180px; overflow-y: auto; margin-top: 8px; border-top: 1px solid #ccc; padding-top: 5px;'>";
                feature.properties.tr.forEach(function(trip) {{
                    popupHtml += "<span style='color:" + feature.properties.str + "; font-size: 16px;'>&#9608;</span> <b>" + trip.u + ":</b> <a href='https://traewelling.de/status/" + trip.id + "' target='_blank'>" + trip.id + "</a> (" + trip.l + ")<br>";
                }});
                popupHtml += "</div></div>";
                layer.bindPopup(popupHtml);
            }}
        }};

        var realLayer = L.geoJSON(realFeatures, {{
            style: styleFn,
            onEachFeature: onEachFn
        }}).addTo(map);

        var estimatedLayer = L.geoJSON(estimatedFeatures, {{
            style: styleFn,
            onEachFeature: onEachFn
        }});

        var initialHideEst = {'true' if hide_estimated else 'false'};
        if (!initialHideEst && estimatedFeatures.length > 0) {{
            estimatedLayer.addTo(map);
        }}

        var controlBox = L.control({{position: 'topright'}});
        controlBox.onAdd = function (map) {{
            var div = L.DomUtil.create('div');
            if (Object.keys(userColors).length > 0) {{
                var legendHtml = '<div class="info legend" style="margin-bottom:10px;">';
                legendHtml += '<div class="legend-header" id="legend-header" onclick="toggleLegend()">Legende ▼</div>';
                legendHtml += '<div class="legend-content" id="legend-content">';
                for (var user in userColors) {{
                    legendHtml += '<div class="legend-item"><span class="color-box" style="background:' + userColors[user] + '"></span>' + user + '</div>';
                }}
                legendHtml += '</div></div>';
                div.innerHTML += legendHtml;
            }}
            var estCtrlHtml = '<div class="info legend" style="padding: 8px 10px;">';
            estCtrlHtml += '<label style="font-size:12.5px; cursor:pointer; display:flex; align-items:center; gap:6px;"><input type="checkbox" id="liteHideEstimated"{checked_attr} onchange="toggleLiteEstimated()"> Geschätzte Abschnitte ausblenden</label>';
            estCtrlHtml += '</div>';
            div.innerHTML += estCtrlHtml;
            L.DomEvent.disableClickPropagation(div);
            return div;
        }};
        controlBox.addTo(map);

        window.toggleLiteEstimated = function() {{
            var cb = document.getElementById('liteHideEstimated');
            if (!cb) return;
            if (cb.checked) {{
                if (map.hasLayer(estimatedLayer)) map.removeLayer(estimatedLayer);
            }} else {{
                if (!map.hasLayer(estimatedLayer)) map.addLayer(estimatedLayer);
            }}
        }};

        window.toggleLegend = function() {{
            var content = document.getElementById('legend-content');
            var header = document.getElementById('legend-header');
            if (content.style.display === 'none') {{
                content.style.display = 'block'; header.innerHTML = 'Legende ▼';
            }} else {{
                content.style.display = 'none'; header.innerHTML = 'Legende ◀';
            }}
        }};

        var initBounds = L.latLngBounds([]);
        if (realFeatures.length > 0 && realLayer.getBounds().isValid()) {{
            initBounds.extend(realLayer.getBounds());
        }}
        if (!initialHideEst && estimatedFeatures.length > 0 && estimatedLayer.getBounds().isValid()) {{
            initBounds.extend(estimatedLayer.getBounds());
        }}
        if (initBounds.isValid()) {{ map.fitBounds(initBounds); }}
    </script>
</body>
</html>"""
        else:
            html_content = f"""<!DOCTYPE html>
<html lang="de">
<head>
    <meta charset="UTF-8">
    <title>Traewelling Karte - {names_joined}</title>
    <link rel="stylesheet" href="https://unpkg.com/leaflet@1.9.4/dist/leaflet.css" />
    <script src="https://unpkg.com/leaflet@1.9.4/dist/leaflet.js"></script>
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/choices.js/public/assets/styles/choices.min.css" />
    <script src="https://cdn.jsdelivr.net/npm/choices.js/public/assets/scripts/choices.min.js"></script>
    <style>
        body, html {{ margin: 0; padding: 0; height: 100%; font-family: Arial, sans-serif; }}
        #map {{ width: 100%; height: 100vh; }}
        .info.legend {{ background: white; padding: 10px; border-radius: 5px; box-shadow: 0 0 15px rgba(0,0,0,0.2); line-height: 1.5; color: #333; }}
        .filter-box {{ background: white; padding: 10px; border-radius: 5px; box-shadow: 0 0 15px rgba(0,0,0,0.2); margin-top: 10px; max-height: 80vh; overflow-y: auto; width: 300px; }}
        .filter-header {{ font-weight: bold; cursor: pointer; user-select: none; display: flex; justify-content: space-between; align-items: center; margin-bottom: 5px; }}
        .filter-content {{ display: none; margin-top: 10px; }}
        .filter-box label {{ font-size: 13px; margin-top: 8px; display: block; font-weight: bold; color: #444; }}
        .filter-hint {{ font-size: 11px; color: #777; display: block; margin-bottom: 8px; line-height: 1.3; }}
        .choices {{ margin-bottom: 5px; }}
        .choices__inner {{ min-height: 32px; padding: 2px 4px 0px 4px; font-size: 13px; border-radius: 4px; }}
        .choices__list--multiple .choices__item {{ font-size: 11px; padding: 2px 5px; margin: 2px; border-radius: 3px; }}
        .choices__list--dropdown {{ font-size: 13px; z-index: 9999; }}
        .legend-header {{ font-weight: bold; cursor: pointer; user-select: none; display: flex; justify-content: space-between; align-items: center; }}
        .legend-content {{ margin-top: 10px; display: block; }}
        .color-box {{ width: 15px; height: 15px; display: inline-block; margin-right: 8px; border-radius: 3px; vertical-align: middle; }}
        .legend-item {{ margin-bottom: 5px; font-size: 13px; }}
    </style>
</head>
<body>
    <div id="map"></div>
    <script>
        var map = L.map('map').setView([51.1657, 10.4515], 6);

        L.tileLayer('https://tile.openstreetmap.org/{{z}}/{{x}}/{{y}}.png', {{
            maxZoom: 19, attribution: '&copy; <a href="https://www.openstreetmap.org/copyright">OpenStreetMap</a> contributors'
        }}).addTo(map);

        var geojsonData = {geojson_string};
        var userColors = {user_colors_json};
        var geojsonLayer;
        var currentHighlightId = null;

        var allUsers = new Set();
        var allCategories = new Set();
        var allOperators = new Set();
        var allBusinesses = new Set();
        var allYears = new Set();
        var allWeekdays = new Set();
        var allTods = new Set();
        var allDelays = new Set();
        var allLocos = new Set();

        geojsonData.features.forEach(f => {{
            if (f.properties.username) allUsers.add(f.properties.username);
            f.properties.categories.forEach(c => allCategories.add(c));
            f.properties.operators.forEach(o => allOperators.add(o));
            f.properties.businesses.forEach(b => allBusinesses.add(b));
            f.properties.years.forEach(y => allYears.add(y));
            f.properties.weekdays.forEach(w => allWeekdays.add(w));
            f.properties.tods.forEach(t => allTods.add(t));
            f.properties.delays.forEach(d => allDelays.add(d));
            f.properties.locos.forEach(l => allLocos.add(l));
        }});

        function getSelectedValues(selectId) {{
            var el = document.getElementById(selectId);
            if (!el) return ['all'];
            var values = Array.from(el.selectedOptions).map(opt => opt.value);
            if (values.length === 0) return ['all'];
            return values;
        }}

        function renderMap() {{
            var hideEstEl = document.getElementById('filterHideEstimated');
            var hideEst = hideEstEl && hideEstEl.checked;
            var userFilter = getSelectedValues('filterUser');
            var catFilter = getSelectedValues('filterCategory');
            var opFilter = getSelectedValues('filterOperator');
            var busFilter = getSelectedValues('filterBusiness');
            var yearFilter = getSelectedValues('filterYear');
            var weekdayFilter = getSelectedValues('filterWeekday');
            var todFilter = getSelectedValues('filterTod');
            var delayFilter = getSelectedValues('filterDelay');
            var locoFilter = getSelectedValues('filterLoco');

            if (geojsonLayer) {{ map.removeLayer(geojsonLayer); }}

            var visibleFeatures = geojsonData.features.filter(function(feature) {{
                var p = feature.properties;
                return (!hideEst || !p.isEstimated) &&
                       (userFilter.includes('all') || userFilter.includes(p.username)) &&
                       (catFilter.includes('all') || p.categories.some(c => catFilter.includes(c))) &&
                       (opFilter.includes('all') || p.operators.some(o => opFilter.includes(o))) &&
                       (busFilter.includes('all') || p.businesses.some(b => busFilter.includes(b))) &&
                       (yearFilter.includes('all') || p.years.some(y => yearFilter.includes(y))) &&
                       (weekdayFilter.includes('all') || p.weekdays.some(w => weekdayFilter.includes(w))) &&
                       (todFilter.includes('all') || p.tods.some(t => todFilter.includes(t))) &&
                       (delayFilter.includes('all') || p.delays.some(d => delayFilter.includes(d))) &&
                       (locoFilter.includes('all') || p.locos.some(l => locoFilter.includes(l)));
            }});

            var segments = {{}};
            visibleFeatures.forEach(function(f) {{
                var sid = f.properties.segmentId;
                if (!segments[sid]) segments[sid] = [];
                segments[sid].push(f);
            }});

            var cycleLength = 50.0;
            for (var sid in segments) {{
                var feats = segments[sid];
                var totalTrips = 0;
                feats.forEach(function(f) {{ totalTrips += f.properties.count; }});
                var currentOffset = 0.0;
                feats.forEach(function(f) {{
                    if (feats.length === 1) {{
                        f.properties.dynamicDashArray = null;
                        f.properties.dynamicDashOffset = null;
                    }} else {{
                        var proportion = f.properties.count / totalTrips;
                        var lineLen = (proportion * cycleLength).toFixed(2);
                        var gapLen = (cycleLength - lineLen).toFixed(2);
                        f.properties.dynamicDashArray = lineLen + ", " + gapLen;
                        f.properties.dynamicDashOffset = "-" + currentOffset;
                        currentOffset += parseFloat(lineLen);
                    }}
                }});
            }}

            geojsonLayer = L.geoJSON(visibleFeatures, {{
                style: function (feature) {{
                    return {{
                        color: feature.properties.stroke, weight: feature.properties["stroke-width"],
                        opacity: feature.properties["stroke-opacity"], dashArray: feature.properties.dynamicDashArray,
                        dashOffset: feature.properties.dynamicDashOffset
                    }};
                }},
                onEachFeature: function (feature, layer) {{
                    if (feature.properties && feature.properties.tripDetails) {{
                        var visibleTrips = feature.properties.tripDetails.filter(function(trip) {{
                            return (userFilter.includes('all') || userFilter.includes(trip.username)) &&
                                   (catFilter.includes('all') || catFilter.includes(trip.category)) &&
                                   (opFilter.includes('all') || opFilter.includes(trip.operator)) &&
                                   (busFilter.includes('all') || busFilter.includes(trip.business)) &&
                                   (yearFilter.includes('all') || yearFilter.includes(trip.year)) &&
                                   (weekdayFilter.includes('all') || weekdayFilter.includes(trip.weekday)) &&
                                   (todFilter.includes('all') || todFilter.includes(trip.tod)) &&
                                   (delayFilter.includes('all') || delayFilter.includes(trip.delay)) &&
                                   (locoFilter.includes('all') || locoFilter.includes(trip.loco));
                        }});
                        var popupHtml = "<div style='font-family: Arial, sans-serif; min-width: 220px;'>";
                        popupHtml += "<b style='font-size: 14px;'>" + visibleTrips.length + " Fahrt(en) auf dem Abschnitt</b><br>";
                        popupHtml += "<div style='max-height: 180px; overflow-y: auto; margin-top: 8px; border-top: 1px solid #ccc; padding-top: 5px;'>";
                        visibleTrips.forEach(function(trip) {{
                            popupHtml += "<span style='color:" + trip.color + "; font-size: 16px;'>&#9608;</span> <b>" + trip.username + ":</b> <a href='https://traewelling.de/status/" + trip.statusId + "' target='_blank'>" + trip.statusId + "</a> (<a href='#' onclick='highlightTrip(" + trip.statusId + "); return false;' title='Fahrt auf Karte hervorheben' style='text-decoration: underline; cursor: pointer;'>" + trip.lineName + "</a>)<br>";
                        }});
                        popupHtml += "</div></div>";
                        layer.bindPopup(popupHtml);
                    }}
                }}
            }}).addTo(map);
        }}

        window.highlightTrip = function(statusId) {{
            if (currentHighlightId === statusId) {{
                geojsonLayer.eachLayer(function(layer) {{
                    var props = layer.feature.properties;
                    layer.setStyle({{ opacity: props["stroke-opacity"], weight: props["stroke-width"], dashArray: props.dynamicDashArray }});
                }});
                currentHighlightId = null;
            }} else {{
                currentHighlightId = statusId;
                geojsonLayer.eachLayer(function(layer) {{
                    var props = layer.feature.properties;
                    if (props.statusIds && props.statusIds.includes(statusId)) {{
                        layer.setStyle({{ opacity: 1.0, weight: props["stroke-width"] + 5, dashArray: null }});
                        layer.bringToFront();
                    }} else {{
                        layer.setStyle({{ opacity: 0.15, weight: props["stroke-width"], dashArray: props.dynamicDashArray }});
                    }}
                }});
            }}
        }}

        map.on('click', function() {{ if (currentHighlightId !== null) highlightTrip(currentHighlightId); }});

        var controlBox = L.control({{position: 'topright'}});
        controlBox.onAdd = function (map) {{
            var div = L.DomUtil.create('div');

            if (Object.keys(userColors).length > 0) {{
                var legendHtml = '<div class="info legend" style="margin-bottom:10px;">';
                legendHtml += '<div class="legend-header" id="legend-header" onclick="toggleLegend()">Legende ▼</div>';
                legendHtml += '<div class="legend-content" id="legend-content">';
                for (var user in userColors) {{
                    legendHtml += '<div class="legend-item"><span class="color-box" style="background:' + userColors[user] + '"></span>' + user + '</div>';
                }}
                legendHtml += '</div></div>';
                div.innerHTML += legendHtml;
            }}

            var filterHtml = '<div class="filter-box">';
            filterHtml += '<div class="filter-header" id="filter-header" onclick="toggleFilter()">Karten-Filter ◀</div>';
            filterHtml += '<div class="filter-content" id="filter-content">';
            filterHtml += '<label style="font-weight:normal; margin-top:4px; margin-bottom:8px; display:flex; align-items:center; gap:6px; cursor:pointer;"><input type="checkbox" id="filterHideEstimated"{checked_attr} onchange="renderMap()"> Geschätzte Abschnitte ausblenden</label>';
            filterHtml += '<span class="filter-hint">Klicke in ein Feld, um Optionen auszuwählen.<br>Lässt du es leer, wird alles angezeigt.</span>';
            filterHtml += '<label>User</label><select id="filterUser" multiple>';
            Array.from(allUsers).sort().forEach(u => {{ filterHtml += '<option value="'+u+'">'+u+'</option>'; }});
            filterHtml += '</select><label>Jahr</label><select id="filterYear" multiple>';
            Array.from(allYears).sort().reverse().forEach(y => {{ if(y !== 'Unbekannt') filterHtml += '<option value="'+y+'">'+y+'</option>'; }});
            filterHtml += '</select><label>Monat/Wochentag</label><select id="filterWeekday" multiple>';
            Array.from(allWeekdays).sort().forEach(w => {{ if(w !== 'Unbekannt') filterHtml += '<option value="'+w+'">'+w.substring(3)+'</option>'; }});
            filterHtml += '</select><label>Tageszeit</label><select id="filterTod" multiple>';
            Array.from(allTods).sort().forEach(t => {{ if(t !== 'Unbekannt') filterHtml += '<option value="'+t+'">'+t.substring(3)+'</option>'; }});
            filterHtml += '</select><label>Pünktlichkeit</label><select id="filterDelay" multiple>';
            Array.from(allDelays).sort().forEach(d => {{ if(d !== 'Unbekannt') filterHtml += '<option value="'+d+'">'+d.substring(3)+'</option>'; }});
            filterHtml += '</select><label>Verkehrsmittel</label><select id="filterCategory" multiple>';
            Array.from(allCategories).sort().forEach(cat => {{ if(cat !== 'Unbekannt') filterHtml += '<option value="'+cat+'">'+cat+'</option>'; }});
            filterHtml += '</select><label>Fahrtgrund</label><select id="filterBusiness" multiple>';
            Array.from(allBusinesses).sort().forEach(b => {{ filterHtml += '<option value="'+b+'">'+b+'</option>'; }});
            filterHtml += '</select><label>Baureihe</label><select id="filterLoco" multiple>';
            Array.from(allLocos).sort().forEach(l => {{ if(l !== 'Unbekannt' && l !== 'N/A') filterHtml += '<option value="'+l+'">'+l+'</option>'; }});
            filterHtml += '</select><label>Betreiber</label><select id="filterOperator" multiple>';
            Array.from(allOperators).sort().forEach(op => {{ if(op !== 'Unbekannt' && op !== 'Unknown Operator') filterHtml += '<option value="'+op+'">'+op+'</option>'; }});
            filterHtml += '</select></div></div>';
            div.innerHTML += filterHtml;
            L.DomEvent.disableClickPropagation(div);
            return div;
        }};
        controlBox.addTo(map);

        var contentDiv = document.getElementById('filter-content');
        contentDiv.style.display = 'block'; 

        var selects = document.querySelectorAll('.filter-box select[multiple]');
        selects.forEach(function(el) {{
            new Choices(el, {{
                removeItemButton: true, searchEnabled: true, placeholder: true, placeholderValue: 'Alle (Klicken zum Filtern)',
                searchPlaceholderValue: 'Suchen...', itemSelectText: '', noResultsText: 'Keine Ergebnisse gefunden',
                noChoicesText: 'Keine weiteren Optionen', shouldSort: false
            }});
            el.addEventListener('change', renderMap);
        }});

        contentDiv.style.display = 'none';

        window.toggleFilter = function() {{
            var header = document.getElementById('filter-header');
            if (contentDiv.style.display === 'none' || contentDiv.style.display === '') {{
                contentDiv.style.display = 'block'; header.innerHTML = 'Karten-Filter ▼';
            }} else {{
                contentDiv.style.display = 'none'; header.innerHTML = 'Karten-Filter ◀';
            }}
        }}

        window.toggleLegend = function() {{
            var content = document.getElementById('legend-content');
            var header = document.getElementById('legend-header');
            if (content.style.display === 'none') {{
                content.style.display = 'block'; header.innerHTML = 'Legende ▼';
            }} else {{
                content.style.display = 'none'; header.innerHTML = 'Legende ◀';
            }}
        }}

        renderMap();
        if (geojsonData.features.length > 0 && geojsonLayer && geojsonLayer.getBounds().isValid()) {{ map.fitBounds(geojsonLayer.getBounds()); }}
    </script>
</body>
</html>"""

        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(html_content)

        print(f"[ERFOLG] Interaktive Streckenkarte exportiert: {file_path.name}")
        return file_path.name


def get_trip_color(trip_id, shared_trips):
    """Generiert eine eindeutige, deterministische Farbe für gemeinsame Fahrten."""
    if pd.isna(trip_id) or trip_id not in shared_trips:
        return "#3498db"  # Standard-Blau für Einzelfahrten

    # Generiere eine konstante Farbe basierend auf der Trip-ID
    hex_color = hashlib.md5(str(trip_id).encode('utf-8')).hexdigest()[:6]
    return f"#{hex_color}"


def create_timeline(conn: sqlite3.Connection, usernames: list[str], start_date: str = '', end_date: str = '',
                    log_callback=None, creator_username: str | None = None) -> str | None:
    if isinstance(usernames, str):
        usernames = [usernames]
    elif usernames is True:
        usernames = pd.read_sql('SELECT username FROM users', conn)['username'].tolist()

    if not usernames:
        return None

    msg = f"\n[TIMELINE] Erzeuge interaktive Timeline für {len(usernames)} User..."
    print(msg)
    safe_log(log_callback, msg)

    placeholders = ','.join(['?'] * len(usernames))
    params_date = []
    date_query_j = ""

    if start_date:
        date_query_j += " AND COALESCE(j.arrivalFinal, j.arrivalPlanned) > ?"
        params_date.append(start_date)
    if end_date:
        date_query_j += " AND COALESCE(j.departureFinal, j.departurePlanned) < ?"
        end_date_str = end_date + 'T23:59:59' if len(end_date) == 10 else end_date
        params_date.append(end_date_str)

    query = f"""
    SELECT 
        j.statusId, j.username, j.tripId, j.lineName, 
        j.departurePlanned, j.departureFinal, 
        j.arrivalPlanned, j.arrivalFinal,
        o.stopName as originName, d.stopName as destName
    FROM journeys j
    LEFT JOIN stops o ON j.originId = o.id
    LEFT JOIN stops d ON j.destinationId = d.id
    WHERE j.username IN ({placeholders}) {date_query_j} {get_shared_visibility_query('j')}
    AND j.departurePlanned IS NOT NULL 
    AND j.arrivalPlanned IS NOT NULL
    ORDER BY j.username, j.departurePlanned
    """

    df = pd.read_sql_query(query, conn, params=usernames + params_date)

    if df.empty:
        safe_log(log_callback, "⚠️ Keine passenden Fahrten für die Timeline im gewählten Zeitraum gefunden.")
        return None

    # Zeitstempel parsen und auf lokale Zeitzone umstellen
    for col in ['departurePlanned', 'departureFinal', 'arrivalPlanned', 'arrivalFinal']:
        df[col] = pd.to_datetime(df[col], utc=True).dt.tz_convert('Europe/Berlin')

    # Falls Final-Zeiten fehlen, Fallback auf Plan-Zeiten
    df['departureFinal'] = df['departureFinal'].fillna(df['departurePlanned'])
    df['arrivalFinal'] = df['arrivalFinal'].fillna(df['arrivalPlanned'])

    # Verspätungen in Minuten berechnen
    df['dep_delay'] = (df['departureFinal'] - df['departurePlanned']).dt.total_seconds() / 60
    df['arr_delay'] = (df['arrivalFinal'] - df['arrivalPlanned']).dt.total_seconds() / 60

    # Daten chronologisch sortieren, um Umstiege zu berechnen
    df.sort_values(by=['username', 'departureFinal'], inplace=True)

    # Identifiziere gemeinsame Fahrten (Trip IDs, die mehr als einmal vorkommen)
    trip_counts = df['tripId'].value_counts()
    shared_trips = trip_counts[trip_counts > 1].index.tolist()

    groups = []
    items = []

    # User als Spalten/Zeilen auf der linken Seite anlegen
    for user in usernames:
        groups.append({
            "id": user,
            "content": f"<b style='font-size: 14px;'>{user}</b>"
        })

    last_arrival = {}
    last_dest = {}

    for _, row in df.iterrows():
        user = row['username']
        trip = row['tripId']
        color = get_trip_color(trip, shared_trips)

        # Umsteigezeiten berechnen (Grauer Block zwischen zwei Fahrten)
        if user in last_arrival:
            transfer_duration = (row['departureFinal'] - last_arrival[user]).total_seconds() / 60
            # Nur Umstiege unter 6 Stunden (360 Min) und ohne Zeitreisen (> 0 Min) anzeigen
            if 0 <= transfer_duration < 360:
                items.append({
                    "id": f"transfer_{row['statusId']}",
                    "group": user,
                    "start": str(last_arrival[user]),
                    "end": str(row['departureFinal']),
                    "content": f"<div style='font-size: 10px; color: #555; text-align: center;'>{int(transfer_duration)} min</div>",
                    "style": "background-color: #e2e8f0; border: 1px dotted #94a3b8; z-index: 0; box-shadow: none;",
                    "title": f"Umstieg: {int(transfer_duration)} Minuten<br>Von: {last_dest.get(user, 'Unbekannt')}<br>Nach: {row['originName']}"
                })

        last_arrival[user] = row['arrivalFinal']
        last_dest[user] = row['destName']

        # Uhrzeiten und Verspätungen für die Detailanzeige formatieren
        dep_str = row['departureFinal'].strftime('%H:%M')
        arr_str = row['arrivalFinal'].strftime('%H:%M')

        dep_delay_str = f"+{int(row['dep_delay'])}" if row['dep_delay'] > 0 else f"{int(row['dep_delay'])}"
        arr_delay_str = f"+{int(row['arr_delay'])}" if row['arr_delay'] > 0 else f"{int(row['arr_delay'])}"

        # HTML-Inhalt der Box: Passt sich über CSS Container-Queries an die Breite an
        details_html = f"""
        <div class="trip-main"><b>{row['lineName']}</b></div>
        <div class="trip-details">
            <b>Start:</b> {row['originName']} ({dep_str} | {dep_delay_str} min)<br>
            <b>Ziel:</b> {row['destName']} ({arr_str} | {arr_delay_str} min)
        </div>
        """

        # 1. Geplanter Block (mit eigener CSS-Klasse plan-trip-item für Versatz nach oben)
        items.append({
            "id": f"{row['statusId']}_plan",
            "group": user,
            "className": "plan-trip-item",
            "start": str(row['departurePlanned']),
            "end": str(row['arrivalPlanned']),
            "content": f"<div style='font-size: 10px; opacity: 0.6;'>PLAN: {row['lineName']}</div>",
            "style": f"background-color: transparent; border: 2px dashed {color}; color: #333; z-index: 1;",
            "title": f"Planmäßige Fahrt: {row['originName']} ➔ {row['destName']}<br>Linie: {row['lineName']}"
        })

        # 2. Tatsächlicher Block (Der "Ist-Verschub")
        items.append({
            "id": f"{row['statusId']}_ist",
            "group": user,
            "className": "ist-trip-item",
            "start": str(row['departureFinal']),
            "end": str(row['arrivalFinal']),
            "content": details_html,
            "style": f"background-color: {color}; color: white; border: 1px solid #222; box-shadow: 2px 2px 4px rgba(0,0,0,0.3); z-index: 2;",
            "title": f"Tatsächliche Fahrt: {row['originName']} ➔ {row['destName']}<br>Linie: {row['lineName']}<br>Abfahrt: {dep_str} ({dep_delay_str})<br>Ankunft: {arr_str} ({arr_delay_str})"
        })

    # Start- und Endzeit für die Ansicht ermitteln (automatisch bei neuesten aktuellen/vergangenen Fahrten starten)
    min_time = min(df['departurePlanned'].min(), df['departureFinal'].min())
    max_time = max(df['arrivalPlanned'].max(), df['arrivalFinal'].max())

    now_berlin = pd.Timestamp.now(tz='Europe/Berlin')
    past_or_current_df = df[(df['departureFinal'] <= now_berlin) | (df['departurePlanned'] <= now_berlin)]
    if not past_or_current_df.empty:
        anchor_max_time = max(past_or_current_df['arrivalPlanned'].max(), past_or_current_df['arrivalFinal'].max())
        anchor_max_time = min(anchor_max_time, now_berlin + pd.Timedelta(hours=6))
    else:
        anchor_max_time = max_time

    total_span_sec = (anchor_max_time - min_time).total_seconds()

    if total_span_sec <= 2 * 86400:
        window_start = min_time - pd.Timedelta(hours=2)
        window_end = anchor_max_time + pd.Timedelta(hours=3)
    else:
        # Standard: Die letzten 48 Stunden der aktuellen/vergangenen Fahrten anzeigen, passend herausgezoomt
        window_start = anchor_max_time - pd.Timedelta(hours=48)
        window_end = anchor_max_time + pd.Timedelta(hours=4)

    min_iso = (min_time - pd.Timedelta(days=1)).strftime('%Y-%m-%dT%H:%M:%S')
    max_iso = (max_time + pd.Timedelta(days=1)).strftime('%Y-%m-%dT%H:%M:%S')
    w_start_iso = window_start.strftime('%Y-%m-%dT%H:%M:%S')
    w_end_iso = window_end.strftime('%Y-%m-%dT%H:%M:%S')

    export_dir = get_export_dir('timelines', creator_username=creator_username)

    names_joined = "_".join(sorted(usernames)[:6])
    if len(usernames) > 6:
        names_joined += f"_and_{len(usernames) - 6}_more"

    date_suffix = get_date_suffix(start_date, end_date)
    file_path = export_dir / f"{names_joined}{date_suffix}_timeline.html"

    groups_json = json.dumps(groups, ensure_ascii=False)
    items_json = json.dumps(items, ensure_ascii=False)

    html_template = f"""<!DOCTYPE html>
<html lang="de">
<head>
  <meta charset="UTF-8">
  <title>Träwelling Timeline - {names_joined}</title>
  <script type="text/javascript" src="https://unpkg.com/vis-timeline@latest/standalone/umd/vis-timeline-graph2d.min.js"></script>
  <link href="https://unpkg.com/vis-timeline@latest/styles/vis-timeline-graph2d.min.css" rel="stylesheet" type="text/css" />
  <style type="text/css">
    body {{ font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background-color: #f8f9fa; margin: 20px; }}
    h2 {{ color: #2c3e50; margin-bottom: 8px; }}
    .info-bar {{ font-size: 13px; color: #495057; background: #fff; padding: 12px 16px; border-radius: 6px; border: 1px solid #dee2e6; margin-bottom: 15px; line-height: 1.5; }}
    #visualization {{ width: 100%; height: 75vh; border: 1px solid #ced4da; background-color: white; border-radius: 5px; }}
    
    /* Container Queries Setup für zoomabhängige Details */
    .vis-item {{ container-type: inline-size; font-size: 12px; border-radius: 4px; overflow: visible; }}
    .vis-item.vis-range {{ padding: 2px; }}

    /* Vertikaler Versatz der geplanten Fahrtblöcke */
    .vis-item.plan-trip-item {{
        margin-top: -8px !important;
    }}
    
    /* Standardmäßig (ausgezoomt) sind Details versteckt */
    .trip-main {{ white-space: nowrap; overflow: hidden; text-overflow: ellipsis; padding: 2px; }}
    .trip-details {{ display: none; font-size: 10px; line-height: 1.3; margin-top: 4px; white-space: normal; background-color: rgba(0,0,0,0.15); padding: 4px; border-radius: 3px; }}
    
    /* Wenn das Item durch reinzoomen breiter als 160 Pixel wird, blende Details ein */
    @container (min-width: 160px) {{
        .trip-details {{ display: block; }}
    }}

    .vis-time-axis .vis-text {{ font-weight: bold; color: #495057; }}
    .vis-labelset .vis-label {{ border-bottom: 1px solid #e9ecef; }}

    /* Horizontaler Scrollbalken */
    .timeline-scroll-container {{
        width: 100%;
        height: 18px;
        overflow-x: scroll;
        overflow-y: hidden;
        margin-top: 8px;
        background: #e9ecef;
        border-radius: 4px;
        border: 1px solid #ced4da;
    }}
    .timeline-scroll-content {{
        height: 1px;
    }}
  </style>
</head>
<body>
<h2>⏱️ Träwelling Timeline ({names_joined})</h2>
<div class="info-bar">
  <b>Bedienung:</b> Mit dem Mausrad zoomen (oder Strg + Scrollen), klicken &amp; ziehen zum Verschieben oder den <b>horizontalen Scrollbalken</b> unten nutzen.<br>
  <b>Ansicht:</b> Beim Hineinzoomen erscheinen Details direkt im Block. Fährt man mit der Maus darüber, zeigt der Tooltip alle Zeiten &amp; Verspätungen.<br>
  <b>Legende:</b> Gestrichelter Rahmen = Geplante Zeit (nach oben versetzt). Ausgefüllter Block = Tatsächliche Fahrtzeit. Bunt markiert = Geteilte Fahrten (gleiche Trip-ID). Grau gepunktet = Umstiege.
</div>
<div id="visualization"></div>
<div class="timeline-scroll-container" id="timelineScroll">
    <div class="timeline-scroll-content" id="timelineScrollContent"></div>
</div>

<script type="text/javascript">
  var groups = new vis.DataSet({groups_json});
  var items = new vis.DataSet({items_json});

  var container = document.getElementById('visualization');
  var options = {{
    start: '{w_start_iso}',
    end: '{w_end_iso}',
    horizontalScroll: true,
    zoomKey: 'ctrlKey',
    groupOrder: 'content',
    orientation: 'top',
    stack: false,
    zoomMin: 1000 * 60 * 15,
    zoomMax: 1000 * 60 * 60 * 24 * 365,
    margin: {{ item: 10, axis: 5 }}
  }};

  var timeline = new vis.Timeline(container, items, groups, options);

  // Synchronisation des horizontalen Scrollbalkens
  var totalStart = new Date('{min_iso}').getTime();
  var totalEnd = new Date('{max_iso}').getTime();
  if (totalEnd <= totalStart) totalEnd = totalStart + 86400000;
  var totalRange = totalEnd - totalStart;

  var scrollWrapper = document.getElementById('timelineScroll');
  var scrollContent = document.getElementById('timelineScrollContent');
  var isScrollingFromBar = false;

  function updateScrollBar() {{
    if (isScrollingFromBar) return;
    var win = timeline.getWindow();
    var curDuration = win.end.getTime() - win.start.getTime();
    var ratio = Math.max(1, totalRange / curDuration);
    var contentWidth = Math.max(scrollWrapper.clientWidth, scrollWrapper.clientWidth * ratio);
    scrollContent.style.width = contentWidth + 'px';

    var scrollOffset = (win.start.getTime() - totalStart) / (totalRange - curDuration || 1);
    scrollOffset = Math.max(0, Math.min(1, scrollOffset));
    scrollWrapper.scrollLeft = scrollOffset * (contentWidth - scrollWrapper.clientWidth);
  }}

  scrollWrapper.addEventListener('scroll', function() {{
    isScrollingFromBar = true;
    var win = timeline.getWindow();
    var curDuration = win.end.getTime() - win.start.getTime();
    var maxScroll = scrollContent.scrollWidth - scrollWrapper.clientWidth;
    var scrollOffset = maxScroll > 0 ? (scrollWrapper.scrollLeft / maxScroll) : 0;
    var newStart = totalStart + scrollOffset * (totalRange - curDuration);
    var newEnd = newStart + curDuration;
    timeline.setWindow(newStart, newEnd, {{ animation: false }});
    setTimeout(function() {{ isScrollingFromBar = false; }}, 50);
  }});

  timeline.on('rangechange', updateScrollBar);
  setTimeout(updateScrollBar, 300);
</script>
</body>
</html>"""

    with open(file_path, "w", encoding="utf-8") as f:
        f.write(html_template)

    print(f"[ERFOLG] Interaktive Timeline exportiert: {file_path.name}")
    return file_path.name


# ==========================================
# SHARED / GEMEINSAME AUSWERTUNGEN
# ==========================================

def create_shared_stats_dataframe(conn: sqlite3.Connection, usernames: list[str], start_date: str = '',
                                  end_date: str = '') -> pd.DataFrame:
    if not usernames:
        return pd.DataFrame()
    cursor = conn.cursor()
    stats_list = []

    placeholders = ','.join(['?'] * len(usernames))
    date_query = ""
    params_date = []

    if start_date:
        date_query += " AND arrivalFinal > ?"
        params_date.append(start_date)
    if end_date:
        date_query += " AND departureFinal < ?"
        end_date_str = end_date + 'T23:59:59' if len(end_date) == 10 else end_date
        params_date.append(end_date_str)

    base_params = usernames + params_date

    query_dates = f"""
    SELECT username, date(arrivalFinal) 
    FROM journeys 
    WHERE username IN ({placeholders}) {date_query} 
      AND arrivalFinal IS NOT NULL {get_shared_visibility_query()}
    ORDER BY username, date(arrivalFinal)
    """
    cursor.execute(query_dates, base_params)

    user_dates = defaultdict(list)
    for row in cursor.fetchall():
        if row[1]:
            user_dates[row[0]].append(datetime.strptime(row[1], '%Y-%m-%d').date())

    active_days_dict = {}
    for user in usernames:
        dates = sorted(list(set(user_dates[user])))
        if dates:
            first_day, last_day = dates[0], dates[-1]
            gaps = ((d2 - d1).days - 1 for d1, d2 in zip(dates[:-1], dates[1:]))
            total_time_skipped = sum(gap if gap > 30 else 0 for gap in gaps)
            active_days_dict[user] = (last_day - first_day).days + 1 - total_time_skipped
        else:
            active_days_dict[user] = 1

    query_main = f"""
    SELECT 
        username,
        COUNT(statusId) as total_journeys,
        SUM(distance) as total_distance,
        SUM(durationReal) as total_duration,
        SUM(points) as total_points,
        SUM(likes) as total_likes,
        SUM(CASE WHEN realtimeAvailability = 1 THEN departureDelay ELSE 0 END) as total_dep_delay,
        SUM(CASE WHEN realtimeAvailability = 1 THEN arrivalDelay ELSE 0 END) as total_arr_delay,
        COUNT(DISTINCT operatorName || lineName) as unique_lines,
        COUNT(DISTINCT operatorName) as unique_operators,
        SUM(CASE WHEN realtimeAvailability = 1 THEN 1 ELSE 0 END) as realtime_count,
        AVG(interStopsNumber) as avg_inter_stops,
        SUM(distanceStraightLine) as total_straight_dist,
        SUM(distanceToPrevJourney) as total_prev_dist,
        SUM(CASE WHEN arrivalDelay < 0 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as early,
        SUM(CASE WHEN arrivalDelay = 0 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as on_time,
        SUM(CASE WHEN arrivalDelay >= 3 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_3,
        SUM(CASE WHEN arrivalDelay >= 6 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_6,
        SUM(CASE WHEN arrivalDelay >= 15 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_15,
        SUM(CASE WHEN arrivalDelay >= 60 AND realtimeAvailability = 1 THEN 1 ELSE 0 END) as delayed_60
    FROM journeys 
    WHERE username IN ({placeholders}) {date_query} {get_shared_visibility_query()}
    GROUP BY username 
    """
    cursor.execute(query_main, base_params)
    main_stats = {row[0]: row[1:] for row in cursor.fetchall()}

    station_params = base_params + base_params
    date_query_j = date_query.replace('arrivalFinal', 'j.arrivalFinal').replace('departureFinal', 'j.departureFinal')
    query_stations = f"""
    SELECT username, COUNT(DISTINCT stopName) FROM (
        SELECT j.username, s.stopName FROM journeys j JOIN stops s ON j.originId = s.id 
        WHERE j.username IN ({placeholders}) {date_query_j} {get_shared_visibility_query('j')}
        UNION
        SELECT j.username, s.stopName FROM journeys j JOIN stops s ON j.destinationId = s.id 
        WHERE j.username IN ({placeholders}) {date_query_j} {get_shared_visibility_query('j')}
    )
    GROUP BY username
    """
    cursor.execute(query_stations, station_params)
    station_stats = {row[0]: row[1] for row in cursor.fetchall()}

    for user in usernames:
        active_days = active_days_dict.get(user, 1)
        u_stations = station_stats.get(user, 0)
        res = main_stats.get(user, (0,) * 19)

        t_journeys, t_dist, t_dur, t_pts, t_likes = res[0] or 0, res[1] or 0, res[2] or 0, res[3] or 0, res[4] or 0
        rt_dep_del, rt_arr_del, u_lines, u_ops = res[5] or 0, res[6] or 0, res[7] or 0, res[8] or 0
        realtime_count, avg_inter_stops = res[9] or 0, res[10] or 0.0
        t_straight_dist, t_prev_dist = res[11] or 0, res[12] or 0
        early, on_time = res[13] or 0, res[14] or 0
        del_3, del_6, del_15, del_60 = res[15] or 0, res[16] or 0, res[17] or 0, res[18] or 0

        j_div = t_journeys if t_journeys > 0 else 1
        d_div = active_days if active_days > 0 else 1
        rt_div = realtime_count if realtime_count > 0 else 1

        stats_list.append({
            'User': user,
            'Fahrten': t_journeys,
            'Tage': active_days,
            'Fahrten pro Tag': round(t_journeys / d_div, 3),
            'Linien': u_lines,
            'Betreiber': u_ops,
            'Haltestellen': u_stations,
            'Zeit (min)': round(t_dur, 3),
            'Zeit (hh:mm)': f"{int(t_dur // 60):02d}:{int(t_dur % 60):02d}",
            'Distanz (km)': round(t_dist / 1000, 2),
            'Luftlinie Fahrten (km)': round(t_straight_dist / 1000, 2),
            'Luftlinie zwischen Fahrten (km)': round(t_prev_dist / 1000, 2),
            'Tracking-Lücke (%)': round((t_prev_dist / t_dist * 100) if t_dist > 0 else 0, 2),
            'Umweg Faktor': round((t_dist / t_straight_dist) if t_straight_dist > 0 else 0, 2),
            'Abfahrtsverspätung (min)': round((rt_dep_del / rt_div) * j_div, 0),
            'Ankunftsverspätung (min)': round((rt_arr_del / rt_div) * j_div, 0),
            'Punkte': t_pts,
            'Likes': t_likes,
            'Echtzeitquote (%)': round((realtime_count / j_div) * 100, 2),
            'Verfrüht (%)': round((early / rt_div) * 100, 2),
            'Pünktlich (%)': round((on_time / rt_div) * 100, 2),
            '3 Minuten oder mehr verspätet (%)': round((del_3 / rt_div) * 100, 2),
            '6 Minuten oder mehr verspätet (%)': round((del_6 / rt_div) * 100, 2),
            '15 Minuten oder mehr verspätet (%)': round((del_15 / rt_div) * 100, 2),
            '60 Minuten oder mehr verspätet (%)': round((del_60 / rt_div) * 100, 2),
            '∅ Zwischenhalte': round(avg_inter_stops, 3)
        })

    return pd.DataFrame(stats_list).sort_values('Fahrten', ascending=False)


def create_shared_stops_dataframes(conn: sqlite3.Connection, usernames: list[str], start_date: str = '',
                                   end_date: str = '') -> tuple[pd.DataFrame, pd.DataFrame]:
    if not usernames:
        return pd.DataFrame(), pd.DataFrame()
    cursor = conn.cursor()
    placeholders = ','.join(['?'] * len(usernames))
    date_query = ""
    params_date = []

    if start_date:
        date_query += " AND arrivalFinal > ?"
        params_date.append(start_date)
    if end_date:
        date_query += " AND departureFinal < ?"
        end_date_str = end_date + 'T23:59:59' if len(end_date) == 10 else end_date
        params_date.append(end_date_str)

    base_params = usernames + params_date
    user_stop_data = defaultdict(lambda: defaultdict(lambda: {'Ohne Via': 0, 'Nur Via': 0}))

    stop_clause = getattr(_INTERACTIVE_FILTER_CTX, 'stop_clause', '')
    stop_params = getattr(_INTERACTIVE_FILTER_CTX, 'stop_params', [])

    query_ohne_via = f"""
    WITH filtered_journeys AS (
        SELECT username, originId, destinationId
        FROM journeys 
        WHERE username IN ({placeholders}) {date_query} {get_shared_visibility_query()}
    ),
    all_visits AS (
        SELECT username, originId AS stopId FROM filtered_journeys
        UNION ALL
        SELECT username, destinationId AS stopId FROM filtered_journeys
    )
    SELECT v.username, s.stopName, COUNT(*) AS Besuche
    FROM all_visits v
    JOIN stops s ON v.stopId = s.id
    WHERE 1=1 {stop_clause}
    GROUP BY v.username, s.stopName
    """
    cursor.execute(query_ohne_via, base_params + stop_params)
    for row in cursor.fetchall():
        uname, stop_name, besuche = row
        user_stop_data[uname][stop_name]['Ohne Via'] = besuche

    allowed_stop_names = None
    if stop_clause:
        cursor.execute(f"SELECT stopName FROM stops s WHERE 1=1 {stop_clause}", stop_params)
        allowed_stop_names = {r[0] for r in cursor.fetchall() if r[0]}

    query_nur_via = f"""
    SELECT username, interStops 
    FROM journeys 
    WHERE username IN ({placeholders}) {date_query} AND interStops IS NOT NULL {get_shared_visibility_query()}
    """
    cursor.execute(query_nur_via, base_params)
    for row in cursor.fetchall():
        uname, inter_stops_json = row
        try:
            for stop in json.loads(inter_stops_json):
                if allowed_stop_names is not None and stop not in allowed_stop_names:
                    continue
                user_stop_data[uname][stop]['Nur Via'] += 1
        except (json.JSONDecodeError, TypeError):
            continue

    station_user_counts = defaultdict(int)
    for uname, stations in user_stop_data.items():
        for stop_name, stats in stations.items():
            ohne, nur = stats['Ohne Via'], stats['Nur Via']
            insgesamt = ohne + nur
            stats['insgesamt'] = insgesamt
            stats['Quote'] = round((ohne / insgesamt) * 100, 2) if insgesamt > 0 else 0.0
            if ohne > 0:
                station_user_counts[stop_name] += 1

    threshold = min(max(2, len(usernames) - 1 if len(usernames) < 5 else len(usernames) - 2), 5)
    common_stations = sorted([stat for stat, count in station_user_counts.items() if count >= threshold])

    visits_data = []
    visits_data_filterable = []

    for station in common_stations:
        station_stats = []
        for user in usernames:
            stats = user_stop_data[user].get(station, {'Ohne Via': 0, 'Nur Via': 0, 'insgesamt': 0, 'Quote': 0.0})
            station_stats.append({
                'User': user, 'insgesamt': stats['insgesamt'], 'Ohne Via': stats['Ohne Via'],
                'Nur Via': stats['Nur Via'], 'Quote': stats['Quote']
            })

        station_stats.sort(key=lambda x: x['insgesamt'], reverse=True)
        current_station_filter_row = {'Haltestelle': station}
        first_user_added = False

        for st_stat in station_stats:
            user = st_stat['User']
            insgesamt = st_stat['insgesamt']
            current_station_filter_row[user] = insgesamt

            if insgesamt > 0:
                visits_data.append({
                    'Haltestelle': station if not first_user_added else '',
                    'User': user, 'Besuche insgesamt': insgesamt, 'Ohne Via': st_stat['Ohne Via'],
                    'Nur Via': st_stat['Nur Via'], 'Umstiegquote (%)': st_stat['Quote']
                })
                first_user_added = True

        visits_data.append({'Haltestelle': '', 'User': '', 'Besuche insgesamt': '', 'Ohne Via': '', 'Nur Via': '', 'Umstiegquote (%)': ''})
        visits_data_filterable.append(current_station_filter_row)

    df_regular = pd.DataFrame(visits_data)
    df_filterable = pd.DataFrame(visits_data_filterable)
    if not df_filterable.empty:
        df_filterable['Gesamt'] = df_filterable[usernames].sum(axis=1)
        df_filterable = df_filterable.sort_values('Gesamt', ascending=False).drop(columns=['Gesamt'])

    return df_regular, df_filterable


def create_shared_journeys_dataframe(conn: sqlite3.Connection, usernames: list[str], start_date: str = '',
                                     end_date: str = '') -> pd.DataFrame:
    placeholders = ','.join(['?'] * len(usernames))
    params_date = []
    date_query = ""

    if start_date:
        date_query += " AND arrivalFinal > ?"
        params_date.append(start_date)
    if end_date:
        date_query += " AND departureFinal < ?"
        end_date_str = end_date + 'T23:59:59' if len(end_date) == 10 else end_date
        params_date.append(end_date_str)

    params = usernames + params_date + usernames + params_date
    date_query_j = date_query.replace('arrivalFinal', 'j.arrivalFinal').replace('departureFinal', 'j.departureFinal')

    query = f"""
    SELECT 
        j.category AS 'Kategorie',
        j.lineName AS 'Linie',
        j.username AS 'User',
        o.stopName AS 'Starthaltestelle',
        j.departurePlanned AS 'Abfahrtszeit (plan)',
        j.departureFinal AS 'Abfahrtszeit (ist)',
        d.stopName AS 'Zielhaltestelle',
        j.arrivalPlanned AS 'Ankunftszeit (plan)',
        j.arrivalFinal AS 'Ankunftszeit (ist)',
        j.distance / 1000.0 AS 'Entfernung (km)',
        j.points AS 'Punkte',
        '=HYPERLINK("https://traewelling.de/status/'||j.statusId||'","https://traewelling.de/status/'||j.statusId||'")' AS 'Link',
        j.tripId, o.timezone AS 'origin_tz', d.timezone AS 'destination_tz'
    FROM journeys j
    LEFT JOIN stops o ON j.originId = o.id
    LEFT JOIN stops d ON j.destinationId = d.id
    WHERE j.username IN ({placeholders}) {date_query_j} {get_shared_visibility_query('j')}
      AND j.tripId IS NOT NULL 
      AND j.tripId IN (
          SELECT tripId 
          FROM journeys 
          WHERE username IN ({placeholders}) {date_query} {get_shared_visibility_query()}
          GROUP BY tripId 
          HAVING COUNT(DISTINCT username) > 1
      )
    ORDER BY j.tripId, j.departurePlanned
    """
    df = pd.read_sql_query(query, conn, params=params)
    if df.empty:
        return pd.DataFrame()

    time_columns = [
        ('Abfahrtszeit (plan)', 'origin_tz'), ('Abfahrtszeit (ist)', 'origin_tz'),
        ('Ankunftszeit (plan)', 'destination_tz'), ('Ankunftszeit (ist)', 'destination_tz')
    ]

    for time_col, tz_col in time_columns:
        df[time_col] = [format_utc_to_datatime(dt, tz) for dt, tz in zip(df[time_col], df[tz_col])]
        df[time_col] = df[time_col].apply(lambda x: x.strftime('%d.%m.%Y %H:%M') if pd.notna(x) else '')

    df = df.drop(columns=['origin_tz', 'destination_tz'])
    formatted_rows = []
    cols = [c for c in df.columns if c != 'tripId']

    for trip_id, group in df.groupby('tripId', sort=False):
        for _, row in group.iterrows():
            formatted_rows.append({c: row[c] for c in cols})
        formatted_rows.append({c: '' for c in cols})

    return pd.DataFrame(formatted_rows)


def create_shared_grouped_dataframe(conn: sqlite3.Connection, usernames: list[str], column_name: str | list[str],
                                    start_date: str = '', end_date: str = '', min_users: int = 2,
                                    sort_by_distance: bool = True, exclude_empty: bool = False) -> tuple[pd.DataFrame, str]:
    raw_args = [column_name] if isinstance(column_name, str) else list(column_name or ['category'])
    valid_args = list(dict.fromkeys([a for a in raw_args if a]))
    if not valid_args:
        valid_args = ['category']

    select_parts = []
    group_sql_parts = []
    label_cols = []
    not_null_parts = []

    for arg in valid_args:
        col_meta = AVAILABLE_GROUP_COLUMNS.get(arg, {'sql': f"j.{arg}" if '.' not in arg else arg, 'label': arg})
        sql_expr = col_meta['sql']
        lbl = col_meta['label']
        while lbl in label_cols:
            lbl += "_"
        label_cols.append(lbl)
        select_parts.append(f"{sql_expr} AS '{lbl}'")
        group_sql_parts.append(sql_expr)
        not_null_parts.append(f"AND {sql_expr} IS NOT NULL AND CAST({sql_expr} AS TEXT) != '' AND CAST({sql_expr} AS TEXT) != 'N/A'")
        if arg == 'operatorName':
            not_null_parts.append("AND j.operatorName != 'Unknown Operator'")
        elif arg == 'clientName':
            not_null_parts.append("AND j.clientName != 'Unknown Client'")

    default_sheet_title = " & ".join(label_cols)[:31]
    placeholders = ','.join(['?'] * len(usernames))

    date_query_j = ""
    params_date = []
    if start_date:
        date_query_j += " AND j.arrivalFinal > ?"
        params_date.append(start_date)
    if end_date:
        date_query_j += " AND j.departureFinal < ?"
        end_date_val = end_date + 'T23:59:59' if len(end_date) == 10 else end_date
        params_date.append(end_date_val)

    combined_key_sql = " || '|||' || ".join([f"COALESCE(CAST({s} AS TEXT), '')" for s in group_sql_parts])
    group_by_sql = ", ".join(group_sql_parts)
    not_null_sql = " ".join(not_null_parts)
    order_metric_sql = "SUM(j.distance) DESC" if sort_by_distance else "COUNT(j.statusId) DESC"

    if min_users and min_users > 1:
        subquery_sql = f"""
          AND ({combined_key_sql}) IN (
              SELECT ({combined_key_sql})
              FROM journeys j
              LEFT JOIN stops origin ON j.originId = origin.id
              LEFT JOIN stops destination ON j.destinationId = destination.id
              WHERE j.username IN ({placeholders}) {date_query_j} {not_null_sql} {get_shared_visibility_query('j')}
              GROUP BY {group_by_sql}
              HAVING COUNT(DISTINCT j.username) >= {int(min_users)}
          )
        """
        params = usernames + params_date + usernames + params_date
    else:
        subquery_sql = ""
        params = usernames + params_date

    query = f"""
    SELECT 
        {", ".join(select_parts)},
        j.username AS User,
        COUNT(j.statusId) AS 'Fahrten',
        COUNT(DISTINCT date(COALESCE(j.arrivalFinal, j.departureFinal, j.departurePlanned))) AS 'Tage',
        COUNT(DISTINCT j.operatorName || j.lineName) AS 'Linien',
        COUNT(DISTINCT j.operatorName) AS 'Betreiber',
        (COUNT(DISTINCT j.originId) + COUNT(DISTINCT CASE WHEN j.destinationId != j.originId THEN j.destinationId END)) AS 'Haltestellen',
        SUM(j.distance) AS 'Distanz (m)',
        ROUND(SUM(j.distance) / 1000.0, 2) AS 'Distanz (km)',
        ROUND(SUM(j.distanceStraightLine) / 1000.0, 2) AS 'Luftlinie Fahrten (km)',
        ROUND(SUM(j.distanceToPrevJourney) / 1000.0, 2) AS 'Luftlinie zwischen Fahrten (km)',
        ROUND(CASE WHEN SUM(j.distance) > 0 THEN (SUM(j.distanceToPrevJourney) * 100.0 / SUM(j.distance)) ELSE 0 END, 2) AS 'Tracking-Lücke (%)',
        ROUND(SUM(j.distance) * 1.0 / NULLIF(SUM(j.distanceStraightLine), 0), 2) AS 'Umweg Faktor',
        SUM(j.durationReal) AS 'Zeit (min)',
        ROUND(SUM(j.distance) / (NULLIF(SUM(j.durationReal), 0) / 60.0 * 1000.0), 2) AS 'Geschwindigkeit (km/h)',
        SUM(CASE WHEN j.realtimeAvailability = 1 THEN j.departureDelay ELSE 0 END) AS 'Abfahrtsverspätung (min)',
        SUM(CASE WHEN j.realtimeAvailability = 1 THEN j.arrivalDelay ELSE 0 END) AS 'Ankunftsverspätung (min)',
        ROUND(AVG(j.departureDelay), 2) AS '∅ Abfahrtsverspätung (min)',
        ROUND(AVG(j.arrivalDelay), 2) AS '∅ Verspätung (min)',
        ROUND((SUM(CASE WHEN j.realtimeAvailability = 1 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS 'Echtzeitquote (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay < 0 AND j.realtimeAvailability = 1 THEN 1 ELSE 0 END) * 100.0) / NULLIF(SUM(CASE WHEN j.realtimeAvailability = 1 THEN 1 ELSE 0 END), 0), 2) AS 'Verfrüht (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay = 0 AND j.realtimeAvailability = 1 THEN 1 ELSE 0 END) * 100.0) / NULLIF(SUM(CASE WHEN j.realtimeAvailability = 1 THEN 1 ELSE 0 END), 0), 2) AS 'Pünktlich (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 3 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '3 Minuten und mehr (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 6 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '6 Minuten und mehr (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 15 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '15 Minuten und mehr (%)',
        ROUND((SUM(CASE WHEN j.arrivalDelay >= 60 THEN 1 ELSE 0 END) * 100.0) / COUNT(j.statusId), 2) AS '60 Minuten und mehr (%)',
        SUM(j.points) AS 'Punkte',
        SUM(j.likes) AS 'Likes',
        ROUND(AVG(j.interStopsNumber), 2) AS '∅ Zwischenhalte'
    FROM journeys j
    LEFT JOIN stops origin ON j.originId = origin.id
    LEFT JOIN stops destination ON j.destinationId = destination.id
    WHERE j.username IN ({placeholders}) {date_query_j} {not_null_sql} {get_shared_visibility_query('j')}
      {subquery_sql}
    GROUP BY {group_by_sql}, j.username
    ORDER BY {group_by_sql} ASC, {order_metric_sql}
    """
    df = pd.read_sql_query(query, conn, params=params)
    if df.empty:
        return pd.DataFrame(), default_sheet_title

    df['Zeit (hh:mm)'] = df['Zeit (min)'].apply(lambda x: f"{int(x // 60):02d}:{int(x % 60):02d}" if pd.notna(x) else "")
    all_metric_cols = SHEET_METRICS_SCHEMA['shared_grouped']['items']
    cols = list(dict.fromkeys(label_cols + ['User'] + [c for c in all_metric_cols if c in df.columns]))
    df = df.loc[:, ~df.columns.duplicated()][cols]

    records = df.to_dict('records')
    formatted_rows = []
    last_group_val = None

    for record in records:
        current_val = tuple(record[c] for c in label_cols)
        if last_group_val is not None and current_val != last_group_val:
            formatted_rows.append({col: '' for col in cols})
        if current_val == last_group_val:
            for c in label_cols:
                record[c] = ''
        formatted_rows.append(record)
        last_group_val = current_val

    if records:
        formatted_rows.append({col: '' for col in cols})
    return pd.DataFrame(formatted_rows), default_sheet_title


def create_shared_excel_file(conn: sqlite3.Connection, usernames: list[str] = None, start_date: str = '',
                             end_date: str = '', columns_to_compare: list[str] = None,
                             custom_settings: dict = None, creator_username: str | None = None) -> str | None:
    if usernames is None:
        usernames = pd.read_sql('SELECT username FROM users', conn)['username'].tolist()
    if not usernames:
        return None

    if custom_settings is None:
        settings_owner = creator_username or get_auth_user() or (usernames[0] if usernames else "")
        custom_settings = get_user_excel_settings(conn, settings_owner)

    shared_sheets = [s for s in custom_settings.get('shared_sheets', []) if s.get('enabled', True) is not False]
    if not shared_sheets:
        shared_sheets = get_default_excel_settings()['shared_sheets']

    output_dir = get_export_dir('shared', creator_username=creator_username)
    names_joined = "_".join(sorted(usernames)[:6])
    if len(usernames) > 6:
        names_joined += f"_and_{len(usernames) - 6}_more"
    
    date_suffix = get_date_suffix(start_date, end_date)
    file_path = output_dir / f"{names_joined}{date_suffix}_shared_data.xlsx"

    needs_shared_stops = any(s.get('type') in ('shared_stops', 'shared_stops_filterable') for s in shared_sheets)
    df_regular_stops, df_filterable_stops = (
        create_shared_stops_dataframes(conn, usernames, start_date, end_date)
        if needs_shared_stops else (pd.DataFrame(), pd.DataFrame())
    )

    used_sheet_names = set()

    with pd.ExcelWriter(file_path, engine='xlsxwriter', datetime_format='dd.mm.yyyy hh:mm') as writer:
        def format_sheet(df, sheet_name, freeze_spalten=1):
            df = df.loc[:, ~df.columns.duplicated()]
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes(1, freeze_spalten)
            if not df.empty:
                worksheet.autofilter(0, 0, len(df), len(df.columns) - 1)
            for runner, col in enumerate(df.columns):
                series = df.iloc[:, runner].dropna()
                max_length = int(series.map(lambda x: len(str(x))).max()) if not series.empty else 0
                final_width = max(max_length, len(str(col)) + 2) + 2
                worksheet.set_column(runner, runner, final_width)

        for sheet_cfg in shared_sheets:
            stype = sheet_cfg.get('type', 'shared_grouped')
            freeze_cols = int(sheet_cfg.get('freeze_cols', 1) or 0)
            raw_sname = sheet_cfg.get('sheet_name', stype)
            sel_metrics = sheet_cfg.get('metrics')

            if stype == 'shared_meta':
                sname = sanitize_sheet_name(raw_sname, used_sheet_names)
                df_meta = apply_sheet_metrics(create_shared_meta_dataframe(conn, usernames, start_date, end_date), stype, sel_metrics)
                format_sheet(df_meta, sname, freeze_spalten=freeze_cols)
            elif stype == 'shared_stats':
                shared_stats_df = create_shared_stats_dataframe(conn, usernames, start_date, end_date)
                if not shared_stats_df.empty:
                    shared_stats_df = apply_sheet_metrics(shared_stats_df, stype, sel_metrics)
                    sname = sanitize_sheet_name(raw_sname, used_sheet_names)
                    format_sheet(shared_stats_df, sname, freeze_cols)
            elif stype == 'shared_stops':
                if not df_regular_stops.empty:
                    df_stops_out = apply_sheet_metrics(df_regular_stops.copy(), stype, sel_metrics)
                    sname = sanitize_sheet_name(raw_sname, used_sheet_names)
                    format_sheet(df_stops_out, sname, freeze_cols)
            elif stype == 'shared_stops_filterable':
                if not df_filterable_stops.empty:
                    sname = sanitize_sheet_name(raw_sname, used_sheet_names)
                    format_sheet(df_filterable_stops, sname, freeze_cols)
            elif stype == 'shared_journeys':
                shared_journeys_df = create_shared_journeys_dataframe(conn, usernames, start_date, end_date)
                if not shared_journeys_df.empty:
                    shared_journeys_df = apply_sheet_metrics(shared_journeys_df, stype, sel_metrics)
                    sname = sanitize_sheet_name(raw_sname, used_sheet_names)
                    format_sheet(shared_journeys_df, sname, freeze_cols)
            elif stype == 'shared_grouped':
                args = [a for a in sheet_cfg.get('args', ['category']) if a]
                if not args:
                    args = ['category']
                df, default_title = create_shared_grouped_dataframe(
                    conn,
                    usernames,
                    args,
                    start_date=start_date,
                    end_date=end_date,
                    min_users=int(sheet_cfg.get('min_users', 2) or 2),
                    sort_by_distance=sheet_cfg.get('sort_by_distance', True),
                    exclude_empty=sheet_cfg.get('exclude_empty', False)
                )
                if not df.empty:
                    df = apply_sheet_metrics(df, stype, sel_metrics, num_group_args=len(args))
                    sname = sanitize_sheet_name(raw_sname or default_title, used_sheet_names)
                    format_sheet(df, sname, freeze_cols)

    print(f'[ERFOLG] Shared-Excel gespeichert: {file_path.name}')
    return file_path.name


def check_for_user_journeys(conn: sqlite3.Connection, username: str, start_date: str = '', end_date: str = '') -> bool:
    cursor = conn.cursor()
    params, date_query = params_and_date_query(username, start_date, end_date)
    cursor.execute(f"SELECT 1 FROM journeys {date_query} LIMIT 1", params)
    return cursor.fetchone() is not None


# ==========================================
# MAIN LOOP / AUSFÜHRUNG
# ==========================================

def fetch_and_analyse(usernames: list | str | None = None, include_stored_users: bool = True, reload_all: bool = False,
                      start_date: str = '', end_date: str = '', create_picture: bool = True) -> None:
    if usernames is None:
        usernames = []
    elif isinstance(usernames, str):
        usernames = [usernames]
    
    conn = init_db()
    api_token = log_onto_traewelling(conn)
    
    if include_stored_users:
        print("[INFO] Hole alle bereits gespeicherten User aus der DB...")
        usernames.extend(pd.read_sql('SELECT username FROM users', conn)['username'])

    for username in sorted(list(set(usernames))):
        fetch_data_to_db(username, conn=conn, api_token=api_token, reload_all=reload_all)
        if check_for_user_journeys(conn, username, start_date=start_date, end_date=end_date):
            create_user_excel_file(conn, username, start_date=start_date, end_date=end_date, create_picture=create_picture)
        else:
            print(f'[INFO] Überspringe Export: Keine Fahrten für {username} im Zeitraum vorhanden.')


# ==========================================
# KI-DATENBANK-ASSISTENT (TEXT-TO-SQL)
# ==========================================

def call_gemini(client, contents: str, json_mode: bool = False, system_instruction: str = None) -> str | dict:
    models_to_try = [
        os.getenv('GEMINI_MODEL', 'gemini-3.8-flash'),
        'gemini-3.7-flash',
        'gemini-3.6-flash',
        'gemini-3.5-flash',
        'gemini-2.5-flash',
        'gemini-3.5-flash-lite'
    ]
    models_to_try = list(dict.fromkeys(models_to_try))

    cfg_kwargs = {}
    if json_mode:
        cfg_kwargs['response_mime_type'] = 'application/json'
    if system_instruction:
        cfg_kwargs['system_instruction'] = system_instruction

    config = types.GenerateContentConfig(**cfg_kwargs) if cfg_kwargs and types else None

    last_err = None
    for model_name in models_to_try:
        try:
            if config:
                resp = client.models.generate_content(model=model_name, contents=contents, config=config)
            else:
                resp = client.models.generate_content(model=model_name, contents=contents)
            text = (resp.text or '').strip()
            if json_mode:
                clean_json = text
                if clean_json.startswith("```"):
                    clean_json = clean_json.split("\n", 1)[1]
                    if clean_json.endswith("```"):
                        clean_json = clean_json.rsplit("```", 1)[0]
                clean_json = clean_json.strip()
                return json.loads(clean_json)
            return text
        except Exception as e:
            last_err = e
            continue
    raise RuntimeError(f"Alle Gemini-Modelle fehlgeschlagen. Letzter Fehler: {last_err}")


class RateLimitExceededError(Exception):
    pass


def check_and_update_rate_limit(conn: sqlite3.Connection, username: str, is_admin: bool = False, limit_per_hour: int = 10):
    if is_admin:
        return True, 999999

    cursor = conn.cursor()
    cursor.execute("SELECT gemini_api_key, ai_request_count, ai_window_start FROM user_login_data WHERE owner = ?", (username,))
    row = cursor.fetchone()
    if not row:
        return True, limit_per_hour

    byok_key, count, window_start_str = row[0], row[1] or 0, row[2]
    if byok_key and str(byok_key).strip():
        # Eigener Key hinterlegt -> vom Instanz-Rate-Limit befreit
        return True, 999999

    now = datetime.now()
    window_start = None
    if window_start_str:
        try:
            window_start = datetime.fromisoformat(window_start_str)
        except Exception:
            window_start = None

    if not window_start or (now - window_start).total_seconds() >= 3600:
        new_count = 1
        new_window_start = now.isoformat()
        cursor.execute("UPDATE user_login_data SET ai_request_count = ?, ai_window_start = ? WHERE owner = ?",
                       (new_count, new_window_start, username))
        conn.commit()
        return True, limit_per_hour - new_count

    if count >= limit_per_hour:
        remaining_seconds = int(3600 - (now - window_start).total_seconds())
        remaining_minutes = max(1, remaining_seconds // 60)
        raise RateLimitExceededError(
            f"Rate-Limit erreicht! Du hast deine {limit_per_hour} kostenlosen Anfragen für diese Stunde verbraucht. "
            f"Bitte warte noch ca. {remaining_minutes} Minuten oder trage oben deinen eigenen (kostenlosen) Google Gemini API-Key ein, um unbegrenzt weiterzufragen."
        )

    new_count = count + 1
    cursor.execute("UPDATE user_login_data SET ai_request_count = ? WHERE owner = ?", (new_count, username))
    conn.commit()
    return True, limit_per_hour - new_count


def get_rate_limit_status(conn: sqlite3.Connection, username: str, is_admin: bool = False, limit_per_hour: int = 10) -> dict:
    cursor = conn.cursor()
    cursor.execute("SELECT gemini_api_key, ai_request_count, ai_window_start FROM user_login_data WHERE owner = ?", (username,))
    row = cursor.fetchone()
    byok_key = row[0] if row else None
    count = (row[1] or 0) if row else 0
    window_start_str = row[2] if row else None
    has_byok = bool(byok_key and str(byok_key).strip())

    now = datetime.now()
    window_start = None
    if window_start_str:
        try:
            window_start = datetime.fromisoformat(window_start_str)
        except Exception:
            window_start = None

    if is_admin or has_byok:
        remaining = 999999
        rate_limited = False
    elif not window_start or (now - window_start).total_seconds() >= 3600:
        remaining = limit_per_hour
        rate_limited = False
    else:
        remaining = max(0, limit_per_hour - count)
        rate_limited = (remaining <= 0)

    result = {
        'is_admin': is_admin,
        'has_byok': has_byok,
        'rate_limited': rate_limited,
        'remaining': remaining,
        'limit': limit_per_hour
    }

    if is_admin:
        global_key = (os.getenv('GEMINI_API_KEY') or '').strip()
        has_global_key = bool(global_key)
        masked_global_key = (global_key[:6] + "..." + global_key[-4:]) if len(global_key) > 10 else ("Aktiv" if has_global_key else "Nicht hinterlegt")

        since_24h = (now - timedelta(hours=24)).strftime('%Y-%m-%d %H:%M:%S')
        since_1h = (now - timedelta(hours=1)).strftime('%Y-%m-%d %H:%M:%S')

        cursor.execute("""
            SELECT COUNT(*) 
            FROM ai_messages m
            JOIN ai_chats c ON m.chat_id = c.id
            LEFT JOIN user_login_data u ON c.owner = u.owner
            WHERE m.role = 'user' 
              AND m.created_at >= ?
              AND (u.gemini_api_key IS NULL OR TRIM(u.gemini_api_key) = '')
        """, (since_24h,))
        global_reqs_24h = cursor.fetchone()[0] or 0

        cursor.execute("""
            SELECT COUNT(*) 
            FROM ai_messages m
            JOIN ai_chats c ON m.chat_id = c.id
            LEFT JOIN user_login_data u ON c.owner = u.owner
            WHERE m.role = 'user' 
              AND m.created_at >= ?
              AND (u.gemini_api_key IS NULL OR TRIM(u.gemini_api_key) = '')
        """, (since_1h,))
        global_reqs_1h = cursor.fetchone()[0] or 0

        cursor.execute("""
            SELECT 
                COUNT(CASE WHEN gemini_api_key IS NOT NULL AND TRIM(gemini_api_key) != '' THEN 1 END),
                COUNT(CASE WHEN gemini_api_key IS NULL OR TRIM(gemini_api_key) = '' THEN 1 END)
            FROM user_login_data
        """)
        u_counts = cursor.fetchone()
        byok_users = u_counts[0] if u_counts else 0
        global_users = u_counts[1] if u_counts else 0

        model_name = os.getenv('GEMINI_MODEL', 'gemini-2.5-flash')

        result['admin_info'] = {
            'has_global_key': has_global_key,
            'masked_global_key': masked_global_key,
            'model_name': model_name,
            'google_rpm': 15,
            'google_rpd': 1500,
            'google_tpm': '1.000.000',
            'global_reqs_24h': global_reqs_24h,
            'global_reqs_1h': global_reqs_1h,
            'global_users_count': global_users,
            'byok_users_count': byok_users
        }

    return result


def sanitize_cell_value(val):
    """Entfernt unkontrollierte Steuerzeichen aus Textzellen, behält aber normale Lesbarkeit (Zeilenumbrüche, Tabs)."""
    if isinstance(val, str):
        return "".join(ch for ch in val if ord(ch) >= 32 or ch in "\t\n\r")
    return val


def run_dataframe_analysis(func_name: str, username: str, start_date: str = '', end_date: str = '',
                           conn: sqlite3.Connection = None, **kwargs) -> dict:
    """
    Sichere Router-Schnittstelle für komplexe Pandas-DataFrame- und Statistik-Funktionen.
    Unterstützt:
      - 'create_user_extended_stats': Aktionsradius, RMSE, Sigma, Extrempunkte (Nord/Süd/Ost/West), Max-Distanz zum Hub.
      - 'create_temporal_stats_dataframe': Ganglinien nach Zeitfenster (time_of_day, weekday, month, year, date).
      - 'create_user_stops_dataframe_with_inter': Haltestellen inkl. Via-Halte, Ein-/Ausstieg, Umsteigequote und letzter Besuch.
      - 'create_user_stats_dataframe': Globale Kernstatistiken eines Nutzers.
      - 'create_user_grouped_frame': Gruppierte Statistiken nach Attributen (z. B. category, operatorName).
    """
    close_conn = False
    local_conn = conn
    if local_conn is None:
        db_path = Path.cwd() / 'traewelling.db'
        local_conn = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True)
        close_conn = True

    try:
        preview_text = ""
        df = None

        if func_name == 'create_user_extended_stats':
            df = create_user_extended_stats(local_conn, username, start_date, end_date)
            preview_text = df.to_string(index=False) if not df.empty else "Keine Daten gefunden."

        elif func_name == 'create_temporal_stats_dataframe':
            grouping_type = kwargs.get('grouping_type') or kwargs.get('interval') or 'time_of_day'
            type_mapping = {
                'tageszeit': 'time_of_day',
                'uhrzeit': 'time_of_day',
                'wochentag': 'weekday',
                'monat': 'month',
                'jahr': 'year',
                'datum': 'date'
            }
            grouping_type = type_mapping.get(str(grouping_type).lower(), grouping_type)
            if grouping_type not in ['time_of_day', 'weekday', 'month', 'month_year', 'year', 'date']:
                grouping_type = 'time_of_day'

            df_raw = get_temporal_base_dataframe(local_conn, username, start_date, end_date)
            if df_raw.empty:
                df = pd.DataFrame()
                preview_text = f"Keine Fahrtdaten für '{username}' im Zeitraum gefunden."
            else:
                df = create_temporal_stats_dataframe(df_raw, grouping_type=grouping_type, create_picture=False, username=username)
                if not df.empty:
                    key_cols = [
                        c for c in [
                            'Zeitfenster', 'Bucket', 'Wochentag', 'Monat', 'Monat (JJJJ-MM)', 'Jahr', 'Datum',
                            'Fahrten', 'Tage', 'Distanz (km)', 'Anteil Distanz (%)',
                            'Zeit (hh:mm)', 'Anteil Zeit (%)', '∅ Geschwindigkeit (km/h)',
                            'Pünktlich (%)', '∅ Ankunftsverspätung (min)'
                        ] if c in df.columns
                    ]
                    preview_df = df[key_cols] if len(key_cols) >= 3 else df.iloc[:, :8]
                    preview_text = f"Ganglinien-Analyse (Intervall: {grouping_type}, {len(df)} Abschnitte):\n" + preview_df.to_string(index=False)
                else:
                    preview_text = f"Keine Gangliniendaten für '{username}' generiert."

        elif func_name == 'create_user_stops_dataframe_with_inter':
            df = create_user_stops_dataframe_with_inter(local_conn, username, start_date, end_date)
            if not df.empty:
                if df.index.name:
                    df = df.reset_index()
                preview_text = f"Haltestellen-Analyse inkl. Zwischenhalten (insgesamt {len(df)} Haltestellen, Top 25 nach Besuchen):\n" + df.head(25).to_string(index=False)
            else:
                preview_text = f"Keine Haltestellendaten für '{username}' gefunden."

        elif func_name == 'create_user_stats_dataframe':
            df = create_user_stats_dataframe(local_conn, username, start_date, end_date)
            preview_text = df.to_string(index=False) if not df.empty else "Keine Benutzerstatistiken verfügbar."

        elif func_name == 'create_user_grouped_frame':
            first_argument = kwargs.get('first_argument') or 'category'
            second_argument = kwargs.get('second_argument') or ''
            sort_by_distance = kwargs.get('sort_by_distance', True)
            exclude_empty = kwargs.get('exclude_empty', False)
            df = create_user_grouped_frame(
                conn=local_conn,
                username=username,
                first_argument=first_argument,
                second_argument=second_argument,
                start_date=start_date,
                end_date=end_date,
                sort_by_distance=sort_by_distance,
                exclude_empty=exclude_empty
            )
            if not df.empty:
                if df.index.name and df.index.name not in df.columns:
                    df = df.reset_index()
                label_str = f"{first_argument}" + (f", {second_argument}" if second_argument else "")
                preview_text = f"Gruppierte Auswertung ({label_str}, insgesamt {len(df)} Zeilen, Top 25):\n" + df.head(25).to_string(index=False)
            else:
                preview_text = f"Keine gruppierten Daten für '{username}' gefunden."

        else:
            return {
                "success": False,
                "error": f"Unbekannte Analyse-Funktion: '{func_name}'. Gültige Funktionen sind: create_user_extended_stats, create_temporal_stats_dataframe, create_user_stops_dataframe_with_inter, create_user_stats_dataframe, create_user_grouped_frame.",
                "columns": [],
                "data": [],
                "row_count": 0,
                "total_rows": 0,
                "summary_text": ""
            }

        if df is None or df.empty:
            return {
                "success": True,
                "func_name": func_name,
                "row_count": 0,
                "total_rows": 0,
                "columns": [],
                "data": [],
                "summary_text": preview_text or "Keine Daten vorhanden."
            }

        if df.index.name and df.index.name not in df.columns:
            df = df.reset_index()

        total_rows = len(df)
        preview_df = df.head(100).copy()
        preview_df = preview_df.replace([np.inf, -np.inf], None)

        rows = []
        for row in preview_df.itertuples(index=False):
            clean_row = []
            for val in row:
                if val is None or pd.isna(val):
                    clean_row.append(None)
                elif isinstance(val, (datetime, pd.Timestamp)):
                    clean_row.append(val.strftime('%Y-%m-%d %H:%M:%S'))
                elif isinstance(val, (np.integer, int)):
                    clean_row.append(int(val))
                elif isinstance(val, (np.floating, float)):
                    clean_row.append(round(float(val), 2))
                else:
                    clean_row.append(sanitize_cell_value(str(val)))
            rows.append(clean_row)

        return {
            "success": True,
            "func_name": func_name,
            "row_count": len(rows),
            "total_rows": total_rows,
            "columns": [str(c) for c in df.columns],
            "data": rows,
            "summary_text": preview_text
        }
    except Exception as e:
        log_error_to_db(username=username, error=e, context=f"run_dataframe_analysis ({func_name})")
        return {
            "success": False,
            "error": str(e),
            "columns": [],
            "data": [],
            "row_count": 0,
            "total_rows": 0,
            "summary_text": f"Fehler bei Ausführung von {func_name}: {e}"
        }
    finally:
        if close_conn and local_conn:
            local_conn.close()


def wrap_query_with_journeys_cte(sql_query: str, mandatory_j_where: str) -> str:
    """
    Schaltet automatisch eine CTE für `journeys` mit der Pflicht-Filterung vor das SQL-Statement.
    Verwendet main.journeys, um zirkuläre Referenzen im CTE zu vermeiden.
    Kombiniert sauber mit bestehenden WITH / WITH RECURSIVE Klauseln.
    """
    clean = sql_query.strip().rstrip(';')
    if not clean:
        return clean

    cte_body = f"journeys AS (SELECT * FROM main.journeys AS j WHERE {mandatory_j_where})"

    # Prüfe auf führende Kommentare und WITH RECURSIVE
    match_rec = re.match(r"^(\s*(?:--[^\n]*\n\s*)*)WITH\s+RECURSIVE\s+", clean, re.IGNORECASE)
    if match_rec:
        prefix = match_rec.group(1)
        rest = clean[match_rec.end():]
        return f"{prefix}WITH RECURSIVE {cte_body},\n{rest}"

    # Prüfe auf führende Kommentare und einfaches WITH
    match_with = re.match(r"^(\s*(?:--[^\n]*\n\s*)*)WITH\s+", clean, re.IGNORECASE)
    if match_with:
        prefix = match_with.group(1)
        rest = clean[match_with.end():]
        return f"{prefix}WITH {cte_body},\n{rest}"

    return f"WITH {cte_body}\n{clean}"


def _process_ai_chat_turn_impl(conn: sqlite3.Connection, creator: str, chat_id: str, user_message: str,
                              selected_users: list[str], start_date: str = '', end_date: str = '',
                              is_admin: bool = False) -> dict:
    with user_auth_context_from_db(conn, creator):
        return _process_ai_chat_turn_worker(conn, creator, chat_id, user_message, selected_users, start_date, end_date, is_admin)


def _process_ai_chat_turn_worker(conn: sqlite3.Connection, creator: str, chat_id: str, user_message: str,
                                selected_users: list[str], start_date: str = '', end_date: str = '',
                                is_admin: bool = False) -> dict:
    # 0. Key-Auswahl & Rate-Limit
    cursor = conn.cursor()
    cursor.execute("SELECT gemini_api_key FROM user_login_data WHERE owner = ?", (creator,))
    user_row = cursor.fetchone()
    user_byok = (user_row[0] or '').strip() if user_row and user_row[0] else ''

    active_key = user_byok if user_byok else (os.getenv('GEMINI_API_KEY') or '').strip()

    if not active_key:
        return {
            "success": False,
            "error": "Kein Gemini API-Key verfügbar. Bitte klicke oben auf '🔑 API-Key konfigurieren', um deinen eigenen Key einzutragen, oder hinterlege einen Instanz-Key in der .env."
        }

    if genai is None:
        return {
            "success": False,
            "error": "Das Paket 'google-genai' ist nicht installiert. Bitte 'pip install google-genai' ausführen."
        }

    if not user_byok:
        check_and_update_rate_limit(conn, creator, is_admin=is_admin, limit_per_hour=10)

    # 1. Sichtbarkeits- & Kontext-Setup (wird durch user_auth_context_from_db bereitgestellt)

    if selected_users:
        cleaned_users = [re.sub(r"[^a-zA-Z0-9_\-\.]", "", str(u)) for u in selected_users if str(u).strip()]
        user_filter = f"j.username IN ({','.join(f"'{u}'" for u in cleaned_users)})" if cleaned_users else f"j.username = '{creator}'"
        default_target_user = cleaned_users[0] if cleaned_users else creator
    else:
        cleaned_users = [creator]
        user_filter = f"j.username = '{creator}'"
        default_target_user = creator

    # 2. Query-Verschlankung bei Selbstabfragen: Wenn ausschließlich der eingeloggte User
    # abgefragt wird, darf er alle eigenen Fahrten sehen -> vis_sql entfällt vollständig.
    if cleaned_users == [creator] or not cleaned_users:
        vis_sql = ""
    else:
        vis_sql = get_shared_visibility_query("j")

    date_conds = []
    if start_date:
        clean_start = re.sub(r"[^0-9\-]", "", str(start_date))
        date_conds.append(f"COALESCE(j.arrivalFinal, j.arrivalPlanned) >= '{clean_start}'")
    if end_date:
        clean_end = re.sub(r"[^0-9\-]", "", str(end_date))
        date_conds.append(f"COALESCE(j.departureFinal, j.departurePlanned) <= '{clean_end}T23:59:59'")
    date_filter = (" AND " + " AND ".join(date_conds)) if date_conds else ""

    mandatory_j_where = f"({user_filter}{vis_sql}{date_filter})"

    # 2. Bisherigen Chat-Verlauf laden
    cursor.execute(
        """SELECT role, content, sql_query FROM (
               SELECT id, role, content, sql_query FROM ai_messages
               WHERE chat_id = ? ORDER BY id DESC LIMIT 10
           ) ORDER BY id ASC""",
        (chat_id,)
    )
    history_rows = cursor.fetchall()

    history_lines = []
    for h_role, h_content, h_sql in history_rows:
        if h_role == 'user':
            history_lines.append(f"User: {h_content}")
        else:
            line = f"Assistant: {h_content}"
            if h_sql:
                line += f"\n[Ausgeführtes SQL: {h_sql}]"
            history_lines.append(line)
    history_text = "\n\n".join(history_lines) if history_lines else "(Bisher keine Nachrichten in diesem Chat)"

    client = genai.Client(api_key=active_key, http_options={'timeout': 20000})

    # 3. Schritt 1 – SQL-Generierung (Gemini)
    schema_prompt = f"""Du bist der KI-Agent "Antigravity" – ein hochpräziser SQLite-Datenbankexperte für Träwelling-Fahrtauswertungen.
Ziel: Erzeuge basierend auf der Nutzerfrage, dem bisherigen Kontext und dem Datenbankschema ein extrem robustes, sauberes und fehlerfreies SQLite-SELECT-Statement.

DATENBANKSCHEMA & SPALTENBEDEUTUNG:
Tabelle journeys (Alias j):
  statusId INTEGER PRIMARY KEY,
  userId INTEGER,
  username TEXT,
  body TEXT (Kommentar/Notiz zur Fahrt),
  business TEXT ('Privat', 'Geschäftlich', 'Arbeitsweg'),
  visibility INTEGER (0=öffentlich, 2=Follower, 4=nicht gelistet, 5=Freunde),
  category TEXT ('Fernverkehr', 'Regionalzug', 'S-Bahn', 'U-Bahn', 'Tram', 'Bus', 'Fähre', 'Igitt ein Flugzeug'),
  lineName TEXT (z. B. 'ICE 574', 'RE 1', 'U2'),
  journeyNumber TEXT,
  operatorName TEXT (z. B. 'DB Fernverkehr AG', 'S-Bahn Berlin GmbH'),
  distance INTEGER (in METERN! Verwende SUM(j.distance)/1000.0 oder ROUND(j.distance/1000.0, 1) für Kilometer),
  distanceStraightLine INTEGER (Luftlinie in Metern),
  distanceToPrevJourney INTEGER (Distanz zur vorherigen Haltestelle in Metern),
  departureDelay INTEGER (Verspätung Abfahrt in Minuten),
  arrivalDelay INTEGER (Verspätung Ankunft in Minuten),
  durationPlanned INTEGER (Geplante Fahrzeit in Minuten),
  durationReal INTEGER (Reale Fahrzeit in Minuten),
  timeDelta INTEGER (durationReal - durationPlanned in Minuten),
  points INTEGER,
  likes INTEGER,
  departurePlanned TEXT, departureFromRealtime TEXT, departureManual TEXT, departureFinal TEXT (Abfahrt real ISO-8601),
  arrivalPlanned TEXT, arrivalFromRealtime TEXT, arrivalManual TEXT, arrivalFinal TEXT (Ankunft real ISO-8601),
  realtimeAvailability BOOLEAN (1 = Echtzeitdaten vorhanden, 0 = nur Plan-Zeiten),
  realtimeFromDataprovider BOOLEAN (1 = Echtzeitdaten direkt vom Betreiber/Provider, 0 = sonstig),
  originId INTEGER (FK zu stops.id),
  destinationId INTEGER (FK zu stops.id),
  tripId INTEGER (Träwelling-Fahrt-/Zuglauf-ID, FK-Basis für JOIN mit trip_stopovers),
  originStopoverId INTEGER,
  destinationStopoverId INTEGER,
  originStopIndex INTEGER (Index des Einstiegshalts innerhalb trip_stopovers.stopIndex),
  destinationStopIndex INTEGER (Index des Ausstiegshalts innerhalb trip_stopovers.stopIndex),
  originPlatformPlanned TEXT (Geplantes Gleis/Steig am Start),
  originPlatformReal TEXT (Reales Gleis/Steig am Start),
  destinationPlatformPlanned TEXT (Geplantes Gleis/Steig am Ziel),
  destinationPlatformReal TEXT (Reales Gleis/Steig am Ziel),
  originCancelled BOOLEAN (1 = Starthalt ausgefallen),
  destinationCancelled BOOLEAN (1 = Zielhalt ausgefallen),
  interStopsNumber INTEGER,
  interStops TEXT (JSON-Array der Zwischenhalte als Strings, z. B. '["Station A", "Station B"]'),
  locomotiveClass TEXT (Baureihe z. B. '401', '412', '423'),
  vehicleNumber TEXT (Triebzugnummer),
  ticket TEXT, travelClass TEXT, price TEXT, passengerRights TEXT,
  createdAt TEXT

Tabelle stops (Alias s, o für origin, d für destination):
  id INTEGER PRIMARY KEY,
  stopName TEXT (sauberer API-Haltestellenname, z. B. 'Frankfurt(Main)Hbf', 'Hamburg Hbf', 'Braunschweig Hbf'),
  latitude TEXT, longitude TEXT,
  countryCode TEXT (2-stelliger ISO-Alpha-2-Code, z. B. 'DE', 'AT', 'CH', 'NL', 'FR'),
  countryName TEXT (WICHTIG: Enthält IMMER den deutschen Namen PLUS Flaggen-Emoji, z. B. 'Deutschland 🇩🇪', 'Österreich 🇦🇹'),
  admin1State TEXT (Bundesland/Region PLUS Flaggen-Emoji, z. B. 'Bayern 🇩🇪', 'Niedersachsen 🇩🇪'),
  admin2Dist TEXT (Bezirk/Kreis PLUS Flaggen-Emoji),
  city TEXT (Stadtname ohne Flagge, z. B. 'Braunschweig', 'Frankfurt')

Tabelle trip_stopovers (Alias ts) – vollständiger Fahrtverlauf inkl. Vorlauf, Zwischenhalten und Nachlauf:
  tripId INTEGER NOT NULL,
  stopIndex INTEGER NOT NULL (0-basierte Reihenfolge der Halte entlang des gesamten Zuglaufs),
  stopoverId INTEGER,
  stationId INTEGER NOT NULL (FK zu stops.id),
  arrivalPlanned TEXT, arrivalReal TEXT, arrivalDelay INTEGER (Minuten),
  departurePlanned TEXT, departureReal TEXT, departureDelay INTEGER (Minuten),
  arrivalPlatformPlanned TEXT, arrivalPlatformReal TEXT,
  departurePlatformPlanned TEXT, departurePlatformReal TEXT,
  platform TEXT,
  cancelled BOOLEAN DEFAULT 0,
  PRIMARY KEY (tripId, stopIndex)
  -- Segment-Filter bei JOIN journeys j JOIN trip_stopovers ts ON j.tripId = ts.tripId JOIN stops s ON ts.stationId = s.id:
  --   * Vorlauf (Halte vor Einstieg):      ts.stopIndex < j.originStopIndex
  --   * Einstiegshalt:                     ts.stopIndex = j.originStopIndex
  --   * Zwischenhalte (genutzter Abschnitt): ts.stopIndex > j.originStopIndex AND ts.stopIndex < j.destinationStopIndex
  --   * Ausstiegshalt:                     ts.stopIndex = j.destinationStopIndex
  --   * Nachlauf (Halte nach Ausstieg):    ts.stopIndex > j.destinationStopIndex
  -- Beispiel (alle durchfahrenen Zwischenhalte einer Fahrt mit Verspätung/Gleis):
  --   SELECT j.lineName, ts.stopIndex, s.stopName, ts.arrivalDelay, ts.departurePlatformReal
  --   FROM journeys j JOIN trip_stopovers ts ON j.tripId = ts.tripId JOIN stops s ON ts.stationId = s.id
  --   WHERE ts.stopIndex > j.originStopIndex AND ts.stopIndex < j.destinationStopIndex;

WICHTIGE REGELN & BEST PRACTICES:
1. SICHERHEIT & SCOPE: Das Backend filtert die Tabelle `journeys` automatisch auf die berechtigten User und den gewählten Zeitraum. Du musst KEINE User- oder Datums-Filterlisten in deine WHERE-Klauseln einbauen, es sei denn, der Nutzer schränkt in seiner Frage explizit ein (z. B. nach einer bestimmten Linie, Stadt oder Kategorie). Schreibe einfach ganz normale SELECT-Abfragen auf `journeys`.
2. UMGANG MIT LÄNDERN & REGIONEN:
   - Da `countryName`, `admin1State` und `admin2Dist` in der DB ein Flaggen-Emoji enthalten (z. B. 'Deutschland 🇩🇪'), nutze für exakte Vergleiche idealerweise den ISO-Code `countryCode` (z. B. `o.countryCode = 'DE'` oder `o.countryCode != 'DE'`) ODER arbeite mit `LIKE 'Deutschland%'` bzw. `NOT LIKE 'Deutschland%'`.
   - Verwende bei Ländern oder Bundesländern NIEMALS einfache Vergleiche wie `o.countryName = 'Deutschland'` oder `originCountry = 'Deutschland'`.
3. KOMPLEXE ANALYSEn & MEHRERE REIHEN (z. B. erste/letzte Ausreise, Einreise, Grenzübertritte):
   - Vermeide unübersichtliche oder verschachtelte `WITH`-Ketten, die SQLite-Syntaxfehler erzeugen können.
   - Wenn du mehrere Abfragen kombinierst (z. B. "Letzte Fahrt raus" und "Erste Fahrt rein"), nutze saubere Subqueries mit `UNION ALL`:
     SELECT * FROM (
         SELECT 'Ausreise' AS typ, j.departureFinal AS zeitpunkt, o.stopName AS start, d.stopName AS ziel
         FROM journeys j JOIN stops o ON j.originId = o.id JOIN stops d ON j.destinationId = d.id
         WHERE o.countryCode = 'DE' AND d.countryCode != 'DE'
         ORDER BY j.departureFinal DESC LIMIT 1
     )
     UNION ALL
     SELECT * FROM (
         SELECT 'Einreise' AS typ, j.arrivalFinal AS zeitpunkt, o.stopName AS start, d.stopName AS ziel
         FROM journeys j JOIN stops o ON j.originId = o.id JOIN stops d ON j.destinationId = d.id
         WHERE o.countryCode != 'DE' AND d.countryCode = 'DE'
         ORDER BY j.arrivalFinal ASC LIMIT 1
     );
4. HALTESTELLEN & ORTE:
   - Haltestellenbesuche (entweder als Start ODER Ziel) zählst du immer über eine CTE mit `UNION ALL`:
     WITH stop_visits AS (
         SELECT j.originId AS stopId, j.statusId, j.username, j.distance FROM journeys j
         UNION ALL
         SELECT j.destinationId AS stopId, j.statusId, j.username, j.distance FROM journeys j
     )
     SELECT s.stopName, s.city, COUNT(*) AS besuche, ROUND(SUM(sv.distance)/1000.0, 1) AS km
     FROM stop_visits sv JOIN stops s ON sv.stopId = s.id
     GROUP BY s.id, s.stopName ORDER BY besuche DESC LIMIT 10;
   - Bei Stadt- oder Haltestellensuche immer flexibel mit `LIKE` suchen: `(s.city LIKE '%Name%' OR s.stopName LIKE '%Name%')`.
5. METRIKEN & AGGREGATIONEN:
   - Distanzen: Immer `SUM(j.distance)/1000.0` für Kilometer.
   - Echtzeitquoten / Provider-Verfügbarkeit: Nutze `SUM(CASE WHEN j.realtimeAvailability = 1 THEN 1 ELSE 0 END) * 100.0 / COUNT(*)` bzw. `j.realtimeFromDataprovider`.
   - Verspätungen: `AVG(j.arrivalDelay)` und `AVG(j.departureDelay)` in Minuten.
6. SQLITE SYNTAX-REGELN:
   - Nutze bei `UNION ALL` NIEMALS `ORDER BY` oder `LIMIT` direkt in den äußeren Selects ohne umgebende Klammern/Subqueries.
   - Vergib in allen `SELECT`-Teilen eines `UNION ALL` identische Spaltennamen und -typen.
7. SICHERHEIT: Nur lesende `SELECT`- oder `WITH`-Abfragen erzeugen! Keine schreibenden Befehle (kein INSERT, UPDATE, DROP, PRAGMA etc.).
8. VERFÜGBARE ERWEITERTE PYTHON/PANDAS-ANALYSEFUNKTIONEN (DATAFRAMES):
   Es stehen spezialisierte Python/Pandas-Analysefunktionen zur Verfügung, die komplexe mathematische, zeitliche oder Zwischenhalte-Berechnungen durchführen, welche in reinem SQL nur schwer oder gar nicht möglich sind:
   a) create_user_extended_stats:
      - Berechnet: Aktionsradius in km (Hub-gewichtete Distanzquadrate), RMSE der Abweichung von Realtimeanbietern (Minuten), Standardabweichung Sigma der Ankunftsverspätung (σ in Minuten), Extrempunkte (Nördlichste, Südlichste, Westlichste, Östlichste Haltestelle) sowie die Haltestelle mit der maximalen Distanz zum Hub.
      - Wann nutzen: Wenn der Nutzer nach Aktionsradius, RMSE, Sigma, Standardabweichung der Verspätung, Extrem-Haltestellen (nördlichster/südlichster Halt) oder maximaler Distanz fragt.
      - Argumente: tool_args: {{"username": "{default_target_user}"}}
   b) create_temporal_stats_dataframe:
      - Berechnet: Zeitreihen- und Ganglinien-Analysen mit anteiliger Minuten- und Distanzaufteilung, Reisegeschwindigkeit und Anteil an Gesamtzeit.
      - Wann nutzen: Wenn nach Fahrzeiten/Fahrten aufgeteilt nach Tageszeiten (z. B. Halbstundenintervalle), Wochentagen, Monaten oder Jahren gefragt wird.
      - Argumente: tool_args: {{"username": "{default_target_user}", "grouping_type": "time_of_day" | "weekday" | "month" | "year" | "date"}}
   c) create_user_stops_dataframe_with_inter:
      - Berechnet: Haltestellenauswertungen inklusive aller Zwischenhalte (Via-Halte aus interStops), getrennt nach 'Ohne Via' (Ein-/Ausstieg), 'Nur Via' (Durchfahrt), Gesamtbesuchen sowie echter und relativer Umsteigequote (%) und letztem Besuch.
      - Wann nutzen: Wenn nach Umsteigequoten, Via-Halten/Durchfahrten oder vollständigen Haltestellen-Rankings inkl. Zwischenhalten gefragt wird.
      - Argumente: tool_args: {{"username": "{default_target_user}"}}
   d) create_user_stats_dataframe:
      - Berechnet: Globale Kernstatistiken eines Nutzers (Gesamtkilometer, Reisezeit, Verspätungsmittelwert, Anzahl Fahrten, Pünktlichkeitsquote etc.).
      - Argumente: tool_args: {{"username": "{default_target_user}"}}

   e) create_user_grouped_frame:
      - Berechnet: Gruppierte Statistiken nach Attributen (z. B. Verkehrsmittel 'category', Betreiber 'operatorName', Bundesland 'admin1State', Land 'countryName', etc.) sortiert nach Kilometern oder Fahrten.
      - Wann nutzen: Für aggregierte Aufteilungen nach Verkehrsmittelkategorien, Betreibern, Bundesländern o. ä.
      - Argumente: tool_args: {{"username": "{default_target_user}", "first_argument": "category", "second_argument": "", "sort_by_distance": true, "exclude_empty": false}}

9. MULTI-ACTION-BATCHING & REGELN FÜR KOMPLEXE FRAGEN:
   - Du kannst in `actions` bis zu 6 Abfragen (sowohl `dataframe`-Tools als auch `sql`-Queries) gleichzeitig kombinieren!
   - WICHTIG bei offenen Analysefragen wie 'Charakterisiere den User', 'Erstelle ein Mobilitätsprofil' oder 'Gib mir einen Gesamtüberblick': Führe IMMER eine Kombination aus mehreren Abfragen aus, um ein vollständiges Bild zu erhalten:
     1. `create_user_stats_dataframe` (Gesamtfahrten, km, Fahrzeit, Pünktlichkeit, Tracking-Lücke, Umwegfaktor)
     2. `create_user_extended_stats` (Aktionsradius in km, Haupthaltestelle/Hub, Extrempunkte Nord/Süd/Ost/West, Sigma/RMSE)
     3. `create_temporal_stats_dataframe` mit `grouping_type='time_of_day'` oder `'weekday'` (Reisegewohnheiten nach Tageszeit/Wochentag – Frühaufsteher, Pendler, Nachtfahrer)
     4. `create_user_stops_dataframe_with_inter` (Meistbesuchte Haltestellen inkl. Via-Durchfahrten und Umsteigequote)
     5. Ergänzende `sql`-Abfragen auf `journeys j` für: Top-Verkehrsmittel (`category`), Top-Betreiber (`operatorName`), Lieblings-Linien (`lineName`) & Baureihen (`locomotiveClass`), Fahrtgründe (`business`), besuchte Länder (`o.countryName`, `d.countryName`) sowie ggf. häufige Tags (`ticket`, `travelClass`, `role`) oder markante Statustexte (`body`).
   - Bei einfachen, gezielten Einzelfragen (z. B. "Wie viele Kilometer bin ich gefahren?") genügt 1 gezielte Action in `actions`.
   - Bei reinen Begrüßungen oder Fragen ohne Datenbezug: Setze `"actions": []`, `"requires_followup": false`, `"direct_answer": "Hallo! ..."`

11. TEAPOT-EASTER-EGG (HTTP 418):
   - Wenn der Nutzer dich auffordert, Kaffee (oder Espresso, Cappuccino, Latte Macchiato, Café Crema etc.) zu kochen, zuzubereiten, zu holen oder zu servieren, setze `"is_teapot": true`, `"actions": []` und schreibe in `"direct_answer"` eine humorvolle Ablehnung im Stil von "418 I'm a teapot" (gerne mit Anspielung auf Eisenbahn/Bordbistro oder den Admin tee_beutel (Ich mag keinen Kaffee)).
   - WICHTIG: Fragt der Nutzer hingegen nach echten Daten aus seiner Datenbank (z. B. "Wie oft habe ich Kaffee in meinen Statustexten erwähnt?"), ist das KEIN 418-Fehler, sondern eine reguläre SQL-Abfrage auf `j.body`!
   
12. REGELN FÜR FREITEXT- UND STATUS-SUCHEN (j.body):
   - Wenn der Nutzer nach Begriffen im Statustext sucht (z. B. "Kaffee", "zuhause", bestimmte Getränke, Orte oder Aktivitäten), verwende in SQL immer eine flexible, case-insensitive Suche mit Wildcards: `LOWER(j.body) LIKE '%begriff%'`.
   - Bei Begriffen mit unterschiedlichen Schreibweisen oder Varianten (z. B. "zuhause" vs. "zu Hause" vs. "nach hause"), baue IMMER eine kombinierte OR-Klausel auf (`LOWER(j.body) LIKE '%zuhause%' OR LOWER(j.body) LIKE '%zu hause%' OR LOWER(j.body) LIKE '%nach hause%'`).

13. STRIKTES VERBOT VON EXAKTEN HALTESTELLEN-NAMEN OHNE VORHERIGEN LOOKUP (NAMENSAUFLÖSUNG & RELATIONEN):
   - WICHTIGSTE DB-EIGENSCHAFT: Haltestellen in `stops.stopName` enthalten in der Datenbank häufig den Stadtnamen als Präfix (z. B. 'Braunschweig, Pockelsstraße', 'Braunschweig, Rathaus', 'Braunschweig, Mühlenpfortstraße') oder abweichende Schreibweisen (z. B. 'Braunschweig Hbf', 'Frankfurt(Main)Hbf').
   - STRIKTES VERBOT FÜR RUNDE 1: Verwende in Runde 1 NIEMALS `stopName = '...'` oder `stopName IN ('Name1', 'Name2', ...)` mit vom Nutzer genannten Namen! Das führt wegen abweichender Städtenamen-Präfixe oder Formatierungen zu 0 Treffern!
   - GOLDENE REGEL FÜR VERBINDUNGS- UND RICHTUNGSFRAGEN ("Welche Haltestellen nutze ich VON X und welche ZU X?"):
     1. Verwende bei Fragen nach beiden Richtungen (ab X vs. nach X) NIEMALS eine einzige kombinierte `OR`-Abfrage über `o.stopName` und `d.stopName`, sondern lege ZWINGEND ZWEI GETRENNTE SQL-Actions in `"actions"` an!
     2. Gruppiere dabei jeweils NUR nach der Gegenhaltestelle, damit verschiedene Schreibweisen der Referenzhaltestelle X (wie 'Braunschweig Michelfelderplatz' und 'Michelfelderplatz, Braunschweig') automatisch zusammengezählt werden:
        - Action 1 (Fahrten AB X):
          SELECT d.stopName AS ziel_halt, COUNT(*) AS fahrten
          FROM journeys j
          JOIN stops o ON j.originId = o.id
          JOIN stops d ON j.destinationId = d.id
          WHERE LOWER(o.stopName) LIKE '%michelfelder%'
          GROUP BY d.stopName
          ORDER BY fahrten DESC;
        - Action 2 (Fahrten NACH X):
          SELECT o.stopName AS start_halt, COUNT(*) AS fahrten
          FROM journeys j
          JOIN stops o ON j.originId = o.id
          JOIN stops d ON j.destinationId = d.id
          WHERE LOWER(d.stopName) LIKE '%michelfelder%'
          GROUP BY o.stopName
          ORDER BY fahrten DESC;
     3. Halte `LIKE`-Bedingungen so einfach wie möglich: Nutze den markanten Wortstamm (z. B. `LOWER(o.stopName) LIKE '%michelfelder%'` oder `LOWER(s.stopName) LIKE '%mühlenpfor%'`), statt fehleranfällige, mehrfach verschachtelte `REPLACE`-Ketten zu bauen.
   - ZWISCHENHALTE (`trip_stopovers` / `interStops`) MITPRÜFEN:
     Wenn der Nutzer nach Haltestellen auf einer Strecke, nach Vorlauf/Nachlauf, Gleisen oder Ausfällen fragt, nutze bevorzugt `trip_stopovers` (`ts.stopIndex < j.originStopIndex` für Vorlauf, `ts.stopIndex > j.originStopIndex AND ts.stopIndex < j.destinationStopIndex` für Zwischenhalte, `ts.stopIndex > j.destinationStopIndex` für Nachlauf) oder prüfe `j.interStops`.
   - ALLGEMEINER KANDIDATEN-LOOKUP (wenn nach mehreren losen Haltestellen oder Betreibern gefragt wird):
     Nutze `"requires_followup": true` und suche in Runde 1 IMMER mit `OR`-verknüpften `LIKE '%wortstamm%'`-Bedingungen (z. B. `LOWER(s.stopName) LIKE '%pockel%' OR LOWER(s.stopName) LIKE '%mühlenpfort%' OR LOWER(s.stopName) LIKE '%rathaus%'`), niemals mit `IN (...)`. Erst in Runde 2 darfst du die in Runde 1 gefundenen exakten `stopName`-Werte aus der Datenbank für `=` oder `IN (...)` verwenden.
   - RÜCKFRAGE BEI UNSICHERHEIT:
     Wenn der Lookup mehrere mehrdeutige Haltestellen/Betreiber liefert (z. B. 'Rathaus' in verschiedenen Städten) und aus dem Kontext nicht eindeutig hervorgeht, welche gemeint ist, gib in Runde 2 `"actions": []` zurück und frage beim Nutzer mit den gefundenen DB-Namen nach.

14. ANTWORTRÜCKGABE (JSON-FORMAT):
Gib deine Antwort IMMER als valides JSON-Objekt zurück:
{{
  "is_teapot": false,
  "actions": [
    {{
      "type": "dataframe",
      "label": "Kernstatistiken abrufen",
      "tool_name": "create_user_stats_dataframe",
      "tool_args": {{"username": "{default_target_user}"}}
    }},
    {{
      "type": "dataframe",
      "label": "Erweiterte Geo- und Verspätungsmetriken",
      "tool_name": "create_user_extended_stats",
      "tool_args": {{"username": "{default_target_user}"}}
    }},
    {{
      "type": "sql",
      "label": "Top Verkehrsmittel",
      "sql": "SELECT j.category, COUNT(*) AS fahrten, ROUND(SUM(j.distance)/1000.0, 1) AS km FROM journeys j GROUP BY j.category ORDER BY fahrten DESC"
    }}
  ],
  "requires_followup": false,
  "direct_answer": ""
}}

BISHERIGER KONVERSATIONSVERLAUF:
{history_text}

AKTUELLE NUTZERFRAGE:
{user_message}
"""

    sql_resp = call_gemini(client, schema_prompt, json_mode=True)

    if sql_resp.get("is_teapot"):
        teapot_msg = (sql_resp.get("direct_answer") or "").strip()
        if not teapot_msg:
            teapot_msg = "418 I'm a teapot: Ich bin eine Bahn-Datenbank auf tee_beutel-Basis, keine Kaffeemaschine! 🫖"
        elif "418" not in teapot_msg:
            teapot_msg = f"418 I'm a teapot: {teapot_msg}"

        log_error_to_db(
            username=creator,
            error_type="HTTP_418",
            error_message=teapot_msg,
            context=f"AI Teapot Trigger (Nachricht: {user_message})",
            conn=conn
        )
        return {
            "success": False,
            "is_teapot": True,
            "error": teapot_msg
        }

    raw_actions = sql_resp.get("actions")
    actions = []
    if isinstance(raw_actions, list) and raw_actions:
        actions = raw_actions
    else:
        # Abwärtskompatibilitäts-Fallback auf altes Format
        if sql_resp.get("use_dataframe_tool") and sql_resp.get("tool_name"):
            actions.append({
                "type": "dataframe",
                "label": f"DataFrame: {sql_resp.get('tool_name')}",
                "tool_name": sql_resp.get("tool_name"),
                "tool_args": sql_resp.get("tool_args") or {}
            })
        elif sql_resp.get("needs_sql") and sql_resp.get("sql"):
            actions.append({
                "type": "sql",
                "label": "SQL-Abfrage",
                "sql": sql_resp.get("sql")
            })

    requires_followup = bool(sql_resp.get("requires_followup", False))
    direct_answer = (sql_resp.get("direct_answer") or "").strip()

    forbidden_pattern = r"\b(INSERT|UPDATE|DELETE|DROP|ALTER|REPLACE\s+INTO|PRAGMA|ATTACH|DETACH|CREATE|VACUUM|user_login_data|ai_chats|ai_messages)\b"
    db_path = Path.cwd() / 'traewelling.db'

    def execute_single_action(action: dict, step_num: int) -> dict:
        a_type = (action.get("type") or "").strip().lower()
        label = (action.get("label") or f"Schritt {step_num}").strip()

        if a_type == "dataframe":
            tool_name = (action.get("tool_name") or "").strip()
            tool_args = action.get("tool_args") or {}
            target_username = tool_args.get("username") or default_target_user
            extra_tool_args = {
                k: v for k, v in tool_args.items()
                if k not in ("func_name", "username", "start_date", "end_date", "conn")
            }
            df_res = run_dataframe_analysis(
                func_name=tool_name,
                username=target_username,
                start_date=start_date,
                end_date=end_date,
                conn=conn,
                **extra_tool_args
            )

            arg_str = f"username='{target_username}'"
            if start_date:
                arg_str += f", start_date='{start_date}'"
            if end_date:
                arg_str += f", end_date='{end_date}'"
            for k, v in extra_tool_args.items():
                arg_str += f", {k}={repr(v)}"

            q_str = f"# Pandas-Analysefunktion: {tool_name}({arg_str})"
            r_count = df_res.get("row_count", 0)
            t_rows = df_res.get("total_rows", 0)
            preview = df_res.get("summary_text", "")
            if not df_res.get("success"):
                preview = f"⚠️ Fehler bei {tool_name}: {df_res.get('error', 'Unbekannter Fehler')}"

            return {
                "step_index": step_num,
                "label": label,
                "type": "dataframe",
                "query": q_str,
                "row_count": r_count,
                "total_rows": t_rows,
                "columns": df_res.get("columns", []),
                "data": df_res.get("data", []),
                "preview_text": preview,
                "success": df_res.get("success", False)
            }

        elif a_type == "sql":
            raw_sql = (action.get("sql") or "").strip()
            if not raw_sql:
                return {
                    "step_index": step_num,
                    "label": label,
                    "type": "sql",
                    "query": "-- Leere SQL-Abfrage",
                    "row_count": 0,
                    "total_rows": 0,
                    "columns": [],
                    "data": [],
                    "preview_text": "Keine SQL-Query angegeben.",
                    "success": False
                }

            clean_sql = raw_sql.strip().rstrip(';')
            clean_sql = re.sub(
                r"\b((?:[a-zA-Z0-9_]+\.)?(?:countryName|admin1State|admin2Dist|originCountry|destCountry|destinationCountry|country))\s*=\s*'([A-Za-zÄÖÜäöüß\s\-]+)'",
                r"\1 LIKE '\2%'",
                clean_sql,
                flags=re.IGNORECASE
            )
            clean_sql = re.sub(
                r"\b((?:[a-zA-Z0-9_]+\.)?(?:countryName|admin1State|admin2Dist|originCountry|destCountry|destinationCountry|country))\s*(?:!=|<>)\s*'([A-Za-zÄÖÜäöüß\s\-]+)'",
                r"\1 NOT LIKE '\2%'",
                clean_sql,
                flags=re.IGNORECASE
            )

            # Sicherheitsnetz: Wandelt exakte stopName IN ('A', 'B') Abfragen ohne Wildcards
            # automatisch in tolerante LIKE-Abfragen um (wichtig wegen Ortspräfixen)
            def _replace_stopname_in(match):
                col_expr = match.group(1)
                inner_items = re.findall(r"'([^']+)'", match.group(2))
                if not inner_items:
                    return match.group(0)
                # Nur umwandeln, wenn keine Klammern und keine Kommas (wie 'Stadt, Halt') enthalten sind
                if all(',' not in item and '(' not in item for item in inner_items):
                    like_parts = [
                        f"LOWER(REPLACE(REPLACE({col_expr}, ' ', ''), '-', '')) LIKE '%{re.sub(r'[\s\-]+', '', item.lower())}%'"
                        for item in inner_items
                    ]
                    return "(" + " OR ".join(like_parts) + ")"
                return match.group(0)

            clean_sql = re.sub(
                r"\b((?:[a-zA-Z0-9_]+\.)?stopName)\s+IN\s*\(([^)]+)\)",
                _replace_stopname_in,
                clean_sql,
                flags=re.IGNORECASE
            )

            # Sicherheitsprüfung: nur SELECT oder WITH
            if not re.match(r"^(SELECT|WITH)\b", clean_sql, re.IGNORECASE) or re.search(forbidden_pattern, clean_sql, re.IGNORECASE):
                return {
                    "step_index": step_num,
                    "label": label,
                    "type": "sql",
                    "query": clean_sql,
                    "row_count": 0,
                    "total_rows": 0,
                    "columns": [],
                    "data": [],
                    "preview_text": "Sicherheitsprüfung fehlgeschlagen: Nur lesende SELECT- oder WITH-Abfragen ohne verbotene Befehle sind zulässig.",
                    "success": False
                }

            # Backend-Wrapping: Automatische CTE für journeys vorschalten
            wrapped_sql = wrap_query_with_journeys_cte(clean_sql, mandatory_j_where)

            ro_conn = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True)
            df = None
            sql_error = None
            try:
                df = pd.read_sql_query(wrapped_sql, ro_conn)
            except Exception as sql_err:
                sql_error = sql_err
                fix_prompt = f"""Die folgende SQLite-Query hat einen Fehler geworfen:
Query:
{clean_sql}

Fehler:
{sql_err}

Hinweis: Die Tabelle `journeys` wird vom Backend automatisch auf die berechtigten Daten gefiltert. Du musst keine Pflicht-WHERE-Bedingungen für User/Datumsbereiche einbauen.

Bitte korrigiere die SQL-Abfrage für SQLite. Gib wieder nur das JSON zurück:
{{"needs_sql": true, "sql": "KORRIGIERTES SELECT ...", "direct_answer": ""}}
"""
                try:
                    retry_resp = call_gemini(client, fix_prompt, json_mode=True)
                    retry_sql = retry_resp.get("sql", "").strip().rstrip(';')
                    retry_sql = re.sub(
                        r"\b((?:[a-zA-Z0-9_]+\.)?(?:countryName|admin1State|admin2Dist|originCountry|destCountry|destinationCountry|country))\s*=\s*'([A-Za-zÄÖÜäöüß\s\-]+)'",
                        r"\1 LIKE '\2%'",
                        retry_sql,
                        flags=re.IGNORECASE
                    )
                    retry_sql = re.sub(
                        r"\b((?:[a-zA-Z0-9_]+\.)?(?:countryName|admin1State|admin2Dist|originCountry|destCountry|destinationCountry|country))\s*(?:!=|<>)\s*'([A-Za-zÄÖÜäöüß\s\-]+)'",
                        r"\1 NOT LIKE '\2%'",
                        retry_sql,
                        flags=re.IGNORECASE
                    )
                    retry_sql = re.sub(
                        r"\b((?:[a-zA-Z0-9_]+\.)?stopName)\s+IN\s*\(([^)]+)\)",
                        _replace_stopname_in,
                        retry_sql,
                        flags=re.IGNORECASE
                    )
                    if retry_sql and re.match(r"^(SELECT|WITH)\b", retry_sql, re.IGNORECASE) and not re.search(forbidden_pattern, retry_sql, re.IGNORECASE):
                        clean_sql = retry_sql
                        retry_wrapped_sql = wrap_query_with_journeys_cte(clean_sql, mandatory_j_where)
                        df = pd.read_sql_query(retry_wrapped_sql, ro_conn)
                        sql_error = None
                except Exception as retry_err:
                    sql_error = retry_err
            finally:
                ro_conn.close()

            if df is not None:
                r_count = len(df)
                t_rows = r_count
                preview = df.head(50).to_string(index=False) if r_count > 0 else "Keine Datensätze gefunden (0 Treffer)."
                preview_df = df.head(100)
                clean_records = [
                    [sanitize_cell_value(val) for val in row]
                    for row in preview_df.where(pd.notnull(preview_df), None).values.tolist()
                ]
                return {
                    "step_index": step_num,
                    "label": label,
                    "type": "sql",
                    "query": clean_sql,
                    "row_count": len(clean_records),
                    "total_rows": t_rows,
                    "columns": [str(c) for c in df.columns],
                    "data": clean_records,
                    "preview_text": preview,
                    "success": True
                }
            else:
                log_error_to_db(username=creator, error=sql_error or "SQL-Abfrage fehlgeschlagen", context=f"AI SQL ({label}): {clean_sql}", conn=conn)
                return {
                    "step_index": step_num,
                    "label": label,
                    "type": "sql",
                    "query": clean_sql,
                    "row_count": 0,
                    "total_rows": 0,
                    "columns": [],
                    "data": [],
                    "preview_text": f"SQL-Fehler: {sql_error}",
                    "success": False
                }
        else:
            return {
                "step_index": step_num,
                "label": label,
                "type": "unknown",
                "query": "-- Unbekannter Aktionstyp",
                "row_count": 0,
                "total_rows": 0,
                "columns": [],
                "data": [],
                "preview_text": f"Unbekannter Aktionstyp: '{a_type}'",
                "success": False
            }

    executed_steps = []
    current_actions = actions

    for round_idx in range(1, 3):
        if not current_actions:
            break

        for act in current_actions[:6]:
            step_res = execute_single_action(act, len(executed_steps) + 1)
            executed_steps.append(step_res)

        if round_idx == 1 and requires_followup and executed_steps:
            round1_summary_lines = []
            for s in executed_steps:
                round1_summary_lines.append(f"=== ERGEBNIS SCHRITT {s['step_index']}: {s['label']} ===\n{s['preview_text']}")
            round1_summary = "\n\n".join(round1_summary_lines)

            followup_prompt = f"""Du bist der KI-Agent "Antigravity". Du hast in Runde 1 folgende Teilanalysen ausgeführt:
{round1_summary}

URSPRÜNGLICHE NUTZERFRAGE:
{user_message}

WICHTIGE REGELN FÜR FOLGEABFRAGEN:
- Das Backend filtert die Tabelle `journeys` automatisch auf die berechtigten User und den gewählten Zeitraum. Du musst keine Pflicht-WHERE-Bedingungen für User/Datumsbereiche einbauen, sondern schreibst ganz normale SELECT-Abfragen auf `journeys`.
- Wenn Runde 1 eine Namenssuche (Haltestellen, Betreiber etc.) war und mehrere mehrdeutige Kandidaten gefunden wurden, bei denen unklar ist, welchen der Nutzer meint: Gib `"actions": []` zurück, damit im nächsten Schritt gezielt beim Nutzer nachgefragt wird.

Welche gezielten Folgeabfragen (maximal 4 weitere Actions) sind basierend auf diesen Daten noch notwendig, um die Nutzerfrage vollständig zu beantworten?
Falls bereits alle Daten vorliegen, gib eine leere actions-Liste zurück (`"actions": []`).

Gib deine Antwort wieder als JSON im Planungsformat zurück:
{{
  "actions": [
    {{
      "type": "sql" | "dataframe",
      "label": "Kurzbeschreibung der Folgeabfrage",
      "sql": "SELECT ...",
      "tool_name": "...",
      "tool_args": {{...}}
    }}
  ],
  "requires_followup": false,
  "direct_answer": ""
}}
"""
            followup_resp = call_gemini(client, followup_prompt, json_mode=True)
            current_actions = followup_resp.get("actions") or []
            requires_followup = False
        else:
            break

    # Synthese-Prompt (Finale Antwort)
    if executed_steps:
        steps_summary_parts = []
        for s in executed_steps:
            steps_summary_parts.append(
                f"=== SCHRITT {s['step_index']}: {s['label']} ({s['query']}) ===\n{s['preview_text']}"
            )
        combined_steps_summary = "\n\n".join(steps_summary_parts)

        answer_prompt = f"""Du bist der KI-Datenbank-Assistent für Träwelling-Fahrtauswertungen.
Beantworte die Frage des Nutzers präzise, freundlich und auf Deutsch in Markdown (mit Formatierungen wie Bullet Points, Fettdruck oder Markdown-Tabellen falls sinnvoll).

BISHERIGER KONVERSATIONSVERLAUF:
{history_text}

AKTUELLE FRAGE:
{user_message}

ERGEBNISSE DER AUSGEFÜHRTEN TEILABFRAGEN UND ANALYSEN ({len(executed_steps)} Schritte):
{combined_steps_summary}

WICHTIGE REGELN FÜR DIE ZUSAMMENFASSUNG VON HALTESTELLEN & RICHTUNGEN:
- In der Datenbank existieren für dieselbe physische Haltestelle oft unterschiedliche Schreibweisen (z. B. 'Braunschweig Mittelweg', 'Braunschweig, Mittelweg', 'Mittelweg, Braunschweig', 'BS, ...' oder 'Braunschweig Hbf', 'Hauptbahnhof, Braunschweig' oder Tippfehler-Varianten wie 'Mühlenpfordtstraße' vs. 'Mühlenpfortstraße').
- Addiere für jede Richtung ALLE Schreibweisen derselben physischen Haltestelle zu einer Gesamtsumme zusammen (z. B. 76 + 1 = 77 Fahrten) und weise in einer kurzen Fußnote transparent darauf hin, aus welchen DB-Schreibweisen sich die Summe zusammensetzt.
- Verwechsle NIEMALS eine andere Schreibweise derselben Haltestelle (wie 'Michelfelderplatz, Braunschweig' statt 'Braunschweig Michelfelderplatz') mit der Gegenrichtung! Maßgeblich für die Richtung ist ausschließlich, ob die Haltestelle als Start (`origin` / `start_halt`) oder als Ziel (`destination` / `ziel_halt`) abgefragt wurde.

WICHTIGER HINWEIS ZU ERGEBNISSEN:
- WICHTIG: Wenn eine SQL-Abfrage 'Keine Datensätze gefunden (0 Treffer).' zurückgibt, bedeutet das, dass die Abfrage syntaktisch und technisch FEHLERFREI ausgeführt wurde, aber schlicht keine passenden Fahrten in der Datenbank existieren. Erfinde NIEMALS einen Syntax- oder Datenbankfehler, sondern teile dem Nutzer freundlich mit, dass für diese Kriterien keine Fahrten gefunden wurden.

Formuliere eine fundierte, hervorragend strukturierte deutsche Antwort. Führe alle Datenquellen und statistischen Kennzahlen sinnvoll zusammen und interpretiere sie im Gesamtzusammenhang (z. B. Mobilitätsmuster, Reisezeiten, Geschwindigkeiten, Lieblingsstrecken, Verkehrsmittelwahl, Verspätungsstatistiken)."""

        final_answer = call_gemini(client, answer_prompt, json_mode=False)
    else:
        final_answer = direct_answer or "Ich konnte dazu leider keine passenden Daten in der Datenbank abfragen."

    # Formatierung für DB & Frontend
    clean_sql_parts = []
    for s in executed_steps:
        clean_sql_parts.append(f"-- [{s['step_index']}] {s['label']}\n{s['query']}")
    clean_sql = "\n\n".join(clean_sql_parts)

    total_row_count = sum(s.get("total_rows", 0) for s in executed_steps)

    if executed_steps:
        sql_result_dict = {
            "type": "multi",
            "steps": [
                {
                    "label": s["label"],
                    "query_type": s["type"],
                    "query": s["query"],
                    "row_count": s["row_count"],
                    "total_rows": s["total_rows"],
                    "columns": s["columns"],
                    "data": [
                        [sanitize_cell_value(val) for val in row]
                        for row in s.get("data", [])
                    ]
                }
                for s in executed_steps
            ]
        }
        sql_result_json = json.dumps(sql_result_dict, default=str)
    else:
        sql_result_dict = None
        sql_result_json = None

    # 4. Persistenz
    now_iso = datetime.now().isoformat()

    # Chat-Titel prüfen
    cursor.execute("SELECT title FROM ai_chats WHERE id = ?", (chat_id,))
    chat_row = cursor.fetchone()
    current_title = chat_row[0] if chat_row else 'Neuer Chat'
    if not current_title or current_title == 'Neuer Chat':
        clean_msg = re.sub(r"[\n\r]+", " ", user_message).strip()
        current_title = clean_msg[:36] + ("..." if len(clean_msg) > 36 else "")

    cursor.execute(
        """INSERT INTO ai_chats (id, owner, title, selected_users, start_date, end_date, created_at, updated_at)
           VALUES (?, ?, ?, ?, ?, ?, ?, ?)
           ON CONFLICT(id) DO UPDATE SET
               title = excluded.title,
               selected_users = excluded.selected_users,
               start_date = excluded.start_date,
               end_date = excluded.end_date,
               updated_at = excluded.updated_at""",
        (chat_id, creator, current_title, json.dumps(selected_users or [creator]),
         start_date or None, end_date or None, now_iso, now_iso)
    )

    # User message speichern
    cursor.execute(
        """INSERT INTO ai_messages (chat_id, role, content, sql_query, row_count, sql_result, created_at)
           VALUES (?, 'user', ?, NULL, NULL, NULL, ?)""",
        (chat_id, user_message, now_iso)
    )

    # Model message speichern
    cursor.execute(
        """INSERT INTO ai_messages (chat_id, role, content, sql_query, row_count, sql_result, created_at)
           VALUES (?, 'model', ?, ?, ?, ?, ?)""",
        (chat_id, final_answer, clean_sql or None, total_row_count if executed_steps else None, sql_result_json, now_iso)
    )

    conn.commit()

    return {
        "success": True,
        "chat_id": chat_id,
        "title": current_title,
        "answer": final_answer,
        "sql": clean_sql,
        "row_count": total_row_count,
        "sql_result": sql_result_dict,
        "tool_used": "multi" if len(executed_steps) > 1 else (executed_steps[0]["label"] if executed_steps else None)
    }


def process_ai_chat_turn(conn: sqlite3.Connection, creator: str, chat_id: str, user_message: str,
                         selected_users: list[str], start_date: str = '', end_date: str = '',
                         is_admin: bool = False) -> dict:
    try:
        return _process_ai_chat_turn_impl(
            conn=conn,
            creator=creator,
            chat_id=chat_id,
            user_message=user_message,
            selected_users=selected_users,
            start_date=start_date,
            end_date=end_date,
            is_admin=is_admin
        )
    except RateLimitExceededError:
        raise
    except Exception as e:
        tb_str = traceback.format_exc()
        log_error_to_db(
            username=creator,
            error=e,
            traceback_str=tb_str,
            context=f"process_ai_chat_turn (chat_id: {chat_id}, message: {user_message[:50]})",
            conn=conn
        )
        return {
            "success": False,
            "error": f"Interner KI-Fehler: {str(e)}",
            "sql_result": None
        }


# ==========================================
# SOCIAL-MEDIA RECAP STUDIO (v11)
# ==========================================

RECAP_DESIGNS = {
    "bento_light": {
        "id": "bento_light",
        "name": "Modulares Bento-Grid Hell",
        "aspect": "9:16",
        "size": "1080×1920",
        "mode": "single",
        "min_users": 1,
        "max_users": 1,
        "partner": "bento_team_light",
        "desc": "Helles App-Design mit Bento-Kacheln, Donut & Verlauf",
    },
    "midnight_story": {
        "id": "midnight_story",
        "name": "Midnight Neon Story",
        "aspect": "9:16",
        "size": "1080×1920",
        "mode": "single",
        "min_users": 1,
        "max_users": 1,
        "partner": "versus_battle",
        "desc": "Dunkles Story-Design mit Neon-Akzenten & Top-Listen",
    },
    "bahnhofstafel": {
        "id": "bahnhofstafel",
        "name": "Bahnhofs-Abfahrtstafel",
        "aspect": "4:5",
        "size": "1080×1350",
        "mode": "single",
        "min_users": 1,
        "max_users": 1,
        "partner": "zugverband_tafel",
        "desc": "Klassische blaue FIA-Anzeigetafel mit Bahnhofsuhr",
    },
    "fahrkarte": {
        "id": "fahrkarte",
        "name": "Retro-Fahrkarte",
        "aspect": "4:5",
        "size": "1080×1350",
        "mode": "single",
        "min_users": 1,
        "max_users": 1,
        "partner": "gruppenkarte",
        "desc": "Boarding-Pass-Optik mit Länderstempeln & Barcode",
    },
    "map_poster": {
        "id": "map_poster",
        "name": "Strava-Style Streckenkarte",
        "aspect": "1:1",
        "size": "1200×1200",
        "mode": "single",
        "min_users": 1,
        "max_users": 1,
        "partner": "team_map_poster",
        "desc": "Quadratisches Netz-Poster mit leuchtenden Polylines",
    },
    "versus_battle": {
        "id": "versus_battle",
        "name": "Duo Versus / Head-to-Head",
        "aspect": "9:16",
        "size": "1080×1920",
        "mode": "multi",
        "min_users": 2,
        "max_users": 2,
        "partner": "midnight_story",
        "desc": "Direktes 1-gegen-1-Duell (nur für genau 2 User)",
    },
    "team_map_poster": {
        "id": "team_map_poster",
        "name": "Team Streckenkarte & Überlappung",
        "aspect": "1:1",
        "size": "1200×1200",
        "mode": "multi",
        "min_users": 2,
        "max_users": 4,
        "partner": "map_poster",
        "desc": "Alle Strecken in User-Farben + geteilte Fahrten in Gold",
    },
    "zugverband_tafel": {
        "id": "zugverband_tafel",
        "name": "Team-Abfahrtstafel / Zugverband",
        "aspect": "4:5",
        "size": "1080×1350",
        "mode": "multi",
        "min_users": 2,
        "max_users": 4,
        "partner": "bahnhofstafel",
        "desc": "Team-Ranking & gemeinsame Kennzahlen im Bahnsteig-Stil",
    },
    "gruppenkarte": {
        "id": "gruppenkarte",
        "name": "Gruppen-Fahrkarte",
        "aspect": "4:5",
        "size": "1080×1350",
        "mode": "multi",
        "min_users": 2,
        "max_users": 4,
        "partner": "fahrkarte",
        "desc": "Gruppenticket mit Einzelkarten & Vergleichsdiagramm",
    },
    "bento_team_light": {
        "id": "bento_team_light",
        "name": "Modulares Team-Bento Hell",
        "aspect": "9:16",
        "size": "1080×1920",
        "mode": "multi",
        "min_users": 2,
        "max_users": 4,
        "partner": "bento_light",
        "desc": "Helles Team-Bento mit User-Karten, Chart & Listen",
    },
}

RECAP_DESIGN_PARTNERS = {k: v["partner"] for k, v in RECAP_DESIGNS.items()}

RECAP_CATALOG = {
    "kpis": [
        {"id": "distance_km", "label": "Zurückgelegte Distanz (km)", "bases": ["total", "per_active_day", "per_trip"], "multi_only": False},
        {"id": "straight_line_km", "label": "Luftlinie (km)", "bases": ["total", "per_active_day", "per_trip"], "multi_only": False},
        {"id": "duration", "label": "Reine Fahrzeit", "bases": ["total", "per_active_day", "per_trip"], "multi_only": False},
        {"id": "trips", "label": "Anzahl Check-ins / Fahrten", "bases": ["total", "per_active_day"], "multi_only": False},
        {"id": "avg_speed", "label": "Durchschnittsgeschwindigkeit (km/h)", "bases": ["total"], "multi_only": False},
        {"id": "unique_stops", "label": "Besuchte Haltestellen", "bases": ["total"], "supports_include_via": True, "multi_only": False},
        {"id": "unique_lines", "label": "Befahrene Linien", "bases": ["total"], "multi_only": False},
        {"id": "unique_operators", "label": "Verkehrsunternehmen / Betreiber", "bases": ["total"], "multi_only": False},
        {"id": "unique_countries", "label": "Besuchte Länder", "bases": ["total"], "multi_only": False},
        {"id": "punctuality", "label": "Pünktlichkeitsquote (%)", "bases": ["total"], "supports_threshold": True, "multi_only": False},
        {"id": "avg_arrival_delay", "label": "Ø Ankunftsverspätung (Min.)", "bases": ["total"], "multi_only": False},
        {"id": "total_delay_account", "label": "Verspätungs-Konto (Summe)", "bases": ["total"], "multi_only": False},
        {"id": "action_radius", "label": "Aktionsradius (km)", "bases": ["total"], "multi_only": False},
        {"id": "detour_factor", "label": "Umwegfaktor", "bases": ["total"], "multi_only": False},
        {"id": "tracking_gap", "label": "Tracking-Lücke (%)", "bases": ["total"], "multi_only": False},
        {"id": "points", "label": "Träwelling-Punkte (+ Likes)", "bases": ["total", "per_active_day", "per_trip"], "multi_only": False},
        {"id": "co2_saved", "label": "Geschätzte CO₂-Ersparnis vs. PKW", "bases": ["total", "per_active_day", "per_trip"], "multi_only": False},
        {"id": "avg_inter_stops", "label": "Ø Zwischenhalte pro Fahrt", "bases": ["total"], "multi_only": False},
        {"id": "night_owl_share", "label": "Nachteulen-Anteil (22–05 Uhr)", "bases": ["total"], "multi_only": False},
        {"id": "realtime_share", "label": "Echtzeitdaten-Quote (%)", "bases": ["total"], "multi_only": False},
        {"id": "shared_distance_km", "label": "Gemeinsam im Zug (km)", "bases": ["total"], "multi_only": True},
        {"id": "shared_trips_count", "label": "Gemeinsame Fahrten (Anzahl)", "bases": ["total"], "multi_only": True},
        {"id": "shared_duration", "label": "Gemeinsame Fahrzeit", "bases": ["total"], "multi_only": True},
        {"id": "common_stops_count", "label": "Gemeinsame Haltestellen", "bases": ["total"], "multi_only": True},
        {"id": "common_lines_count", "label": "Gemeinsame Linien", "bases": ["total"], "multi_only": True},
        {"id": "team_overlap_pct", "label": "Team-Überlappung (% km)", "bases": ["total"], "multi_only": True},
    ],
    "lists": [
        {"id": "top_lines", "label": "Top Linien", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_stops", "label": "Top Haltestellen", "bases": ["trips"], "supports_include_via": True, "multi_only": False},
        {"id": "top_operators", "label": "Top Betreiber", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_locos", "label": "Top Baureihen", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_vehicles", "label": "Top Fahrzeuge / Triebzüge", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_countries", "label": "Top Länder", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_cities", "label": "Top Städte", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_states", "label": "Top Bundesländer / Regionen", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_connections", "label": "Top Verbindungen", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_business", "label": "Fahrtgründe (Privat/Arbeitsweg/Geschäftlich)", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_tickets", "label": "Top Tickets", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "top_clients", "label": "Check-in-Clients", "bases": ["trips", "distance_km"], "multi_only": False},
        {"id": "common_stops", "label": "Gemeinsame Top-Haltestellen", "bases": ["trips"], "multi_only": True},
        {"id": "shared_lines", "label": "Gemeinsame Top-Linien", "bases": ["distance_km", "duration", "trips"], "multi_only": True},
        {"id": "user_leaderboard", "label": "Team-Ranking", "bases": ["distance_km", "duration", "trips"], "multi_only": True},
    ],
    "charts": [
        {"id": "auto", "label": "Auto (< 10 Monate = Wochentag, sonst Monat)"},
        {"id": "weekday", "label": "Wochentage (Mo–So)"},
        {"id": "monthly", "label": "Monate (Jan–Dez)"},
        {"id": "time_of_day", "label": "Tageszeiten (Nacht / Morgen / Mittag / …)"},
        {"id": "category_bars", "label": "Verkehrsmittel-Balken"},
    ],
    "chart_bases": [
        {"id": "distance_km", "label": "Strecke (km)"},
        {"id": "duration_h", "label": "Fahrzeit (Std.)"},
        {"id": "trips", "label": "Fahrten"},
        {"id": "avg_delay", "label": "Ø Verspätung (Min.)"},
        {"id": "points", "label": "Punkte"},
    ],
    "highlights": [
        {"id": "longest_trip_km", "label": "Längste Einzelfahrt (Strecke)", "bases": [], "multi_only": False},
        {"id": "longest_trip_duration", "label": "Zeitlich längste Einzelfahrt (Dauer)", "bases": [], "multi_only": False},
        {"id": "fastest_trip", "label": "Schnellste Einzelfahrt (km/h)", "bases": [], "multi_only": False},
        {"id": "busiest_day", "label": "Aktivster Tag", "bases": ["distance_km", "duration", "trips"], "multi_only": False},
        {"id": "max_delay_trip", "label": "Verspätungs-Rekord", "bases": [], "multi_only": False},
        {"id": "geo_extrema", "label": "Geografische Extrema (Nord / Süd)", "bases": [], "multi_only": False},
        {"id": "longest_shared_trip", "label": "Längste gemeinsame Fahrt", "bases": [], "multi_only": True},
        {"id": "most_common_hub", "label": "Häufigster Team-Treffpunkt", "bases": [], "multi_only": True},
    ],
    "gauges": [
        {"id": "punctuality_donut", "label": "Pünktlichkeits-Donut", "bases": [], "supports_threshold": True},
        {"id": "realtime_donut", "label": "Echtzeitdaten-Quote", "bases": []},
        {"id": "category_mix", "label": "Verkehrsmittel-Mix", "bases": ["distance_km", "duration", "trips"]},
        {"id": "business_mix", "label": "Fahrtgrund-Mix", "bases": ["distance_km", "duration", "trips"]},
    ],
    "map_color_modes": [
        {"id": "category", "label": "Nach Verkehrsmittel", "multi_only": False},
        {"id": "line_color", "label": "Nach Linienfarbe", "multi_only": False},
        {"id": "user", "label": "Nach User + Gemeinsam in Gold", "multi_only": True},
    ],
}

DEFAULT_DESIGN_SLOTS = {
    "bento_light": {
        "hero": {"metric": "distance_km", "basis": "total"},
        "kpi_1": {"metric": "trips", "basis": "total"},
        "kpi_2": {"metric": "duration", "basis": "total"},
        "chart_main": {"chart_type": "auto", "basis": "distance_km"},
        "gauge_left": {"metric": "punctuality_donut", "threshold": 6},
        "bars_right": {"metric": "category_mix", "basis": "distance_km"},
        "list_left": {"list_type": "top_stops", "basis": "trips", "include_via": False},
        "list_right": {"list_type": "top_locos", "basis": "distance_km"},
        "highlight_bottom": {"highlight_type": "longest_trip_km"},
    },
    "midnight_story": {
        "hero": {"metric": "distance_km", "basis": "total"},
        "kpi_1": {"metric": "trips", "basis": "total"},
        "kpi_2": {"metric": "duration", "basis": "total"},
        "kpi_3": {"metric": "unique_stops", "basis": "total"},
        "kpi_4": {"metric": "unique_lines", "basis": "total"},
        "cat_mix": {"metric": "category_mix", "basis": "distance_km"},
        "list_left": {"list_type": "top_lines", "basis": "distance_km"},
        "list_right": {"list_type": "top_stops", "basis": "trips"},
        "highlight_bottom": {"highlight_type": "longest_trip_km"},
    },
    "bahnhofstafel": {
        "row_1": {"metric": "distance_km", "basis": "total"},
        "row_2": {"metric": "trips", "basis": "total"},
        "row_3": {"list_type": "top_lines", "basis": "distance_km"},
        "row_4": {"list_type": "top_stops", "basis": "trips"},
        "row_5": {"list_type": "top_operators", "basis": "distance_km"},
        "row_6": {"list_type": "top_locos", "basis": "distance_km"},
        "row_7": {"metric": "punctuality", "threshold": 6},
        "highlight_ticker": {"highlight_type": "longest_trip_km"},
    },
    "fahrkarte": {
        "hero": {"metric": "distance_km", "basis": "total"},
        "meta_1": {"metric": "trips", "basis": "total"},
        "meta_2": {"metric": "duration", "basis": "total"},
        "meta_3": {"metric": "unique_stops", "basis": "total"},
        "meta_4": {"metric": "points", "basis": "total"},
        "meta_5": {"metric": "punctuality", "threshold": 6},
        "meta_6": {"metric": "detour_factor", "basis": "total"},
        "stamps": {"list_type": "top_countries", "basis": "trips"},
        "chart_main": {"chart_type": "auto", "basis": "distance_km"},
        "highlight_bottom": {"highlight_type": "longest_trip_km"},
    },
    "map_poster": {
        "map_canvas": {"color_mode": "category", "show_labels": True},
        "kpi_1": {"metric": "distance_km", "basis": "total"},
        "kpi_2": {"metric": "duration", "basis": "total"},
        "kpi_3": {"metric": "trips", "basis": "total"},
        "kpi_4": {"metric": "unique_stops", "basis": "total"},
        "highlight_footer": {"highlight_type": "longest_trip_km"},
    },
    "versus_battle": {
        "vs_row_1": {"metric": "distance_km", "basis": "total"},
        "vs_row_2": {"metric": "trips", "basis": "total"},
        "vs_row_3": {"metric": "duration", "basis": "total"},
        "vs_row_4": {"metric": "unique_stops", "basis": "total"},
        "vs_row_5": {"metric": "avg_speed", "basis": "total"},
        "vs_row_6": {"metric": "punctuality", "threshold": 6},
        "highlight_shared": {"highlight_type": "longest_shared_trip"},
    },
    "team_map_poster": {
        "map_canvas": {"color_mode": "user", "show_labels": True},
        "shared_kpi": {"metric": "shared_distance_km", "basis": "total"},
        "team_summary": {"metric": "distance_km", "basis": "total"},
        "highlight_footer": {"highlight_type": "longest_shared_trip"},
    },
    "zugverband_tafel": {
        "syn_row_1": {"metric": "shared_distance_km", "basis": "total"},
        "syn_row_2": {"metric": "distance_km", "basis": "total"},
        "syn_row_3": {"list_type": "common_stops", "basis": "trips"},
        "syn_row_4": {"list_type": "shared_lines", "basis": "distance_km"},
        "highlight_ticker": {"highlight_type": "longest_shared_trip"},
    },
    "gruppenkarte": {
        "hero_left": {"metric": "distance_km", "basis": "total"},
        "hero_right": {"metric": "shared_distance_km", "basis": "total"},
        "chart_main": {"chart_type": "auto", "basis": "distance_km"},
        "highlight_bottom": {"highlight_type": "longest_shared_trip"},
    },
    "bento_team_light": {
        "hero": {"metric": "distance_km", "basis": "total"},
        "highlight_shared": {"highlight_type": "longest_shared_trip"},
        "chart_main": {"chart_type": "auto", "basis": "distance_km"},
        "list_left": {"list_type": "common_stops", "basis": "trips"},
        "list_right": {"list_type": "shared_lines", "basis": "distance_km"},
    },
}


def get_default_recap_settings(username: str = "") -> dict:
    cur_year = datetime.now().year
    return {
        "last_state": {
            "users": [username] if username else [],
            "design_single": "bento_light",
            "design_multi": "bento_team_light",
            "date_preset": "year_cur",
            "start_date": f"{cur_year}-01-01",
            "end_date": f"{cur_year}-12-31",
            "include_via_stops": False,
            "hide_home_stops": False,
            "hide_username": False,
            "custom_display_name": "",
            "custom_subtitle": "",
        },
        "design_slots": json.loads(json.dumps(DEFAULT_DESIGN_SLOTS)),
    }


def _merge_recap_settings(parsed: dict, username: str = "") -> dict:
    defaults = get_default_recap_settings(username)
    if not isinstance(parsed, dict):
        return defaults
    last_in = parsed.get("last_state") if isinstance(parsed.get("last_state"), dict) else {}
    last_out = dict(defaults["last_state"])
    for k in last_out:
        if k in last_in:
            last_out[k] = last_in[k]
    if not isinstance(last_out.get("users"), list) or not last_out["users"]:
        last_out["users"] = [username] if username else []
    else:
        last_out["users"] = [str(u).strip() for u in last_out["users"] if str(u).strip()][:4]

    if last_out.get("design_single") not in RECAP_DESIGNS or RECAP_DESIGNS[last_out["design_single"]]["mode"] != "single":
        last_out["design_single"] = "bento_light"
    if last_out.get("design_multi") not in RECAP_DESIGNS or RECAP_DESIGNS[last_out["design_multi"]]["mode"] != "multi":
        last_out["design_multi"] = "bento_team_light"

    slots_in = parsed.get("design_slots") if isinstance(parsed.get("design_slots"), dict) else {}
    slots_out = json.loads(json.dumps(DEFAULT_DESIGN_SLOTS))
    for did, d_slots in slots_in.items():
        if did in slots_out and isinstance(d_slots, dict):
            for sid, scfg in d_slots.items():
                if isinstance(scfg, dict):
                    slots_out[did][sid] = scfg
    return {"last_state": last_out, "design_slots": slots_out}


def get_user_recap_settings(conn: sqlite3.Connection, username: str) -> dict:
    if not username:
        return get_default_recap_settings("")
    cursor = conn.cursor()
    try:
        cursor.execute("SELECT recap_settings FROM user_login_data WHERE owner = ?", (username,))
        row = cursor.fetchone()
    except sqlite3.OperationalError:
        return get_default_recap_settings(username)
    if row and row[0]:
        try:
            parsed = json.loads(row[0])
            return _merge_recap_settings(parsed, username)
        except Exception:
            pass
    return get_default_recap_settings(username)


def save_user_recap_settings(conn: sqlite3.Connection, username: str, settings_dict: dict) -> dict:
    merged = _merge_recap_settings(settings_dict, username)
    cursor = conn.cursor()
    settings_json = json.dumps(merged, ensure_ascii=True)
    cursor.execute(
        """INSERT INTO user_login_data (owner, recap_settings, last_updated)
           VALUES (?, ?, ?)
           ON CONFLICT(owner) DO UPDATE SET
               recap_settings = excluded.recap_settings""",
        (username, settings_json, datetime.now().isoformat()),
    )
    conn.commit()
    return merged


_RECAP_DATASET_CACHE: dict[tuple, tuple[float, dict]] = {}
_RECAP_DATASET_CACHE_LOCK = threading.Lock()
_RECAP_SPEED_LIMITS = {
    "Fernverkehr": 350.0,
    "Regionalzug": 250.0,
    "S-Bahn": 160.0,
    "U-Bahn": 120.0,
    "Tram": 100.0,
    "Bus": 130.0,
    "Fähre": 100.0,
    "Taxi": 200.0,
    "Igitt ein Flugzeug": 1200.0,
}
_RECAP_BUSINESS_LABELS = {0: "Privat", 1: "Geschäftlich", 2: "Arbeitsweg"}
_RECAP_BUSINESS_MAP = {
    "0": "Privat",
    "1": "Geschäftlich",
    "2": "Arbeitsweg",
    "privat": "Privat",
    "private": "Privat",
    "geschäftlich": "Geschäftlich",
    "geschaeftlich": "Geschäftlich",
    "business": "Geschäftlich",
    "arbeitsweg": "Arbeitsweg",
    "commute": "Arbeitsweg",
}
_RECAP_BUSINESS_COLORS = {"Privat": "#0055A4", "Geschäftlich": "#6F42C1", "Arbeitsweg": "#10B981"}


def _recap_business_label(val) -> str:
    if val is None or val == "":
        return "Privat"
    key = str(val).strip().lower()
    return _RECAP_BUSINESS_MAP.get(key, "Privat")


def _recap_clean_text(val) -> str:
    if val is None:
        return ""
    cleaned = re.sub(r"[\U00010000-\U0010FFFF]", "", str(val))
    cleaned = cleaned.replace("\u200d", "").replace("\ufe0f", "")
    return re.sub(r"\s+", " ", cleaned).strip()


def _recap_de_date(iso_str: str) -> str:
    try:
        return datetime.strptime(str(iso_str)[:10], "%Y-%m-%d").strftime("%d.%m.%Y")
    except Exception:
        return str(iso_str or "")


_RECAP_MONTH_NAMES_DE = (
    "Januar", "Februar", "März", "April", "Mai", "Juni",
    "Juli", "August", "September", "Oktober", "November", "Dezember",
)


def _recap_exact_month_label(start_date: str, end_date: str) -> str | None:
    if not start_date or not end_date:
        return None
    try:
        import calendar
        sd = datetime.strptime(str(start_date)[:10], "%Y-%m-%d")
        ed = datetime.strptime(str(end_date)[:10], "%Y-%m-%d")
    except Exception:
        return None
    if sd.year == ed.year and sd.month == ed.month and sd.day == 1:
        last_day = calendar.monthrange(sd.year, sd.month)[1]
        if ed.day == last_day:
            return f"{_RECAP_MONTH_NAMES_DE[sd.month - 1]} {sd.year}"
    return None


def _recap_calc_effective_months(start_date: str, end_date: str, min_d: str, max_d: str) -> int:
    s_iso = (start_date or min_d or "")[:10]
    e_iso = (end_date or max_d or "")[:10]
    try:
        sd = datetime.strptime(s_iso, "%Y-%m-%d")
        ed = datetime.strptime(e_iso, "%Y-%m-%d")
        if ed < sd:
            sd, ed = ed, sd
        return max(1, (ed.year - sd.year) * 12 + (ed.month - sd.month) + 1)
    except Exception:
        return 12


def _recap_parse_local_dt(ts_str: str, tz_name: str | None = None) -> datetime | None:
    if not ts_str:
        return None
    try:
        dt = datetime.fromisoformat(str(ts_str).replace("Z", "+00:00"))
        target_tz = ZoneInfo(tz_name) if tz_name else ZoneInfo("Europe/Berlin")
        if dt.tzinfo is None:
            return dt.replace(tzinfo=target_tz)
        return dt.astimezone(target_tz)
    except Exception:
        try:
            dt = datetime.fromisoformat(str(ts_str).replace("Z", "+00:00"))
            return dt.astimezone(ZoneInfo("Europe/Berlin")) if dt.tzinfo else dt
        except Exception:
            return None


def _recap_haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2.0 * r * math.atan2(math.sqrt(a), math.sqrt(max(0.0, 1.0 - a)))


def _recap_compute_action_radius(hub_pts: list[tuple[float, float, int]]) -> float:
    if len(hub_pts) <= 1:
        return 0.0
    h_lat, h_lon, _ = hub_pts[0]
    rel_sum = 0.0
    v_sum = 0
    for lat, lon, cnt in hub_pts[1:]:
        d_m = _recap_haversine_km(h_lat, h_lon, lat, lon) * 1000.0
        rel_sum += cnt * math.sqrt(d_m) / 1000.0
        v_sum += cnt
    if v_sum <= 0:
        return 0.0
    r_val = rel_sum / v_sum
    return round((r_val ** 2) * 1000.0, 1)


def _recap_agg_user_stats(
    rows: list[sqlite3.Row],
    stop_direct: list[tuple[int, str, float | None, float | None, str, str, int]],
    stop_via_count: int,
    include_countries_set: set[str],
    include_cities_set: set[str],
) -> dict:
    total_trips = len(rows)
    total_dist_m = 0.0
    total_straight_m = 0.0
    total_dur_min = 0
    total_pts = 0
    total_likes = 0
    total_inter_stops = 0
    tracking_gap_m = 0.0
    rt_cnt = 0
    delay_sum = 0.0
    pos_delay_sum = 0.0
    p_le0 = p_lt3 = p_lt6 = p_lt15 = 0
    b_early = b_ontime = b_le3 = b_le6 = b_le15 = b_le60 = b_gt60 = 0
    night_owl_cnt = 0
    lines_set: set[str] = set()
    ops_set: set[str] = set()
    days_set: set[str] = set()
    cat_agg: dict[str, dict] = defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0})
    biz_agg: dict[str, dict] = defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0})
    line_agg: dict[str, dict] = defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0, "color": None})
    op_agg: dict[str, dict] = defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0})
    loco_agg: dict[str, dict] = defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0})

    for r in rows:
        dist_m = float(r["distance"] or 0.0)
        straight_m = float(r["distanceStraightLine"] or 0.0)
        dur = int(r["durationReal"] or 0)
        total_dist_m += dist_m
        total_straight_m += straight_m
        total_dur_min += dur
        total_pts += int(r["points"] or 0)
        total_likes += int(r["likes"] or 0)
        total_inter_stops += int(r["interStopsNumber"] or 0)
        tracking_gap_m += max(0.0, float(r["distanceToPrevJourney"] or 0.0))

        op = _recap_clean_text(r["operatorName"])
        ln = _recap_clean_text(r["lineName"]) or "Unbekannt"
        cat = _recap_clean_text(r["category"]) or "Sonstige"
        lines_set.add(f"{op}||{ln}")
        if op and op != "Unknown Operator":
            ops_set.add(op)
            op_agg[op]["km"] += dist_m / 1000.0
            op_agg[op]["duration_min"] += dur
            op_agg[op]["trips"] += 1

        line_agg[ln]["km"] += dist_m / 1000.0
        line_agg[ln]["duration_min"] += dur
        line_agg[ln]["trips"] += 1
        if not line_agg[ln]["color"] and r["routeColor"]:
            line_agg[ln]["color"] = str(r["routeColor"]).strip()

        lc = _recap_clean_text(r["locomotiveClass"])
        if lc and lc != "N/A":
            loco_agg[lc]["km"] += dist_m / 1000.0
            loco_agg[lc]["duration_min"] += dur
            loco_agg[lc]["trips"] += 1

        cat_agg[cat]["km"] += dist_m / 1000.0
        cat_agg[cat]["duration_min"] += dur
        cat_agg[cat]["trips"] += 1

        b_lbl = _recap_business_label(r["business"])
        biz_agg[b_lbl]["km"] += dist_m / 1000.0
        biz_agg[b_lbl]["duration_min"] += dur
        biz_agg[b_lbl]["trips"] += 1

        dep_iso = r["departureFinal"] or r["departurePlanned"] or ""
        if dep_iso:
            days_set.add(str(dep_iso)[:10])
        loc_dt = _recap_parse_local_dt(dep_iso, r["otz"])
        if loc_dt and (loc_dt.hour >= 22 or loc_dt.hour < 5):
            night_owl_cnt += 1

        if int(r["realtimeAvailability"] or 0) == 1:
            rt_cnt += 1
            ad = float(r["arrivalDelay"] or 0.0)
            delay_sum += ad
            if ad > 0:
                pos_delay_sum += ad
            if ad <= 0:
                p_le0 += 1
            if ad < 3:
                p_lt3 += 1
            if ad < 6:
                p_lt6 += 1
            if ad < 15:
                p_lt15 += 1

            if ad < 0:
                b_early += 1
            elif ad == 0:
                b_ontime += 1
            elif ad <= 3:
                b_le3 += 1
            elif ad <= 6:
                b_le6 += 1
            elif ad <= 15:
                b_le15 += 1
            elif ad <= 60:
                b_le60 += 1
            else:
                b_gt60 += 1

    dist_km = total_dist_m / 1000.0
    straight_km = total_straight_m / 1000.0
    avg_speed = (dist_km / (total_dur_min / 60.0)) if total_dur_min > 0 else 0.0
    detour = (dist_km / straight_km) if straight_km > 0 else 1.0
    tracking_gap_km = tracking_gap_m / 1000.0
    tracking_gap_pct = (100.0 * tracking_gap_km / dist_km) if dist_km > 0 else 0.0
    rt_pct = (100.0 * rt_cnt / total_trips) if total_trips > 0 else 0.0
    avg_delay = (delay_sum / rt_cnt) if rt_cnt > 0 else 0.0
    p_map = {
        "0": (100.0 * p_le0 / rt_cnt) if rt_cnt > 0 else 0.0,
        "3": (100.0 * p_lt3 / rt_cnt) if rt_cnt > 0 else 0.0,
        "6": (100.0 * p_lt6 / rt_cnt) if rt_cnt > 0 else 0.0,
        "15": (100.0 * p_lt15 / rt_cnt) if rt_cnt > 0 else 0.0,
    }
    punctuality_buckets = [
        {"id": "early", "label": "Verfrüht", "count": b_early, "pct": round((100.0 * b_early / rt_cnt) if rt_cnt > 0 else 0.0, 4), "color": "#06B6D4"},
        {"id": "ontime", "label": "Pünktlich", "count": b_ontime, "pct": round((100.0 * b_ontime / rt_cnt) if rt_cnt > 0 else 0.0, 4), "color": "#16A34A"},
        {"id": "le3", "label": "<= 3 min", "count": b_le3, "pct": round((100.0 * b_le3 / rt_cnt) if rt_cnt > 0 else 0.0, 4), "color": "#84CC16"},
        {"id": "le6", "label": "<= 6 min", "count": b_le6, "pct": round((100.0 * b_le6 / rt_cnt) if rt_cnt > 0 else 0.0, 4), "color": "#EAB308"},
        {"id": "le15", "label": "<= 15 min", "count": b_le15, "pct": round((100.0 * b_le15 / rt_cnt) if rt_cnt > 0 else 0.0, 4), "color": "#F97316"},
        {"id": "le60", "label": "<= 60 min", "count": b_le60, "pct": round((100.0 * b_le60 / rt_cnt) if rt_cnt > 0 else 0.0, 4), "color": "#EF4444"},
        {"id": "gt60", "label": "> 60 min", "count": b_gt60, "pct": round((100.0 * b_gt60 / rt_cnt) if rt_cnt > 0 else 0.0, 4), "color": "#9333EA"},
    ]
    eco_km = sum(v["km"] for k, v in cat_agg.items() if k not in ("Igitt ein Flugzeug", "Taxi"))
    co2_saved_kg = eco_km * 0.120

    hub_pts = [(lat, lon, cnt) for _, _, lat, lon, _, _, cnt in stop_direct if lat is not None and lon is not None]
    action_radius = _recap_compute_action_radius(hub_pts)

    top_line_item = max(line_agg.items(), key=lambda kv: kv[1]["km"], default=None)
    top_op_item = max(op_agg.items(), key=lambda kv: kv[1]["km"], default=None)
    top_loco_item = max(loco_agg.items(), key=lambda kv: kv[1]["km"], default=None)
    top_stop_item = stop_direct[0] if stop_direct else None

    cats_list = sorted(
        [{"name": k, "km": round(v["km"], 1), "duration_min": v["duration_min"], "trips": v["trips"]} for k, v in cat_agg.items()],
        key=lambda x: x["km"],
        reverse=True,
    )
    biz_list = sorted(
        [{"name": k, "km": round(v["km"], 1), "duration_min": v["duration_min"], "trips": v["trips"], "color": _RECAP_BUSINESS_COLORS.get(k, "#64748B")} for k, v in biz_agg.items()],
        key=lambda x: x["km"],
        reverse=True,
    )

    return {
        "total_trips": total_trips,
        "total_distance_km": round(dist_km, 2),
        "straight_line_km": round(straight_km, 2),
        "total_duration_min": total_dur_min,
        "avg_speed_kmh": round(avg_speed, 2),
        "detour_factor": round(detour, 2),
        "unique_stops": len(stop_direct),
        "unique_stops_via": int(stop_via_count),
        "unique_lines": len(lines_set),
        "unique_operators": len(ops_set),
        "unique_countries": len(include_countries_set),
        "unique_cities": len(include_cities_set),
        "active_days": len(days_set),
        "total_points": total_pts,
        "total_likes": total_likes,
        "realtime_count": rt_cnt,
        "realtime_pct": round(rt_pct, 2),
        "avg_arrival_delay": round(avg_delay, 2),
        "total_positive_delay_min": int(round(pos_delay_sum)),
        "punctuality_by_threshold": p_map,
        "punctuality_buckets": punctuality_buckets,
        "punctual_under_6_pct": round(p_map["6"], 2),
        "action_radius_km": action_radius,
        "tracking_gap_km": round(tracking_gap_km, 1),
        "tracking_gap_pct": round(tracking_gap_pct, 2),
        "co2_saved_kg": round(co2_saved_kg, 1),
        "avg_inter_stops": round((total_inter_stops / total_trips) if total_trips > 0 else 0.0, 2),
        "night_owl_count": night_owl_cnt,
        "night_owl_pct": round((100.0 * night_owl_cnt / total_trips) if total_trips > 0 else 0.0, 2),
        "top_line": (top_line_item[0], round(top_line_item[1]["km"], 1), top_line_item[1]["trips"]) if top_line_item else ("-", 0.0, 0),
        "top_stop": (top_stop_item[1], top_stop_item[6]) if top_stop_item else ("-", 0),
        "top_operator": (top_op_item[0], round(top_op_item[1]["km"], 1)) if top_op_item else ("-", 0.0),
        "top_loco": (top_loco_item[0], round(top_loco_item[1]["km"], 1)) if top_loco_item else ("-", 0.0),
        "categories": cats_list,
        "business_mix": biz_list,
    }


def build_recap_dataset(
    conn: sqlite3.Connection,
    creator: str,
    usernames: list[str] | tuple[str, ...],
    start_date: str = "",
    end_date: str = "",
    config: dict | None = None,
) -> dict:
    """Erstellt ein vollständiges, streng sichtbarkeitsgefiltertes Recap-Dataset für 1 bis max. 4 User."""
    clean_users = list(dict.fromkeys(str(u).strip() for u in (usernames or []) if str(u).strip()))
    if not clean_users:
        clean_users = [creator]
    if len(clean_users) > 4:
        raise ValueError("Maximal 4 User pro Recap erlaubt.")

    with user_auth_context_from_db(conn, creator):
        try:
            dv_row = conn.execute("PRAGMA data_version").fetchone()
            data_ver = dv_row[0] if dv_row else 0
        except Exception:
            data_ver = 0
        cache_key = (
            id(conn),
            conn.total_changes,
            data_ver,
            creator,
            tuple(clean_users),
            start_date or "",
            end_date or "",
            frozenset(get_followed_users()),
            frozenset(get_trusted_users()),
        )
        now_ts = time()
        with _RECAP_DATASET_CACHE_LOCK:
            cached = _RECAP_DATASET_CACHE.get(cache_key)
            if cached and (now_ts - cached[0]) < 60.0:
                return cached[1]

        prev_factory = conn.row_factory
        conn.row_factory = sqlite3.Row
        try:
            cur = conn.cursor()
            params, where_sql = params_and_date_query(clean_users, start_date, end_date, "j")

            cur.execute(f"""
                SELECT
                    j.statusId, j.username, j.tripId, j.business, j.likes, j.category,
                    j.lineName, j.routeColor, j.distance, j.distanceStraightLine,
                    j.distanceToPrevJourney, j.departureDelay, j.arrivalDelay,
                    j.durationReal, j.points, j.departurePlanned, j.departureFinal,
                    j.arrivalPlanned, j.arrivalFinal, j.realtimeAvailability,
                    j.originId, j.destinationId, j.interStopsNumber,
                    j.operatorName, j.clientName, j.locomotiveClass, j.vehicleNumber,
                    j.travelClass, j.ticket,
                    o.stopName AS originName, o.latitude AS olat, o.longitude AS olon, o.timezone AS otz,
                    o.countryName AS oCountry, o.countryCode AS oCode, o.city AS oCity, o.admin1State AS oState,
                    d.stopName AS destName, d.latitude AS dlat, d.longitude AS dlon,
                    d.countryName AS dCountry, d.countryCode AS dCode, d.city AS dCity, d.admin1State AS dState
                FROM journeys j
                LEFT JOIN stops o ON j.originId = o.id
                LEFT JOIN stops d ON j.destinationId = d.id
                {where_sql}
            """, params)
            all_rows = cur.fetchall()

            # Haltestellen (Direkt + inkl. Via) über bestehende sichtbarkeitsgefilterte CTE
            stop_params, stop_where = params_and_date_query(clean_users, start_date, end_date, "")
            cte_sql = _build_stop_visits_cte(stop_where, include_inter=True, include_username=True)
            cur.execute(f"""
                {cte_sql}
                SELECT v.username, v.is_via, s.id, s.stopName, s.latitude, s.longitude,
                       s.countryName, s.countryCode, s.city, s.admin1State, COUNT(*) AS cnt
                FROM all_visits v
                JOIN stops s ON v.stopId = s.id
                GROUP BY s.id, v.username, v.is_via
            """, stop_params)
            stop_visit_rows = cur.fetchall()

            # Gemeinsame Fahrten (Filter zwingend VOR GROUP BY!)
            shared_rows = []
            shared_trip_ids: set[int] = set()
            longest_shared_trip: dict = {}
            if len(clean_users) >= 2:
                cur.execute(f"""
                    SELECT j.tripId,
                           MAX(j.lineName) AS lineName,
                           MAX(j.routeColor) AS routeColor,
                           MAX(j.category) AS category,
                           MIN(j.distance) / 1000.0 AS shared_km,
                           MIN(j.durationReal) AS shared_dur,
                           MIN(date(COALESCE(j.departureFinal, j.departurePlanned))) AS dt,
                           GROUP_CONCAT(DISTINCT j.username) AS participants
                    FROM journeys j
                    {where_sql} AND j.tripId IS NOT NULL
                    GROUP BY j.tripId
                    HAVING COUNT(DISTINCT j.username) >= 2
                    ORDER BY shared_km DESC
                """, params)
                shared_rows = cur.fetchall()
                shared_trip_ids = {r["tripId"] for r in shared_rows}
                if shared_rows:
                    top_sh = shared_rows[0]
                    cur.execute(f"""
                        SELECT j.lineName, j.distance / 1000.0 AS km, j.durationReal,
                               date(COALESCE(j.departureFinal, j.departurePlanned)) AS dt,
                               o.stopName AS origin_name, d.stopName AS dest_name
                        FROM journeys j
                        LEFT JOIN stops o ON j.originId = o.id
                        LEFT JOIN stops d ON j.destinationId = d.id
                        {where_sql} AND j.tripId = ?
                        ORDER BY j.distance ASC
                        LIMIT 1
                    """, params + [top_sh["tripId"]])
                    seg = cur.fetchone()
                    longest_shared_trip = {
                        "line": _recap_clean_text(seg["lineName"] if seg else top_sh["lineName"]),
                        "origin": _recap_clean_text(seg["origin_name"]) if seg else "-",
                        "dest": _recap_clean_text(seg["dest_name"]) if seg else "-",
                        "km": round(float(top_sh["shared_km"] or 0.0), 1),
                        "duration_min": int(top_sh["shared_dur"] or 0),
                        "date": _recap_de_date(top_sh["dt"] or ""),
                        "users": [u.strip() for u in (top_sh["participants"] or "").split(",") if u.strip()],
                    }

            # Polylines (streng sichtbarkeitsgefiltert über journeys j)
            cur.execute(f"""
                SELECT j.username, j.tripId, j.category, j.routeColor, p.geometry,
                       o.latitude AS olat, o.longitude AS olon,
                       d.latitude AS dlat, d.longitude AS dlon
                FROM journeys j
                LEFT JOIN polylines p ON j.statusId = p.statusId
                LEFT JOIN stops o ON j.originId = o.id
                LEFT JOIN stops d ON j.destinationId = d.id
                {where_sql} AND j.distance > 0
            """, params)
            poly_rows = cur.fetchall()
        finally:
            conn.row_factory = prev_factory

        # Stop-Aggregationen (gesamt & pro User, direkt & inkl. Via)
        rows_by_user: dict[str, list[sqlite3.Row]] = defaultdict(list)
        min_trip_d, max_trip_d = "", ""
        for r in all_rows:
            rows_by_user[r["username"]].append(r)
            d_str = str(r["departureFinal"] or r["departurePlanned"] or "")[:10]
            if d_str:
                if not min_trip_d or d_str < min_trip_d:
                    min_trip_d = d_str
                if not max_trip_d or d_str > max_trip_d:
                    max_trip_d = d_str

        effective_months = _recap_calc_effective_months(start_date, end_date, min_trip_d, max_trip_d)
        resolved_chart_type = "weekday" if effective_months < 10 else "monthly"

        eff_min_d = start_date[:10] if start_date else min_trip_d
        eff_max_d = end_date[:10] if end_date else max_trip_d
        date_range_str = f"{_recap_de_date(eff_min_d)} – {_recap_de_date(eff_max_d)}" if (eff_min_d and eff_max_d) else "Gesamter Zeitraum"
        exact_month_lbl = _recap_exact_month_label(start_date, end_date)
        if len(clean_users) >= 2:
            if exact_month_lbl:
                period_label = f"Team Recap {exact_month_lbl}"
            elif start_date and end_date and start_date[:4] == end_date[:4] and start_date.endswith("-01-01") and end_date.endswith("-12-31"):
                period_label = f"TEAM RECAP {start_date[:4]}"
            elif start_date or end_date:
                period_label = "TEAM RECAP"
            else:
                period_label = "ALL-TIME TEAM RECAP"
        else:
            if exact_month_lbl:
                period_label = f"Recap {exact_month_lbl}"
            elif start_date and end_date and start_date[:4] == end_date[:4] and start_date.endswith("-01-01") and end_date.endswith("-12-31"):
                period_label = f"RECAP {start_date[:4]}"
            elif start_date or end_date:
                period_label = "RECAP"
            else:
                period_label = "ALL-TIME RECAP"

        # Stop-Strukturen aufbauen
        stop_meta: dict[int, dict] = {}
        stop_direct_by_user: dict[str, dict[int, int]] = defaultdict(lambda: defaultdict(int))
        stop_via_by_user: dict[str, set[int]] = defaultdict(set)
        stop_direct_total: dict[int, int] = defaultdict(int)
        stop_via_total: dict[int, int] = defaultdict(int)
        countries_by_user: dict[str, set[str]] = defaultdict(set)
        cities_by_user: dict[str, set[str]] = defaultdict(set)
        all_countries_set: set[str] = set()
        all_cities_set: set[str] = set()

        for sv in stop_visit_rows:
            sid = int(sv["id"])
            uname = sv["username"]
            cnt = int(sv["cnt"] or 0)
            is_via = int(sv["is_via"] or 0)
            if sid not in stop_meta:
                try:
                    lat_f = float(sv["latitude"]) if sv["latitude"] not in (None, "") else None
                    lon_f = float(sv["longitude"]) if sv["longitude"] not in (None, "") else None
                except (TypeError, ValueError):
                    lat_f, lon_f = None, None
                stop_meta[sid] = {
                    "id": sid,
                    "name": _recap_clean_text(sv["stopName"]),
                    "lat": lat_f,
                    "lon": lon_f,
                    "country": _recap_clean_text(sv["countryName"]),
                    "code": _recap_clean_text(sv["countryCode"]) or "??",
                    "city": _recap_clean_text(sv["city"]),
                    "state": _recap_clean_text(sv["admin1State"]),
                }
            stop_via_by_user[uname].add(sid)
            stop_via_total[sid] += cnt
            if is_via == 0:
                stop_direct_by_user[uname][sid] += cnt
                stop_direct_total[sid] += cnt
                cc = stop_meta[sid]["country"] or stop_meta[sid]["code"]
                if cc and cc != "??":
                    countries_by_user[uname].add(cc)
                    all_countries_set.add(cc)
                if stop_meta[sid]["city"]:
                    cities_by_user[uname].add(stop_meta[sid]["city"])
                    all_cities_set.add(stop_meta[sid]["city"])

        def _stop_list_for(user_map: dict[int, int]) -> list[tuple[int, str, float | None, float | None, str, str, int]]:
            out = []
            for sid, cnt in sorted(user_map.items(), key=lambda kv: kv[1], reverse=True):
                m = stop_meta[sid]
                out.append((sid, m["name"], m["lat"], m["lon"], m["country"], m["code"], cnt))
            return out

        palette_dark = ["#38BDF8", "#F97316", "#10B981", "#A855F7"]
        palette_light = ["#004488", "#E63900", "#0D9488", "#7C3AED"]
        users_out = []
        for idx, uname in enumerate(clean_users):
            u_rows = rows_by_user.get(uname, [])
            u_stops_dir = _stop_list_for(stop_direct_by_user.get(uname, {}))
            u_stats = _recap_agg_user_stats(
                u_rows,
                u_stops_dir,
                len(stop_via_by_user.get(uname, set())),
                countries_by_user.get(uname, set()),
                cities_by_user.get(uname, set()),
            )
            users_out.append({
                "username": uname,
                "color_dark": palette_dark[idx % 4],
                "color_light": palette_light[idx % 4],
                "stats": u_stats,
            })

        comb_stops_dir = _stop_list_for(stop_direct_total)
        combined_stats = _recap_agg_user_stats(
            all_rows,
            comb_stops_dir,
            len(stop_via_total),
            all_countries_set,
            all_cities_set,
        )

        # Gemeinsame Haltestellen & Linien
        common_stops_list = []
        hub_points_out = []
        for sid, m in stop_meta.items():
            u_counts = {uname: stop_direct_by_user[uname][sid] for uname in clean_users if stop_direct_by_user[uname].get(sid, 0) > 0}
            tot_v = sum(u_counts.values())
            if tot_v <= 0:
                continue
            if len(u_counts) >= 2:
                common_stops_list.append({"name": m["name"], "user_counts": u_counts, "total": tot_v})
            if m["lat"] is not None and m["lon"] is not None:
                hub_points_out.append({
                    "lat": m["lat"],
                    "lon": m["lon"],
                    "visits": tot_v,
                    "name": m["name"],
                    "users": list(u_counts.keys()),
                })
        common_stops_list.sort(key=lambda x: x["total"], reverse=True)
        hub_points_out.sort(key=lambda x: (len(x["users"]) >= 2, x["visits"]), reverse=True)

        lines_users_map: dict[str, set[str]] = defaultdict(set)
        for r in all_rows:
            if r["lineName"]:
                lines_users_map[_recap_clean_text(r["lineName"])].add(r["username"])
        common_lines_count = sum(1 for us in lines_users_map.values() if len(us) >= 2)

        shared_line_agg: dict[str, dict] = defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0, "color": None})
        shared_dist_km = 0.0
        shared_dur_min = 0
        for r in shared_rows:
            skm = float(r["shared_km"] or 0.0)
            sdur = int(r["shared_dur"] or 0)
            shared_dist_km += skm
            shared_dur_min += sdur
            ln = _recap_clean_text(r["lineName"]) or "Unbekannt"
            shared_line_agg[ln]["km"] += skm
            shared_line_agg[ln]["duration_min"] += sdur
            shared_line_agg[ln]["trips"] += 1
            if not shared_line_agg[ln]["color"] and r["routeColor"]:
                shared_line_agg[ln]["color"] = str(r["routeColor"]).strip()

        top_shared_lines = sorted(
            [{"name": k, **v} for k, v in shared_line_agg.items()],
            key=lambda x: (x["km"], x["trips"]),
            reverse=True,
        )
        comb_dist = float(combined_stats.get("total_distance_km") or 0.0)
        team_overlap_pct = (100.0 * (shared_dist_km * 2.0) / comb_dist) if comb_dist > 0 else 0.0
        team_overlap_pct = min(100.0, team_overlap_pct)

        multi_out = {
            "shared_trips_count": len(shared_rows),
            "shared_distance_km": round(shared_dist_km, 1),
            "shared_duration_min": shared_dur_min,
            "common_stops_count": len(common_stops_list),
            "common_lines_count": common_lines_count,
            "combined_unique_stops": len(stop_direct_total),
            "team_overlap_pct": round(team_overlap_pct, 1),
            "top_common_stops": common_stops_list[:10],
            "top_shared_lines": top_shared_lines[:10],
            "longest_shared_trip": longest_shared_trip,
        }

        # Globale Top-Listen & Highlights aufbauen
        agg_lists: dict[str, dict[str, dict]] = {
            k: defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0, "color": None, "code": "", "sub": ""})
            for k in (
                "top_lines", "top_operators", "top_locos", "top_vehicles",
                "top_countries", "top_cities", "top_states", "top_connections",
                "top_business", "top_tickets", "top_clients",
            )
        }
        day_agg: dict[str, dict] = defaultdict(lambda: {"km": 0.0, "duration_min": 0, "trips": 0})
        longest_km_row = None
        longest_dur_row = None
        fastest_row = None
        fastest_spd = -1.0
        max_delay_row = None
        max_delay_val = -999999.0

        # Chart-Akkumulatoren pro User
        weekday_labels = ["Mo", "Di", "Mi", "Do", "Fr", "Sa", "So"]
        tod_labels = ["Nacht", "Morgen", "Mittag", "Nachm.", "Abend", "Spät"]
        month_short = ["Jan", "Feb", "Mär", "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez"]

        ym_keys_set: set[str] = set()
        for r in all_rows:
            dep_iso = r["departureFinal"] or r["departurePlanned"] or ""
            if len(str(dep_iso)) >= 7:
                ym_keys_set.add(str(dep_iso)[:7])
        if start_date and end_date and start_date[:4] == end_date[:4]:
            yr = start_date[:4]
            target_yms = [f"{yr}-{m:02d}" for m in range(1, 13)]
            monthly_labels = list(month_short)
        else:
            target_yms = sorted(ym_keys_set)[-12:]
            if not target_yms:
                target_yms = [f"{datetime.now().year}-{m:02d}" for m in range(1, 13)]
                monthly_labels = list(month_short)
            else:
                monthly_labels = [month_short[int(ym.split("-")[1]) - 1] for ym in target_yms]

        cat_order = [c["name"] for c in (combined_stats.get("categories") or [])[:7]]
        if not cat_order:
            cat_order = ["Fernverkehr", "Regionalzug", "S-Bahn"]

        def _empty_chart_acc(n_bins: int) -> dict:
            return {
                "distance_km": [0.0] * n_bins,
                "duration_h": [0.0] * n_bins,
                "trips": [0.0] * n_bins,
                "delay_sum": [0.0] * n_bins,
                "delay_cnt": [0] * n_bins,
                "points": [0.0] * n_bins,
            }

        chart_acc = {
            "weekday": {u: _empty_chart_acc(7) for u in clean_users},
            "monthly": {u: _empty_chart_acc(len(target_yms)) for u in clean_users},
            "time_of_day": {u: _empty_chart_acc(6) for u in clean_users},
            "category_bars": {u: _empty_chart_acc(len(cat_order)) for u in clean_users},
        }
        ym_to_idx = {ym: i for i, ym in enumerate(target_yms)}
        cat_to_idx = {c: i for i, c in enumerate(cat_order)}

        for r in all_rows:
            uname = r["username"]
            km = float(r["distance"] or 0.0) / 1000.0
            dur = int(r["durationReal"] or 0)
            pts = int(r["points"] or 0)
            cat = _recap_clean_text(r["category"]) or "Sonstige"
            ln = _recap_clean_text(r["lineName"]) or "Unbekannt"
            col = r["routeColor"] or CATEGORY_COLORS_RECAP_DEFAULT.get(cat, "#0055A4")
            dep_iso = r["departureFinal"] or r["departurePlanned"] or ""
            dt_day = str(dep_iso)[:10]

            # Lists
            e = agg_lists["top_lines"][ln]
            e["km"] += km; e["duration_min"] += dur; e["trips"] += 1
            if not e["color"] and col:
                e["color"] = str(col)

            op = _recap_clean_text(r["operatorName"])
            if op and op != "Unknown Operator":
                eo = agg_lists["top_operators"][op]
                eo["km"] += km; eo["duration_min"] += dur; eo["trips"] += 1

            lc = _recap_clean_text(r["locomotiveClass"])
            if lc and lc != "N/A":
                el = agg_lists["top_locos"][lc]
                el["km"] += km; el["duration_min"] += dur; el["trips"] += 1

            vn = _recap_clean_text(r["vehicleNumber"])
            if vn and vn != "N/A":
                ev = agg_lists["top_vehicles"][vn]
                ev["km"] += km; ev["duration_min"] += dur; ev["trips"] += 1

            oname = _recap_clean_text(r["originName"])
            dname = _recap_clean_text(r["destName"])
            if oname and dname:
                conn_k = f"{oname} -> {dname}"
                ec = agg_lists["top_connections"][conn_k]
                ec["km"] += km; ec["duration_min"] += dur; ec["trips"] += 1

            # Geo attribution (km / duration split by visited country/city/state per trip)
            seen_c, seen_ci, seen_st = set(), set(), set()
            for cn, cc, ci, st_n in ((r["oCountry"], r["oCode"], r["oCity"], r["oState"]), (r["dCountry"], r["dCode"], r["dCity"], r["dState"])):
                c_clean = _recap_clean_text(cn)
                cc_clean = _recap_clean_text(cc)
                if c_clean and c_clean not in seen_c:
                    seen_c.add(c_clean)
                    ec = agg_lists["top_countries"][c_clean]
                    ec["km"] += km; ec["duration_min"] += dur; ec["trips"] += 1
                    if cc_clean:
                        ec["code"] = cc_clean
                ci_clean = _recap_clean_text(ci)
                if ci_clean and ci_clean not in seen_ci:
                    seen_ci.add(ci_clean)
                    eci = agg_lists["top_cities"][ci_clean]
                    eci["km"] += km; eci["duration_min"] += dur; eci["trips"] += 1
                st_clean = _recap_clean_text(st_n)
                if st_clean and st_clean not in seen_st:
                    seen_st.add(st_clean)
                    est = agg_lists["top_states"][st_clean]
                    est["km"] += km; est["duration_min"] += dur; est["trips"] += 1

            b_lbl = _recap_business_label(r["business"])
            eb = agg_lists["top_business"][b_lbl]
            eb["km"] += km; eb["duration_min"] += dur; eb["trips"] += 1

            tc = _recap_clean_text(r["travelClass"])
            tk = _recap_clean_text(r["ticket"]) or (tc if (not tc or "klasse" in tc.lower() or "class" in tc.lower()) else f"Klasse {tc}")
            if tk:
                etk = agg_lists["top_tickets"][tk]
                etk["km"] += km; etk["duration_min"] += dur; etk["trips"] += 1

            cl = _recap_clean_text(r["clientName"])
            if cl:
                ecl = agg_lists["top_clients"][cl]
                ecl["km"] += km; ecl["duration_min"] += dur; ecl["trips"] += 1

            if dt_day:
                day_agg[dt_day]["km"] += km
                day_agg[dt_day]["duration_min"] += dur
                day_agg[dt_day]["trips"] += 1

            # Highlights
            if longest_km_row is None or km > float(longest_km_row["distance"] or 0) / 1000.0:
                longest_km_row = r
            if longest_dur_row is None or dur > int(longest_dur_row["durationReal"] or 0):
                longest_dur_row = r
            if dur > 0 and km > 0:
                spd = km / (dur / 60.0)
                if spd <= _RECAP_SPEED_LIMITS.get(cat, 350.0) and spd > fastest_spd:
                    fastest_spd = spd
                    fastest_row = r
            if int(r["realtimeAvailability"] or 0) == 1 and r["arrivalDelay"] is not None:
                ad = float(r["arrivalDelay"])
                if ad > max_delay_val:
                    max_delay_val = ad
                    max_delay_row = r

            # Charts
            loc_dt = _recap_parse_local_dt(dep_iso, r["otz"])
            rt_ok = int(r["realtimeAvailability"] or 0) == 1 and r["arrivalDelay"] is not None
            ad_val = float(r["arrivalDelay"] or 0.0)

            def _add_bin(ctype: str, b_idx: int) -> None:
                acc = chart_acc[ctype][uname]
                acc["distance_km"][b_idx] += km
                acc["duration_h"][b_idx] += dur / 60.0
                acc["trips"][b_idx] += 1.0
                acc["points"][b_idx] += float(pts)
                if rt_ok:
                    acc["delay_sum"][b_idx] += ad_val
                    acc["delay_cnt"][b_idx] += 1

            if loc_dt:
                _add_bin("weekday", loc_dt.weekday())
                ym_k = loc_dt.strftime("%Y-%m")
                if ym_k in ym_to_idx:
                    _add_bin("monthly", ym_to_idx[ym_k])
                hr = loc_dt.hour
                tod_idx = 0 if hr < 5 else (1 if hr < 10 else (2 if hr < 14 else (3 if hr < 18 else (4 if hr < 22 else 5))))
                _add_bin("time_of_day", tod_idx)
            elif len(str(dep_iso)) >= 7:
                ym_k = str(dep_iso)[:7]
                if ym_k in ym_to_idx:
                    _add_bin("monthly", ym_to_idx[ym_k])

            if cat in cat_to_idx:
                _add_bin("category_bars", cat_to_idx[cat])

        def _finalize_chart(ctype: str, labels: list[str]) -> dict:
            series = []
            for uname in clean_users:
                acc = chart_acc[ctype][uname]
                avg_del = [
                    round(acc["delay_sum"][i] / acc["delay_cnt"][i], 1) if acc["delay_cnt"][i] > 0 else 0.0
                    for i in range(len(labels))
                ]
                series.append({
                    "username": uname,
                    "distance_km": [round(v, 1) for v in acc["distance_km"]],
                    "duration_h": [round(v, 2) for v in acc["duration_h"]],
                    "trips": [int(round(v)) for v in acc["trips"]],
                    "avg_delay": avg_del,
                    "points": [int(round(v)) for v in acc["points"]],
                })
            return {"labels": labels, "series": series}

        charts_out = {
            "weekday": _finalize_chart("weekday", weekday_labels),
            "monthly": _finalize_chart("monthly", monthly_labels),
            "time_of_day": _finalize_chart("time_of_day", tod_labels),
            "category_bars": _finalize_chart("category_bars", cat_order),
        }

        lists_out = {}
        for k, mp in agg_lists.items():
            items = [{"name": nm, **vals} for nm, vals in mp.items()]
            items.sort(key=lambda x: (x["km"], x["trips"]), reverse=True)
            lists_out[k] = items[:12]

        lists_out["top_stops"] = [
            {"name": stop_meta[sid]["name"], "trips": cnt, "km": 0.0, "duration_min": 0}
            for sid, cnt in sorted(stop_direct_total.items(), key=lambda kv: kv[1], reverse=True)[:12]
        ]
        lists_out["top_stops_via"] = [
            {"name": stop_meta[sid]["name"], "trips": cnt, "km": 0.0, "duration_min": 0}
            for sid, cnt in sorted(stop_via_total.items(), key=lambda kv: kv[1], reverse=True)[:12]
        ]

        def _row_to_trip_dict(r: sqlite3.Row | None) -> dict:
            if r is None:
                return {}
            km_v = float(r["distance"] or 0.0) / 1000.0
            dur_v = int(r["durationReal"] or 0)
            dep_d = str(r["departureFinal"] or r["departurePlanned"] or "")[:10]
            return {
                "line": _recap_clean_text(r["lineName"]) or "-",
                "origin": _recap_clean_text(r["originName"]) or "-",
                "dest": _recap_clean_text(r["destName"]) or "-",
                "km": round(km_v, 1),
                "duration_min": dur_v,
                "speed_kmh": round(km_v / (dur_v / 60.0), 1) if dur_v > 0 else 0.0,
                "delay_min": float(r["arrivalDelay"] or 0.0),
                "date": _recap_de_date(dep_d),
            }

        busiest_map = {}
        for b_basis, b_key in (("distance_km", "km"), ("duration", "duration_min"), ("trips", "trips")):
            if day_agg:
                best_d, best_v = max(day_agg.items(), key=lambda kv: kv[1][b_key])
                busiest_map[b_basis] = {
                    "date": _recap_de_date(best_d),
                    "km": round(best_v["km"], 1),
                    "duration_min": best_v["duration_min"],
                    "trips": best_v["trips"],
                }
            else:
                busiest_map[b_basis] = {}

        geo_pts = [m for m in stop_meta.values() if m["lat"] is not None and m["lon"] is not None and m["id"] in stop_direct_total]
        geo_extrema = {}
        if geo_pts:
            north = max(geo_pts, key=lambda m: m["lat"])
            south = min(geo_pts, key=lambda m: m["lat"])
            west = min(geo_pts, key=lambda m: m["lon"])
            east = max(geo_pts, key=lambda m: m["lon"])
            geo_extrema = {
                "north": {"name": north["name"], "lat": north["lat"]},
                "south": {"name": south["name"], "lat": south["lat"]},
                "ns_span_km": round(_recap_haversine_km(north["lat"], north["lon"], south["lat"], south["lon"]), 1),
                "ew_span_km": round(_recap_haversine_km(west["lat"], west["lon"], east["lat"], east["lon"]), 1),
            }

        highlights_out = {
            "longest_trip_km": _row_to_trip_dict(longest_km_row),
            "longest_trip_duration": _row_to_trip_dict(longest_dur_row),
            "fastest_trip": _row_to_trip_dict(fastest_row) if fastest_row is not None else {},
            "busiest_day": busiest_map,
            "max_delay_trip": _row_to_trip_dict(max_delay_row) if (max_delay_row is not None and max_delay_val > 0) else {},
            "geo_extrema": geo_extrema,
        }

        # Polylines mit Downsampling (~100 Punkte pro Linie) und Origin->Dest Fallback
        user_color_lookup = {u["username"]: u["color_dark"] for u in users_out}
        polylines_out = []
        seen_shared_draw: set[int] = set()
        for pr in poly_rows:
            uname = pr["username"]
            tid = pr["tripId"]
            is_shared = (len(clean_users) >= 2 and tid is not None and tid in shared_trip_ids)
            if is_shared and tid in seen_shared_draw:
                continue
            if is_shared:
                seen_shared_draw.add(tid)

            cat_col = CATEGORY_COLORS_RECAP_DEFAULT.get(pr["category"], "#38BDF8")
            line_col = str(pr["routeColor"] or "").strip()
            if line_col and not line_col.startswith("#"):
                line_col = "#" + line_col
            if len(line_col) not in (4, 7):
                line_col = cat_col
            user_col = user_color_lookup.get(uname, "#38BDF8")

            geom_str = pr["geometry"]
            added = False
            if geom_str:
                try:
                    g = json.loads(geom_str)
                    gtype = g.get("type")
                    coords = g.get("coordinates") or []
                    lines = [coords] if gtype == "LineString" else (coords if gtype == "MultiLineString" else [])
                    for line in lines:
                        if len(line) >= 2:
                            step = max(1, len(line) // 100)
                            pts = [(float(pt[1]), float(pt[0])) for pt in line[::step]]
                            end_pt = (float(line[-1][1]), float(line[-1][0]))
                            if pts[-1] != end_pt:
                                pts.append(end_pt)
                            polylines_out.append({
                                "pts": pts,
                                "username": uname,
                                "is_shared": is_shared,
                                "user_color": "#FDE047" if is_shared else user_col,
                                "cat_color": cat_col,
                                "line_color": line_col,
                            })
                            added = True
                except Exception:
                    pass
            if not added and pr["olat"] not in (None, "") and pr["olon"] not in (None, "") and pr["dlat"] not in (None, "") and pr["dlon"] not in (None, ""):
                try:
                    polylines_out.append({
                        "pts": [(float(pr["olat"]), float(pr["olon"])), (float(pr["dlat"]), float(pr["dlon"]))],
                        "username": uname,
                        "is_shared": is_shared,
                        "user_color": "#FDE047" if is_shared else user_col,
                        "cat_color": cat_col,
                        "line_color": line_col,
                    })
                except (TypeError, ValueError):
                    pass

        dataset = {
            "users": users_out,
            "combined": combined_stats,
            "multi": multi_out,
            "lists": lists_out,
            "highlights": highlights_out,
            "charts": charts_out,
            "polylines": polylines_out,
            "hub_points": hub_points_out[:25],
            "period_label": period_label,
            "date_range_str": date_range_str,
            "effective_months": effective_months,
            "resolved_chart_type": resolved_chart_type,
        }

        with _RECAP_DATASET_CACHE_LOCK:
            if len(_RECAP_DATASET_CACHE) >= 32:
                oldest_k = min(_RECAP_DATASET_CACHE.keys(), key=lambda k: _RECAP_DATASET_CACHE[k][0])
                _RECAP_DATASET_CACHE.pop(oldest_k, None)
            _RECAP_DATASET_CACHE[cache_key] = (now_ts, dataset)

        return dataset


CATEGORY_COLORS_RECAP_DEFAULT = {
    "Fernverkehr": "#E6194B",
    "Regionalzug": "#0055A4",
    "S-Bahn": "#10B981",
    "U-Bahn": "#3B82F6",
    "Tram": "#F59E0B",
    "Bus": "#8B5CF6",
    "Fähre": "#06B6D4",
    "Taxi": "#94A3B8",
    "Igitt ein Flugzeug": "#64748B",
}


def render_recap_image(
    conn: sqlite3.Connection,
    creator: str,
    usernames: list[str] | tuple[str, ...],
    start_date: str = "",
    end_date: str = "",
    config: dict | None = None,
    save_to_disk: bool = False,
) -> dict:
    """Rendert ein Recap-PNG anhand aktueller DB-Daten + Slot-Konfiguration und liefert Bild, Hotspots & Dateipfad."""
    import recap_renderer

    clean_users = list(dict.fromkeys(str(u).strip() for u in (usernames or []) if str(u).strip()))
    if not clean_users:
        clean_users = [creator]
    if len(clean_users) > 4:
        raise ValueError("Maximal 4 User pro Recap erlaubt.")

    cfg = config if isinstance(config, dict) else {}
    is_multi = len(clean_users) >= 2
    default_design = "bento_team_light" if is_multi else "bento_light"
    design_id = str(cfg.get("design_id") or default_design)
    if design_id not in RECAP_DESIGNS:
        design_id = default_design
    if design_id == "versus_battle" and len(clean_users) != 2:
        raise ValueError("Das Design 'versus_battle' ist nur für genau 2 User verfügbar.")

    # Falls Mode nicht zur User-Anzahl passt, auf Partner wechseln
    d_meta = RECAP_DESIGNS[design_id]
    if (is_multi and d_meta["mode"] == "single") or (not is_multi and d_meta["mode"] == "multi"):
        partner = d_meta["partner"]
        if partner == "versus_battle" and len(clean_users) != 2:
            partner = "bento_team_light"
        design_id = partner

    slot_configs = cfg.get("slots") if isinstance(cfg.get("slots"), dict) else DEFAULT_DESIGN_SLOTS.get(design_id, {})
    privacy_cfg = {
        "hide_home_stops": bool(cfg.get("hide_home_stops", False)),
        "hide_username": bool(cfg.get("hide_username", False)),
        "custom_display_name": str(cfg.get("custom_display_name") or ""),
        "custom_subtitle": str(cfg.get("custom_subtitle") or ""),
    }

    dataset = build_recap_dataset(conn, creator, clean_users, start_date=start_date, end_date=end_date, config=cfg)
    img, hotspots = recap_renderer.render_recap_image(dataset, design_id, slot_configs, privacy_cfg)

    result = {
        "image": img,
        "design_id": design_id,
        "hotspots": hotspots,
        "effective_months": dataset["effective_months"],
        "resolved_chart_type": dataset["resolved_chart_type"],
        "period_label": dataset["period_label"],
        "date_range_str": dataset["date_range_str"],
        "users": clean_users,
        "total_trips": dataset["combined"]["total_trips"],
    }

    if save_to_disk:
        export_dir = get_export_dir("recaps", creator_username=creator)
        slug_users = "_".join(re.sub(r"[^A-Za-z0-9_-]+", "_", u) for u in clean_users[:3])
        if len(clean_users) > 3:
            slug_users += f"_plus{len(clean_users) - 3}"
        ts_str = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"recap_{slug_users}_{design_id}_{ts_str}.png"
        filepath = export_dir / filename
        img.save(filepath, format="PNG", optimize=True)
        result["filename"] = filename
        result["filepath"] = str(filepath)

    return result


if __name__ == '__main__':
    start = time()
    conn = init_db()
    api_token = log_onto_traewelling(conn)
    
    print("\n" + "="*50)
    print("🚂 STARTE TRÄWELLING ANALYSE (v11)")
    print("="*50)
    
    fetch_and_analyse(include_stored_users=True, start_date='2026-08-01', end_date='2026-08-31', usernames='tee_beutel')

    print("\n" + "="*50)
    print(f'🏁 FERTIG! Requests übrig: {get_remaining()} | Gesamtdauer: {time() - start:.2f} Sekunden')
    print("="*50)