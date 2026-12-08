import json
import sqlite3
import unittest
from unittest.mock import MagicMock, patch

import traewelling_analysis as ta


def create_in_memory_db() -> sqlite3.Connection:
    conn = sqlite3.connect(':memory:')
    cur = conn.cursor()
    cur.execute('''CREATE TABLE users (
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
        privilegeCheckpoints TEXT
    )''')
    cur.execute('''CREATE TABLE stops (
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
    cur.execute('''CREATE TABLE journeys (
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
        lineNumber TEXT,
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
        createdAt TEXT
    )''')
    cur.execute('''CREATE TABLE trip_stopovers (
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
    cur.execute('''CREATE TABLE synced_trips (
        tripId INTEGER PRIMARY KEY,
        status TEXT NOT NULL,
        stopCount INTEGER DEFAULT 0,
        syncedAt TEXT NOT NULL
    )''')
    cur.execute('''CREATE TABLE polylines (
        statusId INTEGER PRIMARY KEY,
        geometry TEXT,
        estimatedSegments TEXT
    )''')
    cur.execute('''CREATE TABLE error_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        timestamp TEXT NOT NULL,
        username TEXT,
        error_type TEXT,
        error_message TEXT,
        traceback TEXT,
        context TEXT
    )''')
    cur.execute('''CREATE TABLE download_telemetry (
        metric_key TEXT PRIMARY KEY,
        avg_sec_per_unit REAL NOT NULL,
        sample_count INTEGER DEFAULT 0,
        last_updated TEXT
    )''')
    conn.commit()
    return conn


class TestStopoverResourceFix(unittest.TestCase):
    def setUp(self):
        self.conn = create_in_memory_db()

    def tearDown(self):
        self.conn.close()

    def test_1_extract_stopover_fields(self):
        # Neues API-Format: Top-level id = stopoverId, nested station dict
        new_fmt = {
            'id': 1123013065,
            'station': {
                'id': 5453,
                'name': 'Braunschweig Hbf',
                'latitude': 52.252,
                'longitude': 10.540,
            },
            'departurePlanned': '2026-12-01T10:00:00+00:00',
        }
        self.assertEqual(
            ta._extract_stopover_fields(new_fmt),
            (5453, 1123013065, 'Braunschweig Hbf')
        )

        # Altes Legacy-Format: Top-level id = stationId, optional stopoverId
        legacy_fmt = {
            'id': 5453,
            'stopoverId': 998877,
            'name': 'Braunschweig Hbf',
        }
        self.assertEqual(
            ta._extract_stopover_fields(legacy_fmt),
            (5453, 998877, 'Braunschweig Hbf')
        )

        # Hint-Dict aus sync_journeys_from_trip_stopovers
        hint_dict = {
            'id': 8,
            'stopoverId': 1123013099,
            'arrivalPlanned': '2026-12-01T11:30:00+00:00',
        }
        self.assertEqual(
            ta._extract_stopover_fields(hint_dict),
            (8, 1123013099, None)
        )

        self.assertEqual(ta._extract_stopover_fields(None), (None, None, None))

    def test_2_save_trip_stopovers_new_format(self):
        trip_id = 777001
        raw_stops = [
            {
                'id': 9001,
                'station': {
                    'id': 101,
                    'name': 'Startbahnhof',
                    'latitude': 52.252,
                    'longitude': 10.540,
                },
                'departurePlanned': '2026-12-01T10:00:00+00:00',
                'arrivalPlanned': None,
            },
            {
                'id': 9002,
                'station': {
                    'id': 102,
                    'name': 'Zwischenhalt',
                    'latitude': 52.422,
                    'longitude': 10.786,
                },
                'departurePlanned': '2026-12-01T10:20:00+00:00',
                'arrivalPlanned': '2026-12-01T10:18:00+00:00',
            },
            {
                'id': 9003,
                'station': {
                    'id': 103,
                    'name': 'Zielbahnhof',
                    'latitude': 52.525,
                    'longitude': 13.369,
                },
                'departurePlanned': None,
                'arrivalPlanned': '2026-12-01T11:30:00+00:00',
            },
        ]

        ta.save_trip_stopovers(self.conn, {str(trip_id): raw_stops}, requested_trip_ids=[trip_id])

        cur = self.conn.cursor()
        cur.execute("SELECT stopIndex, stopoverId, stationId FROM trip_stopovers WHERE tripId = ? ORDER BY stopIndex", (trip_id,))
        rows = cur.fetchall()
        self.assertEqual(rows, [(0, 9001, 101), (1, 9002, 102), (2, 9003, 103)])

        cur.execute("SELECT id, stopName FROM stops WHERE id IN (101, 102, 103) ORDER BY id")
        stop_rows = cur.fetchall()
        self.assertEqual(stop_rows, [(101, 'Startbahnhof'), (102, 'Zwischenhalt'), (103, 'Zielbahnhof')])

        # Stopover-IDs dürfen NICHT als stops.id angelegt worden sein
        cur.execute("SELECT id FROM stops WHERE id IN (9001, 9002, 9003)")
        self.assertEqual(cur.fetchall(), [])

    def test_3_resolve_stop_indices_and_inter_stops_new_format(self):
        raw_stops = [
            {
                'id': 9001,
                'station': {'id': 101, 'name': 'Halt A'},
                'departurePlanned': '2026-12-01T10:00:00+00:00',
            },
            {
                'id': 9002,
                'station': {'id': 102, 'name': 'Halt B'},
                'arrivalPlanned': '2026-12-01T10:15:00+00:00',
                'departurePlanned': '2026-12-01T10:16:00+00:00',
            },
            {
                'id': 9003,
                'station': {'id': 103, 'name': 'Halt C'},
                'arrivalPlanned': '2026-12-01T10:30:00+00:00',
                'departurePlanned': '2026-12-01T10:31:00+00:00',
            },
            {
                'id': 9004,
                'station': {'id': 104, 'name': 'Halt D'},
                'arrivalPlanned': '2026-12-01T10:45:00+00:00',
            },
        ]
        stopovers_norm = ta._normalize_api_stopovers(raw_stops)
        origin = {
            'id': 9001,
            'station': {'id': 101, 'name': 'Halt A'},
            'departurePlanned': '2026-12-01T10:00:00+00:00',
        }
        destination = {
            'id': 9004,
            'station': {'id': 104, 'name': 'Halt D'},
            'arrivalPlanned': '2026-12-01T10:45:00+00:00',
        }
        o_idx, d_idx, inter_stops, inter_num = ta._resolve_stop_indices_and_inter_stops(
            stopovers_norm, origin, destination
        )
        self.assertEqual(o_idx, 0)
        self.assertEqual(d_idx, 3)
        self.assertEqual(inter_num, 2)
        self.assertEqual(json.loads(inter_stops), ['Halt B', 'Halt C'])

    def test_4_calculate_and_insert_stores_station_id_and_stopover_id_without_station_api(self):
        trip_id = 888001
        raw_stops = [
            {
                'id': 1123013065,
                'station': {'id': 5453, 'name': 'Braunschweig Hbf', 'latitude': 52.252, 'longitude': 10.540},
                'departurePlanned': '2026-12-01T10:00:00+00:00',
            },
            {
                'id': 1123013066,
                'station': {'id': 6369, 'name': 'Wolfsburg Hbf', 'latitude': 52.429, 'longitude': 10.787},
                'arrivalPlanned': '2026-12-01T10:15:00+00:00',
                'departurePlanned': '2026-12-01T10:17:00+00:00',
            },
            {
                'id': 1123013067,
                'station': {'id': 8, 'name': 'Berlin Hbf', 'latitude': 52.525, 'longitude': 13.369},
                'arrivalPlanned': '2026-12-01T11:25:00+00:00',
            },
        ]
        user_data = [
            {
                'id': 990001,
                'body': 'Testfahrt',
                'bodyMentions': [],
                'business': 0,
                'visibility': 0,
                'likes': 0,
                'isLikable': True,
                'createdAt': '2026-12-01T10:00:00+00:00',
                'user': {'id': 25897, 'username': 'tee_beutel'},
                'client': {'id': 1, 'name': 'TestClient'},
                'checkin': {
                    'trip': trip_id,
                    'hafasId': 'hafas-1',
                    'lineName': 'ICE 123',
                    'category': 'nationalExpress',
                    'distance': 230000,
                    'points': 30,
                    'origin': raw_stops[0],
                    'destination': raw_stops[2],
                    'operator': {'id': 1, 'name': 'DB Fernverkehr'},
                },
                'tags': [],
            }
        ]

        with patch.object(ta, 'traewelling_api_get', side_effect=AssertionError("Unerwarteter API-Aufruf!")):
            ta.calculate_and_insert('dummy-token', self.conn, user_data, {str(trip_id): raw_stops})

        cur = self.conn.cursor()
        cur.execute("""
            SELECT originId, destinationId, originStopoverId, destinationStopoverId,
                   originStopIndex, destinationStopIndex, interStops, interStopsNumber
            FROM journeys WHERE statusId = 990001
        """)
        row = cur.fetchone()
        self.assertIsNotNone(row)
        self.assertEqual(row[0], 5453)
        self.assertEqual(row[1], 8)
        self.assertEqual(row[2], 1123013065)
        self.assertEqual(row[3], 1123013067)
        self.assertEqual(row[4], 0)
        self.assertEqual(row[5], 2)
        self.assertEqual(json.loads(row[6]), ['Wolfsburg Hbf'])
        self.assertEqual(row[7], 1)

    def test_5_repair_orphaned_journey_from_stopovers(self):
        cur = self.conn.cursor()
        # Gültige Haltestellen in stops anlegen
        cur.executemany(
            """INSERT INTO stops (id, stopName, latitude, longitude, timezone, countryCode, countryName)
               VALUES (?, ?, ?, ?, 'Europe/Berlin', 'DE', 'Deutschland')""",
            [
                (5453, 'Braunschweig Hbf', '52.252', '10.540'),
                (6369, 'Wolfsburg Hbf', '52.429', '10.787'),
                (8, 'Berlin Hbf', '52.525', '13.369'),
            ]
        )
        # trip_stopovers ohne stopoverId (wie vor dem Fix), nur mit Zeiten und stationId
        cur.executemany(
            """INSERT INTO trip_stopovers (tripId, stopIndex, stopoverId, stationId, departurePlanned, arrivalPlanned)
               VALUES (?, ?, ?, ?, ?, ?)""",
            [
                (555001, 0, None, 5453, '2026-12-01T10:00:00Z', None),
                (555001, 1, None, 6369, '2026-12-01T10:17:00+00:00', '2026-12-01T10:15:00+00:00'),
                (555001, 2, None, 8, None, '2026-12-01T11:25:00+00:00'),
            ]
        )
        # Kaputte Journey: originId und destinationId sind fälschlich Stopover-IDs!
        cur.execute(
            """INSERT INTO journeys (statusId, tripId, originId, destinationId,
                                     originStopoverId, destinationStopoverId,
                                     departurePlanned, arrivalPlanned)
               VALUES (?, ?, ?, ?, NULL, NULL, ?, ?)""",
            (777888, 555001, 1123013065, 1123013067, '2026-12-01T10:00:00+00:00', '2026-12-01T11:25:00Z')
        )
        self.conn.commit()

        repaired = ta.repair_orphaned_journey_from_stopovers(self.conn, 777888)
        self.assertTrue(repaired)

        cur.execute("""
            SELECT originId, destinationId, originStopoverId, destinationStopoverId,
                   originStopIndex, destinationStopIndex, interStops, interStopsNumber, distanceStraightLine
            FROM journeys WHERE statusId = 777888
        """)
        row = cur.fetchone()
        self.assertEqual(row[0], 5453)
        self.assertEqual(row[1], 8)
        self.assertEqual(row[2], 1123013065)
        self.assertEqual(row[3], 1123013067)
        self.assertEqual(row[4], 0)
        self.assertEqual(row[5], 2)
        self.assertEqual(json.loads(row[6]), ['Wolfsburg Hbf'])
        self.assertEqual(row[7], 1)
        self.assertGreater(row[8], 180000)

    def test_6_get_or_fetch_stop_info_404_immediate_and_force_refresh(self):
        # 404 sollte sofort ohne sleep(5) abbrechen und nur 1 API-Call machen
        resp_404 = MagicMock()
        resp_404.status_code = 404
        http_err = ta.requests.exceptions.HTTPError("404 Not Found", response=resp_404)
        resp_404.raise_for_status.side_effect = http_err

        with patch.object(ta, 'traewelling_api_get', return_value=(resp_404, 'tok')) as mock_get, \
             patch.object(ta, 'sleep') as mock_sleep:
            res = ta.get_or_fetch_stop_info(self.conn, 'tok', 1123013065, 'Unbekannt')
            self.assertEqual(mock_get.call_count, 1)
            mock_sleep.assert_not_called()
            self.assertEqual(res, ('Europe/Berlin', 'Unbekannt', None, None))

        # Bestehender Eintrag bleibt bei force_refresh=True + 404 unangetastet
        cur = self.conn.cursor()
        cur.execute(
            """INSERT INTO stops (id, stopName, latitude, longitude, timezone, countryCode, countryName)
               VALUES (5453, 'Braunschweig Hbf', '52.252', '10.540', 'Europe/Berlin', 'XX', 'Unbekannt')"""
        )
        self.conn.commit()

        with patch.object(ta, 'traewelling_api_get', return_value=(resp_404, 'tok')) as mock_get:
            res = ta.get_or_fetch_stop_info(self.conn, 'tok', 5453, 'Braunschweig Hbf', force_refresh=True)
            self.assertEqual(mock_get.call_count, 1)
            self.assertEqual(res, ('Europe/Berlin', 'Braunschweig Hbf', '52.252', '10.540'))
            cur.execute("SELECT stopName FROM stops WHERE id = 5453")
            self.assertEqual(cur.fetchone()[0], 'Braunschweig Hbf')

        # Bei force_refresh=True + 200 wird aktualisiert
        resp_200 = MagicMock()
        resp_200.status_code = 200
        resp_200.headers = {'x-ratelimit-remaining': '500'}
        resp_200.json.return_value = {
            'data': {
                'id': 5453,
                'name': 'Braunschweig Hbf (Neu)',
                'latitude': 52.252398,
                'longitude': 10.53916,
            }
        }
        with patch.object(ta, 'traewelling_api_get', return_value=(resp_200, 'tok')):
            res = ta.get_or_fetch_stop_info(self.conn, 'tok', 5453, 'Braunschweig Hbf', force_refresh=True)
            self.assertEqual(res[1], 'Braunschweig Hbf (Neu)')
            cur.execute("SELECT stopName, countryCode FROM stops WHERE id = 5453")
            row = cur.fetchone()
            self.assertEqual(row[0], 'Braunschweig Hbf (Neu)')
            self.assertEqual(row[1], 'DE')

    def test_7_reload_single_status_new_format(self):
        trip_id = 444001
        raw_stops = [
            {
                'id': 2001,
                'station': {'id': 11, 'name': 'Alpha', 'latitude': 52.0, 'longitude': 10.0},
                'departurePlanned': '2026-12-01T08:00:00+00:00',
            },
            {
                'id': 2002,
                'station': {'id': 12, 'name': 'Beta', 'latitude': 52.1, 'longitude': 10.2},
                'arrivalPlanned': '2026-12-01T08:10:00+00:00',
                'departurePlanned': '2026-12-01T08:11:00+00:00',
            },
            {
                'id': 2003,
                'station': {'id': 13, 'name': 'Gamma', 'latitude': 52.2, 'longitude': 10.4},
                'arrivalPlanned': '2026-12-01T08:25:00+00:00',
            },
        ]
        status_payload = {
            'data': {
                'id': 333001,
                'body': 'Reload test',
                'bodyMentions': [],
                'business': 0,
                'visibility': 0,
                'likes': 0,
                'isLikable': True,
                'createdAt': '2026-12-01T08:00:00+00:00',
                'user': {'id': 1, 'username': 'tester'},
                'client': {'id': 1, 'name': 'App'},
                'checkin': {
                    'trip': trip_id,
                    'lineName': 'RB 1',
                    'category': 'regional',
                    'distance': 15000,
                    'points': 5,
                    'origin': raw_stops[0],
                    'destination': raw_stops[2],
                    'operator': {'id': 1, 'name': 'Op'},
                },
                'tags': [],
            }
        }
        stopovers_payload = {'data': {str(trip_id): raw_stops}}

        def fake_api_get(url, token, conn=None, username=None, timeout=20):
            resp = MagicMock()
            resp.status_code = 200
            resp.headers = {'x-ratelimit-remaining': '500'}
            if f'/status/{333001}' in url:
                resp.json.return_value = status_payload
            elif f'/stopovers/{trip_id}' in url:
                resp.json.return_value = stopovers_payload
            else:
                raise AssertionError(f"Unerwarteter API-Aufruf: {url}")
            return resp, token

        with patch.object(ta, 'traewelling_api_get', side_effect=fake_api_get):
            ok, diffs = ta.reload_single_status(self.conn, 'tok', 333001)

        self.assertTrue(ok)
        cur = self.conn.cursor()
        cur.execute("""
            SELECT originId, destinationId, originStopoverId, destinationStopoverId, interStops
            FROM journeys WHERE statusId = 333001
        """)
        row = cur.fetchone()
        self.assertEqual(row[0], 11)
        self.assertEqual(row[1], 13)
        self.assertEqual(row[2], 2001)
        self.assertEqual(row[3], 2003)
        self.assertEqual(json.loads(row[4]), ['Beta'])

    def test_8_fetch_statuses_snippets_and_fetch_data_order(self):
        # 1) Snippets in fetch_statuses_from_user lesen station.name
        status_item = {
            'id': 810001,
            'body': 'Unterwegs!',
            'bodyMentions': [],
            'business': 0,
            'visibility': 0,
            'likes': 1,
            'isLikable': True,
            'createdAt': '2026-12-01T09:00:00+00:00',
            'user': {'id': 42, 'username': 'tester'},
            'client': {'id': 1, 'name': 'App'},
            'checkin': {
                'trip': 666001,
                'lineName': 'RE 1',
                'category': 'regional',
                'distance': 10000,
                'points': 4,
                'origin': {
                    'id': 5001,
                    'station': {'id': 201, 'name': 'Station Origin'},
                    'departurePlanned': '2026-12-01T09:00:00+00:00',
                },
                'destination': {
                    'id': 5002,
                    'station': {'id': 202, 'name': 'Station Dest'},
                    'arrivalPlanned': '2026-12-01T09:20:00+00:00',
                },
                'operator': {'id': 1, 'name': 'Op'},
            },
            'tags': [],
        }

        collected_snippets = []
        called_urls = []

        def fake_api_get(url, token, conn=None, username=None, timeout=20):
            called_urls.append(url)
            resp = MagicMock()
            resp.status_code = 200
            resp.headers = {'x-ratelimit-remaining': '500'}
            if url.endswith('/user/tester'):
                resp.json.return_value = {'data': {'id': 42, 'username': 'tester', 'displayName': 'Tester'}}
            elif '/user/tester/statuses' in url:
                resp.json.return_value = {'data': [status_item], 'links': {'next': None}}
            elif '/stopovers/666001' in url:
                # Liefert Koordinaten für 201 & 202 über trip_stopovers!
                resp.json.return_value = {
                    'data': {
                        '666001': [
                            {
                                'id': 5001,
                                'station': {'id': 201, 'name': 'Station Origin', 'latitude': 52.0, 'longitude': 10.0},
                                'departurePlanned': '2026-12-01T09:00:00+00:00',
                            },
                            {
                                'id': 5002,
                                'station': {'id': 202, 'name': 'Station Dest', 'latitude': 52.3, 'longitude': 10.5},
                                'arrivalPlanned': '2026-12-01T09:20:00+00:00',
                            },
                        ]
                    }
                }
            elif '/stations/' in url:
                raise AssertionError(f"Unnötiger Stations-API-Request trotz trip_stopovers-Koordinaten: {url}")
            return resp, token

        with patch.object(ta, 'traewelling_api_get', side_effect=fake_api_get), \
             patch.object(ta, 'get_privilege_level', return_value=2):
            ta.fetch_data_to_db(
                'tester',
                reload_all=True,
                conn=self.conn,
                api_token='tok',
                on_statuses_callback=collected_snippets.extend,
            )

        self.assertEqual(len(collected_snippets), 1)
        self.assertEqual(collected_snippets[0]['origin'], 'Station Origin')
        self.assertEqual(collected_snippets[0]['destination'], 'Station Dest')
        self.assertFalse(any('/stations/' in u for u in called_urls))

    def test_9_repair_orphaned_preserves_valid_side(self):
        cur = self.conn.cursor()
        cur.executemany(
            """INSERT INTO stops (id, stopName, latitude, longitude, timezone, countryCode, countryName)
               VALUES (?, ?, ?, ?, 'Europe/Berlin', 'DE', 'Deutschland')""",
            [
                (5453, 'Braunschweig Hbf', '52.252', '10.540'),
                (8, 'Berlin Hbf', '52.525', '13.369'),
            ]
        )
        cur.executemany(
            """INSERT INTO trip_stopovers (tripId, stopIndex, stopoverId, stationId, departurePlanned, arrivalPlanned)
               VALUES (?, ?, ?, ?, ?, ?)""",
            [
                (555002, 0, 1123013065, 5453, '2026-12-01T10:00:00+00:00', None),
                (555002, 1, 1123013067, 8, None, '2026-12-01T11:25:00+00:00'),
            ]
        )
        # Nur destinationId ist kaputt (Stopover-ID), originId ist bereits gültig (5453)
        cur.execute(
            """INSERT INTO journeys (statusId, tripId, originId, destinationId,
                                     originStopoverId, destinationStopoverId,
                                     departurePlanned, arrivalPlanned)
               VALUES (?, ?, ?, ?, NULL, NULL, ?, ?)""",
            (777889, 555002, 5453, 1123013067, '2026-12-01T10:00:00+00:00', '2026-12-01T11:25:00+00:00')
        )
        self.conn.commit()

        repaired = ta.repair_orphaned_journey_from_stopovers(self.conn, 777889)
        self.assertTrue(repaired)
        cur.execute("""
            SELECT originId, destinationId, originStopoverId, destinationStopoverId
            FROM journeys WHERE statusId = 777889
        """)
        self.assertEqual(cur.fetchone(), (5453, 8, 1123013065, 1123013067))


if __name__ == '__main__':
    unittest.main()
