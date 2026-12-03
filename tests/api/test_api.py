"""HTTP API over a tiny processed-data folder and journal (see conftest)."""

from fastapi.testclient import TestClient

from imsa_api.app import create_app

from .conftest import BASE, write_journal


def test_health_and_races(client):
    health = client.get("/health").json()
    assert health["status"] == "ok"
    assert {"laps", "race_results", "pit_stops"} <= set(health["tables"])
    assert client.get("/races").json() == [
        {
            "season": 2025,
            "series": "mpc",
            "series_name": "IMSA Michelin Pilot Challenge",
            "event": "Indy RC",
        }
    ]
    assert client.get("/races", params={"series": "wsc"}).json() == []
    assert client.get("/races", params={"series": "f1"}).status_code == 422


def test_results_are_ordered_and_keep_car_numbers_as_text(client):
    rows = client.get(f"{BASE}/results").json()
    assert [r["number"] for r in rows] == ["44", "021"]
    assert rows[1]["gap_first_laps"] == 2
    assert client.get("/races/2025/mpc/Nowhere/results").status_code == 404


def test_laps_filters(client):
    assert len(client.get(f"{BASE}/laps").json()) == 8
    car = client.get(f"{BASE}/laps", params={"car": "021"}).json()
    assert {lap["number"] for lap in car} == {"021"}
    green = client.get(f"{BASE}/laps", params={"car": "44", "green_only": True}).json()
    assert [lap["lap_number"] for lap in green] == [2, 3, 5]  # no yellow, no pit lap


def test_pace_ranks_within_class_on_green_laps(client):
    pace = client.get(f"{BASE}/pace", params={"top": 2}).json()
    assert [(p["number"], p["class_rank"]) for p in pace] == [("44", 1), ("021", 2)]
    assert pace[0]["best_lap_s"] == 90.5 and pace[0]["top2_mean_s"] == 90.75
    assert pace[1]["green_laps"] == 1
    assert client.get(f"{BASE}/pace", params={"top": 0}).status_code == 422


def test_stints_split_at_pit_stops(client):
    stints = client.get(f"{BASE}/stints", params={"car": "44"}).json()
    assert [(s["first_lap"], s["last_lap"], s["driver"]) for s in stints] == [
        (1, 3, "Ann Lee"),
        (4, 5, "Bo Ray"),
    ]


def test_cautions(client):
    assert client.get(f"{BASE}/cautions", params={"car": "44"}).json() == [
        {"start": 0.5, "end": 1.5, "flag": "FCY"}
    ]
    assert len(client.get(f"{BASE}/cautions").json()) == 2  # 021 also yellow on lap 3


def test_pit_stops(client):
    stops = client.get(f"{BASE}/pit-stops").json()
    assert len(stops) == 1 and stops[0]["pit_time_seconds"] == 45.0
    assert client.get(f"{BASE}/pit-stops", params={"car": "021"}).json() == []


def test_live_feed(client):
    status = client.get("/live/status").json()
    assert status["status"] == "LIVE" and status["cars"] == 1
    car = client.get("/live/cars/96").json()
    assert car["values"] == {"last_lap_s": "90.876", "driver": "Smith, J"}  # latest wins
    assert client.get("/live/cars/7").status_code == 404
    assert [c["car"] for c in client.get("/live/cars").json()] == ["*", "96"]


def test_live_status_goes_stale_then_offline(tmp_path):
    for age, expected in ((30, "STALE"), (600, "OFFLINE")):
        root = tmp_path / str(age)
        app = create_app(root / "none", write_journal(root, heartbeat_age_s=age))
        assert TestClient(app).get("/live/status").json()["status"] == expected


def test_without_data_the_api_says_how_to_get_it(tmp_path):
    client = TestClient(create_app(tmp_path / "empty", tmp_path / "no-journals"))
    assert client.get("/health").json()["status"] == "no data"
    response = client.get("/races")
    assert response.status_code == 503 and "imsa-aggregate" in response.json()["detail"]
    assert client.get("/live/status").json() == {
        "status": "OFFLINE",
        "heartbeat_age_s": None,
        "journal": None,
        "cars": 0,
    }
