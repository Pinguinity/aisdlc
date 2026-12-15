"""Direct requests to the public biathlon results service."""

import json
from urllib.parse import urlencode
from urllib.request import Request, urlopen


BASE_URL = "https://biathlon-results.ru/Race/"


def _request(endpoint, event_id, race_id, ranking_number):
    form = urlencode({
        "eventId": event_id,
        "raceId": race_id,
        "rankingNr": ranking_number,
    }).encode("ascii")
    request = Request(BASE_URL + endpoint, data=form, headers={
        "Accept": "application/json",
        "Content-Type": "application/x-www-form-urlencoded",
    })
    with urlopen(request, timeout=20) as response:
        return json.load(response)


def _protocol(endpoint, event_id, race_id, ranking_number):
    payload = _request(endpoint, event_id, race_id, ranking_number)
    if not isinstance(payload, dict) or not isinstance(payload.get("SplitResults"), list):
        raise ValueError(f"Unexpected protocol response from {endpoint}")
    return payload


def get_start(event_id, race_id):
    return _protocol("GetStartSplitData", event_id, race_id, 1)


def get_split(event_id, race_id, ranking_number):
    return _protocol("GetSplitData", event_id, race_id, ranking_number)


def get_standings(event_id, race_id):
    return _protocol("GetStandings", event_id, race_id, 998)


def get_shooting_state(event_id, race_id):
    payload = _request("GetSplitData", event_id, race_id, 999)
    if not isinstance(payload, list):
        raise ValueError("Unexpected shooting state response")
    return payload
