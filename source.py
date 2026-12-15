"""Direct requests to the public biathlon results service."""

import json
import re
from html.parser import HTMLParser
from urllib.error import URLError
from urllib.parse import parse_qs, urlencode, urljoin, urlsplit
from urllib.request import Request, urlopen


HOME_URL = "https://biathlon-results.ru/"
BASE_URL = urljoin(HOME_URL, "Race/")
SPLIT_LIST = re.compile(r"\bconst\s+splitList\s*=\s*")


class RaceLinks(HTMLParser):
    def __init__(self):
        super().__init__()
        self.urls = {}

    def handle_starttag(self, tag, attrs):
        href = dict(attrs).get("href")
        if tag != "a" or not href:
            return
        url = urljoin(HOME_URL, href)
        parts = urlsplit(url)
        if (parts.scheme, parts.netloc, parts.path.rstrip("/").lower()) != (
            "https", "biathlon-results.ru", "/race"
        ):
            return
        query = parse_qs(parts.query)
        if "eventId" in query and "raceId" in query:
            key = (query["eventId"][0], query["raceId"][0])
            self.urls.setdefault(key, url)


def _read_page(url):
    with urlopen(url, timeout=20) as response:
        return response.read().decode(response.headers.get_content_charset() or "utf-8")


def discover_race_urls():
    parser = RaceLinks()
    parser.feed(_read_page(HOME_URL))
    parser.close()
    if not parser.urls:
        raise ValueError("На главной странице не найдены ссылки на гонки")
    return list(parser.urls.values())


def discover_points(url):
    page = _read_page(url)
    match = SPLIT_LIST.search(page)
    if not match:
        raise ValueError("На странице гонки отсутствует splitList")
    points, _ = json.JSONDecoder().raw_decode(page, match.end())
    if not isinstance(points, list) or not points or any(
        not isinstance(point, dict) or type(point.get("RankingNr")) is not int
        for point in points
    ):
        raise ValueError("Некорректный список контрольных точек")
    return points


def discover_races():
    for url in discover_race_urls():
        try:
            points = discover_points(url)
        except (URLError, TimeoutError, ValueError) as error:
            yield {"url": url, "points": [], "discovery_error": str(error)}
        else:
            yield {"url": url, "points": points}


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
