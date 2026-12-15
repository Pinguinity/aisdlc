"""Direct requests to the public biathlon results service."""

import json
import re
from html.parser import HTMLParser
from datetime import date
from urllib.error import URLError
from urllib.parse import parse_qs, urlencode, urljoin, urlsplit
from urllib.request import Request, urlopen


HOME_URL = "https://biathlon-results.ru/"
BASE_URL = urljoin(HOME_URL, "Race/")
SPLIT_LIST = re.compile(r"\bconst\s+splitList\s*=\s*")
RACE_DATE = re.compile(r"\b(\d{2})\.(\d{2})\.(\d{4})\b")
CITY = re.compile(r"(?:^|[.,]\s*)г\.\s+([^,]+)$", re.IGNORECASE)
MOSCOW_CLOCK = re.compile(r"(\d{1,2}:\d{2})\s*\(МСК\)", re.IGNORECASE)


class RaceLinks(HTMLParser):
    def __init__(self):
        super().__init__()
        self.races = {}
        self.event_title = None
        self.race = None
        self.text_tag = None
        self.chunks = []

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        classes = (attrs.get("class") or "").split()
        if tag == "div" and "dropdown__item" in classes:
            self.event_title = None
        if ((tag == "h2" and "headline-2" in classes)
                or (tag == "li" and self.race is not None and {"col-1", "col-9"}.intersection(classes))):
            self.text_tag = tag
            self.race_title = "col-9" in classes
            self.chunks = []
        href = attrs.get("href")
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
            self.race = {"url": url, "event_title": self.event_title}
            if self.event_title:
                city = CITY.search(self.event_title)
                if city:
                    self.race["event_place"] = city[1].strip().rstrip(".")
            self.races.setdefault(key, self.race)

    def handle_data(self, data):
        if self.text_tag is not None:
            self.chunks.append(data)

    def handle_endtag(self, tag):
        if tag == "a":
            self.race = None
        if tag != self.text_tag:
            return
        content = " ".join("".join(self.chunks).split())
        self.text_tag = None
        if tag == "h2":
            self.event_title = content or None
        elif self.race is not None and self.race_title:
            self.race["race_title"] = content
        elif self.race is not None and (match := RACE_DATE.search(content)):
            day, month, year = map(int, match.groups())
            try:
                self.race["event_date"] = date(year, month, day).isoformat()
            except ValueError:
                pass
            if MOSCOW_CLOCK.search(content):
                # The catalog gives the local clock before the explicitly labeled Moscow clock.
                clocks = re.findall(r"\b(\d{1,2}):(\d{2})\b", content)
                if len(clocks) >= 2:
                    local, moscow = (int(h) * 60 + int(m) for h, m in (clocks[0], clocks[-1]))
                    self.race["utc_offset_minutes"] = (local - moscow + 720) % 1440 - 720 + 180
                    self.race["scheduled_start"] = f"{local // 60:02d}:{local % 60:02d}:00"


def _read_page(url):
    with urlopen(url, timeout=20) as response:
        return response.read().decode(response.headers.get_content_charset() or "utf-8")


def _discover_race_entries():
    parser = RaceLinks()
    parser.feed(_read_page(HOME_URL))
    parser.close()
    if not parser.races:
        raise ValueError("На главной странице не найдены ссылки на гонки")
    return parser.races.values()


def discover_race_urls():
    return [race["url"] for race in _discover_race_entries()]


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
    for race in _discover_race_entries():
        try:
            points = discover_points(race["url"])
        except (URLError, TimeoutError, ValueError) as error:
            yield {**race, "points": [], "discovery_error": str(error)}
        else:
            yield {**race, "points": points}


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
