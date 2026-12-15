"""Export biathlon results to a cumulative Excel workbook."""

import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path
from urllib.error import URLError
from urllib.parse import parse_qs, urlsplit

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

import source


SHEETS = {
    "Соревнования": (1, ("ID соревнования", "Название", "Сезон", "Даты", "Место")),
    "Гонки": (2, ("ID соревнования", "ID гонки", "Название", "Дисциплина",
                 "Категория", "Источник", "Завершённость", "Основание")),
    "Участники": (3, ("ID соревнования", "ID гонки", "Номер", "Имя",
                     "Регион", "Код")),
    "Команды эстафет": (3, ("ID соревнования", "ID гонки", "Номер", "Команда",
                          "Регион", "Код", "Состав")),
    "Отметки": (4, ("ID соревнования", "ID гонки", "Номер", "ID точки",
                   "Точка", "Время", "Место", "Отставание", "Стрельба")),
    "Сводка загрузки": (2, ("ID соревнования", "ID гонки", "Выгрузка", "Подробности")),
    "Время отметок": (2, ("ID соревнования", "ID гонки", "Последняя отметка", "Основание")),
}
OLD_PARTICIPANTS = (*SHEETS["Участники"][1][:4], "Регион или команда", "Код",
                    "Участник 1", "Участник 2", "Участник 3", "Участник 4")
ELAPSED = re.compile(r"(?:(\d+):)?(\d+):([0-5]\d)(\.\d+)?")
CLOCK = re.compile(r"(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d")
SCHEDULED_START = "Старт (по расписанию)"
PASSAGE_BASIS = "Время последней известной отметки"


def duration(value):
    if not isinstance(value, str):
        return None
    match = ELAPSED.fullmatch(value.strip().replace(",", "."))
    if not match:
        return None
    hours, minutes, seconds, fraction = match.groups()
    if hours is not None and int(minutes) >= 60:
        return None
    prefix = f"{int(hours):02d}:" if hours is not None else ""
    return f"{prefix}{int(minutes):02d}:{seconds}{fraction or '.0'}"


def start_clock(value):
    if not isinstance(value, str):
        return None
    if CLOCK.fullmatch(value.strip()):
        return value.strip()
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00")).time().isoformat(timespec="seconds")
    except ValueError:
        return None


def normalize_mark(row):
    number, raw_time, place, gap = row[3], row[5], row[6], row[7]
    formatted_time = start_clock(raw_time) if number == 1 else duration(raw_time)
    raw_gap = str(gap).strip().removeprefix("+").strip().replace(",", ".") if gap is not None else ""
    formatted_gap = duration(raw_gap)
    if not formatted_gap and (seconds := re.fullmatch(r"(\d+)(\.\d+)?", raw_gap)):
        minutes, remainder = divmod(int(seconds[1]), 60)
        formatted_gap = f"{minutes:02d}:{remainder:02d}{seconds[2] or '.0'}"
    if formatted_gap:
        formatted_gap = "+" + formatted_gap
    elif number != 1 and str(place) == "1" and gap in (None, "", 0):
        formatted_gap = "+00:00.0"
    else:
        formatted_gap = "—"
    return (*row[:5], formatted_time, place, formatted_gap, row[8])


def read_rows(path):
    tables = {name: {} for name in SHEETS}
    if not path.exists():
        return tables
    book = load_workbook(path, read_only=True)
    try:
        for name, (key_length, headers) in SHEETS.items():
            if name in ("Команды эстафет", "Время отметок") and name not in book:
                continue
            rows = book[name].values
            actual_headers = next(rows, ())
            if name == "Участники" and actual_headers == OLD_PARTICIPANTS:
                for row in rows:
                    members = [str(member) for member in row[6:] if member]
                    if members:
                        tables["Команды эстафет"][row[:3]] = (*row[:6], "\n".join(members))
                    else:
                        tables[name][row[:3]] = row[:6]
                continue
            if name == "Гонки" and actual_headers == headers[:-1]:
                tables[name] = {row[:key_length]: (*row, None) for row in rows}
                continue
            if actual_headers != headers:
                raise ValueError(f"Неожиданные столбцы листа «{name}»")
            if name == "Команды эстафет":
                tables[name].update((row[:key_length], row) for row in rows)
                continue
            tables[name] = {row[:key_length]: row for row in rows}
    finally:
        book.close()
    tables["Отметки"] = {
        key: normalize_mark(row) for key, row in tables["Отметки"].items()
        if key[3] not in (998, 999)
    }
    for key, row in tables["Гонки"].items():
        if row[-1] == "Оценка: протокол не изменился за 30 минут":
            tables["Гонки"][key] = (*row[:-2], "Неизвестно", "Нет времени прохождения")
    return tables


def format_sheet(sheet):
    for column in sheet.iter_cols():
        header = column[0]
        header.font = Font(bold=True)
        header.alignment = Alignment(wrap_text=True, vertical="center")
        size = max(
            (len(line) for cell in column for line in str(cell.value or "").splitlines()),
            default=0,
        )
        sheet.column_dimensions[header.column_letter].width = min(48, max(13, size + 3))
        for cell in column[1:]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
                cell.alignment = Alignment(wrap_text=True, vertical="top")
    sheet.row_dimensions[1].height = 44
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def write_rows(path, tables):
    book = Workbook()
    book.remove(book.active)
    for name, (_, headers) in SHEETS.items():
        sheet = book.create_sheet(name)
        sheet.append(headers)
        for row in tables[name].values():
            sheet.append(row)
        format_sheet(sheet)
        if name == "Время отметок":
            sheet.sheet_state = "hidden"
        if name == "Гонки":
            for index in (3, 4):
                if not any(row[index] for row in tables[name].values()):
                    sheet.column_dimensions[get_column_letter(index + 1)].hidden = True
    write_race_summary(book, tables)
    write_finish_sheets(book, tables)
    fd, temporary = tempfile.mkstemp(suffix=".xlsx", dir=path.parent)
    os.close(fd)
    try:
        book.save(temporary)
        os.replace(temporary, path)
    finally:
        Path(temporary).unlink(missing_ok=True)


def write_race_summary(book, tables):
    sheet = book.create_sheet("Протоколы гонок")
    participants = tables["Участники"] | tables["Команды эстафет"]
    races = tables["Гонки"]
    marks_by_participant = defaultdict(dict)
    points = set()
    for mark in tables["Отметки"].values():
        event_id, race_id, bib, number, title, time, place, gap, shooting = mark
        if number == 1 and not time:
            continue
        point = (number, "Старт" if number == 1 else title or f"Точка {number}")
        if number == 1 and title == SCHEDULED_START:
            time += " (по расписанию)"
        points.add(point)
        marks_by_participant[event_id, race_id, bib][point] = (time, shooting, place, gap)
    ordered = sorted(points)
    headers = ["Гонка", "Номер", "Участник или команда"]
    for _, title in ordered:
        headers.extend(f"{title} — {field}" for field in ("Время", "Штрафы", "Место", "Отставание"))
    sheet.append(headers)
    for key, participant in participants.items():
        race = races[key[:2]]
        race_label = f"{race[2] or race[1]} ({race[0]})"
        row = [race_label, key[2], participant[3] or participant[4]]
        for point in ordered:
            row.extend(marks_by_participant[key].get(point, (None,) * 4))
        sheet.append(row)
    format_sheet(sheet)
    sheet.freeze_panes = "D2"


def write_finish_sheets(book, tables):
    finish = defaultdict(list)
    entrants = tables["Участники"] | tables["Команды эстафет"]
    for mark in tables["Отметки"].values():
        if mark[3] not in (1, 998, 999) and "финиш" in (mark[4] or "").casefold() and (
            mark[5] or mark[6]
        ):
            finish[mark[:2]].append(mark)
    for key, marks in finish.items():
        race = tables["Гонки"][key]
        base = re.sub(r"[\\/*?:\[\]]", " ", f"Финиш {race[2] or race[1]}").strip("' ")
        title = base[:31].rstrip("' ")
        used = {name.casefold() for name in book.sheetnames}
        suffix = 2
        while title.casefold() in used:
            tail = f" {suffix}"
            title = base[:31 - len(tail)].rstrip("' ") + tail
            suffix += 1
        sheet = book.create_sheet(title)
        sheet.append(("Номер", "Спортсмен или команда", "Время", "Штрафы", "Место", "Отставание"))
        for mark in sorted(marks, key=lambda item: int(item[6]) if str(item[6]).isdigit() else float("inf")):
            entrant = entrants.get(mark[:3])
            sheet.append((mark[2], entrant[3] if entrant else None, mark[5], mark[8], mark[6], mark[7]))
        format_sheet(sheet)


def point_label(value):
    title = value.casefold()
    if title.strip() == "финиш":
        return "финиш"
    if "перед" not in title and (shoot := re.search(r"(\d+).*(рубеж|трельб)", title)):
        return f"рубеж {shoot[1]}"
    return re.sub(r"\W+", "", title)


def merge_standings_points(tables, race_key, standings, points):
    by_label = defaultdict(set)
    point_titles = {}
    for point in points:
        number = point["RankingNr"]
        if number in (1, 998, 999):
            continue
        point_titles[number] = point.get("ProgressTitle") or point.get("ShortTitle")
        for title in (point.get("ProgressTitle"), point.get("ShortTitle")):
            if title:
                by_label[point_label(title)].add(number)
    for row in standings["SplitResults"]:
        for field, result in row.items():
            if not field.startswith("Intermediate") or not isinstance(result, dict) or not result.get("Name"):
                continue
            numbers = by_label.get(point_label(result["Name"]), ())
            if len(numbers) != 1:
                continue
            number, = numbers
            key = (*race_key, row["Bib"], number)
            fallback = normalize_mark((
                *key, point_titles[number], result.get("Score") or result.get("Result"),
                result.get("Rank"), result.get("Diff"),
                row.get("Shooting") if point_label(result["Name"]) == "финиш" else None,
            ))
            if not fallback[5]:
                continue
            old = tables["Отметки"].get(key)
            if old:
                fallback = (*old[:5], old[5] or fallback[5], old[6] or fallback[6],
                            fallback[7] if old[7] == "—" else old[7], old[8] or fallback[8])
            tables["Отметки"][key] = fallback


def scheduled_starts(rows, race, race_id):
    title = f"{race.get('race_title') or ''} {race_id}".casefold()
    if not rows:
        return {}
    if "масс-старт" in title or "масс старт" in title or "massstart" in title or "эстафет" in title:
        clock = race.get("scheduled_start")
        return {row["Bib"]: clock for row in rows if clock}
    if "пасьют" in title or "преследован" in title or "pursuit" in title:
        return {}
    if "суперспринт" in title or "supersprint" in title:
        if "квалификац" not in title and "qualification" not in title:
            return {}
        step = 15
    elif any(word in title for word in ("спринт", "btsprint", "индивидуальн", "individual")):
        step = 30
    else:
        return {}
    try:
        bibs = [int(row["Bib"]) for row in rows]
    except (TypeError, ValueError):
        return {}
    if sorted(bibs) != list(range(min(bibs), max(bibs) + 1)):
        return {}
    anchors = []
    for bib, row in zip(bibs, rows):
        clock = start_clock(row.get("StartTime")) or start_clock(row.get("Score"))
        if clock:
            start = time.fromisoformat(clock)
            anchors.append(start.hour * 3600 + start.minute * 60 + start.second - bib * step)
    if len(anchors) < 2 or len(set(anchors)) != 1:
        return {}
    offsets = [anchors[0] + bib * step for bib in bibs]
    if not all(0 <= value < 86400 for value in offsets):
        return {}
    return {
        row["Bib"]: str(timedelta(seconds=value)).zfill(8)
        for row, value in zip(rows, offsets)
        if str(row.get("Score") or "").casefold().strip() in ("старт.", "старт")
    }


def clock_stamp(value, day, offset):
    if not isinstance(value, str):
        return None
    try:
        if CLOCK.fullmatch(value.strip()) and day and offset is not None:
            return datetime.combine(date.fromisoformat(day), time.fromisoformat(value.strip()),
                                    timezone(timedelta(minutes=offset)))
        stamp = datetime.fromisoformat(value.replace("Z", "+00:00"))
        return stamp if stamp.tzinfo is not None else None
    except ValueError:
        return None


def latest_passage(rows, marks, race, now):
    day, offset = race.get("event_date"), race.get("utc_offset_minutes")
    starts = {}
    for row in rows:
        stamp = clock_stamp(row.get("StartTime"), day, offset) or clock_stamp(row.get("Score"), day, offset)
        if stamp is not None and stamp <= now:
            starts[row["Bib"]] = (stamp, False)
    for row in marks:
        if row[3] == 1 and row[4] == SCHEDULED_START and row[2] not in starts:
            stamp = clock_stamp(row[5], day, offset)
            if stamp is not None and stamp <= now:
                starts[row[2]] = (stamp, True)
    passages = []
    for row in marks:
        bib, number, elapsed = row[2], row[3], row[5]
        if number in (1, 998, 999) or bib not in starts or elapsed is None:
            continue
        parts = elapsed.split(":")
        seconds = float(parts[-1]) + int(parts[-2]) * 60 + (int(parts[0]) * 3600 if len(parts) == 3 else 0)
        start, estimated = starts[bib]
        try:
            passage = start + timedelta(seconds=seconds)
        except OverflowError:
            continue
        if passage <= now:
            passages.append((passage, estimated))
    return max(passages, key=lambda item: (item[0], not item[1]), default=(None, False))


def load_protocols(event_id, race_id, points):
    for number in dict.fromkeys([1, *points, 998, 999]):
        try:
            if number == 1:
                result = source.get_start(event_id, race_id)
            elif number == 998:
                result = source.get_standings(event_id, race_id)
            elif number == 999:
                result = source.get_shooting_state(event_id, race_id)
            else:
                result = source.get_split(event_id, race_id, number)
        except (URLError, TimeoutError, ValueError) as error:
            yield number, None, str(error)
        else:
            yield number, result, None


def merge_participant(tables, key, row, relay):
    members = [str(row[f"Member{i}"]) for i in range(1, 5) if row.get(f"Member{i}")]
    is_team = bool(members or relay or key in tables["Команды эстафет"])
    participants = tables["Команды эстафет" if is_team else "Участники"]
    name = row.get("FullName") or row.get("OriginalName") or row.get("Name")
    region = row.get("NOCTitle") or row.get("RegionTitle")
    fields = (name, region, row.get("NOC") or row.get("Region"))
    if is_team:
        old_entry = tables["Участники"].pop(key, None)
        if old_entry is not None:
            participants.setdefault(key, (*old_entry, None))
        fields = (name or region, *fields[1:], "\n".join(members) or None)
    previous = participants.get(key, (*key, *([None] * len(fields))))
    participants[key] = (*key, *(new or old for new, old in zip(fields, previous[3:])))


def merge_protocol(tables, race_key, number, protocol, relay=False, schedule=None):
    rows = protocol["SplitResults"]
    if any(not isinstance(row, dict) or row.get("Bib") is None for row in rows):
        raise ValueError("В строке протокола отсутствует стартовый номер")
    for row in rows:
        participant_key = (*race_key, row["Bib"])
        merge_participant(tables, participant_key, row, relay)
        if number == 998:
            continue
        mark_key = (*participant_key, number)
        title = protocol.get("ProgressTitle")
        value = (start_clock(row.get("StartTime")) or start_clock(row.get("Score"))
                 if number == 1 else row.get("Score"))
        if number == 1 and not value and schedule and row["Bib"] in schedule:
            value = schedule[row["Bib"]]
            title = SCHEDULED_START
        mark = normalize_mark((*mark_key, title, value, row.get("Rank"),
                               row.get("Diff"), row.get("ShootString") or row.get("Shooting")))
        previous = tables["Отметки"].get(mark_key)
        if previous and mark[5] is None:
            title = previous[4] if number == 1 else mark[4] or previous[4]
            mark = (*mark[:4], title, previous[5], mark[6] or previous[6],
                    previous[7] if mark[7] == "—" else mark[7], mark[8] or previous[8])
        if number == 1 and previous and previous[5] and previous[4] != SCHEDULED_START and title == SCHEDULED_START:
            mark = previous
        tables["Отметки"][mark_key] = mark


def update_completion(tables, key, protocols, race, now, errors):
    starts = protocols.get(1, {}).get("SplitResults", [])
    marks = [row for mark_key, row in tables["Отметки"].items() if mark_key[:2] == key]
    latest, estimated = latest_passage(starts, marks, race, now)
    known = tables["Время отметок"]
    saved = known.get(key)
    passage_basis = f"{PASSAGE_BASIS} (старт по расписанию)" if estimated else PASSAGE_BASIS
    if saved:
        stamp = clock_stamp(saved[2], None, None)
        if stamp is not None and stamp <= now and (latest is None or stamp > latest):
            latest = stamp
            passage_basis = saved[3]
    old = tables["Гонки"][key]
    if latest is not None:
        timestamp = latest.isoformat()
        known[key] = (*key, timestamp, passage_basis)
        status = "Завершена" if now - latest >= timedelta(minutes=30) else "Не завершена"
        basis = f"{passage_basis}: {timestamp}"
    elif old[-1] == "Фактическое время прохождения":
        return
    else:
        status = "Неизвестно"
        basis = ("Ошибка загрузки протокола" if errors else "Нет времени прохождения"
                 if any(row[3] not in (1, 998, 999) and row[5] for row in marks)
                 else "Нет пройденных отметок")
    tables["Гонки"][key] = (*old[:-2], status, basis)


def merge_event(events, event_id, race):
    key = (event_id,)
    _, title, season, dates, place = events.get(key, (event_id, None, None, None, None))
    new_date = race.get("event_date")
    if new_date:
        all_dates = set(dates.split(", ")) if dates else set()
        all_dates.add(new_date)
        dates = ", ".join(sorted(all_dates))
    season = race.get("season") or season
    if not season and dates:
        try:
            first = date.fromisoformat(dates.split(", ")[0])
        except ValueError:
            pass
        else:
            year = first.year - (first.month < 7)
            season = f"{year}/{year + 1}"
    events[key] = (
        event_id, race.get("event_title") or title, season, dates,
        race.get("event_place") or place,
    )


def export_races(path, races, *, live=False, discovery_note=None):
    path = Path(path)
    tables = read_rows(path)
    summary = tables["Сводка загрузки"]
    summary.clear()
    summary[(None, None)] = ()
    seen = set()
    processed_races = 0
    now = datetime.now(timezone.utc)
    for event_key in tuple(tables["Соревнования"]):
        merge_event(tables["Соревнования"], event_key[0], {})
    for race in races:
        params = parse_qs(urlsplit(race["url"]).query)
        event_id, race_id = params["eventId"][0], params["raceId"][0]
        key = (event_id, race_id)
        if key in seen:
            continue
        seen.add(key)
        merge_event(tables["Соревнования"], event_id, race)
        tables["Гонки"].setdefault(
            key, (*key, None, None, None, race["url"], "Неизвестно", None)
        )
        if race.get("race_title"):
            old = tables["Гонки"][key]
            tables["Гонки"][key] = (*key, race["race_title"], *old[3:])
        relay = "эстафет" in (tables["Гонки"][key][2] or "").casefold() or any(
            "relay" in (point.get("RankingMode") or "").casefold() for point in race.get("points", [])
        )
        if live:
            protocols = load_protocols(*key, [point["RankingNr"] for point in race["points"]])
        else:
            protocols = ((int(n), data, None) for n, data in race["protocols"].items())
        errors = []
        if race.get("discovery_error"):
            errors.append(f"Контрольные точки: {race['discovery_error']}")
        processed = 0
        loaded_protocols = {}
        for number, protocol, error in protocols:
            if error is not None:
                errors.append(f"{number}: {error}")
                continue
            if number != 999:
                try:
                    schedule = (scheduled_starts(protocol["SplitResults"], race, race_id)
                                if number == 1 and all(isinstance(row, dict) and row.get("Bib") is not None
                                                       for row in protocol["SplitResults"]) else None)
                    merge_protocol(tables, key, number, protocol, relay, schedule)
                except ValueError as error:
                    errors.append(f"{number}: {error}")
                    continue
                processed += 1
                loaded_protocols[number] = protocol
        if 998 in loaded_protocols:
            merge_standings_points(tables, key, loaded_protocols[998], race.get("points", []))
        update_completion(tables, key, loaded_protocols, race, now, errors)
        processed_races += bool(processed)
        status = "Обработана"
        if errors:
            status = "Частично" if processed else "Ошибка"
        summary[key] = (*key, status, "\n".join(errors) or None)
    totals = f"Обнаружено гонок: {len(seen)}. Обработано гонок: {processed_races}."
    if discovery_note:
        totals += f" {discovery_note}"
    summary[(None, None)] = (None, None, "Итого", totals)
    write_rows(path, tables)
    partial = any(row[2] in ("Частично", "Ошибка") for row in summary.values())
    return totals, partial


def export_current_races(workbook):
    if sys.platform == "darwin" and getattr(sys, "frozen", False):
        workbook.parent.mkdir(parents=True, exist_ok=True)
    return export_races(
        workbook, source.discover_races(), live=True,
        discovery_note="Обследована главная страница. Доступ к архиву не подтверждён.",
    )


def default_workbook():
    if getattr(sys, "frozen", False):
        if sys.platform == "darwin":
            return Path.home() / "Documents" / "biathlon-results.xlsx"
        application = Path(sys.executable)
    else:
        application = Path(__file__)
    return application.resolve().with_name("biathlon-results.xlsx")


def open_workbook_file(workbook):
    if sys.platform == "darwin":
        result = subprocess.run(["/usr/bin/open", str(workbook)], capture_output=True, text=True)
        if result.returncode:
            raise OSError(result.stderr.strip() or "macOS не смогла открыть книгу")
    else:
        os.startfile(workbook)


def athlete_results(tables, query):
    words = query.casefold().replace("ё", "е").split()
    if not words:
        return {}
    marks = defaultdict(list)
    for mark in tables["Отметки"].values():
        if mark[3] not in (998, 999) and (mark[3] != 1 or mark[5]):
            marks[mark[:3]].append(mark)
    matches = {}
    entrants = tables["Участники"] | tables["Команды эстафет"]
    for key, entrant in entrants.items():
        team = key in tables["Команды эстафет"]
        names = (entrant[6] or "").splitlines() if team else [entrant[3] or ""]
        race = tables["Гонки"].get(key[:2])
        race_name = (race[2] or race[1]) if race else key[1]
        for name in names:
            normalized = name.casefold().replace("ё", "е")
            if not all(word in normalized for word in words):
                continue
            context = " · ".join(str(part) for part in (race_name, entrant[4], key[2], key[0]) if part)
            label = f"{name} · {context}"
            if team:
                label += f" · {entrant[3] or 'эстафета'} (время команды)"
            if label in matches:
                label += f" · {key[1]}"
            matches[label] = [
                (mark[4] or f"Точка {mark[3]}", mark[5] or "—", mark[7] or "—")
                for mark in sorted(marks[key], key=lambda item: item[3])
            ]
    return matches


def show_athlete_search(window, workbook):
    import tkinter as tk
    from tkinter import messagebox, ttk

    try:
        tables = read_rows(workbook)
    except Exception as error:
        messagebox.showerror("Не удалось прочитать книгу", str(error), parent=window)
        return
    popup = tk.Toplevel(window)
    popup.title("Поиск спортсмена")
    popup.minsize(720, 380)
    panel = ttk.Frame(popup, padding=16)
    panel.pack(fill="both", expand=True)
    ttk.Label(panel, text="Фамилия и имя").pack(anchor="w")
    query = ttk.Entry(panel)
    query.pack(fill="x", pady=(4, 8))
    choices = ttk.Combobox(panel, state="readonly")
    hint = ttk.Label(panel)
    results = ttk.Treeview(panel, columns=("point", "time", "gap"), show="headings")
    for column, heading, width in (("point", "Контрольная точка", 360),
                                   ("time", "Время", 120), ("gap", "Отставание", 120)):
        results.heading(column, text=heading)
        results.column(column, width=width)
    matches = {}

    def select(_event=None):
        results.delete(*results.get_children())
        for row in matches.get(choices.get(), ()):
            results.insert("", "end", values=row)

    def search(_event=None):
        nonlocal matches
        matches = athlete_results(tables, query.get())
        choices.configure(values=list(matches))
        choices.set(next(iter(matches), ""))
        hint.configure(text=f"Найдено записей: {len(matches)}" if matches else "Совпадений нет")
        select()

    ttk.Button(panel, text="Найти", command=search).pack(anchor="w")
    hint.pack(anchor="w", pady=(8, 4))
    choices.pack(fill="x", pady=(0, 8))
    scroll = ttk.Scrollbar(panel, orient="vertical", command=results.yview)
    scroll.pack(side="right", fill="y")
    results.configure(yscrollcommand=scroll.set)
    results.pack(fill="both", expand=True)
    query.bind("<Return>", search)
    choices.bind("<<ComboboxSelected>>", select)
    query.focus_set()


def show_export_window(workbook):
    import tkinter as tk
    from tkinter import messagebox, ttk

    window = tk.Tk()
    window.title("Выгрузка результатов биатлона")
    window.minsize(530, 200)
    panel = ttk.Frame(window, padding=20)
    panel.pack(fill="both", expand=True)
    status = tk.StringVar(master=window, value="Загружаем гонки и протоколы…")
    ttk.Label(panel, textvariable=status, wraplength=480, justify="left").pack(anchor="w")
    progress = ttk.Progressbar(panel, mode="indeterminate")
    progress.pack(fill="x", pady=12)
    progress.start()
    buttons = ttk.Frame(panel)
    buttons.pack(fill="x", pady=(12, 0))

    def open_workbook():
        try:
            open_workbook_file(workbook)
        except OSError as error:
            messagebox.showerror("Не удалось открыть книгу", str(error), parent=window)

    open_button = ttk.Button(buttons, text="Открыть книгу", command=open_workbook, state="disabled")
    open_button.pack(side="left")
    search_button = ttk.Button(buttons, text="Найти спортсмена",
                               command=lambda: show_athlete_search(window, workbook),
                               state="normal" if workbook.is_file() else "disabled")
    search_button.pack(side="left", padx=8)
    close_button = ttk.Button(buttons, text="Закрыть", command=window.destroy, state="disabled")
    close_button.pack(side="right")

    def run_export():
        try:
            return export_current_races(workbook), None
        except Exception as error:
            return None, str(error) or type(error).__name__

    with ThreadPoolExecutor(max_workers=1) as executor:
        result = executor.submit(run_export)

        def close_when_done():
            if result.done():
                window.destroy()

        def show_result():
            if not result.done():
                window.after(100, show_result)
                return
            progress.stop()
            progress.pack_forget()
            close_button.configure(state="normal")
            report, error = result.result()
            if error is not None:
                status.set(f"Не удалось создать книгу.\n\n{error}")
            else:
                totals, partial = report
                note = "\nПодробности ошибок — на листе «Сводка загрузки»." if partial else ""
                status.set(f"Книга сохранена:\n{workbook}\n\n{totals}{note}")
                open_button.configure(state="normal")
                search_button.configure(state="normal")

        window.protocol("WM_DELETE_WINDOW", close_when_done)
        window.after(0, show_result)
        window.mainloop()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", nargs="?", type=Path, help="JSON с гонками и точками")
    parser.add_argument("workbook", nargs="?", type=Path, help="Путь к книге Excel")
    parser.add_argument("--live", action="store_true", help="Получить протоколы с сайта")
    args = parser.parse_args()
    if args.manifest is None:
        workbook = default_workbook()
        if getattr(sys, "frozen", False) and len(sys.argv) == 1 and sys.platform in ("win32", "darwin"):
            show_export_window(workbook)
            return
        try:
            export_current_races(workbook)
        except (OSError, ValueError) as error:
            parser.exit(1, f"Ошибка выгрузки: {error}\n")
        return
    if args.workbook is None:
        parser.error("Для выгрузки из JSON укажите путь к книге Excel")
    with args.manifest.open(encoding="utf-8") as manifest:
        export_races(args.workbook, json.load(manifest), live=args.live)


if __name__ == "__main__":
    main()
