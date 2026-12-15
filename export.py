"""Export biathlon results to a cumulative Excel workbook."""

import argparse
import hashlib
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
    "Наблюдения": (2, ("ID соревнования", "ID гонки", "Контрольная сумма", "Начало наблюдения")),
}
OLD_PARTICIPANTS = (*SHEETS["Участники"][1][:4], "Регион или команда", "Код",
                    "Участник 1", "Участник 2", "Участник 3", "Участник 4")
ELAPSED = re.compile(r"(?:(\d+):)?(\d+):([0-5]\d)(\.\d+)?")
CLOCK = re.compile(r"(?:[01]\d|2[0-3]):[0-5]\d:[0-5]\d")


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
    formatted_gap = duration(gap.removeprefix("+").strip()) if isinstance(gap, str) else None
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
            if name in ("Команды эстафет", "Наблюдения") and name not in book:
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
    tables["Отметки"] = {key: normalize_mark(row) for key, row in tables["Отметки"].items()}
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
        if name == "Наблюдения":
            sheet.sheet_state = "hidden"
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
        point = (number, title or f"Точка {number}")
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


def merge_standings_finish(tables, race_key, standings, points):
    finish_numbers = [
        point["RankingNr"] for point in points
        if (point.get("ProgressTitle") or "").casefold().strip() == "финиш"
    ]
    if not finish_numbers:
        return
    number = finish_numbers[-1]
    for row in standings["SplitResults"]:
        key = (*race_key, row["Bib"], number)
        old = tables["Отметки"].get(key)
        if old and old[5] and old[6]:
            continue
        result = next(
            (value for value in row.values()
             if isinstance(value, dict) and (value.get("Name") or "").casefold().strip() == "финиш"),
            None,
        )
        if result:
            tables["Отметки"][key] = normalize_mark((
                *key, "Финиш", result.get("Score") or result.get("Result"),
                result.get("Rank") or row.get("Rank"), result.get("Diff"),
                row.get("Shooting"),
            ))


def completion_status(protocols, now, race=None):
    race = race or {}
    day, offset = race.get("event_date"), race.get("utc_offset_minutes")
    starts = {}
    for row in protocols.get(1, {}).get("SplitResults", []):
        value = row.get("StartTime")
        try:
            if start_clock(value) and CLOCK.fullmatch(value.strip()) and day and offset is not None:
                stamp = datetime.combine(date.fromisoformat(day), time.fromisoformat(value.strip()),
                                         timezone(timedelta(minutes=offset)))
            elif isinstance(value, str):
                stamp = datetime.fromisoformat(value.replace("Z", "+00:00"))
            else:
                continue
        except ValueError:
            continue
        if stamp.tzinfo is not None and stamp <= now:
            starts[row["Bib"]] = stamp

    passages = []
    missing_passage = False
    for number, protocol in protocols.items():
        if number in (1, 998, 999):
            continue
        for row in protocol["SplitResults"]:
            score = row.get("Score")
            try:
                start = starts[row["Bib"]]
                parts = score.split(":") if isinstance(score, str) else []
                if len(parts) not in (2, 3):
                    raise ValueError("Invalid elapsed time")
                minutes, seconds = int(parts[-2]), float(parts[-1])
                hours = int(parts[0]) if len(parts) == 3 else 0
                if not (hours >= 0 and minutes >= 0 and 0 <= seconds < 60):
                    raise ValueError("Invalid elapsed time")
                passages.append(start + timedelta(
                    hours=hours, minutes=minutes, seconds=seconds,
                ))
            except (KeyError, ValueError, OverflowError):
                missing_passage |= bool(row.get("Rank") or score)
    if not passages or max(passages) > now:
        return None
    if now - max(passages) < timedelta(minutes=30):
        return "Не завершена"
    return None if missing_passage else "Завершена"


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


def merge_protocol(tables, race_key, number, protocol, relay=False):
    rows = protocol["SplitResults"]
    if any(not isinstance(row, dict) or row.get("Bib") is None for row in rows):
        raise ValueError("В строке протокола отсутствует стартовый номер")
    for row in rows:
        participant_key = (*race_key, row["Bib"])
        merge_participant(tables, participant_key, row, relay)
        mark_key = (*participant_key, number)
        title = protocol.get("ProgressTitle")
        value = (start_clock(row.get("StartTime")) or start_clock(row.get("Score"))
                 if number == 1 else row.get("Score"))
        mark = normalize_mark((*mark_key, title, value, row.get("Rank"),
                               row.get("Diff"), row.get("ShootString") or row.get("Shooting")))
        previous = tables["Отметки"].get(mark_key)
        if previous and number == 1 and mark[5] is None:
            mark = (*mark[:5], previous[5], *mark[6:])
        tables["Отметки"][mark_key] = mark


def update_completion(tables, key, protocols, race, now, errors):
    observations = tables["Наблюдения"]
    if errors:
        observations.pop(key, None)
        return
    status = completion_status(protocols, now, race)
    basis = "Фактическое время прохождения"
    expected = {point["RankingNr"] for point in race.get("points", [])}
    passages = [
        (number, str(row["Bib"]), row.get("Score"), row.get("Rank"),
         row.get("Diff"), row.get("ShootString"))
        for number, protocol in sorted(protocols.items()) if number not in (1, 998, 999)
        for row in sorted(protocol["SplitResults"], key=lambda item: str(item["Bib"]))
        if duration(row.get("Score"))
    ]
    if status is None and passages and expected and expected.issubset(protocols):
        fingerprint = hashlib.sha256(json.dumps(passages, ensure_ascii=False).encode()).hexdigest()
        previous = observations.get(key)
        if previous and previous[2] == fingerprint:
            observed = datetime.fromisoformat(previous[3])
        else:
            observed = now
            observations[key] = (*key, fingerprint, now.isoformat())
        if now - observed >= timedelta(minutes=30):
            status, basis = "Завершена", "Оценка: протокол не изменился за 30 минут"
        elif tables["Гонки"][key][-1] == "Оценка: протокол не изменился за 30 минут":
            status, basis = "Неизвестно", None
    if status is not None:
        tables["Гонки"][key] = (*tables["Гонки"][key][:-2], status, basis)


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
                    merge_protocol(tables, key, number, protocol, relay)
                except ValueError as error:
                    errors.append(f"{number}: {error}")
                    continue
                processed += 1
                loaded_protocols[number] = protocol
        if 998 in loaded_protocols:
            merge_standings_finish(tables, key, loaded_protocols[998], race.get("points", []))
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
        if mark[3] not in (998, 999):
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
