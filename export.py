"""Export biathlon results to a cumulative Excel workbook."""

import argparse
import json
import os
import sys
import tempfile
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.error import URLError
from urllib.parse import parse_qs, urlsplit

from openpyxl import Workbook, load_workbook

import source


SHEETS = {
    "Соревнования": (1, ("ID соревнования", "Название", "Сезон", "Даты", "Место")),
    "Гонки": (2, ("ID соревнования", "ID гонки", "Название", "Дисциплина",
                 "Категория", "Источник", "Завершённость")),
    "Участники": (3, ("ID соревнования", "ID гонки", "Номер", "Имя",
                     "Регион или команда", "Код", "Участник 1", "Участник 2",
                     "Участник 3", "Участник 4")),
    "Отметки": (4, ("ID соревнования", "ID гонки", "Номер", "ID точки",
                   "Точка", "Время", "Место", "Отставание", "Стрельба")),
    "Сводка загрузки": (2, ("ID соревнования", "ID гонки", "Выгрузка", "Подробности")),
}


def read_rows(path):
    tables = {name: {} for name in SHEETS}
    if not path.exists():
        return tables
    book = load_workbook(path, read_only=True)
    try:
        for name, (key_length, headers) in SHEETS.items():
            rows = book[name].values
            if next(rows, ()) != headers:
                raise ValueError(f"Неожиданные столбцы листа «{name}»")
            tables[name] = {row[:key_length]: row for row in rows}
    finally:
        book.close()
    return tables


def write_rows(path, tables):
    book = Workbook()
    book.remove(book.active)
    for name, (_, headers) in SHEETS.items():
        sheet = book.create_sheet(name)
        sheet.append(headers)
        sheet.freeze_panes = "A2"
        for row in tables[name].values():
            sheet.append(row)
            for cell in sheet[sheet.max_row]:
                if isinstance(cell.value, str):
                    cell.data_type = "s"
        sheet.auto_filter.ref = sheet.dimensions
    write_race_summary(book, tables)
    fd, temporary = tempfile.mkstemp(suffix=".xlsx", dir=path.parent)
    os.close(fd)
    try:
        book.save(temporary)
        os.replace(temporary, path)
    finally:
        Path(temporary).unlink(missing_ok=True)


def write_race_summary(book, tables):
    sheet = book.create_sheet("Протоколы гонок")
    participants = tables["Участники"]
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
        for cell in sheet[sheet.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
    sheet.freeze_panes = "D2"
    sheet.auto_filter.ref = sheet.dimensions
    for cells in sheet.iter_cols(min_row=1, max_row=1):
        cell = cells[0]
        sheet.column_dimensions[cell.column_letter].width = min(48, max(14, len(cell.value) + 2))
    sheet.column_dimensions["A"].width = 55
    sheet.column_dimensions["C"].width = 28


def completion_status(protocols, now):
    starts = {}
    for row in protocols.get(1, {}).get("SplitResults", []):
        value = row.get("StartTime")
        if not isinstance(value, str):
            continue
        try:
            stamp = datetime.fromisoformat(value.replace("Z", "+00:00"))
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


def merge_participant(tables, key, row):
    participants = tables["Участники"]
    fields = (
        row.get("FullName") or row.get("OriginalName"), row.get("NOCTitle"),
        row.get("NOC"), *(row.get(f"Member{i}") for i in range(1, 5)),
    )
    previous = participants.get(key, (*key, *([None] * len(fields))))
    participants[key] = (*key, *(new or old for new, old in zip(fields, previous[3:])))


def merge_protocol(tables, race_key, number, protocol):
    rows = protocol["SplitResults"]
    if any(not isinstance(row, dict) or row.get("Bib") is None for row in rows):
        raise ValueError("В строке протокола отсутствует стартовый номер")
    for row in rows:
        participant_key = (*race_key, row["Bib"])
        merge_participant(tables, participant_key, row)
        mark_key = (*participant_key, number)
        tables["Отметки"][mark_key] = (
            *mark_key, protocol.get("ProgressTitle"),
            row.get("StartTime") or row.get("Score"), row.get("Rank"),
            row.get("Diff"), row.get("ShootString"),
        )


def merge_event(events, event_id, race):
    key = (event_id,)
    _, title, season, dates, place = events.get(key, (event_id, None, None, None, None))
    new_date = race.get("event_date")
    if new_date:
        all_dates = set(dates.split(", ")) if dates else set()
        all_dates.add(new_date)
        dates = ", ".join(sorted(all_dates))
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
    for race in races:
        params = parse_qs(urlsplit(race["url"]).query)
        event_id, race_id = params["eventId"][0], params["raceId"][0]
        key = (event_id, race_id)
        if key in seen:
            continue
        seen.add(key)
        merge_event(tables["Соревнования"], event_id, race)
        tables["Гонки"].setdefault(
            key, (*key, None, None, None, race["url"], "Неизвестно")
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
                    merge_protocol(tables, key, number, protocol)
                except ValueError as error:
                    errors.append(f"{number}: {error}")
                    continue
                processed += 1
                loaded_protocols[number] = protocol
        if not errors:
            completion = completion_status(loaded_protocols, datetime.now(timezone.utc))
            if completion:
                row = tables["Гонки"][key]
                tables["Гонки"][key] = (*row[:-1], completion)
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
    return export_races(
        workbook, source.discover_races(), live=True,
        discovery_note="Обследована главная страница. Доступ к архиву не подтверждён.",
    )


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
            os.startfile(workbook)
        except OSError as error:
            messagebox.showerror("Не удалось открыть книгу", str(error), parent=window)

    open_button = ttk.Button(buttons, text="Открыть книгу", command=open_workbook, state="disabled")
    open_button.pack(side="left")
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
        application = Path(sys.executable if getattr(sys, "frozen", False) else __file__)
        workbook = application.resolve().with_name("biathlon-results.xlsx")
        if getattr(sys, "frozen", False) and len(sys.argv) == 1 and sys.platform == "win32":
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
