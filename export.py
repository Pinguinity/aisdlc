"""Export biathlon results to a cumulative Excel workbook."""

import argparse
import json
import os
import sys
import tempfile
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
    fd, temporary = tempfile.mkstemp(suffix=".xlsx", dir=path.parent)
    os.close(fd)
    try:
        book.save(temporary)
        os.replace(temporary, path)
    finally:
        Path(temporary).unlink(missing_ok=True)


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
        tables["Соревнования"].setdefault((event_id,), (event_id, None, None, None, None))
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


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("manifest", nargs="?", type=Path, help="JSON с гонками и точками")
    parser.add_argument("workbook", nargs="?", type=Path, help="Путь к книге Excel")
    parser.add_argument("--live", action="store_true", help="Получить протоколы с сайта")
    args = parser.parse_args()
    if args.manifest is None:
        application = Path(sys.executable if getattr(sys, "frozen", False) else __file__)
        workbook = application.resolve().with_name("biathlon-results.xlsx")
        try:
            export_races(
                workbook, source.discover_races(), live=True,
                discovery_note="Обследована главная страница. Доступ к архиву не подтверждён.",
            )
        except (OSError, ValueError) as error:
            parser.exit(1, f"Ошибка выгрузки: {error}\n")
        return
    if args.workbook is None:
        parser.error("Для выгрузки из JSON укажите путь к книге Excel")
    with args.manifest.open(encoding="utf-8") as manifest:
        export_races(args.workbook, json.load(manifest), live=args.live)


if __name__ == "__main__":
    main()
