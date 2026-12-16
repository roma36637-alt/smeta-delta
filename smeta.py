#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Смета Δ — объясняет, почему изменилась сумма сметы.

Программа сравнивает две версии сметы (старую и новую) и раскладывает
изменение итоговой суммы на понятные составляющие:

* эффект объёма работ (старая цена, новый объём);
* эффект цены за единицу (новая цена);
* эффект состава (добавленные и удалённые позиции).

Результат — автономный HTML-отчёт, который можно просто открыть
в браузере или отправить заказчику. Без зависимостей и без интернета.

Поддерживаются файлы CSV (разделитель определяется автоматически) и,
если установлен openpyxl, файлы Excel .xlsx.

Запуск без параметров показывает встроенный пример:
    python smeta.py --demo
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import webbrowser
from dataclasses import dataclass
from decimal import Decimal, ROUND_HALF_UP
from html import escape
from io import StringIO
from pathlib import Path

__version__ = "1.1.0"

ZERO = Decimal("0.00")
CENT = Decimal("0.01")
HUNDRED = Decimal("100")

FIELDS = {"id", "name", "qty", "price"}
REQUIRED_ORDER_HINT = "id;name;qty;price"

# Разделители, которые мы пробуем, если файл не распознан как «;».
DELIMITERS = (";", "\t", ",", "|")

DEMO_OLD = """id;name;qty;price
paint;Покраска стен (м2);10;500
prep;Подготовка стен;1;3000
cleanup;Уборка;1;400
"""

DEMO_NEW = """id;name;qty;price
paint;Покраска стен (м2);12;550
prep;Подготовка стен;1;3000
delivery;Доставка;1;900
"""


# --------------------------------------------------------------------------- #
# Деньги и числа
# --------------------------------------------------------------------------- #
def rounded(value: Decimal) -> Decimal:
    """Округляет до копеек по правилам бухгалтерии (половина вверх)."""
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def rub(value: Decimal, signed: bool = False) -> str:
    """Форматирует сумму как «1 234,56 ₽» (тонкий пробел как разделитель)."""
    spec = "+,.2f" if signed and value != ZERO else ",.2f"
    return format(value, spec).replace(",", "\u202f").replace(".", ",") + " ₽"


def format_qty(value: Decimal) -> str:
    """Компактно печатает количество: 12,5 вместо 12.500."""
    text = format(value.normalize(), "f")
    if "." in text:
        text = text.rstrip("0").rstrip(".")
    return (text or "0").replace(".", ",")


def parse_number(text: str, places: int) -> Decimal:
    """Разбирает неотрицательное число с необязательной группировкой тысяч."""
    value = text.strip().replace(",", ".")
    value = value.replace("\u00a0", " ").replace("\u202f", " ")
    integer = r"(?:[0-9]{1,9}|[0-9]{1,3}(?: [0-9]{3}){1,2})"
    pattern = rf"{integer}(?:\.[0-9]{{1,{places}}})?"
    if not re.fullmatch(pattern, value):
        raise ValueError(
            f"{text!r}: нужно неотрицательное число (пробелы только между группами тысяч), "
            f"до {places} знаков после запятой"
        )
    return Decimal(value.replace(" ", ""))


# --------------------------------------------------------------------------- #
# Модель данных
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class Item:
    name: str
    qty: Decimal
    price: Decimal

    @property
    def total(self) -> Decimal:
        return rounded(self.qty * self.price)


@dataclass
class Change:
    code: str
    status: str
    before: Item | None
    after: Item | None
    delta: Decimal
    qty_effect: Decimal
    price_effect: Decimal
    scope_effect: Decimal

    @property
    def kind(self) -> str:
        if self.before is None:
            return "added"
        if self.after is None:
            return "removed"
        return "changed"


# --------------------------------------------------------------------------- #
# Чтение смет
# --------------------------------------------------------------------------- #
def detect_delimiter(sample: str) -> str:
    """Подбирает разделитель по первой непустой строке."""
    header = next((line for line in sample.splitlines() if line.strip()), "")
    best, best_count = ";", 0
    for candidate in DELIMITERS:
        count = header.count(candidate)
        if count > best_count:
            best, best_count = candidate, count
    if best_count == 0:
        # Попробуем csv.Sniffer как запасной вариант.
        try:
            return csv.Sniffer().sniff(sample, delimiters="".join(DELIMITERS)).delimiter
        except csv.Error:
            return ";"
    return best


def read_estimate(stream, source: str) -> dict[str, Item]:
    """Читает смету из потока в формате id;name;qty;price."""
    sample = stream.read()
    if isinstance(sample, bytes):
        sample = sample.decode("utf-8-sig")
    stream.seek(0)

    delimiter = detect_delimiter(sample)
    reader = csv.DictReader(StringIO(sample), delimiter=delimiter, strict=True)
    header = reader.fieldnames or []
    if len(header) != len(FIELDS) or set(header) != FIELDS:
        raise ValueError(
            f"{source}: ожидаются колонки {REQUIRED_ORDER_HINT} "
            f"(разделитель {delimiter!r} найден)"
        )

    items: dict[str, Item] = {}
    for row in reader:
        try:
            if None in row or any(row[key] is None for key in FIELDS):
                raise ValueError("в строке должно быть 4 поля")

            code = row["id"].strip()
            name = row["name"].strip()
            if not code or not name:
                raise ValueError("id и название не должны быть пустыми")
            if code in items:
                raise ValueError(f"повторяется id {code!r}")

            items[code] = Item(
                name, parse_number(row["qty"], 3), parse_number(row["price"], 2)
            )
        except ValueError as error:
            raise ValueError(
                f"{source}, строка {reader.line_num}: {error}"
            ) from error

    if not items:
        raise ValueError(f"{source}: смета пуста")
    return items


def read_xlsx(path: Path) -> dict[str, Item]:
    """Читает первый лист .xlsx. Требует необязательный пакет openpyxl."""
    try:
        from openpyxl import load_workbook  # type: ignore
    except ImportError as error:  # pragma: no cover - зависит от окружения
        raise ValueError(
            "для файлов .xlsx установите openpyxl: pip install openpyxl"
        ) from error

    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.active
    rows = sheet.iter_rows(values_only=True)
    try:
        header = [str(cell).strip() if cell is not None else "" for cell in next(rows)]
    except StopIteration as error:
        raise ValueError(f"{path}: книга Excel пуста") from error

    if len(header) != len(FIELDS) or set(header) != FIELDS:
        raise ValueError(f"{path}: ожидаются колонки {REQUIRED_ORDER_HINT}")
    index = {name: header.index(name) for name in FIELDS}

    items: dict[str, Item] = {}
    for line, raw in enumerate(rows, start=2):
        if raw is None or all(cell is None for cell in raw):
            continue
        cells = ["" if cell is None else str(cell) for cell in raw]
        try:
            code = cells[index["id"]].strip()
            name = cells[index["name"]].strip()
            if not code or not name:
                raise ValueError("id и название не должны быть пустыми")
            if code in items:
                raise ValueError(f"повторяется id {code!r}")
            items[code] = Item(
                name,
                parse_number(cells[index["qty"]], 3),
                parse_number(cells[index["price"]], 2),
            )
        except (ValueError, IndexError) as error:
            raise ValueError(f"{path}, строка {line}: {error}") from error

    if not items:
        raise ValueError(f"{path}: смета пуста")
    return items


def read_file(path) -> dict[str, Item]:
    """Читает смету из CSV или XLSX в зависимости от расширения."""
    path = Path(path)
    if not path.exists():
        raise ValueError(f"файл не найден: {path}")
    if path.suffix.lower() in {".xlsx", ".xlsm"}:
        return read_xlsx(path)
    if path.suffix.lower() == ".xls":
        raise ValueError("старый формат .xls не поддержан, сохраните файл как .xlsx")
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return read_estimate(stream, str(path))


# --------------------------------------------------------------------------- #
# Анализ
# --------------------------------------------------------------------------- #
def describe(item: Item | None) -> str:
    if item is None:
        return "—"
    return (
        f"{item.name} · {format_qty(item.qty)} × {rub(item.price)} "
        f"= {rub(item.total)}"
    )


def analyse(before: dict[str, Item], after: dict[str, Item]) -> dict:
    """Считает разложение изменения суммы и собирает список строк."""
    old_total = sum((item.total for item in before.values()), ZERO)
    new_total = sum((item.total for item in after.values()), ZERO)

    qty_total = price_total = scope_total = ZERO
    changes: list[Change] = []

    for code in before.keys() | after.keys():
        old, new = before.get(code), after.get(code)
        if old == new:
            continue

        start = old.total if old else ZERO
        end = new.total if new else ZERO
        delta = end - start
        qty_effect = price_effect = scope_effect = ZERO

        if old is None or new is None:
            status = "Добавлено" if old is None else "Удалено"
            scope_effect = delta
        else:
            # Сначала считаем новый объём по старой цене,
            # затем применяем новую цену.
            middle = rounded(new.qty * old.price)
            qty_effect = middle - start
            price_effect = end - middle

            changes_list = []
            if old.name != new.name:
                changes_list.append("название")
            if old.qty != new.qty:
                changes_list.append("объём")
            if old.price != new.price:
                changes_list.append("цена")
            status = "Изменилось: " + ", ".join(changes_list)

        qty_total += qty_effect
        price_total += price_effect
        scope_total += scope_effect

        changes.append(
            Change(code, status, old, new, delta, qty_effect, price_effect, scope_effect)
        )

    changes.sort(key=lambda c: (-abs(c.delta), c.code))

    added = sum(1 for c in changes if c.kind == "added")
    removed = sum(1 for c in changes if c.kind == "removed")
    changed = sum(1 for c in changes if c.kind == "changed")

    return {
        "old_total": old_total,
        "new_total": new_total,
        "delta": new_total - old_total,
        "qty_effect": qty_total,
        "price_effect": price_total,
        "scope_effect": scope_total,
        "changes": changes,
        "counts": {"added": added, "removed": removed, "changed": changed},
    }


def verb_delta(delta: Decimal) -> str:
    if delta > ZERO:
        return "выросла"
    if delta < ZERO:
        return "снизилась"
    return "не изменилась"


def headline(result: dict) -> str:
    """Главная фраза: почему изменилась сумма."""
    delta = result["delta"]
    if delta == ZERO and not result["changes"]:
        return "Изменений нет: версии сметы совпадают."

    parts = []
    for label, value in (
        ("объём работ", result["qty_effect"]),
        ("цены за единицу", result["price_effect"]),
        ("состав работ", result["scope_effect"]),
    ):
        if value != ZERO:
            parts.append(f"{label} {rub(value, True)}")

    if delta == ZERO:
        return (
            "Сумма не изменилась, но состав работ перестроился: "
            + ", ".join(parts)
            + "."
        )

    text = f"Смета {verb_delta(delta)} на {rub(abs(delta))}"
    if parts:
        text += ": " + ", ".join(parts)
    return text + "."


# --------------------------------------------------------------------------- #
# Отчёты
# --------------------------------------------------------------------------- #
def build_json(result: dict, title: str) -> str:
    payload = {
        "title": title,
        "version": __version__,
        "old_total": str(result["old_total"]),
        "new_total": str(result["new_total"]),
        "delta": str(result["delta"]),
        "qty_effect": str(result["qty_effect"]),
        "price_effect": str(result["price_effect"]),
        "scope_effect": str(result["scope_effect"]),
        "counts": result["counts"],
        "summary": headline(result),
        "changes": [
            {
                "id": c.code,
                "status": c.status,
                "kind": c.kind,
                "before": describe(c.before),
                "after": describe(c.after),
                "delta": str(c.delta),
                "qty_effect": str(c.qty_effect),
                "price_effect": str(c.price_effect),
                "scope_effect": str(c.scope_effect),
            }
            for c in result["changes"]
        ],
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


def _cell(value: Decimal, extra: str = "") -> str:
    """Ячейка с суммой и цветом по знаку."""
    if value > ZERO:
        cls = "pos"
    elif value < ZERO:
        cls = "neg"
    else:
        cls = "zero"
    text = rub(value, True) if value != ZERO else rub(ZERO)
    return f"<td class='num {cls}{extra}'>{escape(text)}</td>"


def build_report(result: dict, title: str) -> str:
    old_total = result["old_total"]
    new_total = result["new_total"]
    delta = result["delta"]

    rows = []
    for change in result["changes"]:
        cells = [
            f"<td class='code'>{escape(change.code)}</td>",
            f"<td>{escape(change.status)}</td>",
            f"<td>{escape(describe(change.before))}</td>",
            f"<td>{escape(describe(change.after))}</td>",
            _cell(change.delta),
            _cell(change.qty_effect),
            _cell(change.price_effect),
            _cell(change.scope_effect),
        ]
        rows.append("<tr>" + "".join(cells) + "</tr>")

    if rows:
        body = "".join(rows)
    else:
        body = '<tr><td colspan="8" class="empty">Изменений нет.</td></tr>'

    percent = ""
    if old_total:
        percent = f" ({rub(delta / old_total * HUNDRED, True)}%)"

    stats = [
        ("Было", rub(old_total), "neutral"),
        ("Стало", rub(new_total), "neutral"),
        ("Разница", rub(delta, True), "pos" if delta > ZERO else "neg" if delta < ZERO else "zero"),
        ("Из-за объёма", rub(result["qty_effect"], True), _sign(result["qty_effect"])),
        ("Из-за цены за единицу", rub(result["price_effect"], True), _sign(result["price_effect"])),
        ("Добавлено / удалено", rub(result["scope_effect"], True), _sign(result["scope_effect"])),
    ]
    cards = "".join(
        f"<div class='card {cls}'><span class='label'>{escape(label)}</span>"
        f"<strong>{escape(value)}</strong></div>"
        for label, value, cls in stats
    )

    counts = result["counts"]
    subtitle = (
        f"Позиций изменено: {counts['changed']} · "
        f"добавлено: {counts['added']} · удалено: {counts['removed']}"
    )

    return f"""<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{escape(title)}</title>
<style>
:root {{
  --ink: #172033; --muted: #5b6b85; --line: #d9e0ec;
  --pos: #b42318; --neg: #067647; --accent: #2a5bd7;
}}
* {{ box-sizing: border-box; }}
body {{ font: 16px/1.5 system-ui, -apple-system, Segoe UI, Roboto, sans-serif;
       color: var(--ink); max-width: 1200px; margin: 32px auto; padding: 0 16px; }}
h1 {{ margin: 0 0 4px; font-size: 1.7rem; }}
h2 {{ margin: 32px 0 8px; font-size: 1.2rem; }}
.verdict {{ font-size: 1.15rem; margin: 12px 0 20px; padding: 14px 16px;
           border-left: 4px solid var(--accent); background: #f2f6ff;
           border-radius: 0 10px 10px 0; }}
.subtitle {{ color: var(--muted); margin: 0; }}
.summary {{ display: grid; gap: 12px;
           grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); }}
.card {{ display: flex; flex-direction: column; gap: 4px; padding: 14px;
        border-radius: 10px; background: #eef3ff; }}
.card .label {{ color: var(--muted); font-size: .82rem; }}
.card strong {{ font-size: 1.3rem; }}
.card.pos {{ background: #fdecea; }} .card.pos strong {{ color: var(--pos); }}
.card.neg {{ background: #e7f6ee; }} .card.neg strong {{ color: var(--neg); }}
.card.zero strong {{ color: var(--muted); }}
.table-wrap {{ overflow-x: auto; border: 1px solid var(--line); border-radius: 10px; }}
table {{ border-collapse: collapse; width: 100%; min-width: 900px; }}
th, td {{ text-align: left; padding: 10px 12px; border-bottom: 1px solid var(--line);
         vertical-align: top; }}
th {{ background: #f5f7fb; font-size: .85rem; position: sticky; top: 0; }}
tbody tr:last-child td {{ border-bottom: none; }}
td.num {{ text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }}
td.code {{ font-family: ui-monospace, Consolas, monospace; }}
td.pos {{ color: var(--pos); }} td.neg {{ color: var(--neg); }}
td.zero {{ color: var(--muted); }}
td.empty {{ text-align: center; color: var(--muted); padding: 24px; }}
footer {{ margin-top: 24px; color: var(--muted); font-size: .85rem; }}
@media print {{
  body {{ margin: 0; max-width: none; }}
  th {{ position: static; }}
  .card {{ border: 1px solid var(--line); }}
}}
</style>
</head>
<body>
<h1>{escape(title)}</h1>
<p class="subtitle">{escape(subtitle)}</p>
<p class="verdict">{escape(headline(result))}{escape(percent)}</p>
<div class="summary">{cards}</div>
<h2>Изменённые позиции</h2>
<p class="subtitle">Сначала строки с наибольшим изменением суммы.</p>
<div class="table-wrap">
<table>
<thead><tr>
<th>ID</th><th>Что изменилось</th><th>Было</th><th>Стало</th>
<th>Разница</th><th>Объём</th><th>Цена</th><th>Состав</th>
</tr></thead>
<tbody>{body}</tbody>
</table>
</div>
<footer>
Суммы округляются до копеек по каждой строке. Если изменились и объём,
и цена, сначала меняем объём по старой цене, затем применяем новую цену.
Вклад объёма, цены и состава в сумме даёт общую разницу.<br>
Смета Δ v{__version__}
</footer>
</body>
</html>
"""


def _sign(value: Decimal) -> str:
    if value > ZERO:
        return "pos"
    if value < ZERO:
        return "neg"
    return "zero"


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def configure_console() -> None:
    """Не даёт печати упасть на консоли Windows с кодировкой cp1251."""
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):  # pragma: no cover
            pass


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="smeta",
        description="Смета Δ — сравнение двух версий сметы и разбор причин "
                    "изменения суммы.",
    )
    parser.add_argument("old", nargs="?", help="старая смета (.csv или .xlsx)")
    parser.add_argument("new", nargs="?", help="новая смета (.csv или .xlsx)")
    parser.add_argument("--demo", action="store_true",
                        help="запуск на встроенном примере")
    parser.add_argument("-o", "--output", default="report.html",
                        help="имя HTML-отчёта (по умолчанию report.html)")
    parser.add_argument("--json", metavar="FILE",
                        help="дополнительно сохранить результат в JSON")
    parser.add_argument("--title", default="Смета Δ: почему изменилась сумма",
                        help="заголовок отчёта / название проекта")
    parser.add_argument("--open", action="store_true",
                        help="открыть отчёт в браузере после создания")
    parser.add_argument("--force", action="store_true",
                        help="перезаписать существующий отчёт")
    parser.add_argument("--version", action="version",
                        version=f"Смета Δ {__version__}")
    return parser


def run(args, parser) -> int:
    try:
        if args.demo:
            before = read_estimate(StringIO(DEMO_OLD), "Демо: старая смета")
            after = read_estimate(StringIO(DEMO_NEW), "Демо: новая смета")
        else:
            before, after = read_file(args.old), read_file(args.new)

        result = analyse(before, after)
        report = build_report(result, args.title)

        output = Path(args.output)
        if output.exists() and not args.force:
            parser.exit(2, f"Файл {output} уже существует. "
                           f"Укажи другое имя через -o или добавь --force.\n")
        output.parent.mkdir(parents=True, exist_ok=True)
        output.write_text(report, encoding="utf-8")

        if args.json:
            Path(args.json).write_text(
                build_json(result, args.title), encoding="utf-8"
            )

        print(headline(result))
        print(f"Открой отчёт в браузере: {output.resolve()}")

        if args.open:
            webbrowser.open(output.resolve().as_uri())
        return 0
    except FileExistsError:
        parser.exit(2, "Файл уже существует. Укажи другое имя через -o.\n")
    except (OSError, ValueError, csv.Error) as error:
        parser.exit(2, f"Ошибка: {error}\n")
    return 2


def main(argv=None) -> int:
    configure_console()
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.demo and (args.old or args.new):
        parser.error("--demo запускается без входных файлов")
    if not args.demo and not (args.old and args.new):
        parser.error("укажи два файла смет или используй --demo")

    return run(args, parser)


if __name__ == "__main__":
    sys.exit(main())
