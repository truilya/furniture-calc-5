# utils/excel_generator.py
"""
Разбор JSON-ответа ИИ в pandas.DataFrame и генерация xlsx по JSON-шаблону
(templates/excel_template.json, загружается в config.EXCEL_TEMPLATE).

Код не знает конкретных полей: колонки, заголовки, группы, формулы,
верхние и нижние служебные строки берутся из шаблона. Чтобы добавить
или изменить колонку, правьте шаблон (и промпт, если поле приходит от ИИ).

Формат шаблона
--------------
freeze_rows   — (необяз.) сколько верхних строк листа зафиксировать при
                прокрутке (freeze panes): целое число >= 0. Поставляемый
                шаблон задаёт 3 — служебная строка ввода и две строки
                шапки; 0 или отсутствие ключа — прокрутка без фиксации.
defaults      — (необяз.) оформление по умолчанию:
                    style       — база для ВСЕХ ячеек (данные, шапка,
                                  подписи, итоги);
                    format      — база формата значений (данные, ячейки
                                  ввода сверху, итоговые ячейки);
                    header      — {"style": {...}} только для шапки;
                    label       — {"style": {...}} только для подписей
                                  служебных строк;
                    value_cell  — {"style": {...}} только для ячеек-значений
                                  служебных строк (ввод сверху и итоги снизу).
                Порядок применения: defaults.style -> (встроенный вид
                области | defaults.<область>.style) -> style конкретной
                колонки или ячейки. Встроенный вид шапки, подписей и
                ячеек-значений сильнее defaults.style, поэтому глобальные
                настройки не ломают служебные строки; переопределить их
                можно через defaults.header / .label / .value_cell.
columns[] — список колонок слева направо:
    key           — внутреннее имя (ключ в JSON ответа ИИ и колонка DataFrame)
    label         — заголовок в Excel
    source        — "ai" (значение из ответа модели),
                    "manual" (пустая, заполняет пользователь),
                    "formula" (формула Excel, поле "formula")
    group         — (необяз.) общий заголовок над соседними колонками
    type          — (необяз.) "list": значение — массив, каждый элемент
                    выводится в отдельной строке
    item_level    — (необяз., по умолчанию true) ячейки колонки объединяются
                    по вертикали, если у позиции несколько строк
    width         — (необяз.) ширина колонки; иначе подбирается автоматически
    style         — (необяз.) оформление ячеек данных колонки
    header_style  — (необяз.) оформление ячейки этой колонки в шапке
    format        — (необяз.) формат значения колонки
    formula       — для source="formula"
    wrap          — устаревшее, оставлено для совместимости: style.wrap
    number_format — устаревшее, оставлено для совместимости: format.mask

top_rows[]    — строки НАД шапкой: id, label, input_column
                (под подписью объединяются ячейки до input_column,
                сама ячейка ввода остаётся пустой),
                style (необяз., оформление ячейки ввода),
                label_style (необяз., оформление подписи),
                format (необяз., формат значения ячейки ввода)
footer_rows[] — строки ПОД таблицей (итоги). В одной строке может быть
                несколько итоговых ячеек:
                    label        — подпись строки
                    label_column — (необяз.) колонка подписи, по умолчанию первая
                    label_style  — (необяз.) оформление подписи
                    cells[]      — итоговые ячейки: column, formula,
                                   id (необяз., имя ячейки для {@id} в формулах),
                                   input (необяз., true — ячейка ручного ввода
                                   без формулы; value — значение по умолчанию),
                                   style (необяз.), format (необяз.),
                                   number_format (необяз., устаревшее = format.mask),
                                   end_column (необяз., объединить ячейки
                                   от column до end_column включительно)
                Подпись объединяется от label_column до первой итоговой ячейки.
                Старый формат value_column + formula читается как одна ячейка.

Блок style (оформление ячейки):
    horizontal    — general | left | center | right | fill | justify |
                    centerContinuous | distributed;
    vertical      — top | center | bottom | justify | distributed
                    (у данных по умолчанию top);
    align         — шорткат: задаёт сразу horizontal и vertical
                    (center | justify | distributed);
    wrap          — перенос по словам;
    font_size     — размер шрифта в пунктах;
    bold, italic  — начертание;
    color         — цвет шрифта "RRGGBB" или "AARRGGBB".
    Неизвестный ключ — TemplateError (защита от опечаток).

Блок format (формат значения):
    type            — "text" (значение пишется как есть), "number",
                      "currency";
    mask            — точный код формата Excel; если задан, побеждает
                      и не пересобирается: "#,##0.00\" ₽\"", "#,##0.000\" м³\"";
    decimals        — знаков после запятой (по умолчанию 0 у number,
                      2 у currency);
    symbol          — символ валюты (по умолчанию "₽");
    symbol_position — "suffix" (по умолчанию) или "prefix";
    symbol_space    — пробел между числом и символом; по умолчанию есть
                      при suffix и нет при prefix: «1 234,50 ₽», но «$1 234,50»;
    thousands       — группировать разряды (по умолчанию да).
    Формат — только отображение: значения НЕ приводятся к числу, поэтому
    type="number"/"currency" имеет смысл, когда в ячейке уже число или
    результат формулы.
    В коде OOXML разделитель разрядов — всегда ",", десятичный — всегда ".";
    Excel показывает их по локали пользователя.

Плейсхолдеры в формулах:
    {key}        — ячейка колонки key в текущей строке позиции
    {key:range}  — диапазон данных колонки key (первая—последняя строка)
    {@id}        — абсолютный адрес ячейки ввода из top_rows или итоговой
                   ячейки footer_rows (cells[].id); циклы проверяет Excel

Формулы пишутся с английскими именами функций и запятой между
аргументами: так они хранятся в xlsx, Excel сам покажет их в локали
пользователя (ЕСЛИ, И, ЕЧИСЛО, ;).
"""
from __future__ import annotations

import io
import json
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from config import EXCEL_TEMPLATE
from utils.normalizer import render_characteristic


class ResponseParsingError(Exception):
    """Ошибка разбора ответа ИИ в табличный вид."""


class TemplateError(Exception):
    """Ошибка в JSON-шаблоне Excel."""


_PLACEHOLDER_RE = re.compile(r"\{(@?)([A-Za-z0-9_]+)(?::(range))?\}")
_VALID_SOURCES = {"ai", "manual", "formula"}

# --- блоки оформления (style) и формата значений (format) ------------------
_HORIZONTAL_VALUES = (
    "general", "left", "center", "right", "fill", "justify",
    "centerContinuous", "distributed",
)
_VERTICAL_VALUES = ("top", "center", "bottom", "justify", "distributed")
# Значения, допустимые и по горизонтали, и по вертикали (для шортката "align").
_ALIGN_BOTH_VALUES = ("center", "justify", "distributed")
_STYLE_KEYS = {
    "align", "horizontal", "vertical", "wrap",
    "font_size", "bold", "italic", "color",
}
_FORMAT_KEYS = {
    "type", "mask", "decimals", "symbol", "symbol_position", "symbol_space", "thousands",
}
_FORMAT_TYPES = ("text", "number", "currency")
_SYMBOL_POSITIONS = ("prefix", "suffix")
_DEFAULT_CURRENCY_SYMBOL = "₽"
_MAX_DECIMALS = 6
_MAX_FONT_SIZE = 409
_DEFAULTS_KEYS = {"style", "format", "header", "label", "value_cell"}
_DEFAULTS_AREAS = ("header", "label", "value_cell")
_COLOR_RE = re.compile(r"#?(?:[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})")

# Встроенный вид областей: то оформление, которое генератор ставил жёстко
# до появления блоков style/format. Структура шаблона его не меняет.
_AREA_BASE = {
    "data": {"vertical": "top"},
    "header": {"horizontal": "center", "vertical": "center", "bold": True, "wrap": True},
    "label": {"horizontal": "right", "bold": True},
    "value_cell": {"horizontal": "center", "bold": True},
}


# ---------------------------------------------------------------------------
# Работа с шаблоном
# ---------------------------------------------------------------------------

def _is_list_column(col: dict) -> bool:
    return col.get("type") == "list"


def _is_item_level(col: dict) -> bool:
    return col.get("item_level", True)


# ---------------------------------------------------------------------------
# Оформление и формат значений
# ---------------------------------------------------------------------------

def _block(obj, key: str) -> dict:
    """Возвращает вложенный блок-объект шаблона или пустой словарь."""
    if not isinstance(obj, dict):
        return {}
    value = obj.get(key)
    return value if isinstance(value, dict) else {}


def _merge(*blocks: dict) -> dict:
    """Сливает блоки оформления по ключам: побеждает последний."""
    merged: dict = {}
    for block in blocks:
        if block:
            merged.update(block)
    return merged


def _style_block(obj, key: str = "style") -> dict:
    """
    Блок оформления объекта с развёрнутым шорткатом align.

    Разворачиваем на уровне конкретного блока, а не при отрисовке: иначе
    align не смог бы перекрыть vertical/horizontal, унаследованные от
    defaults или от встроенного вида области.
    """
    style = _block(obj, key)
    if "align" not in style:
        return style
    expanded = dict(style)
    expanded.setdefault("horizontal", style["align"])
    expanded.setdefault("vertical", style["align"])
    return expanded


def _template_defaults(template: dict, area: str) -> dict:
    """
    Базовое оформление области с учётом defaults шаблона.

    defaults.style — глобальная база. У шапки, подписей и ячеек-значений
    встроенный вид сильнее неё (глобальные настройки не должны ломать
    служебные строки); у данных — слабее (top можно переопределить).
    """
    defaults = template.get("defaults")
    if not isinstance(defaults, dict):
        defaults = {}
    global_style = _style_block(defaults)
    area_base = _AREA_BASE.get(area, {})
    if area == "data":
        return _merge(area_base, global_style)
    return _merge(global_style, area_base, _style_block(defaults.get(area), "style"))


def _resolve_data_style(template: dict, col: dict) -> dict:
    """Оформление ячеек данных колонки (+ устаревший ключ col.wrap)."""
    col_style = dict(_style_block(col))
    if "wrap" in col and "wrap" not in col_style:
        col_style["wrap"] = col["wrap"]
    return _merge(_template_defaults(template, "data"), col_style)


def _resolve_header_style(template: dict, col: dict) -> dict:
    """Оформление ячейки колонки в шапке."""
    return _merge(
        _template_defaults(template, "header"), _style_block(col, "header_style")
    )


def _resolve_label_style(template: dict, row: dict) -> dict:
    """Оформление подписи служебной строки (сверху или снизу)."""
    return _merge(
        _template_defaults(template, "label"), _style_block(row, "label_style")
    )


def _resolve_value_cell_style(template: dict, obj: dict) -> dict:
    """Оформление ячейки-значения служебной строки (ввод сверху, итог снизу)."""
    return _merge(_template_defaults(template, "value_cell"), _style_block(obj))


def _resolve_format(template: dict, obj) -> dict:
    """Блок format объекта с учётом глобального defaults.format."""
    defaults = template.get("defaults")
    base = _block(defaults, "format") if isinstance(defaults, dict) else {}
    return _merge(base, _block(obj, "format"))


def _number_mask(thousands: bool, decimals: int) -> str:
    """Код числового формата Excel без валюты."""
    integer = "#,##0" if thousands else "0"
    if decimals <= 0:
        return integer
    return integer + "." + "0" * decimals


def _build_number_format(fmt: dict, legacy: str | None = None) -> str | None:
    """
    Собирает код числового формата Excel из блока format.

    Явный 'mask' (и устаревший 'number_format') берётся дословно;
    иначе код собирается из type/decimals/symbol/symbol_position/thousands.
    """
    mask = fmt.get("mask")
    if mask:
        return str(mask)
    if legacy:
        return str(legacy)
    kind = fmt.get("type")
    if not kind:
        return None
    if kind == "text":
        return "@"

    thousands = fmt.get("thousands", True)
    default_decimals = 0 if kind == "number" else 2
    decimals = int(fmt.get("decimals", default_decimals))
    number_mask = _number_mask(bool(thousands), decimals)
    if kind == "number":
        return number_mask

    symbol = fmt.get("symbol", _DEFAULT_CURRENCY_SYMBOL)
    if not symbol:
        return number_mask
    position = fmt.get("symbol_position", "suffix")
    # Разделитель по умолчанию — как принято в записи: «1 234,50 ₽», но «$1 234,50».
    space = fmt.get("symbol_space", position == "suffix")
    symbol_text = str(symbol)
    if space:
        symbol_text = symbol_text + " " if position == "prefix" else " " + symbol_text
    literal = '"{}"'.format(symbol_text.replace('"', '""'))
    if position == "prefix":
        return literal + number_mask
    return number_mask + literal


def _number_format(template: dict, obj) -> str | None:
    """Код числового формата для колонки или служебной ячейки."""
    legacy = obj.get("number_format") if isinstance(obj, dict) else None
    return _build_number_format(_resolve_format(template, obj), legacy)


def _normalize_color(color) -> str | None:
    """Приводит "RRGGBB"/"AARRGGBB" к виду, который понимает openpyxl."""
    if not color:
        return None
    value = str(color).lstrip("#").upper()
    if len(value) == 6:
        value = "FF" + value
    return value


def _apply_style(cell, style: dict) -> None:
    """
    Ставит оформление ячейке одним Alignment и одним Font.

    Шрифт собирается целиком из настроенных ключей: openpyxl сбрасывает
    размер, если задать только Font(bold=True) поверх уже настроенного
    font_size. Если ключей шрифта нет, шрифт ячейки не трогаем — остаётся
    шрифт по умолчанию, как было до появления блоков style.
    """
    cell.alignment = Alignment(
        horizontal=style.get("horizontal", style.get("align")),
        vertical=style.get("vertical", style.get("align")),
        wrap_text=style.get("wrap"),
    )
    font_kwargs: dict = {}
    if style.get("font_size") is not None:
        font_kwargs["size"] = style["font_size"]
    if style.get("bold") is not None:
        font_kwargs["bold"] = style["bold"]
    if style.get("italic") is not None:
        font_kwargs["italic"] = style["italic"]
    color = _normalize_color(style.get("color"))
    if color:
        font_kwargs["color"] = color
    if font_kwargs:
        cell.font = Font(**font_kwargs)


def _validate_style_block(style, where: str) -> None:
    """Проверяет блок style и ловит опечатки в ключах."""
    if not isinstance(style, dict):
        raise TemplateError(f"{where}: 'style' должен быть объектом.")
    unknown = set(style) - _STYLE_KEYS
    if unknown:
        raise TemplateError(
            f"{where}: неизвестные ключи оформления {sorted(unknown)}; "
            f"допустимо: {sorted(_STYLE_KEYS)}."
        )
    if "align" in style and style["align"] not in _ALIGN_BOTH_VALUES:
        raise TemplateError(
            f"{where}: align={style['align']!r} недопустим "
            f"(допустимо: {list(_ALIGN_BOTH_VALUES)})."
        )
    if "horizontal" in style and style["horizontal"] not in _HORIZONTAL_VALUES:
        raise TemplateError(
            f"{where}: horizontal={style['horizontal']!r} недопустим "
            f"(допустимо: {list(_HORIZONTAL_VALUES)})."
        )
    if "vertical" in style and style["vertical"] not in _VERTICAL_VALUES:
        raise TemplateError(
            f"{where}: vertical={style['vertical']!r} недопустим "
            f"(допустимо: {list(_VERTICAL_VALUES)})."
        )
    for key in ("wrap", "bold", "italic"):
        if key in style and not isinstance(style[key], bool):
            raise TemplateError(f"{where}: {key} должен быть true или false.")
    if "font_size" in style:
        size = style["font_size"]
        if isinstance(size, bool) or not isinstance(size, (int, float)):
            raise TemplateError(f"{where}: font_size должен быть числом.")
        if not 0 < size <= _MAX_FONT_SIZE:
            raise TemplateError(
                f"{where}: font_size={size} вне диапазона 0..{_MAX_FONT_SIZE}."
            )
    if "color" in style and not _COLOR_RE.fullmatch(str(style["color"])):
        raise TemplateError(
            f"{where}: color={style['color']!r} — ожидается 'RRGGBB' или 'AARRGGBB'."
        )


def _validate_format_block(fmt, where: str) -> None:
    """Проверяет блок format."""
    if not isinstance(fmt, dict):
        raise TemplateError(f"{where}: 'format' должен быть объектом.")
    unknown = set(fmt) - _FORMAT_KEYS
    if unknown:
        raise TemplateError(
            f"{where}: неизвестные ключи формата {sorted(unknown)}; "
            f"допустимо: {sorted(_FORMAT_KEYS)}."
        )
    if "type" in fmt and fmt["type"] not in _FORMAT_TYPES:
        raise TemplateError(
            f"{where}: type={fmt['type']!r} недопустим "
            f"(допустимо: {list(_FORMAT_TYPES)})."
        )
    if not fmt.get("type") and not fmt.get("mask"):
        raise TemplateError(f"{where}: нужен 'type' или 'mask'.")
    if "mask" in fmt and (not isinstance(fmt["mask"], str) or not fmt["mask"].strip()):
        raise TemplateError(f"{where}: mask должен быть непустой строкой.")
    if "decimals" in fmt:
        decimals = fmt["decimals"]
        if isinstance(decimals, bool) or not isinstance(decimals, int):
            raise TemplateError(f"{where}: decimals должен быть целым числом.")
        if not 0 <= decimals <= _MAX_DECIMALS:
            raise TemplateError(
                f"{where}: decimals={decimals} вне диапазона 0..{_MAX_DECIMALS}."
            )
    if "symbol" in fmt and not isinstance(fmt["symbol"], str):
        raise TemplateError(f"{where}: symbol должен быть строкой.")
    if "symbol_position" in fmt and fmt["symbol_position"] not in _SYMBOL_POSITIONS:
        raise TemplateError(
            f"{where}: symbol_position={fmt['symbol_position']!r} недопустим "
            f"(допустимо: {list(_SYMBOL_POSITIONS)})."
        )
    if "thousands" in fmt and not isinstance(fmt["thousands"], bool):
        raise TemplateError(f"{where}: thousands должен быть true или false.")
    if "symbol_space" in fmt and not isinstance(fmt["symbol_space"], bool):
        raise TemplateError(f"{where}: symbol_space должен быть true или false.")


def _validate_cell_config(obj, where: str) -> None:
    """Проверяет style/format/устаревшие ключи ячейки или строки шаблона."""
    if not isinstance(obj, dict):
        return
    for key in ("style", "header_style", "label_style"):
        if key in obj:
            _validate_style_block(obj[key], f"{where}.{key}")
    if "format" in obj:
        _validate_format_block(obj["format"], f"{where}.format")
        if obj.get("number_format"):
            raise TemplateError(
                f"{where}: заданы и 'format.mask', и 'number_format' — "
                f"оставьте что-то одно."
            )
    if "number_format" in obj and (
        not isinstance(obj["number_format"], str) or not obj["number_format"].strip()
    ):
        raise TemplateError(f"{where}: number_format должен быть непустой строкой.")
    if "wrap" in obj and not isinstance(obj["wrap"], bool):
        raise TemplateError(f"{where}: wrap должен быть true или false.")


def _validate_defaults(defaults) -> None:
    """Проверяет корневой блок defaults."""
    if defaults is None:
        return
    if not isinstance(defaults, dict):
        raise TemplateError("'defaults' должен быть объектом.")
    unknown = set(defaults) - _DEFAULTS_KEYS
    if unknown:
        raise TemplateError(
            f"defaults: неизвестные ключи {sorted(unknown)}; "
            f"допустимо: {sorted(_DEFAULTS_KEYS)}."
        )
    if "style" in defaults:
        _validate_style_block(defaults["style"], "defaults.style")
    if "format" in defaults:
        _validate_format_block(defaults["format"], "defaults.format")
    for area in _DEFAULTS_AREAS:
        if area not in defaults:
            continue
        block = defaults[area]
        if not isinstance(block, dict):
            raise TemplateError(
                f"defaults.{area} должен быть объектом вида {{\"style\": {{...}}}}."
            )
        unknown = set(block) - {"style"}
        if unknown:
            raise TemplateError(
                f"defaults.{area}: неизвестные ключи {sorted(unknown)}; "
                f"допустимо: style."
            )
        if "style" in block:
            _validate_style_block(block["style"], f"defaults.{area}.style")


def _validate_freeze_rows(value) -> None:
    """Проверяет корневой ключ freeze_rows: целое число строк >= 0."""
    if value is None:
        return
    # bool — это тоже int, но true/false здесь бессмысленны.
    if isinstance(value, bool) or not isinstance(value, int) or value < 0:
        raise TemplateError(
            f"'freeze_rows' должен быть целым числом строк >= 0 "
            f"(сколько верхних строк зафиксировать), получено {value!r}."
        )


def validate_template(template: dict) -> None:
    """Проверяет шаблон и бросает TemplateError с понятным текстом."""
    columns = template.get("columns")
    if not isinstance(columns, list) or not columns:
        raise TemplateError("В шаблоне нет непустого списка 'columns'.")

    _validate_freeze_rows(template.get("freeze_rows"))
    _validate_defaults(template.get("defaults"))

    keys: list[str] = []
    for col in columns:
        key = col.get("key")
        if not key:
            raise TemplateError(f"У колонки нет 'key': {col}")
        if key in keys:
            raise TemplateError(f"Ключ колонки повторяется: {key}")
        keys.append(key)
        if "label" not in col:
            raise TemplateError(f"У колонки '{key}' нет 'label'.")
        source = col.get("source")
        if source not in _VALID_SOURCES:
            raise TemplateError(
                f"У колонки '{key}' неверный source: {source!r} "
                f"(допустимо: {sorted(_VALID_SOURCES)})."
            )
        if source == "formula" and not col.get("formula"):
            raise TemplateError(f"У формульной колонки '{key}' нет 'formula'.")
        _validate_cell_config(col, f"Колонка '{key}'")

    top_ids = []
    for row in template.get("top_rows", []):
        if row.get("input_column") not in keys:
            raise TemplateError(f"top_rows: неизвестная input_column в {row}")
        if not row.get("id"):
            raise TemplateError(f"top_rows: у строки нет 'id': {row}")
        top_ids.append(row["id"])
        _validate_cell_config(row, f"top_rows[{row['id']}]")

    for row in template.get("footer_rows", []):
        label_key = row.get("label_column", keys[0])
        if label_key not in keys:
            raise TemplateError(f"footer_rows: неизвестная label_column в {row}")
        cells = _footer_cells(row)
        if not cells:
            raise TemplateError(f"footer_rows: у строки нет итоговых ячеек: {row}")
        _validate_cell_config(row, f"footer_rows[{row.get('label')!r}]")
        used: set[str] = set()
        occupied: set[int] = set()
        for cell in cells:
            column = cell.get("column")
            if column not in keys:
                raise TemplateError(f"footer_rows: неизвестная колонка {column!r} в {row}")
            if column in used:
                raise TemplateError(f"footer_rows: колонка '{column}' повторяется в одной строке: {row}")
            used.add(column)
            _validate_cell_config(
                cell, f"footer_rows[{row.get('label')!r}].cells[{column!r}]"
            )
            cell_id = cell.get("id")
            if cell_id is not None:
                if not isinstance(cell_id, str) or not re.fullmatch(r"[A-Za-z0-9_]+", cell_id):
                    raise TemplateError(
                        f"footer_rows: id {cell_id!r} должен состоять из латиницы, цифр и '_': {row}"
                    )
                if cell_id in top_ids:
                    raise TemplateError(f"Повторяющийся id ячейки: {cell_id}")
                top_ids.append(cell_id)
            start_i = keys.index(column)
            end_key = cell.get("end_column", column)
            if end_key not in keys:
                raise TemplateError(f"footer_rows: неизвестная end_column {end_key!r} в {row}")
            end_i = keys.index(end_key)
            if end_i < start_i:
                raise TemplateError(f"footer_rows: end_column '{end_key}' левее column '{column}'.")
            span = set(range(start_i, end_i + 1))
            if span & occupied:
                raise TemplateError(f"footer_rows: объединённые ячейки пересекаются в строке: {row}")
            occupied |= span
            if keys.index(column) <= keys.index(label_key):
                raise TemplateError(
                    f"footer_rows: итоговая ячейка '{column}' должна быть правее колонки подписи '{label_key}'."
                )
            if cell.get("input"):
                if cell.get("formula"):
                    raise TemplateError(
                        f"footer_rows: ячейка '{column}' с input=true не может иметь 'formula': {row}"
                    )
                continue
            if not cell.get("formula"):
                raise TemplateError(f"footer_rows: у ячейки '{column}' нет 'formula' (или input=true): {row}")
            for at, name, range_flag in _PLACEHOLDER_RE.findall(cell["formula"]):
                if not at and not range_flag:
                    raise TemplateError(
                        f"footer_rows: в формуле итога {{{name}}} нужно писать как {{{name}:range}}: {cell['formula']}"
                    )

    # Проверяем, что все плейсхолдеры формул ссылаются на существующее.
    formulas = [c["formula"] for c in columns if c.get("source") == "formula"]
    for r in template.get("footer_rows", []):
        formulas += [cell["formula"] for cell in _footer_cells(r) if cell.get("formula")]
    for formula in formulas:
        for at, name, _range in _PLACEHOLDER_RE.findall(formula):
            if at and name not in top_ids:
                raise TemplateError(f"В формуле неизвестная ячейка ввода {{@{name}}}: {formula}")
            if not at and name not in keys:
                raise TemplateError(f"В формуле неизвестная колонка {{{name}}}: {formula}")


def _render_formula(
    formula: str,
    col_letters: dict[str, str],
    top_cells: dict[str, str],
    row: int | None,
    first_row: int,
    last_row: int,
) -> str:
    """Подставляет адреса ячеек вместо плейсхолдеров."""

    def repl(match: re.Match) -> str:
        at, name, range_flag = match.group(1), match.group(2), match.group(3)
        if at:
            return top_cells[name]
        letter = col_letters[name]
        if range_flag:
            return f"{letter}{first_row}:{letter}{last_row}"
        if row is None:
            raise TemplateError(
                f"Плейсхолдер {{{name}}} без ':range' нельзя использовать в строке итогов."
            )
        return f"{letter}{row}"

    return _PLACEHOLDER_RE.sub(repl, formula)


# ---------------------------------------------------------------------------
# Вспомогательные функции разбора
# ---------------------------------------------------------------------------

def _is_empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _extract_json_block(raw_text: str) -> str:
    """Вырезает JSON-объект из ответа, даже если он обёрнут в ```json ... ```."""
    match = re.search(r"\{.*\}", raw_text, flags=re.DOTALL)
    if not match:
        raise ResponseParsingError("В ответе модели не найден JSON-объект.")
    return match.group(0)


def _normalize_list(raw_value) -> list[str]:
    """
    Приводит значение list-колонки к списку непустых строк.

    Штатный путь — строки, уже отрендеренные нормализатором в ai_client.
    Объект характеристики {"name", "value", "unit"} тоже принимается
    (страховка для ручных вызовов и старых данных): он рендерится в строку.
    """
    if raw_value is None:
        return []
    if isinstance(raw_value, dict):
        text = render_characteristic(raw_value)
        return [text] if text else []
    if isinstance(raw_value, list):
        result: list[str] = []
        for value in raw_value:
            if value is None:
                continue
            if isinstance(value, (dict, str)):
                text = render_characteristic(value)
            else:
                text = str(value).strip()
            if text:
                result.append(text)
        return result
    if isinstance(raw_value, str):
        text = render_characteristic(raw_value)
    else:
        text = str(raw_value).strip()
    return [text] if text else []


def _find_item_ranges(df: pd.DataFrame, columns: list[dict]) -> list[tuple[int, int]]:
    """
    Определяет позиции по самому DataFrame (0-based, включительно).
    Строка — продолжение предыдущей позиции, если в ней нет ни одного
    значения скалярных ai-колонок, но есть значение list-колонки.
    Работает и после ручного редактирования в st.data_editor.
    """
    scalar_keys = [c["key"] for c in columns if c["source"] == "ai" and not _is_list_column(c)]
    list_keys = [c["key"] for c in columns if _is_list_column(c)]

    starts: list[int] = []
    for idx in range(len(df)):
        row = df.iloc[idx]
        has_scalar = any(not _is_empty(row[k]) for k in scalar_keys)
        has_list = any(not _is_empty(row[k]) for k in list_keys)
        if idx == 0 or has_scalar or not has_list:
            starts.append(idx)

    ranges = []
    for i, start in enumerate(starts):
        end = (starts[i + 1] - 1) if i + 1 < len(starts) else len(df) - 1
        ranges.append((start, end))
    return ranges


def _to_excel_value(value):
    """Приводит значение ячейки DataFrame к типу, понятному openpyxl."""
    if _is_empty(value):
        return None
    if hasattr(value, "item"):  # numpy-скаляры
        value = value.item()
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


# ---------------------------------------------------------------------------
# Ответ ИИ -> DataFrame
# ---------------------------------------------------------------------------

def parse_ai_response_to_df(raw_response: str, template: dict | None = None) -> pd.DataFrame:
    """
    Преобразует сырой ответ ИИ в DataFrame с колонками из шаблона.

    Ожидаемые форматы ответа:
      - {"items": [...]}          — успешный разбор
      - {"error": "текст ошибки"} — модель не смогла прочитать файл

    Колонки type="list" раскладываются по строкам (элемент списка — строка).
    Значения остальных колонок записываются только в первую строку позиции.
    Колонки не от ИИ (manual/formula) остаются пустыми.

    Raises:
        ResponseParsingError: невалидный JSON, нет 'items' или ошибка модели.
    """
    template = template or EXCEL_TEMPLATE
    columns = template["columns"]
    keys = [c["key"] for c in columns]

    json_block = _extract_json_block(raw_response)
    try:
        data = json.loads(json_block)
    except json.JSONDecodeError as exc:
        raise ResponseParsingError(f"Ответ модели — невалидный JSON: {exc}") from exc

    if not isinstance(data, dict):
        raise ResponseParsingError("Ответ модели должен быть JSON-объектом.")

    if "error" in data:
        error_text = data.get("error") or "Модель сообщила об ошибке анализа файла."
        raise ResponseParsingError(str(error_text))

    items = data.get("items")
    if not isinstance(items, list) or not items:
        raise ResponseParsingError("В JSON отсутствует непустой список 'items'.")

    rows: list[dict] = []
    for item in items:
        if not isinstance(item, dict):
            continue

        lists = {c["key"]: _normalize_list(item.get(c["key"])) for c in columns if _is_list_column(c)}
        row_count = max([len(v) for v in lists.values()] + [1])

        for i in range(row_count):
            row: dict = {}
            for col in columns:
                key = col["key"]
                if _is_list_column(col):
                    row[key] = lists[key][i] if i < len(lists[key]) else None
                elif i == 0 and col["source"] == "ai":
                    row[key] = item.get(key)
                else:
                    row[key] = None
            rows.append(row)

    return pd.DataFrame(rows, columns=keys)


# ---------------------------------------------------------------------------
# DataFrame -> xlsx
# ---------------------------------------------------------------------------

def _merge_item_cells(ws, columns: list[dict], ranges: list[tuple[int, int]], data_start: int) -> None:
    """Объединяет по вертикали ячейки item_level-колонок у позиций с несколькими строками."""
    item_level_idx = [i for i, c in enumerate(columns, start=1) if _is_item_level(c)]
    for start, end in ranges:
        if end <= start:
            continue
        for col_idx in item_level_idx:
            ws.merge_cells(
                start_row=data_start + start, end_row=data_start + end,
                start_column=col_idx, end_column=col_idx,
            )


def _write_header(ws, columns: list[dict], header_row: int, template: dict) -> None:
    """Двухстрочная шапка: группы объединяются по горизонтали, остальные — по вертикали."""
    idx = 1
    while idx <= len(columns):
        col = columns[idx - 1]
        group = col.get("group")
        if group:
            end = idx
            while end + 1 <= len(columns) and columns[end].get("group") == group:
                end += 1
            ws.cell(row=header_row, column=idx).value = group
            if end > idx:
                ws.merge_cells(start_row=header_row, end_row=header_row, start_column=idx, end_column=end)
            for j in range(idx, end + 1):
                ws.cell(row=header_row + 1, column=j).value = columns[j - 1]["label"]
            idx = end + 1
        else:
            ws.cell(row=header_row, column=idx).value = col["label"]
            ws.merge_cells(start_row=header_row, end_row=header_row + 1, start_column=idx, end_column=idx)
            idx += 1

    # Оформление — по колонке: у объединённой ячейки группы виден стиль
    # первой колонки группы, у остальных ячеек — стиль своей колонки.
    for col_i, col in enumerate(columns, start=1):
        style = _resolve_header_style(template, col)
        for r in (header_row, header_row + 1):
            _apply_style(ws.cell(row=r, column=col_i), style)


def _write_label_row(
    ws,
    row: int,
    label: str,
    value_col_idx: int,
    label_style: dict,
    value_style: dict,
    value_format: str | None = None,
) -> None:
    """Подпись, прижатая вправо и объединённая до колонки значения."""
    if value_col_idx > 1:
        ws.merge_cells(start_row=row, end_row=row, start_column=1, end_column=value_col_idx - 1)
    label_cell = ws.cell(row=row, column=1)
    label_cell.value = label
    _apply_style(label_cell, label_style)
    value_cell = ws.cell(row=row, column=value_col_idx)
    _apply_style(value_cell, value_style)
    if value_format:
        value_cell.number_format = value_format


def _footer_cells(row: dict) -> list[dict]:
    """Итоговые ячейки строки footer_rows; поддерживает старый формат value_column + formula."""
    if "cells" in row:
        cells = row["cells"]
        return cells if isinstance(cells, list) else []
    if row.get("value_column"):
        return [{"column": row["value_column"], "formula": row.get("formula")}]
    return []


def _write_footer_label(
    ws, row: int, label: str, label_idx: int, first_value_idx: int, label_style: dict
) -> None:
    """Подпись итоговой строки: объединяется от колонки подписи до первой итоговой ячейки."""
    if first_value_idx - 1 > label_idx:
        ws.merge_cells(start_row=row, end_row=row, start_column=label_idx, end_column=first_value_idx - 1)
    label_cell = ws.cell(row=row, column=label_idx)
    label_cell.value = label
    _apply_style(label_cell, label_style)


def dataframe_to_excel_bytes(
    df: pd.DataFrame,
    sheet_name: str | None = None,
    template: dict | None = None,
) -> bytes:
    """
    Сериализует DataFrame в xlsx по шаблону и возвращает байты
    (для st.download_button).
    """
    template = template or EXCEL_TEMPLATE
    validate_template(template)

    columns = template["columns"]
    keys = [c["key"] for c in columns]
    top_rows = template.get("top_rows", [])
    footer_rows = template.get("footer_rows", [])
    col_letters = {key: get_column_letter(i) for i, key in enumerate(keys, start=1)}
    col_index = {key: i for i, key in enumerate(keys, start=1)}

    # Колонки, которых нет в df (например, добавили в шаблон после создания df), — пустые.
    df = df.reindex(columns=keys)
    df = df.reset_index(drop=True)

    wb = Workbook()
    ws = wb.active
    ws.title = (sheet_name or template.get("sheet_name") or "Лист1")[:31]

    # Фиксация верхних строк: «A{N+1}» — первая прокручиваемая строка,
    # то есть строки 1..N остаются на экране. Число строк берётся из
    # шаблона, а не из раскладки: служебные строки и шапку можно менять
    # независимо от того, что зафиксировано.
    freeze_rows = template.get("freeze_rows") or 0
    if freeze_rows:
        ws.freeze_panes = f"A{freeze_rows + 1}"

    # Раскладка: top_rows, затем 2 строки шапки, затем данные, затем footer_rows.
    header_row = len(top_rows) + 1
    data_start = header_row + 2
    data_end = data_start + len(df) - 1

    # Верхние служебные строки (ячейки ввода).
    top_cells: dict[str, str] = {}
    for r, top in enumerate(top_rows, start=1):
        value_idx = col_index[top["input_column"]]
        _write_label_row(
            ws, r, top["label"], value_idx,
            label_style=_resolve_label_style(template, top),
            value_style=_resolve_value_cell_style(template, top),
            value_format=_number_format(template, top),
        )
        top_cells[top["id"]] = f"${get_column_letter(value_idx)}${r}"

    # Адреса итоговых ячеек с id (заранее, чтобы на них можно было ссылаться
    # из любых формул, в том числе из строк выше). Циклы проверяет Excel.
    for offset, footer in enumerate(footer_rows, start=1):
        for cell_def in _footer_cells(footer):
            if cell_def.get("id"):
                letter = get_column_letter(col_index[cell_def["column"]])
                top_cells[cell_def["id"]] = f"${letter}${data_end + offset}"

    _write_header(ws, columns, header_row, template)

    # Данные. Оформление и формат колонки одинаковы для всех её ячеек —
    # считаем один раз.
    ranges = _find_item_ranges(df, columns)
    start_rows = {start for start, _ in ranges}
    column_styles = [_resolve_data_style(template, col) for col in columns]
    column_formats = [_number_format(template, col) for col in columns]

    for idx in range(len(df)):
        excel_row = data_start + idx
        for col_i, col in enumerate(columns, start=1):
            cell = ws.cell(row=excel_row, column=col_i)
            if col["source"] == "formula":
                # Формула — только в первой строке позиции, остальные ячейки объединены.
                if idx in start_rows or not _is_item_level(col):
                    cell.value = _render_formula(
                        col["formula"], col_letters, top_cells, excel_row, data_start, data_end
                    )
            else:
                cell.value = _to_excel_value(df.iloc[idx][col["key"]])
            if column_formats[col_i - 1]:
                cell.number_format = column_formats[col_i - 1]
            _apply_style(cell, column_styles[col_i - 1])

    _merge_item_cells(ws, columns, ranges, data_start)

    # Нижние служебные строки.
    for offset, footer in enumerate(footer_rows, start=1):
        footer_row = data_end + offset
        cells = _footer_cells(footer)
        label_idx = col_index[footer.get("label_column", keys[0])]
        first_value_idx = min(col_index[c["column"]] for c in cells)
        _write_footer_label(
            ws, footer_row, footer["label"], label_idx, first_value_idx,
            _resolve_label_style(template, footer),
        )
        for cell_def in cells:
            value_idx = col_index[cell_def["column"]]
            cell = ws.cell(row=footer_row, column=value_idx)
            if cell_def.get("input"):
                # Ячейка ручного ввода: формулы нет, значение по умолчанию (необяз.).
                cell.value = cell_def.get("value")
            else:
                cell.value = _render_formula(
                    cell_def["formula"], col_letters, top_cells, None, data_start, data_end
                )
            end_idx = col_index[cell_def.get("end_column", cell_def["column"])]
            if end_idx > value_idx:
                ws.merge_cells(
                    start_row=footer_row, end_row=footer_row,
                    start_column=value_idx, end_column=end_idx,
                )
            _apply_style(cell, _resolve_value_cell_style(template, cell_def))
            number_format = _number_format(template, cell_def)
            if number_format:
                cell.number_format = number_format

    # Ширина колонок.
    for col_i, col in enumerate(columns, start=1):
        if col.get("width"):
            width = col["width"]
        else:
            lengths = [len(str(col["label"]))]
            for value in df[col["key"]].tolist():
                if not _is_empty(value):
                    lengths.append(max(len(line) for line in str(value).split("\n")))
            width = min(max(lengths) + 2, 60)
        ws.column_dimensions[get_column_letter(col_i)].width = width

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
