# utils/normalizer.py
"""
Детерминированная канонизация технических характеристик позиций.

На батче модель возвращает характеристики структурно:

    {"name": "Высота", "value": "850", "unit": "мм"}

Этот модуль приводит названия, значения и единицы к единому виду и
гарантирует одинаковый формат строки в итоговом документе независимо
от модели, номера батча и формата исходной таблицы:

    "Высота: 850 мм"

Что нормализуется:
    * названия — синонимы («Высота изделия», «габаритная высота», «H»)
      сводятся к каноническим («Высота»), первая буква — заглавная,
      из названия убирается единица измерения («Высота, мм» -> «Высота»);
    * единицы — синонимы и опечатки («мм.», «миллиметры», «mm», «кв.м»)
      сводятся к каноническим («мм», «м²»); «см» переводится в «мм»;
    * дублирование — если единица стоит и в значении, и в поле unit,
      из значения она убирается; если единица только в значении,
      она переносится в поле unit;
    * дубликаты характеристик внутри позиции отбрасываются;
    * порядок строк одинаков во всех позициях: габариты -> материал ->
      цвет -> комплектность -> остальные (в порядке появления).

Функции:
    normalize_characteristics(raw)  — список объектов/строк -> канонические объекты
                                      {"name", "value", "unit"} (названия, единицы,
                                      порядок, дедупликация);
    render_characteristic(attr)     — объект/строка -> итоговая строка для Excel;
    characteristics_to_lines(raw)   — сразу список строк для DataFrame/JSON.
"""
from __future__ import annotations

import re
from typing import Any

# ---------------------------------------------------------------------------
# Базовые регулярные выражения и очистка текста
# ---------------------------------------------------------------------------
_SPACES_RE = re.compile(r"[\s\u00a0]+")
# Снимаем только markdown-обвязку (```, **, __), но не одиночные * и _:
# одиночная «*» в значениях — это знак умножения («800*900»).
_MARKDOWN_RE = re.compile(r"`{1,3}|\*{2,3}|_{2,3}")
_NUM_RE = re.compile(r"\d+(?:[.,]\d+)?")


def _key(text: Any) -> str:
    """Нормализованный ключ для сравнения названий/единиц (регистр, ё, пунктуация)."""
    flat = _MARKDOWN_RE.sub("", str(text)).replace("ё", "е").replace("Ё", "Е")
    flat = _SPACES_RE.sub(" ", flat).strip().lower()
    return flat.strip(" .,:;—-–")


def _clean_text(text: Any) -> str:
    """Убирает markdown, лишние пробелы, маркеры списков и точку в конце."""
    result = _MARKDOWN_RE.sub("", str(text))
    result = _SPACES_RE.sub(" ", result).strip()
    result = result.lstrip("•·–—-:; ").strip()
    return result.rstrip(" .")


def _clean_value(raw: Any) -> str:
    """Приводит значение характеристики к строке без markdown-обвязки."""
    if raw is None:
        return ""
    if isinstance(raw, bool):
        return str(raw).lower()
    if isinstance(raw, (int, float)):
        return str(int(raw)) if float(raw).is_integer() else str(raw)
    return _clean_text(raw)


# ---------------------------------------------------------------------------
# Канонические наименования и порядок характеристик
# ---------------------------------------------------------------------------
# Порядок строк одинаков во всех позициях: габариты -> материал -> цвет ->
# комплектность -> остальные (в порядке появления в исходной таблице).
_CANONICAL_ORDER = ("Высота", "Ширина", "Глубина", "Материал", "Цвет", "Комплектность")
_ORDER_INDEX = {_key(name): index for index, name in enumerate(_CANONICAL_ORDER)}

# Синонимы названий -> каноническое название.
_NAME_ALIASES = {
    # Габариты
    "высота изделия": "Высота",
    "габаритная высота": "Высота",
    "высота, мм": "Высота",
    "высота (мм)": "Высота",
    "высота max": "Высота",
    "макс. высота": "Высота",
    "h": "Высота",
    "ширина изделия": "Ширина",
    "габаритная ширина": "Ширина",
    "ширина, мм": "Ширина",
    "ширина (мм)": "Ширина",
    "макс. ширина": "Ширина",
    "w": "Ширина",
    "глубина изделия": "Глубина",
    "габаритная глубина": "Глубина",
    "глубина, мм": "Глубина",
    "глубина (мм)": "Глубина",
    "макс. глубина": "Глубина",
    "d": "Глубина",
    # Материалы и цвет
    "материал изделия": "Материал",
    "материал изготовления": "Материал",
    "цвет изделия": "Цвет",
    "цвет обивки": "Цвет",
    "цвет каркаса": "Цвет",
    "комплектация": "Комплектность",
    "комплект": "Комплектность",
}
_ALIAS_INDEX = {_key(alias): canonical for alias, canonical in _NAME_ALIASES.items()}

# ---------------------------------------------------------------------------
# Единицы измерения
# ---------------------------------------------------------------------------
_UNIT_ALIASES = {
    "мм": "мм",
    "миллиметр": "мм",
    "миллиметры": "мм",
    "mm": "мм",
    "см": "см",
    "сантиметр": "см",
    "сантиметры": "см",
    "cm": "см",
    "м": "м",
    "метр": "м",
    "метры": "м",
    "m": "м",
    "кг": "кг",
    "килограмм": "кг",
    "килограммы": "кг",
    "kg": "кг",
    "г": "г",
    "гр": "г",
    "грамм": "г",
    "граммы": "г",
    "шт": "шт",
    "штука": "шт",
    "штук": "шт",
    "pcs": "шт",
    "м2": "м²",
    "м²": "м²",
    "кв.м": "м²",
    "кв. м": "м²",
    "m2": "м²",
    "мм2": "мм²",
    "мм²": "мм²",
    "л": "л",
    "литр": "л",
    "литры": "л",
    "вт": "Вт",
    "w": "Вт",
    "квт": "кВт",
    "kw": "кВт",
    "°c": "°C",
    "°с": "°C",
}
_UNIT_INDEX = {_key(alias): canonical for alias, canonical in _UNIT_ALIASES.items()}
# Самая длинная единица — первой, чтобы «мм» не распознавалось как «м».
_UNIT_TOKEN = "|".join(
    re.escape(unit) for unit in sorted(_UNIT_ALIASES, key=len, reverse=True)
)
_TRAILING_UNIT_RE = re.compile(
    r"(?:^|(?<=[\s\d,]))(?P<unit>" + _UNIT_TOKEN + r")\.?\s*$",
    re.IGNORECASE,
)
_EMPTY_UNITS = {"", "-", "—", "–", "нет", "без", "null", "none", "ед. изм. не указана"}


def normalize_unit(raw: Any) -> str | None:
    """Синоним единицы -> каноническая единица; пустое значение -> None."""
    if raw is None:
        return None
    text = _key(raw)
    if text in _EMPTY_UNITS:
        return None
    canonical = _UNIT_INDEX.get(text)
    if canonical:
        return canonical
    # Неизвестную единицу не выбрасываем, а показываем как есть (без точки в конце).
    fallback = _clean_text(raw).rstrip(" .")
    return fallback or None


def _detach_unit(value: str, unit: str | None) -> tuple[str, str | None]:
    """
    Убирает дублирование единицы: если значение уже заканчивается единицей
    измерения, она переносится/остаётся только в поле unit.
    """
    value = value.rstrip()
    match = _TRAILING_UNIT_RE.search(value)
    if not match:
        return value, unit
    inline_unit = normalize_unit(match.group("unit"))
    if not inline_unit:
        return value, unit
    cleaned = value[: match.start()].rstrip(" .,")
    if not cleaned:
        return value, unit
    return cleaned, unit or inline_unit


def _convert_cm(value: str) -> str | None:
    """Переводит все числа значения из сантиметров в миллиметры (×10)."""
    if not _NUM_RE.search(value):
        return None

    def repl(match: re.Match) -> str:
        number = float(match.group(0).replace(",", ".")) * 10
        if number.is_integer():
            return str(int(number))
        return f"{number:.1f}".rstrip("0").rstrip(".")

    return _NUM_RE.sub(repl, value)


def canonical_name(raw: Any) -> str:
    """Синоним названия -> каноническое написание с заглавной буквы."""
    text = _clean_text(raw)
    if not text:
        return ""
    alias = _ALIAS_INDEX.get(_key(text))
    if alias:
        return alias
    # «Высота, мм» / «Глубина (мм)» -> «Высота» / «Глубина»
    without_unit, detached = _detach_unit(text, None)
    if detached and without_unit:
        alias = _ALIAS_INDEX.get(_key(without_unit))
        text = alias or without_unit
    text = text.rstrip(" :")
    if not text:
        return ""
    return text[0].upper() + text[1:]


def _order_bucket(name: str) -> int:
    """Индекс группы порядка; характеристики вне списка идут последними."""
    key = _key(name)
    for canonical_key, index in _ORDER_INDEX.items():
        if key == canonical_key or key.startswith(canonical_key):
            return index
    return len(_CANONICAL_ORDER)


# ---------------------------------------------------------------------------
# Приведение входа к объекту характеристики
# ---------------------------------------------------------------------------
_PAIR_SEP_RE = re.compile(
    r"^\s*(?P<name>[^:—–]{2,80}?)\s*(?::|—|–| - )\s*(?P<value>.+)$",
    re.DOTALL,
)


def _first(mapping: dict, candidates: tuple[str, ...]) -> Any:
    """Первое непустое значение из набора возможных ключей (разные модели — разные ключи)."""
    for candidate in candidates:
        if candidate in mapping and mapping[candidate] not in (None, ""):
            return mapping[candidate]
    for candidate in candidates:
        if candidate in mapping:
            return mapping[candidate]
    return None


def _split_pair(text: str) -> tuple[str, str, str | None]:
    """«Наименование: значение» -> (наименование, значение, unit=None)."""
    match = _PAIR_SEP_RE.match(text)
    if not match:
        return "", text, None
    return match.group("name"), match.group("value"), None


def _coerce_attribute(source: Any) -> dict[str, str | None] | None:
    """Объект/строка характеристики -> канонический объект {"name", "value", "unit"}."""
    raw_unit: Any = None
    if isinstance(source, dict):
        raw_name = _first(source, ("name", "characteristic", "наименование", "показатель"))
        raw_value = _first(source, ("value", "значение", "val"))
        raw_unit = _first(source, ("unit", "units", "единица", "ед. изм.", "ед.изм."))
    elif isinstance(source, str):
        raw_name, raw_value, raw_unit = _split_pair(source)
    else:
        return None

    name = canonical_name(raw_name)
    value = _clean_value(raw_value)
    unit = normalize_unit(raw_unit)

    if value:
        value, unit = _detach_unit(value, unit)
        if unit and _key(unit) == "см":
            converted = _convert_cm(value)
            if converted is not None:
                value, unit = converted, "мм"

    if not name and not value:
        return None
    # Характеристика без названия (например, «сырая» строка без разделителя)
    # не получает придуманного названия: рендерится только её значение.
    return {"name": name, "value": value, "unit": unit}


def _as_list(raw: Any) -> list[Any]:
    """Нормализует входной контейнер характеристик к списку элементов."""
    if raw is None:
        return []
    if isinstance(raw, (list, tuple, set)):
        return list(raw)
    if isinstance(raw, str):
        return [line for line in raw.splitlines() if line.strip()] or [raw]
    if isinstance(raw, dict):
        return [raw]
    return [raw]


# ---------------------------------------------------------------------------
# Публичный API
# ---------------------------------------------------------------------------
def normalize_characteristics(raw: Any) -> list[dict[str, str | None]]:
    """
    Приводит характеристики позиции к каноническому виду.

    Принимает список объектов {"name", "value", "unit"}, список строк
    «Наименование: значение» (терпимо к ответам старых промптов) или одну строку.
    Возвращает список канонических объектов в едином порядке, без дубликатов.
    """
    attributes: list[dict[str, str | None]] = []
    seen: set[tuple[str, str, str]] = set()

    for source in _as_list(raw):
        attribute = _coerce_attribute(source)
        if not attribute:
            continue
        identity = (
            _key(attribute["name"]),
            _key(attribute["value"]),
            _key(attribute.get("unit") or ""),
        )
        if identity in seen:
            continue
        seen.add(identity)
        attributes.append(attribute)

    # sorted() устойчив: внутри одной группы сохраняется порядок появления.
    attributes.sort(key=lambda attribute: _order_bucket(attribute["name"]))
    return attributes


def render_characteristic(attribute: Any) -> str:
    """
    Канонический объект (или «сырой» объект/строка) -> итоговая строка
    «Наименование: значение единица». Пустая строка, если характеристика пуста.
    """
    normalized = _coerce_attribute(attribute)
    if not normalized:
        return ""
    name = normalized["name"]
    value = normalized["value"]
    unit = normalized.get("unit")
    if name and value:
        return f"{name}: {value} {unit}" if unit else f"{name}: {value}"
    return name or value


def characteristics_to_lines(raw: Any) -> list[str]:
    """Характеристики позиции -> готовые строки для DataFrame/итогового JSON."""
    lines = (render_characteristic(attribute) for attribute in normalize_characteristics(raw))
    return [line for line in lines if line]
