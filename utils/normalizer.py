# utils/normalizer.py
"""
Сборка характеристик позиции в единый вид БЕЗ искажения исходных данных.

На батче модель возвращает характеристики структурно:

    {"name": "Высота секции", "value": "850", "unit": "мм"}

Модуль собирает из этого итоговую строку:

    "Высота секции: 850 мм"

Главное правило: названия и порядок характеристик НЕ меняются. В ТЗ одна и
та же характеристика может называться по-разному («Высота изделия»,
«Высота секции», «H»), и переименование меняет смысл; кроме того, перестановка
строк не даёт построчно сверить результат с оригинальным документом.
Поэтому здесь нет ни таблицы синонимов, ни сортировки, ни дедупликации.

Что нормализуется:
    * единицы — только написание: «мм.», «миллиметры», «mm» -> «мм»,
      «кв.м» -> «м²»; значения при этом НЕ пересчитываются,
      «170 см» не превращается в «1700 мм»;
    * дублирование единицы — если она стоит и в value, и в unit,
      из значения убирается; если только в value — переносится в unit
      (итоговая строка от этого не меняется);
    * markdown-обвязка, лишние пробелы, маркеры пустой ячейки («—», «-»)
      и точка в конце — убираются;
    * название очищается от markdown и хвостового двоеточия,
      регистр и формулировка сохраняются как в ТЗ.

Функции:
    normalize_characteristics(raw)  — список объектов/строк -> канонические объекты
                                      {"name", "value", "unit"} в исходном порядке;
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

# Строка, целиком состоящая из такого маркера, — пустая ячейка таблицы.
_EMPTY_MARKERS = {"-", "—", "–", "−", "•", "·", ":", ";", ".", "..."}


def _key(text: Any) -> str:
    """Нормализованный ключ для сравнения единиц (регистр, ё, пунктуация)."""
    flat = _MARKDOWN_RE.sub("", str(text)).replace("ё", "е").replace("Ё", "Е")
    flat = _SPACES_RE.sub(" ", flat).strip().lower()
    return flat.strip(" .,:;—-–")


def _clean_text(text: Any) -> str:
    """
    Убирает markdown, лишние пробелы, маркеры списков и точку в конце.
    Дефис/минус в начале значения не трогает: «-10» и «— 850» остаются как есть.
    """
    result = _MARKDOWN_RE.sub("", str(text))
    result = _SPACES_RE.sub(" ", result).strip()
    result = result.lstrip("•·:; ").strip()
    if result in _EMPTY_MARKERS:
        return ""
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


def _clean_name(raw: Any) -> str:
    """
    Гигиена названия БЕЗ переименования: markdown, пробелы, хвостовое двоеточие.
    Регистр, сокращения и уточнения («Высота секции») сохраняются как в ТЗ.
    """
    return _clean_text(raw).rstrip(" :").strip()


# ---------------------------------------------------------------------------
# Единицы измерения: нормализуется только написание, значения не пересчитываются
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
    """Синоним единицы -> каноническое написание; пустое значение -> None."""
    if raw is None:
        return None
    text = _key(raw)
    if text in _EMPTY_UNITS:
        return None
    canonical = _UNIT_INDEX.get(text)
    if canonical:
        return canonical
    # Неизвестную единицу не выбрасываем, а показываем как есть (без точки в конце).
    fallback = _clean_text(raw)
    return fallback or None


def _detach_unit(value: str, unit: str | None) -> tuple[str, str | None]:
    """
    Убирает дублирование единицы: если значение уже заканчивается единицей
    измерения, она переносится/остаётся только в поле unit.
    Само значение не изменяется — меняется только место хранения единицы.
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


# ---------------------------------------------------------------------------
# Приведение входа к объекту характеристики
# ---------------------------------------------------------------------------
_PAIR_COLON_RE = re.compile(r"^\s*(?P<name>[^:]{2,80}?)\s*:\s*(?P<value>.+)$", re.DOTALL)
_PAIR_DASH_RE = re.compile(r"^\s*(?P<name>[^:—–]{2,80}?)\s*(?:—|–| - )\s*(?P<value>.+)$", re.DOTALL)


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
    """
    «Наименование: значение» -> (наименование, значение, unit=None).
    Двоеточие в приоритете: тогда тире внутри названия не сбивает разбор.
    """
    for pattern in (_PAIR_COLON_RE, _PAIR_DASH_RE):
        match = pattern.match(text)
        if match:
            return match.group("name"), match.group("value"), None
    return "", text, None


def _coerce_attribute(source: Any) -> dict[str, str | None] | None:
    """Объект/строка характеристики -> объект {"name", "value", "unit"} без переименования."""
    raw_unit: Any = None
    if isinstance(source, dict):
        raw_name = _first(source, ("name", "characteristic", "наименование", "показатель"))
        raw_value = _first(source, ("value", "значение", "val"))
        raw_unit = _first(source, ("unit", "units", "единица", "ед. изм.", "ед.изм."))
    elif isinstance(source, str):
        raw_name, raw_value, raw_unit = _split_pair(source)
    else:
        return None

    name = _clean_name(raw_name)
    value = _clean_value(raw_value)
    unit = normalize_unit(raw_unit)

    if value:
        value, unit = _detach_unit(value, unit)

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
    Приводит характеристики позиции к объектам {"name", "value", "unit"}.

    Принимает список объектов, список строк «Наименование: значение»
    (терпимо к ответам старых промптов) или одну строку.
    Порядок элементов и наименования сохраняются как в ТЗ; дубликаты не удаляются.
    """
    attributes: list[dict[str, str | None]] = []
    for source in _as_list(raw):
        attribute = _coerce_attribute(source)
        if attribute:
            attributes.append(attribute)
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
