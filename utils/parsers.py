# utils/parsers.py
"""
Модуль отвечает за извлечение текста и таблиц из загруженных файлов (.pdf, .docx).

Таблицы передаются модели компактным HTML (`<table>` с атрибутами `rowspan` и
`colspan`): объединённые ячейки сохраняются как объединённые, поэтому модель не
теряет привязку характеристик к позициям и не путает строки. Пустые ячейки
заменяются на '-', чтобы столбцы не сдвигались. Текст вне таблиц добавляется
отдельно и не дублирует содержимое ячеек.
"""
from __future__ import annotations

import html
import io

import streamlit as st
import mammoth
from pypdf import PdfReader
from bs4 import BeautifulSoup

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False


class ParsingError(Exception):
    """Ошибка извлечения текста из файла."""


# Допуск (в pt) при сопоставлении координат ячеек pdfplumber: линии сетки,
# найденные с небольшой погрешностью, должны попадать в один узел сетки.
TABLE_TOLERANCE = 3.0

# Сколько строк таблицы DOCX кладём в один чанк. Крупные чанки уменьшают число
# разрывов таблицы, а значит и риск оторвать характеристики от названия позиции.
DOCX_TABLE_ROWS_PER_CHUNK = 28


def _escape_cell_text(text: str | None) -> str:
    """Схлопывает лишние переносы/пробелы в тексте ячейки и экранирует HTML."""
    cleaned = " ".join((text or "").split()).strip()
    return html.escape(cleaned) if cleaned else "-"


def _rows_to_compact_table(rows: list[list[str | None]]) -> str:
    """
    Резервное преобразование матрицы строк таблицы из pdfplumber в компактный
    Markdown-подобный вид (используется, если сетку ячеек восстановить не удалось).
    Пустые ячейки заменяются на '-', чтобы сохранить строгую привязку колонок.
    """
    if not rows:
        return ""
    lines = []
    for r_idx, row in enumerate(rows):
        cells = []
        has_content = False
        for cell in row:
            cleaned = " ".join((cell or "").split()).strip()
            if cleaned:
                has_content = True
                cells.append(cleaned)
            else:
                cells.append("-")
        if has_content:
            lines.append("| " + " | ".join(cells) + " |")
            if r_idx == 0:
                lines.append("| " + " | ".join(["---"] * len(cells)) + " |")
    return "\n".join(lines)


def _clean_box(box) -> tuple[float, float, float, float] | None:
    """Приводит прямоугольник ячейки к виду (x0, top, x1, bottom)."""
    if not box or len(box) < 4:
        return None
    try:
        x0, top, x1, bottom = (float(value) for value in box[:4])
    except (TypeError, ValueError):
        return None
    return (min(x0, x1), min(top, bottom), max(x0, x1), max(top, bottom))


def _clamp_box(box: tuple[float, float, float, float], page_bbox) -> tuple[float, float, float, float]:
    """Обрезает прямоугольник ячейки по границам страницы (допуски округления)."""
    page_box = _clean_box(page_bbox)
    if not page_box:
        return box
    px0, ptop, px1, pbottom = page_box
    x0, top, x1, bottom = box
    return (
        min(max(x0, px0), px1),
        min(max(top, ptop), pbottom),
        min(max(x1, px0), px1),
        min(max(bottom, ptop), pbottom),
    )


def _snap_coordinates(values, tolerance: float = TABLE_TOLERANCE) -> list[float]:
    """
    Схлопывает близкие координаты (погрешность ~tolerance pt) в узлы сетки.
    Возвращает отсортированные центры групп — границы строк и столбцов таблицы.
    """
    clusters: list[list[float]] = []
    for value in sorted(values):
        if clusters and value - clusters[-1][-1] <= tolerance:
            clusters[-1].append(value)
        else:
            clusters.append([value])
    return [sum(cluster) / len(cluster) for cluster in clusters]


def _nearest_node(nodes: list[float], value: float) -> int:
    """Индекс ближайшего узла сетки для координаты ячейки."""
    return min(range(len(nodes)), key=lambda idx: abs(nodes[idx] - value))


def _build_html_table(cell_boxes, cell_text, tolerance: float = TABLE_TOLERANCE) -> str:
    """
    Собирает компактный HTML таблицы по координатам уникальных ячеек pdfplumber.

    Из координат (x0, top, x1, bottom) восстанавливается сетка строк и столбцов,
    после чего для каждой ячейки вычисляются `rowspan` и `colspan` — именно они
    показывают модели, что характеристика относится сразу к нескольким строкам.

    `cell_text(box)` вызывается по одному разу на уникальную ячейку и должен
    вернуть уже очищенный и экранированный текст.
    """
    boxes: list[tuple[float, float, float, float]] = []
    seen: set[tuple[float, float, float, float]] = set()
    for raw_box in cell_boxes or []:
        box = _clean_box(raw_box)
        if not box:
            continue
        # pdfplumber может отдать одну и ту же ячейку повторно (по строке на каждую
        # строку, которую она накрывает) — оставляем её в сетке ровно один раз.
        key = tuple(round(value, 1) for value in box)
        if key in seen:
            continue
        seen.add(key)
        boxes.append(box)

    if not boxes:
        return ""

    row_nodes = _snap_coordinates(
        {box[1] for box in boxes} | {box[3] for box in boxes}, tolerance
    )
    col_nodes = _snap_coordinates(
        {box[0] for box in boxes} | {box[2] for box in boxes}, tolerance
    )
    if len(row_nodes) < 2 or len(col_nodes) < 2:
        return ""

    last_row_node = len(row_nodes) - 1
    last_col_node = len(col_nodes) - 1

    placed: list[tuple[int, int, int, int, tuple[float, float, float, float]]] = []
    for box in boxes:
        x0, top, x1, bottom = box
        row_start = min(_nearest_node(row_nodes, top), last_row_node)
        row_end = min(_nearest_node(row_nodes, bottom), last_row_node)
        col_start = min(_nearest_node(col_nodes, x0), last_col_node)
        col_end = min(_nearest_node(col_nodes, x1), last_col_node)
        rowspan = max(1, row_end - row_start)
        colspan = max(1, col_end - col_start)
        placed.append((row_start, col_start, rowspan, colspan, box))

    rows_html: list[str] = []
    for row_idx in range(last_row_node):
        row_cells = sorted(
            (cell for cell in placed if cell[0] == row_idx), key=lambda cell: cell[1]
        )
        if not row_cells:
            continue
        parts = []
        for _, _, rowspan, colspan, box in row_cells:
            attrs = ""
            if rowspan > 1:
                attrs += f' rowspan="{rowspan}"'
            if colspan > 1:
                attrs += f' colspan="{colspan}"'
            parts.append(f"<td{attrs}>{cell_text(box)}</td>")
        rows_html.append("<tr>" + "".join(parts) + "</tr>")

    if not rows_html:
        return ""
    return "<table>" + "".join(rows_html) + "</table>"


def _cell_text_from_page(page, box: tuple[float, float, float, float]) -> str:
    """Извлекает текст одной ячейки через page.within_bbox(cell).extract_text()."""
    clamped = _clamp_box(box, getattr(page, "bbox", None))
    try:
        try:
            cropped = page.within_bbox(clamped, strict=False)
        except TypeError:  # старые версии pdfplumber без параметра strict
            cropped = page.within_bbox(clamped)
        raw_text = cropped.extract_text() or ""
    except Exception:
        raw_text = ""
    return _escape_cell_text(raw_text)


def _table_cell_boxes(table) -> list:
    """Возвращает прямоугольники уникальных ячеек таблицы pdfplumber."""
    boxes = [cell for cell in (getattr(table, "cells", None) or []) if cell]
    if boxes:
        return boxes
    # Таблицы, распознанные без явных линий сетки, отдают ячейки по строкам.
    for row in getattr(table, "rows", None) or []:
        boxes.extend(cell for cell in (getattr(row, "cells", None) or []) if cell)
    return boxes


def _table_bbox(table) -> tuple[float, float, float, float] | None:
    """Габариты таблицы; если pdfplumber не отдал bbox — считаем по ячейкам."""
    bbox = _clean_box(getattr(table, "bbox", None))
    if bbox:
        return bbox
    boxes = [box for box in (_clean_box(cell) for cell in _table_cell_boxes(table)) if box]
    if not boxes:
        return None
    return (
        min(box[0] for box in boxes),
        min(box[1] for box in boxes),
        max(box[2] for box in boxes),
        max(box[3] for box in boxes),
    )


def _table_to_html(table, page) -> str:
    """
    Преобразует найденную pdfplumber таблицу в HTML с rowspan/colspan.
    Если сетку восстановить не удалось — откатывается на компактный Markdown,
    чтобы содержимое таблицы не потерялось.
    """
    cell_boxes = _table_cell_boxes(table)
    if cell_boxes:
        table_html = _build_html_table(
            cell_boxes, lambda box: _cell_text_from_page(page, box)
        )
        if table_html:
            return table_html

    try:
        extracted = table.extract() or []
    except Exception:
        extracted = []
    return _rows_to_compact_table(extracted)


def _read_pdf_pages(file_bytes: bytes) -> list[str]:
    """
    Извлекает текст и таблицы из PDF постранично.
    При наличии pdfplumber таблицы передаются как компактный HTML с rowspan и
    colspan (координаты ячеек → сетка → объединения), а текст вне границ таблиц
    добавляется отдельно, без дублирования содержимого ячеек.
    """
    if HAS_PDFPLUMBER:
        pages_out = []
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                found_tables = page.find_tables() or []
                if found_tables:
                    table_blocks = []
                    table_bboxes = []
                    for tbl in found_tables:
                        table_html = _table_to_html(tbl, page)
                        if not table_html:
                            continue
                        table_blocks.append(table_html)
                        bbox = _table_bbox(tbl)
                        if bbox:
                            table_bboxes.append(bbox)

                    # Фильтруем текст вне рамок таблиц, чтобы не дублировать цифры количества
                    def _not_inside_tables(obj, bboxes=tuple(table_bboxes)):
                        x0 = obj.get("x0", 0)
                        top = obj.get("top", 0)
                        x1 = obj.get("x1", 0)
                        bottom = obj.get("bottom", 0)
                        cx = (x0 + x1) / 2
                        cy = (top + bottom) / 2
                        for bx0, btop, bx1, bbottom in bboxes:
                            if bx0 <= cx <= bx1 and btop <= cy <= bbottom:
                                return False
                        return True

                    if table_blocks:
                        outside_page = page.filter(_not_inside_tables)
                        outside_text = (outside_page.extract_text() or "").strip()
                        parts = []
                        if outside_text:
                            parts.append(outside_text)
                        parts.extend(table_blocks)
                        pages_out.append("\n\n".join(parts).strip())
                    else:
                        # Таблицы найдены, но сетку восстановить не удалось —
                        # читаем страницу целиком, чтобы не потерять текст.
                        pages_out.append((page.extract_text(layout=True) or "").strip())
                else:
                    raw_text = (page.extract_text(layout=True) or "").strip()
                    pages_out.append(raw_text)
        return pages_out

    reader = PdfReader(io.BytesIO(file_bytes))
    return [(page.extract_text() or "").strip() for page in reader.pages]


# ---------------------------------------------------------------------------
# DOCX: HTML от mammoth → строки таблицы с rowspan/colspan → чанки без разрывов
# ---------------------------------------------------------------------------


def _coerce_span(value, default: int = 1, limit: int = 1000) -> int:
    """Безопасно читает атрибут rowspan/colspan из HTML."""
    if value is None:
        return default
    try:
        span = int(str(value).strip())
    except (TypeError, ValueError):
        return default
    return span if 1 <= span <= limit else default


def _docx_table_rows(table_tag) -> list[dict]:
    """
    Разбирает HTML-таблицу mammoth в строки, сохраняя оригинальные rowspan и
    colspan. Внутренние теги форматирования (<p>, <span>, <strong>, ...) не
    нужны модели: остаётся только текст, поэтому они схлопываются в строку.

    Возвращает список строк вида
    {"cells": [{"text": str, "rowspan": int, "colspan": int}, ...]}.
    """
    rows: list[dict] = []
    for tr in table_tag.find_all("tr"):
        # Строки вложенных таблиц принадлежат ячейке-контейнеру и отдельными
        # строками внешней таблицы не являются.
        if tr.find_parent("table") is not table_tag:
            continue

        cells: list[dict] = []
        for cell in tr.find_all(["td", "th"], recursive=False):
            nested_tables = cell.find_all("table")
            if nested_tables:
                # Вложенную таблицу (часто — разбивка количества по адресам)
                # разворачиваем в текст той же ячейки.
                nested_lines = []
                for nested_table in nested_tables:
                    for nested_tr in nested_table.find_all("tr"):
                        values = [
                            " ".join(nested_cell.get_text(" ", strip=True).split())
                            for nested_cell in nested_tr.find_all(["td", "th"])
                        ]
                        values = [value for value in values if value]
                        if values:
                            nested_lines.append(" — ".join(values))
                text = "; ".join(nested_lines)
            else:
                text = cell.get_text(" ", strip=True)

            cells.append(
                {
                    "text": " ".join(text.split()).strip(),
                    "rowspan": _coerce_span(cell.get("rowspan")),
                    "colspan": _coerce_span(cell.get("colspan")),
                }
            )

        if cells:
            rows.append({"cells": cells})

    # Хвостовые пустые строки (хвост Word-таблицы) не несут информации и только
    # тратят токены; строку, накрытую вертикальным объединением, не трогаем.
    coverage = _rowspan_coverage(rows)
    while rows and coverage[len(rows) - 1] == 0 and _is_blank_row(rows[-1]):
        rows.pop()
    return rows


def _is_blank_row(row: dict) -> bool:
    """Строка без текста и без объединений — в ней нет данных."""
    return all(
        not cell["text"] and cell["rowspan"] <= 1 and cell["colspan"] <= 1
        for cell in row["cells"]
    )


def _render_html_row(row: dict, rowspan_limit: int | None = None) -> str:
    """Рендерит строку таблицы в <tr>...</tr>, сохраняя rowspan и colspan."""
    parts = []
    for cell in row["cells"]:
        rowspan = cell["rowspan"]
        if rowspan_limit is not None:
            rowspan = min(rowspan, rowspan_limit)
        attrs = ""
        if rowspan > 1:
            attrs += f' rowspan="{rowspan}"'
        if cell["colspan"] > 1:
            attrs += f' colspan="{cell["colspan"]}"'
        parts.append(f"<td{attrs}>{_escape_cell_text(cell['text'])}</td>")
    return "<tr>" + "".join(parts) + "</tr>"


def _flatten_docx_table_rows(table_tag) -> list[str]:
    """
    Совместимая обёртка: строки HTML-таблицы mammoth в виде готовых фрагментов
    <tr>...</tr> с сохранёнными rowspan/colspan.
    """
    return [_render_html_row(row) for row in _docx_table_rows(table_tag)]


def _header_row_count(rows: list[dict], max_header_rows: int = 3) -> int:
    """
    Сколько строк сверху считать шапкой таблицы. Обычно одна, но если в шапке
    есть вертикальные объединения, захватываем и следующие строки шапки
    (не глубже max_header_rows).
    """
    if not rows:
        return 0
    header_rows = 1
    limit = min(len(rows), max_header_rows)
    while header_rows < limit:
        extends = any(
            r_idx + cell["rowspan"] > header_rows
            for r_idx, row in enumerate(rows[:header_rows])
            for cell in row["cells"]
        )
        if not extends:
            break
        header_rows += 1
    return header_rows


def _rowspan_coverage(rows: list[dict]) -> list[int]:
    """
    coverage[i] — сколько вертикальных объединений из ПРЕДЫДУЩИХ строк накрывает
    строку i. Разрезать таблицу можно только там, где coverage[i] == 0, иначе
    объединённая позиция разъедется по разным чанкам и характеристики останутся
    без названия.
    """
    total = len(rows)
    coverage = [0] * (total + 1)
    for r_idx, row in enumerate(rows):
        for cell in row["cells"]:
            span = cell["rowspan"]
            if span <= 1:
                continue
            for covered in range(r_idx + 1, min(r_idx + span, total)):
                coverage[covered] += 1
    return coverage


def _split_rows_smart(
    rows: list[dict], rows_per_chunk: int, header_rows: int
) -> list[tuple[int, int]]:
    """
    Режет строки таблицы на чанки по rows_per_chunk строк, но границу сдвигает
    вниз до первой строки, свободной от активного rowspan. Если объединение
    длиннее лимита — чанк получается больше лимита: лучше длинный чанк, чем
    характеристики без названия позиции.
    """
    total = len(rows)
    if total == 0:
        return []
    safe_rows = _rowspan_coverage(rows)
    chunk_limit = max(1, rows_per_chunk)

    slices: list[tuple[int, int]] = []
    start = min(max(header_rows, 0), total)
    while start < total:
        end = min(start + chunk_limit, total)
        while end < total and safe_rows[end] > 0:
            end += 1
        slices.append((start, end))
        start = end
    return slices


def _render_table_chunk(
    rows: list[dict], start: int, end: int, header_rows: int
) -> str:
    """
    Рендерит чанк таблицы в HTML. Если таблица разрезана, в начало каждого
    следующего чанка дублируется шапка (с обрезанными по её границам rowspan).
    """
    parts = ["<table>"]
    if start > 0 and header_rows > 0:
        for h_idx, header_row in enumerate(rows[:header_rows]):
            parts.append(_render_html_row(header_row, rowspan_limit=header_rows - h_idx))
    for row in rows[start:end]:
        parts.append(_render_html_row(row))
    parts.append("</table>")
    return "".join(parts)


def _parse_docx_to_chunks(
    html_content: str, rows_per_chunk: int = DOCX_TABLE_ROWS_PER_CHUNK
) -> list[str]:
    """
    Проходит по ВСЕМ элементам DOCX (заголовки, параграфы и ВСЕ таблицы).
    Таблицы передаются как HTML с rowspan/colspan и режутся на логические
    страницы только по строкам, свободным от незавершённых объединений,
    с дублированием шапки в каждом новом чанке.
    """
    soup = BeautifulSoup(html_content, "html.parser")
    body = soup.body if soup.body else soup

    chunks = []
    text_buffer = []

    for elem in body.find_all(["p", "h1", "h2", "h3", "h4", "table"], recursive=False):
        if elem.name == "table":
            table_rows = _docx_table_rows(elem)
            if not table_rows:
                continue

            prefix_text = "\n".join(text_buffer).strip()
            text_buffer = []

            header_rows = _header_row_count(table_rows)

            # Маленькая таблица (шапка + одна строка данных) — одним чанком.
            if len(table_rows) <= header_rows + 1:
                table_html = _render_table_chunk(
                    table_rows, 0, len(table_rows), header_rows=0
                )
                block = f"{prefix_text}\n{table_html}" if prefix_text else table_html
                chunks.append(block.strip())
                continue

            first_chunk = True
            for start, end in _split_rows_smart(table_rows, rows_per_chunk, header_rows):
                chunk_html = _render_table_chunk(
                    table_rows, start, end, header_rows=header_rows
                )
                if first_chunk and prefix_text:
                    chunks.append(f"{prefix_text}\n{chunk_html}".strip())
                else:
                    chunks.append(chunk_html)
                first_chunk = False
        else:
            txt = " ".join(elem.get_text(" ", strip=True).split()).strip()
            if txt:
                text_buffer.append(txt)
                if len("\n".join(text_buffer)) > 2500:
                    chunks.append("\n".join(text_buffer).strip())
                    text_buffer = []

    if text_buffer:
        chunks.append("\n".join(text_buffer).strip())

    return chunks


def _read_docx_pages(file_bytes: bytes) -> list[str]:
    """Конвертирует DOCX в компактный HTML таблиц и режет на логические страницы."""
    try:
        file_obj = io.BytesIO(file_bytes)
        result = mammoth.convert_to_html(file_obj)
        raw_html = result.value.strip()
        return _parse_docx_to_chunks(raw_html, rows_per_chunk=DOCX_TABLE_ROWS_PER_CHUNK)
    except Exception as exc:
        raise ParsingError(f"Ошибка парсинга DOCX через Mammoth: {exc}") from exc


@st.cache_data(show_spinner=False)
def get_file_metadata_and_pages(file_bytes: bytes, file_name: str) -> dict:
    """
    Главная агентская функция. Возвращает словарь с метаданными и списком страниц/чанков.
    """
    suffix = file_name.lower().rsplit(".", 1)[-1] if "." in file_name else ""
    try:
        if suffix == "pdf":
            pages = _read_pdf_pages(file_bytes)
        elif suffix == "docx":
            pages = _read_docx_pages(file_bytes)
        else:
            raise ParsingError(f"Неподдерживаемый формат: .{suffix}")
    except ParsingError:
        raise
    except Exception as exc:
        raise ParsingError(f"Не удалось прочитать '{file_name}': {exc}") from exc

    pages = [p for p in pages if p.strip()]

    if not pages:
        raise ParsingError(
            f"Из файла '{file_name}' не удалось извлечь текст "
            "(возможно, это скан без текстового слоя)."
        )

    summary_limit = min(2, len(pages))
    summary_text = f"Файл: {file_name}. Всего логических страниц/секций: {len(pages)}.\n\n"
    summary_text += "--- НАЧАЛО ДОКУМЕНТА (ПЕРВЫЕ СТРАНИЦЫ) ---\n"
    summary_text += "\n\n=== Новая секция ===\n\n".join(pages[:summary_limit])
    summary_text += "\n\n--- КОНЕЦ ВВОДНОЙ ЧАСТИ ---"

    return {
        "total_pages": len(pages),
        "pages": pages,
        "summary": summary_text,
    }


def extract_text_from_file(file_bytes: bytes, file_name: str) -> str:
    """Обратная совместимость со старым кодом."""
    data = get_file_metadata_and_pages(file_bytes, file_name)
    return "\n\n=== Новая секция/Страница ===\n\n".join(data["pages"])
