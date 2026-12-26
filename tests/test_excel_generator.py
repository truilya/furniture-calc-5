# tests/test_excel_generator.py
"""
Тесты генератора xlsx: блоки оформления (style) и формата значений (format)
в шаблоне, их наследование и валидация.

Запуск из корня проекта:

    python -m unittest discover -s tests -t . -v

Тесты написаны на стандартном unittest, поэтому их подхватит и pytest,
если он установлен: pytest tests -q
"""
from __future__ import annotations

import io
import sys
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from config import EXCEL_TEMPLATE  # noqa: E402
from utils.excel_generator import (  # noqa: E402
    TemplateError,
    dataframe_to_excel_bytes,
    validate_template,
)


def template(**overrides) -> dict:
    """Минимальный валидный шаблон; overrides заменяют целиком верхний ключ."""
    result = {
        "sheet_name": "Тест",
        "columns": [
            {"key": "item_number", "label": "№", "source": "ai"},
            {"key": "name", "label": "Наименование", "source": "ai"},
            {"key": "quantity", "label": "Количество", "source": "ai"},
            {"key": "price", "label": "Цена", "source": "manual"},
            {
                "key": "total",
                "label": "Сумма",
                "source": "formula",
                "formula": "={quantity}*{price}",
            },
        ],
        "footer_rows": [
            {
                "label": "Итого",
                "cells": [
                    {"id": "grand_total", "column": "total", "formula": "=SUM({total:range})"}
                ],
            }
        ],
    }
    result.update(overrides)
    return result


def sheet(tpl: dict, rows: list[dict] | None = None):
    """Собирает xlsx по шаблону и открывает его на чтение."""
    df = pd.DataFrame(
        rows if rows is not None else [{"item_number": 1, "name": "Стул", "quantity": 2}]
    )
    data = dataframe_to_excel_bytes(df, template=tpl)
    return load_workbook(io.BytesIO(data)).active


def merged(ws) -> set[str]:
    return {str(rng.coord) for rng in ws.merged_cells.ranges}


class LayoutTest(unittest.TestCase):
    """Раскладка листа и оформление по умолчанию (шаблон без defaults)."""

    def setUp(self) -> None:
        self.ws = sheet(template())

    def test_header_is_bold_and_centered(self) -> None:
        for coord in ("A1", "B1", "E1"):
            cell = self.ws[coord]
            self.assertTrue(cell.font.bold)
            self.assertEqual(cell.alignment.horizontal, "center")
            self.assertEqual(cell.alignment.vertical, "center")
            self.assertTrue(cell.alignment.wrap_text)

    def test_data_cell_keeps_previous_look(self) -> None:
        cell = self.ws["A3"]
        self.assertIsNone(cell.alignment.horizontal)
        self.assertEqual(cell.alignment.vertical, "top")
        self.assertIsNone(cell.alignment.wrap_text)
        self.assertEqual(cell.number_format, "General")
        self.assertFalse(cell.font.bold)
        self.assertEqual(cell.font.sz, 11.0)

    def test_footer_label_and_value_keep_previous_look(self) -> None:
        label = self.ws["A4"]
        self.assertEqual(label.value, "Итого")
        self.assertEqual(label.alignment.horizontal, "right")
        self.assertTrue(label.font.bold)

        value = self.ws["E4"]
        self.assertEqual(value.alignment.horizontal, "center")
        self.assertTrue(value.font.bold)

    def test_formula_and_merges_still_rendered(self) -> None:
        self.assertEqual(self.ws["E3"].value, "=C3*D3")
        self.assertEqual(self.ws["E4"].value, "=SUM(E3:E3)")
        self.assertIn("A4:D4", merged(self.ws))


class ColumnStyleTest(unittest.TestCase):
    def test_column_style_applied_to_data_and_header(self) -> None:
        tpl = template(
            columns=[
                {
                    "key": "item_number",
                    "label": "№",
                    "source": "ai",
                    "style": {
                        "horizontal": "center",
                        "vertical": "center",
                        "font_size": 14,
                        "bold": True,
                        "italic": True,
                        "color": "FF0000",
                    },
                    "header_style": {"horizontal": "left", "bold": False},
                }
            ],
            footer_rows=[],
        )
        ws = sheet(tpl, rows=[{"item_number": 1}])

        cell = ws["A3"]
        self.assertEqual(cell.alignment.horizontal, "center")
        self.assertEqual(cell.alignment.vertical, "center")
        self.assertEqual(cell.font.sz, 14.0)
        self.assertTrue(cell.font.bold)
        self.assertTrue(cell.font.italic)
        self.assertEqual(cell.font.color.rgb, "FFFF0000")

        header = ws["A1"]
        self.assertEqual(header.alignment.horizontal, "left")
        self.assertFalse(header.font.bold)

    def test_wrap_inside_style(self) -> None:
        tpl = template(
            columns=[
                {"key": "item_number", "label": "№", "source": "ai"},
                {
                    "key": "name",
                    "label": "Наименование",
                    "source": "ai",
                    "style": {"wrap": True, "vertical": "center"},
                },
            ],
            footer_rows=[],
        )
        ws = sheet(tpl)
        self.assertTrue(ws["B3"].alignment.wrap_text)
        self.assertEqual(ws["B3"].alignment.vertical, "center")
        self.assertFalse(ws["A3"].alignment.wrap_text)

    def test_legacy_wrap_key_still_works(self) -> None:
        tpl = template(
            columns=[
                {"key": "item_number", "label": "№", "source": "ai"},
                {"key": "name", "label": "Наименование", "source": "ai", "wrap": True},
            ],
            footer_rows=[],
        )
        ws = sheet(tpl)
        self.assertTrue(ws["B3"].alignment.wrap_text)

    def test_align_shorthand_sets_both_axes(self) -> None:
        tpl = template(
            columns=[
                {
                    "key": "item_number",
                    "label": "№",
                    "source": "ai",
                    "style": {"align": "center"},
                }
            ],
            footer_rows=[],
        )
        ws = sheet(tpl, rows=[{"item_number": 1}])
        self.assertEqual(ws["A3"].alignment.horizontal, "center")
        self.assertEqual(ws["A3"].alignment.vertical, "center")


class DefaultsTest(unittest.TestCase):
    def test_global_style_reaches_all_areas(self) -> None:
        tpl = template(defaults={"style": {"font_size": 9, "horizontal": "center"}})
        ws = sheet(tpl)
        # Данные: глобальная горизонталь перекрывает встроенный вид области.
        self.assertEqual(ws["A3"].alignment.horizontal, "center")
        self.assertEqual(ws["A3"].alignment.vertical, "top")
        self.assertEqual(ws["A3"].font.sz, 9.0)
        # Шапка и подписи сохраняют свой вид, но получают размер шрифта.
        self.assertEqual(ws["A1"].alignment.horizontal, "center")
        self.assertTrue(ws["A1"].font.bold)
        self.assertEqual(ws["A1"].font.sz, 9.0)
        self.assertEqual(ws["A4"].alignment.horizontal, "right")
        self.assertEqual(ws["A4"].font.sz, 9.0)
        self.assertEqual(ws["E4"].alignment.horizontal, "center")
        self.assertEqual(ws["E4"].font.sz, 9.0)

    def test_area_defaults_override_global(self) -> None:
        tpl = template(
            defaults={
                "style": {"horizontal": "center"},
                "header": {"style": {"horizontal": "left", "wrap": False}},
                "label": {"style": {"horizontal": "center"}},
                "value_cell": {"style": {"horizontal": "right"}},
            }
        )
        ws = sheet(tpl)
        self.assertEqual(ws["A1"].alignment.horizontal, "left")
        self.assertIsNone(ws["A1"].alignment.wrap_text)
        self.assertEqual(ws["A4"].alignment.horizontal, "center")
        self.assertEqual(ws["E4"].alignment.horizontal, "right")

    def test_object_style_beats_defaults(self) -> None:
        tpl = template(
            defaults={"style": {"font_size": 9}},
            columns=[
                {
                    "key": "item_number",
                    "label": "№",
                    "source": "ai",
                    "style": {"font_size": 16},
                },
                {"key": "name", "label": "Наименование", "source": "ai"},
            ],
            footer_rows=[],
        )
        ws = sheet(tpl, rows=[{"item_number": 1, "name": "Стул"}])
        self.assertEqual(ws["A3"].font.sz, 16.0)
        self.assertEqual(ws["B3"].font.sz, 9.0)

    def test_global_format_applies_to_data(self) -> None:
        tpl = template(defaults={"format": {"type": "number", "decimals": 1}})
        ws = sheet(tpl)
        self.assertEqual(ws["A3"].number_format, "#,##0.0")


class FormatTest(unittest.TestCase):
    def _format_of(self, fmt: dict) -> str:
        tpl = template(
            columns=[
                {"key": "item_number", "label": "№", "source": "ai", "format": fmt}
            ],
            footer_rows=[],
        )
        return sheet(tpl, rows=[{"item_number": 1}])["A3"].number_format

    def test_number(self) -> None:
        self.assertEqual(self._format_of({"type": "number"}), "#,##0")
        self.assertEqual(self._format_of({"type": "number", "decimals": 2}), "#,##0.00")
        self.assertEqual(
            self._format_of({"type": "number", "decimals": 3, "thousands": False}),
            "0.000",
        )

    def test_currency(self) -> None:
        self.assertEqual(self._format_of({"type": "currency"}), '#,##0.00" ₽"')
        self.assertEqual(
            self._format_of({"type": "currency", "decimals": 0, "symbol_position": "prefix"}),
            '"₽"#,##0',
        )
        self.assertEqual(
            self._format_of(
                {"type": "currency", "symbol_position": "prefix", "symbol_space": True}
            ),
            '"₽ "#,##0.00',
        )
        self.assertEqual(
            self._format_of({"type": "currency", "symbol_space": False}),
            '#,##0.00"₽"',
        )
        self.assertEqual(
            self._format_of({"type": "currency", "symbol": "$", "decimals": 2,
                             "symbol_position": "prefix"}),
            '"$"#,##0.00',
        )
        self.assertEqual(
            self._format_of({"type": "currency", "symbol": ""}), "#,##0.00"
        )

    def test_text(self) -> None:
        self.assertEqual(self._format_of({"type": "text"}), "@")

    def test_mask_is_taken_verbatim_and_wins(self) -> None:
        self.assertEqual(self._format_of({"mask": '#,##0.000" м³"'}), '#,##0.000" м³"')
        self.assertEqual(
            self._format_of({"type": "number", "decimals": 2, "mask": "0.0"}), "0.0"
        )

    def test_legacy_number_format_still_works(self) -> None:
        tpl = template(
            columns=[
                {
                    "key": "item_number",
                    "label": "№",
                    "source": "ai",
                    "number_format": "0.00",
                }
            ],
            footer_rows=[],
        )
        ws = sheet(tpl, rows=[{"item_number": 1}])
        self.assertEqual(ws["A3"].number_format, "0.00")

    def test_format_does_not_coerce_values(self) -> None:
        tpl = template(
            columns=[
                {"key": "item_number", "label": "№", "source": "ai"},
                {
                    "key": "size",
                    "label": "Размер",
                    "source": "ai",
                    "format": {"type": "number", "decimals": 0},
                },
            ],
            footer_rows=[],
        )
        ws = sheet(tpl, rows=[{"item_number": 1, "size": "1 700"}])
        self.assertEqual(ws["B3"].value, "1 700")
        self.assertEqual(ws["B3"].number_format, "#,##0")

    def test_formula_cell_gets_number_format(self) -> None:
        tpl = template(
            columns=[
                {"key": "item_number", "label": "№", "source": "ai"},
                {"key": "quantity", "label": "Количество", "source": "ai"},
                {"key": "price", "label": "Цена", "source": "manual"},
                {
                    "key": "total",
                    "label": "Сумма",
                    "source": "formula",
                    "formula": "={quantity}*{price}",
                    "format": {"type": "currency"},
                },
            ],
            footer_rows=[],
        )
        ws = sheet(tpl, rows=[{"item_number": 1, "quantity": 2}])
        self.assertEqual(ws["D3"].value, "=B3*C3")
        self.assertEqual(ws["D3"].number_format, '#,##0.00" ₽"')


class ServiceRowsTest(unittest.TestCase):
    def test_top_row_style_and_format(self) -> None:
        tpl = template(
            top_rows=[
                {
                    "id": "check_count",
                    "label": "всего из ЕИС →",
                    "input_column": "quantity",
                    "style": {"horizontal": "center", "vertical": "center"},
                    "format": {"type": "number", "decimals": 0},
                    "label_style": {"italic": True},
                }
            ]
        )
        ws = sheet(tpl)
        label = ws["A1"]
        self.assertEqual(label.value, "всего из ЕИС →")
        self.assertEqual(label.alignment.horizontal, "right")
        self.assertTrue(label.font.bold)
        self.assertTrue(label.font.italic)

        value = ws["C1"]
        self.assertEqual(value.alignment.horizontal, "center")
        self.assertEqual(value.alignment.vertical, "center")
        self.assertTrue(value.font.bold)
        self.assertEqual(value.number_format, "#,##0")
        self.assertIn("A1:B1", merged(ws))

    def test_footer_cell_style_and_format(self) -> None:
        tpl = template(
            footer_rows=[
                {
                    "label": "Итого",
                    "label_style": {"font_size": 12},
                    "cells": [
                        {
                            "id": "grand_total",
                            "column": "total",
                            "formula": "=SUM({total:range})",
                            "style": {"horizontal": "right", "font_size": 12},
                            "format": {"type": "currency", "decimals": 2},
                        }
                    ],
                }
            ]
        )
        ws = sheet(tpl)
        self.assertEqual(ws["A4"].font.sz, 12.0)
        cell = ws["E4"]
        self.assertEqual(cell.alignment.horizontal, "right")
        self.assertEqual(cell.font.sz, 12.0)
        self.assertTrue(cell.font.bold)
        self.assertEqual(cell.number_format, '#,##0.00" ₽"')

    def test_item_level_merge_keeps_style(self) -> None:
        tpl = template(
            columns=[
                {
                    "key": "item_number",
                    "label": "№",
                    "source": "ai",
                    "style": {"horizontal": "center", "vertical": "center"},
                },
                {"key": "characteristics", "label": "Характеристики", "source": "ai",
                 "type": "list", "item_level": False, "style": {"wrap": True}},
            ],
            footer_rows=[],
        )
        ws = sheet(
            tpl,
            rows=[
                {"item_number": 1, "characteristics": "Материал: ткань"},
                {"item_number": None, "characteristics": "Цвет: серый"},
            ],
        )
        self.assertIn("A3:A4", merged(ws))
        self.assertNotIn("B3:B4", merged(ws))
        self.assertEqual(ws["A3"].alignment.horizontal, "center")
        self.assertEqual(ws["A3"].alignment.vertical, "center")
        self.assertTrue(ws["B3"].alignment.wrap_text)


class ValidationTest(unittest.TestCase):
    def assert_invalid(self, message: str, **overrides) -> None:
        with self.assertRaises(TemplateError) as ctx:
            validate_template(template(**overrides))
        self.assertIn(message, str(ctx.exception))

    def test_valid_templates_pass(self) -> None:
        validate_template(EXCEL_TEMPLATE)
        validate_template(template(defaults={"style": {"font_size": 12}}))

    def test_unknown_style_key(self) -> None:
        self.assert_invalid(
            "неизвестные ключи оформления",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "style": {"font_sizee": 12}}
            ],
        )

    def test_bad_alignment_values(self) -> None:
        self.assert_invalid(
            "horizontal=",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "style": {"horizontal": "centre"}}
            ],
        )
        self.assert_invalid(
            "vertical=",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "style": {"vertical": "middle"}}
            ],
        )
        self.assert_invalid(
            "align=",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "style": {"align": "left"}}
            ],
        )

    def test_bad_font_and_color(self) -> None:
        self.assert_invalid(
            "диапазона",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "style": {"font_size": 1000}}
            ],
        )
        self.assert_invalid(
            "color=",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "style": {"color": "red"}}
            ],
        )

    def test_bad_format_blocks(self) -> None:
        self.assert_invalid(
            "нужен 'type' или 'mask'",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "format": {"decimals": 2}}
            ],
        )
        self.assert_invalid(
            "type=",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "format": {"type": "money"}}
            ],
        )
        self.assert_invalid(
            "decimals=",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "format": {"type": "number", "decimals": 7}}
            ],
        )
        self.assert_invalid(
            "symbol_position=",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "format": {"type": "currency", "symbol_position": "middle"}}
            ],
        )
        self.assert_invalid(
            "неизвестные ключи формата",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "format": {"type": "number", "maska": "0"}}
            ],
        )

    def test_mask_and_legacy_number_format_conflict(self) -> None:
        self.assert_invalid(
            "оставьте что-то одно",
            columns=[
                {"key": "item_number", "label": "№", "source": "ai",
                 "format": {"type": "number"}, "number_format": "0.00"}
            ],
        )

    def test_bad_defaults(self) -> None:
        self.assert_invalid("defaults: неизвестные ключи", defaults={"styles": {}})
        self.assert_invalid(
            "defaults.header: неизвестные ключи", defaults={"header": {"format": {}}}
        )
        self.assert_invalid(
            "defaults.style", defaults={"style": {"fontSize": 12}}
        )
        self.assert_invalid(
            "defaults.value_cell", defaults={"value_cell": {"style": {"vertical": "middle"}}}
        )

    def test_bad_service_row_style(self) -> None:
        self.assert_invalid(
            "top_rows[check]",
            top_rows=[
                {"id": "check", "label": "всего", "input_column": "quantity",
                 "style": {"horizontal": "centre"}}
            ],
        )
        self.assert_invalid(
            "label_style",
            footer_rows=[
                {"label": "Итого", "label_style": {"font_size": 0},
                 "cells": [{"id": "grand_total", "column": "total",
                            "formula": "=SUM({total:range})"}]}
            ],
        )
        self.assert_invalid(
            "cells['total']",
            footer_rows=[
                {"label": "Итого",
                 "cells": [{"id": "grand_total", "column": "total",
                            "formula": "=SUM({total:range})",
                            "style": {"horizontal": "centre"}}]}
            ],
        )


class ShippedTemplateTest(unittest.TestCase):
    """Проверки на реальном шаблоне проекта (колонки те же, что в README)."""

    def setUp(self) -> None:
        validate_template(EXCEL_TEMPLATE)
        self.ws = sheet(EXCEL_TEMPLATE)

    def test_layout(self) -> None:
        # top_rows: 1, шапка: 2 строки, данные: строка 4, далее 7 итоговых строк.
        self.assertEqual(self.ws["H1"].value, None)
        self.assertEqual(self.ws["A2"].value, "№")
        self.assertEqual(self.ws["A4"].value, 1)

    def test_centered_columns(self) -> None:
        for coord in ("A4", "E4", "H4", "I4", "N4"):
            cell = self.ws[coord]
            self.assertEqual(cell.alignment.horizontal, "center", coord)
            self.assertEqual(cell.alignment.vertical, "center", coord)

    def test_number_and_currency_formats(self) -> None:
        self.assertEqual(self.ws["E4"].number_format, "#,##0")
        self.assertEqual(self.ws["H4"].number_format, "#,##0")
        self.assertEqual(self.ws["H1"].number_format, "#,##0")
        self.assertEqual(self.ws["I4"].number_format, "#,##0.000")
        for coord in ("J4", "K4", "L4", "M4"):
            self.assertEqual(self.ws[coord].number_format, '#,##0.00" ₽"', coord)

    def test_long_text_column_keeps_wrap_and_top(self) -> None:
        cell = self.ws["D4"]
        self.assertTrue(cell.alignment.wrap_text)
        self.assertEqual(cell.alignment.vertical, "top")
        self.assertEqual(self.ws["B4"].alignment.vertical, "center")

    def test_totals_are_currency_formatted(self) -> None:
        # footer_rows: 1 проверка, 2 итого без доставки, 3 доставка м3, ...
        self.assertEqual(self.ws["J6"].number_format, '#,##0.00" ₽"')
        self.assertEqual(self.ws["I7"].number_format, '#,##0.00" ₽"')
        self.assertEqual(self.ws["J10"].number_format, '#,##0.00" ₽"')
        self.assertEqual(self.ws["J11"].number_format, '#,##0.00" ₽"')

    def test_formulas_are_intact(self) -> None:
        self.assertEqual(
            self.ws["I4"].value,
            '=IF(AND(ISNUMBER(E4),ISNUMBER(F4),ISNUMBER(G4),ISNUMBER(H4)),'
            '(E4/1000)*(F4/1000)*(G4/1000)*H4,"")',
        )
        self.assertEqual(
            self.ws["K4"].value, '=IF(AND(ISNUMBER(H4),ISNUMBER(J4)),H4*J4,"")'
        )


class FreezePanesTest(unittest.TestCase):
    """Фиксация верхних строк листа (корневой ключ freeze_rows)."""

    def test_no_freeze_by_default(self) -> None:
        self.assertIsNone(sheet(template()).freeze_panes)

    def test_freeze_rows_from_template(self) -> None:
        ws = sheet(template(freeze_rows=2))
        # «A3» — прокрутка начинается с третьей строки, верхние две зафиксированы.
        self.assertEqual(ws.freeze_panes, "A3")

    def test_zero_disables_freeze(self) -> None:
        self.assertIsNone(sheet(template(freeze_rows=0)).freeze_panes)

    def test_shipped_template_freezes_three_rows(self) -> None:
        # Служебная строка ввода (1) + две строки шапки (2, 3): данные
        # начинаются с 4-й строки и прокручиваются.
        ws = sheet(EXCEL_TEMPLATE)
        self.assertEqual(ws.freeze_panes, "A4")
        self.assertEqual(ws["H1"].value, None)   # ячейка ввода служебной строки
        self.assertEqual(ws["A2"].value, "№")    # шапка зафиксирована
        self.assertEqual(ws["A4"].value, 1)      # первая строка данных прокручивается

    def test_bad_freeze_rows(self) -> None:
        for bad in ("3", 2.5, -1, True):
            with self.assertRaises(TemplateError, msg=repr(bad)):
                validate_template(template(freeze_rows=bad))


if __name__ == "__main__":
    unittest.main(verbosity=2)
