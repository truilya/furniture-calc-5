# tests/test_timing.py
"""
Тесты секундомера обработки ТЗ (utils/timing.py): формат «минуты:секунды»
для подвала страницы и отсчёт времени от старта до остановки.

Запуск из корня проекта:

    python -m unittest discover -s tests -t . -v

Тесты написаны на стандартном unittest, поэтому их подхватит и pytest,
если он установлен: pytest tests -q
"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from utils.timing import ProcessingTimer, format_duration  # noqa: E402


class FakeClock:
    """Управляемые часы: время идёт только когда его двигают вручную."""

    def __init__(self, start: float = 0.0) -> None:
        self.now = start

    def __call__(self) -> float:
        return self.now

    def advance(self, seconds: float) -> None:
        self.now += seconds


class FormatDurationTest(unittest.TestCase):
    """Секунды -> «ММ:СС» для подвала страницы."""

    def test_minutes_and_seconds(self) -> None:
        for seconds, expected in (
            (0, "00:00"),
            (5, "00:05"),
            (59, "00:59"),
            (60, "01:00"),
            (61, "01:01"),
            (125, "02:05"),
            (3599, "59:59"),
        ):
            self.assertEqual(format_duration(seconds), expected, seconds)

    def test_minutes_are_not_folded_into_hours(self) -> None:
        self.assertEqual(format_duration(3600), "60:00")
        self.assertEqual(format_duration(4500), "75:00")

    def test_fraction_is_truncated(self) -> None:
        # Показывается уже прошедшее время, поэтому 59.9 с — это «00:59».
        self.assertEqual(format_duration(59.9), "00:59")
        self.assertEqual(format_duration(60.5), "01:00")

    def test_none_and_negative(self) -> None:
        self.assertEqual(format_duration(None), "00:00")
        self.assertEqual(format_duration(-5), "00:00")


class ProcessingTimerTest(unittest.TestCase):
    """Секундомер пайплайна: start() -> elapsed() -> stop()."""

    def setUp(self) -> None:
        self.clock = FakeClock(start=1000.0)
        self.timer = ProcessingTimer(clock=self.clock)

    def test_elapsed_before_start_is_zero(self) -> None:
        self.assertEqual(self.timer.elapsed(), 0.0)
        self.assertFalse(self.timer.running)

    def test_stop_before_start_is_zero(self) -> None:
        self.assertEqual(self.timer.stop(), 0.0)

    def test_counts_from_start_to_stop(self) -> None:
        self.timer.start()
        self.assertTrue(self.timer.running)

        self.clock.advance(75.0)
        self.assertEqual(self.timer.elapsed(), 75.0)
        self.assertEqual(format_duration(self.timer.elapsed()), "01:15")

        self.assertEqual(self.timer.stop(), 75.0)
        self.assertFalse(self.timer.running)

    def test_elapsed_is_frozen_after_stop(self) -> None:
        self.timer.start()
        self.clock.advance(10.0)
        self.timer.stop()

        self.clock.advance(600.0)
        self.assertEqual(self.timer.elapsed(), 10.0)
        # Повторный stop() не сдвигает итог — это важно для finally в пайплайне.
        self.assertEqual(self.timer.stop(), 10.0)

    def test_restart_resets_elapsed(self) -> None:
        self.timer.start()
        self.clock.advance(30.0)
        self.timer.stop()

        self.clock.advance(100.0)
        self.timer.start()
        self.clock.advance(5.0)
        self.assertEqual(self.timer.elapsed(), 5.0)

    def test_clock_going_backwards_does_not_give_negative(self) -> None:
        self.timer.start()
        self.clock.advance(-5.0)
        self.assertEqual(self.timer.elapsed(), 0.0)

    def test_default_clock_measures_real_time(self) -> None:
        timer = ProcessingTimer()
        timer.start()
        self.assertGreaterEqual(timer.stop(), 0.0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
