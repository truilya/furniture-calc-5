# utils/timing.py
"""
Замер времени обработки ТЗ.

`ProcessingTimer` — секундомер от нажатия кнопки «Проанализировать» до
окончания анализа (успех или ошибка), `format_duration` приводит секунды
к виду «минуты:секунды» для подвала страницы в `streamlit_app.py`.

Модуль намеренно не зависит от Streamlit: его можно тестировать и
переиспользовать отдельно от интерфейса.
"""
from __future__ import annotations

import time
from typing import Callable

# Разделитель минут и секунд в подвале страницы.
_DURATION_SEPARATOR = ":"


class ProcessingTimer:
    """Секундомер пайплайна: start() -> elapsed() -> stop()."""

    def __init__(self, clock: Callable[[], float] = time.monotonic) -> None:
        # time.monotonic не зависит от перевода системных часов.
        self._clock = clock
        self._started_at: float | None = None
        self._stopped_at: float | None = None

    def start(self) -> None:
        """Запускает отсчёт заново (повторный start() сбрасывает итог)."""
        self._started_at = self._clock()
        self._stopped_at = None

    def elapsed(self) -> float:
        """Секунды с момента start(); 0.0, если отсчёт ещё не запускали."""
        if self._started_at is None:
            return 0.0
        end = self._stopped_at if self._stopped_at is not None else self._clock()
        return max(0.0, end - self._started_at)

    def stop(self) -> float:
        """
        Останавливает отсчёт и возвращает итоговое время в секундах.

        Повторный вызов (и вызов до start()) не меняет результат — это
        важно для finally, где итог фиксируется на любом исходе анализа.
        """
        if self._started_at is None:
            return 0.0
        if self._stopped_at is None:
            self._stopped_at = self._clock()
        return self.elapsed()

    @property
    def running(self) -> bool:
        """True, пока секундомер запущен и не остановлен."""
        return self._started_at is not None and self._stopped_at is None


def format_duration(seconds: float | None) -> str:
    """
    Секунды -> «ММ:СС» для подвала страницы.

    Минуты не сворачиваются в часы: 75 минут — это «75:00». Дробная часть
    отбрасывается, поэтому 59.9 с — это «00:59», а не «01:00»: в подвале
    показывается уже прошедшее время. None и отрицательные значения дают
    «00:00».
    """
    total = int(seconds) if seconds is not None and seconds > 0 else 0
    minutes, secs = divmod(total, 60)
    return f"{minutes:02d}{_DURATION_SEPARATOR}{secs:02d}"
