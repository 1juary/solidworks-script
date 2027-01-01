"""Small monotonic timing helper for one extraction run."""
from contextlib import contextmanager
import time


class TimingRecorder:
    def __init__(self, clock=time.perf_counter):
        self._clock = clock
        self._started = clock()
        self._milliseconds = {}

    def add_ms(self, name, milliseconds):
        self._milliseconds[name] = self._milliseconds.get(name, 0.0) + float(milliseconds)

    def clock(self):
        return self._clock()

    @contextmanager
    def measure(self, name):
        started = self._clock()
        try:
            yield
        finally:
            self.add_ms(name, (self._clock() - started) * 1000.0)

    def report(self):
        return {
            "clock": "perf_counter",
            "total_ms": round((self._clock() - self._started) * 1000.0, 3),
            "phases_ms": {
                name: round(value, 3) for name, value in self._milliseconds.items()
            },
        }
