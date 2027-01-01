import unittest

from sw_timing import TimingRecorder


class FakeClock:
    def __init__(self):
        self.now = 10.0

    def __call__(self):
        return self.now

    def advance(self, seconds):
        self.now += seconds


class TimingRecorderTests(unittest.TestCase):
    def test_accumulates_repeated_stages_and_records_failures(self):
        clock = FakeClock()
        timer = TimingRecorder(clock)
        with timer.measure("logical_merge"):
            clock.advance(1.25)
        with timer.measure("logical_merge"):
            clock.advance(0.75)
        with self.assertRaises(RuntimeError):
            with timer.measure("view.Front.screenshot"):
                clock.advance(0.5)
                raise RuntimeError("save failed")
        report = timer.report()
        self.assertEqual(report["clock"], "perf_counter")
        self.assertEqual(report["total_ms"], 2500.0)
        self.assertEqual(report["phases_ms"]["logical_merge"], 2000.0)
        self.assertEqual(report["phases_ms"]["view.Front.screenshot"], 500.0)


if __name__ == "__main__":
    unittest.main()
