"""Sample the benchmark process tree's resident memory during a job."""

import os
from threading import Event, Thread

import psutil


INTERVAL_MS = 5


def workbook_resident(path):
    target = str(path.resolve())
    for process in psutil.process_iter(["cmdline"]):
        args = process.info["cmdline"] or []
        if "__resident-serve__" in args and target in args:
            return process
    raise RuntimeError(f"could not identify the OfficeCLI resident for {path.name}")


class PeakRSS:
    def __init__(self, resident=None, additional=()):
        self.root = psutil.Process(os.getpid())
        self.resident = resident
        self.additional = additional
        self.stop = Event()
        self.worker = Thread(target=self._sample_loop)
        self.peak = 0
        self.samples = 0

    def _sample(self):
        processes = {p.pid: p for p in self.root.children(recursive=True)}
        processes[self.root.pid] = self.root
        if self.resident is not None and self.resident.is_running():
            processes[self.resident.pid] = self.resident
        for root in self.additional:
            if root.is_running():
                processes[root.pid] = root
                processes.update((p.pid, p) for p in root.children(recursive=True))
        rss = 0
        for process in processes.values():
            try:
                rss += process.memory_info().rss
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                continue
        self.peak = max(self.peak, rss)
        self.samples += 1

    def _sample_loop(self):
        while not self.stop.wait(INTERVAL_MS / 1000):
            self._sample()

    def __enter__(self):
        self._sample()
        self.worker.start()
        return self

    def __exit__(self, *_):
        self.stop.set()
        self.worker.join()
        self._sample()

    def metrics(self):
        return {"sampled_peak_rss_bytes": self.peak, "rss_samples": self.samples}
