"""ICD v1 RESEARCH reconstruction on the DepthControl host-relative clock."""
import struct

import numpy as np


RATES = {1: 1000, 2: 500, 3: 250, 4: 100}
SAMPLES = np.dtype([
    ("time_s", "f8"), ("sample_mv", "f8"), ("sample_index", "i8"),
    ("session", "i4"), ("rate_hz", "i4"), ("sample_in_frame", "i1"),
    ("missing", "?"),
])


def infer_rate(frames):
    # USB delivers frames in bursts. Match the firmware tool's long-baseline
    # check in depthcontrol_log.py, including the three local slope checks.
    first, last = frames[0], frames[-1]
    duration = last[0] - first[0]
    if len(frames) < 20 or duration < 3:
        return None
    measured = (last[1] - first[1]) / duration
    hz = min(RATES.values(), key=lambda r: abs(r - measured))
    if abs(measured - hz) > .04 * hz:
        return None
    marks = [frames[(len(frames) - 1) * i // 3] for i in range(4)]
    for start, end in zip(marks, marks[1:]):
        dt = end[0] - start[0]
        if dt <= 0 or abs((end[1] - start[1]) / dt - hz) > .1 * hz:
            return None
    return hz


class ResearchDecoder:
    def __init__(self, fallback_hz=None):
        self.fallback_hz = fallback_hz
        self.configured_hz = None
        self.frames = []
        self.parts = []
        self.uptime = None

    def flush(self):
        if not self.frames:
            return
        first_t, first_idx, _ = self.frames[0]
        hz = self.configured_hz or self.fallback_hz or infer_rate(self.frames)
        rows = np.empty(self.frames[-1][1] - first_idx + 3, dtype=SAMPLES)
        offsets = np.arange(len(rows))
        rows["time_s"] = (first_t - 2 / hz) + offsets / hz if hz else np.nan
        rows["sample_index"] = first_idx + offsets
        rows["rate_hz"] = hz or 0
        rows["session"] = len(self.parts)
        rows["sample_mv"] = np.nan
        rows["sample_in_frame"] = -1
        for _, idx, words in self.frames:
            frame = rows[idx - first_idx:idx - first_idx + 3]
            frame["sample_mv"] = words
            frame["sample_in_frame"] = (0, 1, 2)
        mv = rows["sample_mv"]
        mv[mv == 65535] = np.nan
        mv /= 10
        rows["missing"] = ~np.isfinite(mv)
        self.parts.append(rows)
        self.frames.clear()

    def reset(self):
        self.flush()
        self.configured_hz = self.uptime = None

    def configuration(self, data):
        if data[:2] == b"\x46\x01":
            self.reset()
            return
        cmd, index, sub, value = struct.unpack("<BHBI", data)
        if cmd in (1, 2) and (index, sub) == (0x2300, 10) and value in (0, *RATES):
            hz = RATES.get(value)
            if cmd == 2 or self.configured_hz not in (None, hz):
                self.flush()
            self.configured_hz = hz

    def info(self, data):
        uptime = int.from_bytes(data[2:4], "little")
        if self.uptime is not None and (uptime - self.uptime) % 65536 > 32768:
            self.reset()
        self.uptime = uptime

    def append(self, t, data):
        idx, *words = struct.unpack("<4H", data)
        if self.frames:
            prev_t, prev_idx, prev_words = self.frames[-1]
            dt = t - prev_t
            delta = (idx - prev_idx) % 65536
            max_hz = self.configured_hz or self.fallback_hz or max(RATES.values())
            if 0 <= dt < 32768 / max_hz and delta == 0 and words == prev_words:
                return
            if (not 0 <= dt <= 32768 / max_hz or not 3 <= delta <= 32768
                    or delta / max_hz > dt + .25):
                self.flush()
            else:
                idx = prev_idx + delta
        self.frames.append((t, idx, words))

    def finish(self):
        self.flush()
        return np.concatenate(self.parts) if self.parts else np.empty(0, dtype=SAMPLES)
