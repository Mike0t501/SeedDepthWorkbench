"""Offline seed-depth analysis. Voltage in mV, speed in km/h, depth in mm."""
from __future__ import annotations

import ast
import csv
import math
import operator
import os
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

import numpy as np
from openpyxl import Workbook
from research import RATES, SAMPLES, ResearchDecoder

NOV_SPEEDS = {15: 2, 25: 3, 35: 4, 45: 6, 55: 8}
DEFAULT_SPEEDS = dict(NOV_SPEEDS)
RUN_ENCODER = [(5472728, 20), (42556032, 80)]
STATIC_ENCODER = list(zip([4483841, 16350498, 28217155, 40083812, 51950470], [19, 37, 57, 75, 96]))
DIRECT = "报文读数"
ENCODED = "编码器标定换算"
MODES = ("已有标定公式", "本批统一公式", "本批分车速公式")
STATUS, RESEARCH = SIGNALS = ("STATUS", "RESEARCH")


def node_base(status):
    return status - 2 if status in range(0x682, 0x6c3, 8) else 0x680


def number(value):
    try:
        v = float(value)
        return v if math.isfinite(v) else None
    except (TypeError, ValueError):
        return None


def default_profile(folder):
    # Apply the built-in trolley gear->speed table by default for every batch;
    # known batches also receive their recorded encoder calibration points.
    november = folder.name in {"50-series--speed-1127", "50-series--speed-1127-17pm"}
    known_encoder = november or folder.name in {"20261201logs", "20261202logs"}
    return dict(batch=folder.name, speeds=dict(DEFAULT_SPEEDS),
                encoder_points=list(RUN_ENCODER) if known_encoder else [],
                formula="", formulas_by_speed={}, max_age_s=0.25,
                depth_frame=None, sensor_status_id="0x682", servo_node=11,
                signal=STATUS, research_hz=None)


def gear_from_name(path):
    """Extract trolley speed gear (frq) from standard log filenames.

    Supported examples:
    - 50-20-15frq-2.csv, 50-20-25frq.csv (explicit '<gear>frq')
    - 50-20-25.csv, 50-20-25--left.csv, 50-20-25-2.csv, 50_20_25_run1.csv
      (swing_arm_mm - depth_mm - gear_frq)
    """
    stem = Path(path).stem
    match = re.search(r"(?:^|[^0-9a-zA-Z])(\d+(?:\.\d+)?)\s*frq(?=$|[^0-9a-zA-Z])", stem, re.I)
    if match:
        return float(match[1])
    match = re.match(r"^(\d{1,3})([-_])(\d{1,3})\2(\d{1,3}(?:\.\d+)?)(?=$|[^0-9.])", stem)
    return float(match[4]) if match else None


def speed_from_name(path):
    """Extract explicit speed in km/h from filenames such as 'run_4kmh.csv'."""
    stem = Path(path).stem
    match = re.search(r"(?:^|[^0-9a-zA-Z])(\d+(?:\.\d+)?)\s*km[_-]?h(?=$|[^0-9a-zA-Z])", stem, re.I)
    return float(match[1]) if match else None


def encoder_line(points):
    if len(points) < 2:
        raise ValueError("编码器标定至少需要 2 组不同位置及其对应播深。")
    a = np.asarray(points, dtype=float)
    if a.ndim != 2 or a.shape[1] != 2 or not np.isfinite(a).all() or len(set(a[:, 0])) < 2:
        raise ValueError("编码器标定点应为有效的 [counts, mm] 数值对，且至少包含 2 个不同位置。")
    return np.polyfit(a[:, 0], a[:, 1], 1)


def check_profile(p):
    if p.setdefault("signal", STATUS) not in SIGNALS:
        raise ValueError("电压采样流仅支持 STATUS 或 RESEARCH。")
    if p.setdefault("research_hz", None) not in (None, *RATES.values()):
        raise ValueError("高频采样率 research_hz 仅支持 null（自动识别）或 100、250、500、1000。")
    if not str(p["batch"]).strip():
        raise ValueError("请填写批次名称。")
    p["speeds"] = {float(k): float(v) for k, v in p["speeds"].items()}
    if any(number(k) is None or number(v) is None or v < 0 for k, v in p["speeds"].items()):
        raise ValueError("档位与车速必须为有效数字，且车速不能为负数。")
    if p["encoder_points"]:
        encoder_line(p["encoder_points"])
    if number(p["max_age_s"]) is None or not 0 <= float(p["max_age_s"]) <= 60:
        raise ValueError("最大对齐时间差（max_age_s）须在 0 到 60 秒之间。")
    p["max_age_s"] = float(p["max_age_s"])
    p["formulas_by_speed"] = {float(k): str(v) for k, v in p.get("formulas_by_speed", {}).items()}
    for s in [p["formula"], *p["formulas_by_speed"].values()]:
        if s:
            expression(s)
    sensor = int(str(p["sensor_status_id"]), 0)
    node = int(p["servo_node"])
    if not (0 <= sensor <= 0x7ff and 1 <= node <= 127):
        raise ValueError("传感器状态帧 ID（0x000–0x7FF）或伺服节点号（1–127）超出有效范围。")
    frame = p.get("depth_frame")
    base = node_base(sensor)
    if frame is not None:
        if not isinstance(frame, dict):
            raise ValueError("独立播深报文（depth_frame）须为 JSON 对象或 null。")
        cid = int(str(frame["id"]), 0)
        start, size = frame["offset"], frame["length"]
        if (cid in (sensor, base + 4, 0x180 + node, 0x380 + node) or not 0 <= cid <= 0x1fffffff
                or type(start) is not int or type(size) is not int or size not in (1, 2, 4)
                or not 0 <= start <= 8 - size or frame["endian"] not in ("little", "big")
                or not isinstance(frame["signed"], bool) or number(frame["mm_per_unit"]) in (None, 0)
                or number(frame.get("offset_mm", 0)) is None):
            raise ValueError("独立播深报文（depth_frame）配置无效，或其报文 ID 与电压、编码器帧冲突。")
    return p


OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}


def expression(source):
    """Compile only arithmetic over U (mV) and v (km/h), never Python code."""
    if len(source) > 300:
        raise ValueError("公式长度超过 300 个字符，请精简后重试。")
    tree = ast.parse(source.strip(), mode="eval").body

    def build(n):
        if isinstance(n, ast.Constant) and type(n.value) in (int, float) and number(n.value) is not None:
            return lambda u, v: float(n.value)
        if isinstance(n, ast.Name) and n.id in ("U", "v"):
            return (lambda u, v: u) if n.id == "U" else (lambda u, v: v)
        if isinstance(n, ast.UnaryOp) and isinstance(n.op, (ast.UAdd, ast.USub)):
            child = build(n.operand)
            return lambda u, v: (-1 if isinstance(n.op, ast.USub) else 1) * child(u, v)
        if isinstance(n, ast.BinOp) and type(n.op) in OPS:
            left, right, op = build(n.left), build(n.right), OPS[type(n.op)]
            return lambda u, v: op(left(u, v), right(u, v))
        if isinstance(n, ast.BinOp) and isinstance(n.op, ast.Pow) and isinstance(n.right, ast.Constant) and n.right.value in (2, 3):
            left = build(n.left)
            return lambda u, v: left(u, v) ** n.right.value
        raise ValueError("公式仅支持变量 U（电压 mV）、v（车速 km/h）、数字、括号、四则运算及 **2、**3 幂运算。")
    return build(tree)


@dataclass
class Log:
    path: Path
    voltage: np.ndarray
    depth: np.ndarray
    encoder: np.ndarray
    gear: float | None
    skipped: int = 0
    intervals: list = field(default_factory=list)
    next_id: int = 1
    research: np.ndarray = field(default_factory=lambda: np.empty(0, dtype=SAMPLES))
    manual_speed: float | None = None

    def speed(self, profile):
        if self.manual_speed is not None:
            return float(self.manual_speed)
        if self.gear is not None and profile is not None:
            return profile["speeds"].get(self.gear)
        return None

    def signal_data(self, signal):
        if signal == STATUS:
            return self.voltage
        if signal != RESEARCH:
            raise ValueError("未知的电压采样流类型。")
        if (self.research["rate_hz"] == 0).any():
            raise ValueError("RESEARCH 高频流无法自动确定采样率（有效帧不足），请在“批次标定 → 报文与时间对齐”中手动填写 research_hz。")
        return np.column_stack((self.research["time_s"], self.research["sample_mv"]))

    def bounds(self, signal=None):
        if signal is not None:
            data = self.signal_data(signal)
            if not len(data):
                raise ValueError(f"当前日志不包含 {signal} 采样数据。")
            return data[:, 0].min(), data[:, 0].max()
        data = [s for s in (self.voltage, self.depth, self.encoder) if len(s)]
        times = [s[:, 0] for s in data]
        research_t = self.research["time_s"]
        if np.isfinite(research_t).any():
            times.append(research_t[np.isfinite(research_t)])
        if not times:
            raise ValueError("当前日志没有有效的时间采样数据。")
        return min(t.min() for t in times), max(t.max() for t in times)


def stream(pairs):
    a = np.asarray(pairs, dtype=float).reshape(-1, 2)
    return a[np.argsort(a[:, 0], kind="stable")]


def read_log(path, profile):
    path = Path(path).resolve()
    enc = "utf-8-sig"
    with path.open("rb") as f:
        try:
            f.readline().decode(enc)
        except UnicodeDecodeError:
            enc = "gb18030"
    volts, depths, positions = [], [], []
    skipped = 0
    status = int(str(profile["sensor_status_id"]), 0)
    base = node_base(status)
    research = ResearchDecoder(profile.get("research_hz"))
    connection = None
    node = int(profile["servo_node"])
    frame = profile.get("depth_frame")
    depth_id = int(str(frame["id"]), 0) if frame else -1
    with path.open(encoding=enc, newline="") as f:
        header = f.readline()
        f.seek(0)
        delim = max((",", "\t", ";"), key=header.count)
        rows = csv.DictReader(f, delimiter=delim)
        cols = set(rows.fieldnames or [])
        raw = {"relative_us", "can_id_hex", "data_hex"} <= cols
        def pick(names):
            return next((c for c in names if c in cols), None)
        tc = pick(["relative_us", "log_time_s", "elapsed_ms", "time_s", "t_rel", "日志时间(s)"])
        uc = pick(["u_mean_mv", "voltage_mv", "电压采集值(mV)"])
        dc = pick(["current_depth_mm", "independent_depth_mm", "reported_depth_mm", "measured_depth_mm", "报文播深(mm)"])
        ec = pick(["position_counts", "encoder_position", "encoder_pos"])
        if not tc or not (raw or uc or dc or ec):
            raise ValueError("无法识别日志表头。请导入原始 CAN 日志，或包含时间与电压/播深/编码器列的 CSV 文件。")
        scale = {"relative_us": 1e6, "elapsed_ms": 1000}.get(tc, 1)
        for row in rows:
            t = number(row.get(tc))
            if t is None:
                skipped += 1
                continue
            t /= scale
            if not raw:
                if uc and (u := number(row.get(uc))) is not None:
                    volts.append((t, u))
                if ec and (pos := number(row.get(ec))) is not None:
                    positions.append((t, pos))
                if dc and (d := number(row.get(dc))) is not None:
                    depths.append((t, d))
                continue
            event = row.get("event", "Rx").lower()
            conn = row.get("connection_sequence")
            if conn != connection or event in ("sessionstart", "connected", "disconnected", "fault", "sessionend"):
                research.reset()
            connection = conn
            if event != "rx" or row.get("direction", "RX").upper() != "RX":
                continue
            if dc and (d := number(row.get(dc))) is not None:
                depths.append((t, d))
            try:
                cid = int(row["can_id_hex"], 16)
                if cid not in (status, base, base + 3, base + 4, 0x180 + node, 0x380 + node, depth_id):
                    continue
                if row.get("frame_type", "Data") != "Data" or (
                        cid != depth_id and row.get("frame_format", "Standard") != "Standard"):
                    continue
                data = bytes.fromhex(row["data_hex"])
                if row.get("dlc") and len(data) != int(row["dlc"]):
                    raise ValueError()
                if cid == status and len(data) == 8:
                    mv = int.from_bytes(data[2:4], "little")
                    volts.append((t, mv / 10 if mv != 65535 else np.nan))
                elif ((cid == 0x180 + node and 6 <= len(data) <= 8)
                      or (cid == 0x380 + node and len(data) == 8)):
                    positions.append((t, int.from_bytes(data[:4], "little", signed=True)))
                elif frame and cid == depth_id and frame["offset"] + frame["length"] <= len(data):
                    off = frame["offset"]
                    n = int.from_bytes(data[off:off+frame["length"]], frame["endian"], signed=frame["signed"])
                    if n != frame.get("invalid_raw"):
                        depths.append((t, n * frame["mm_per_unit"] + frame.get("offset_mm", 0)))
                elif cid == base + 4 and len(data) == 8:
                    research.append(t, data)
                elif cid == base and len(data) == 8:
                    research.configuration(data)
                elif cid == base + 3 and len(data) == 8:
                    research.info(data)
                else:
                    skipped += 1
            except (ValueError, TypeError):
                skipped += 1
    samples = research.finish()
    if not (volts or depths or positions or len(samples)):
        raise ValueError("日志中未解析到可用的电压、编码器或独立播深数据，请检查“批次标定 → 报文与时间对齐”中的报文 ID 设置。")
    gear = gear_from_name(path)
    manual_speed = None if gear is not None else speed_from_name(path)
    return Log(path, stream(volts), stream(depths), stream(positions), gear, skipped,
               research=samples, manual_speed=manual_speed)


def reference(log, profile):
    if len(log.depth):
        return log.depth, DIRECT
    if len(log.encoder) and profile["encoder_points"]:
        slope, intercept = encoder_line(profile["encoder_points"])
        return np.column_stack((log.encoder[:, 0], slope * log.encoder[:, 1] + intercept)), ENCODED
    return stream([]), ""


def add_interval(log, start, end, signal=None):
    lo, hi = log.bounds(signal)
    if not (lo - 1e-8 <= start < end <= hi + 0.0000011):
        raise ValueError(f"起止时间须在日志有效范围 {lo:.7f} ～ {hi:.7f} s 内，且起点早于终点。")
    if any(start < b and a < end for _, a, b in log.intervals):
        raise ValueError("该时间段与已添加的区间重叠，请重新选择。")
    window = (log.next_id, start, end)
    log.intervals.append(window)
    log.next_id += 1
    return window


@dataclass
class Segment:
    log: Log
    window: tuple
    speed: float
    source: str
    time: np.ndarray
    u: np.ndarray
    d: np.ndarray
    ref_time: np.ndarray
    mean_u: float
    mean_d: float
    signal: str
    research: np.ndarray | None


def segment(log, window, p, signal=None):
    signal = signal or p.get("signal", STATUS)
    speed = log.speed(p)
    if speed is None:
        if log.gear is not None:
            raise ValueError(f"已识别档位 {log.gear:g}，但未配置对应车速。请在“批次标定 → 档位与车速”中补充，或选中该文件点击“设置车速”。")
        raise ValueError("未能从文件名识别速度档，请选中该文件后点击“设置车速”手动填写车速（km/h）。")
    _, start, end = window
    arr, source = reference(log, p)
    if not len(arr):
        raise ValueError("缺少参考播深数据：日志无独立播深报文，且未配置编码器标定点。")
    u = log.signal_data(signal)
    selected = (u[:, 0] >= start) & (u[:, 0] < end)
    t, mv = u[selected].T
    if not len(t):
        raise ValueError(f"所选区间内没有 {signal} 电压采样数据。")
    ix = np.searchsorted(arr[:, 0], t, side="right") - 1
    ref_t, d = arr[np.maximum(ix, 0)].T.copy()
    stale = (ix < 0) | ((t-ref_t) > p["max_age_s"])
    ref_t[stale] = d[stale] = np.nan
    valid = np.isfinite(mv) & np.isfinite(d)
    if not valid.any():
        raise ValueError("所选区间内没有电压与参考播深同时有效的配对点，请检查时间范围、最大对齐时差或编码器标定。")
    metadata = log.research[selected] if signal == RESEARCH else None
    return Segment(log, window, speed, source, t, mv, d, ref_t, float(mv[valid].mean()),
                   float(d[valid].mean()), signal, metadata)


def collect(logs, p):
    result = []
    for log in logs:
        for w in sorted(log.intervals, key=lambda x: x[1]):
            try:
                result.append(segment(log, w, p))
            except ValueError as exc:
                raise ValueError(f"{log.path.name} · 区间 {w[0]}：{exc}") from exc
    if not result:
        raise ValueError("当前没有任何有效区间，请先在波形图上框选并添加至少一个区间。")
    return result


@dataclass
class Model:
    coefficients: np.ndarray
    per_speed: bool

    def __call__(self, u, v):
        b, a, *rest = self.coefficients
        return b + a * u if self.per_speed else b + a * u + rest[0] * v + rest[1] * u * v

    def formula(self):
        terms = ("", "*U") if self.per_speed else ("", "*U", "*v", "*U*v")
        return "".join(f"{c:+.15g}{t}" for c, t in zip(self.coefficients, terms))


def fit(samples):
    def regress(group, per_speed):
        u, v, d = np.array([(s.mean_u, s.speed, s.mean_d) for s in group]).T
        cols = [np.ones_like(u), u]
        if not per_speed:
            cols += [v, u*v]
        matrix = np.column_stack(cols)
        coef, _, rank, _ = np.linalg.lstsq(matrix, d, rcond=None)
        return Model(coef, per_speed) if rank == matrix.shape[1] else None

    speeds = sorted({s.speed for s in samples})
    groups = {v: regress([s for s in samples if s.speed == v], True) for v in speeds}
    return regress(samples, False), groups


def choose_model(mode, speed, p, unified, groups):
    if mode == MODES[0]:
        src = p["formulas_by_speed"].get(speed) or p["formula"]
        if not src:
            raise ValueError(f"未找到适用于 {speed:g} km/h 的已有检测公式，请在“批次标定 → 已有检测公式”中填写通用公式或该车速的专用公式。")
        return expression(src), src
    m = unified if mode == MODES[1] else groups.get(speed)
    if m is None:
        raise ValueError(f"无法拟合“{mode}”：有效样本不足。分车速公式需要同一车速下至少 2 个平均电压不同的区间；统一公式还需要覆盖多个不同车速。")
    return m, m.formula()


def other_signal(signal):
    return RESEARCH if signal == STATUS else STATUS


def comparison_segment(s, p):
    try:
        return segment(s.log, s.window, p, other_signal(s.signal))
    except ValueError as exc:
        raise ValueError(f"{s.log.path.name} · 区间 {s.window[0]}：{exc}") from exc


def predict(s, fn):
    valid = np.isfinite(s.u)
    pred = np.full(s.u.shape, np.nan)
    with np.errstate(all="ignore"):
        pred[valid] = fn(s.u[valid], s.speed)
    if not np.isfinite(pred[valid]).all():
        raise ValueError(f"{s.log.path.name} 套用检测公式后出现无效值（NaN/Inf），请检查公式系数或分母是否为零。")
    return pred


def prediction_stats(s, pred):
    paired = np.isfinite(s.d) & np.isfinite(pred)
    error = pred[paired] - s.d[paired]
    return int(paired.sum()), float(pred[paired].mean()), float(np.sqrt(np.mean(error**2)))


def export(path, samples, p, mode, compare=False):
    if mode not in MODES:
        raise ValueError("请选择有效的检测播深换算方式。")
    path = Path(path)
    unified, groups = fit(samples)
    models = {s: choose_model(mode, s, p, unified, groups) for s in {x.speed for x in samples}}
    model_signal = samples[0].signal
    if compare:
        samples = [item for s in samples for item in (s, comparison_segment(s, p))]
    if sum(len(s.time) for s in samples) >= 1048576:
        raise ValueError("逐点明细总行数超过 Excel 单表上限（1,048,576 行），请减少区间或分批导出。")
    wb = Workbook(write_only=True)
    detail, summary = (wb.create_sheet(n) for n in ("逐点明细", "区间汇总"))
    common = ["日志文件", "区间编号", "批次", "档位(frq)", "标定车速(km/h)"]
    h1 = common + ["日志时间(s)", "播种深度(mm)", "播深来源", "电压采集值(mV)", "换算检测播深(mm)", "参考读数时间(s)"]
    h2 = common + ["开始(s)", "结束(s，左闭右开)", "平均电压(mV)", "平均参考播深(mm)", "播深来源", "电压采样数", "有效配对数", "导出公式类型", "检测播深公式(U=mV,v=km/h)", "编码器标定(mm/counts)", "源文件路径"]
    h1 += ["采样流", "研究流段号", "sample_index", "帧内序号(0–2)", "缺样", "rate_hz"]
    h2 += ["采样流", "缺样数", "rate_hz", "有效配对平均预测(mm)", "预测RMSE(mm)", "拟合采样流"]
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    def literal(sheet, val):
        cell = WriteOnlyCell(sheet, value=val)
        if isinstance(val, str):
            cell.data_type = "s"
        return cell
    for sheet, header in [(detail,h1),(summary,h2)]:
        sheet.freeze_panes = "C2"
        cells = []
        for i, h in enumerate(header, 1):
            sheet.column_dimensions[get_column_letter(i)].width = 30 if i == 1 else max(14, min(48, len(h)*2+2))
            c = literal(sheet, h)
            c.font = Font(color="FFFFFF", bold=True)
            c.fill = PatternFill("solid", fgColor="17695A")
            cells.append(c)
        sheet.append(cells)
    fd, tmp = tempfile.mkstemp(dir=path.parent, suffix=".xlsx")
    os.close(fd)
    try:
        for s in samples:
            fn, formula = models[s.speed]
            prefix = [s.log.path.name, s.window[0], p["batch"], s.log.gear, s.speed]
            pred = predict(s, fn)
            for i, (t,d,u,det,rt) in enumerate(zip(s.time,s.d,s.u,pred,s.ref_time)):
                values = prefix + [t, number(d), s.source if np.isfinite(d) else None, number(u), number(det) if np.isfinite(u) else None, number(rt)]
                if s.research is None:
                    values += [s.signal, None, None, None, int(not np.isfinite(u)), None]
                else:
                    row = s.research[i]
                    slot = int(row["sample_in_frame"])
                    values += [s.signal, int(row["session"]), int(row["sample_index"]),
                               slot if slot >= 0 else None, int(row["missing"]), int(row["rate_hz"])]
                detail.append([literal(detail,v) if isinstance(v,str) else v for v in values])
            enc = ""
            if s.source == ENCODED:
                a,b = encoder_line(p["encoder_points"])
                enc = f"{a:.15g}*counts{b:+.15g}"
            count, mean_pred, rmse = prediction_stats(s, pred)
            rates = np.unique(s.research["rate_hz"]) if s.research is not None else []
            rate = int(rates[0]) if len(rates) == 1 else ", ".join(map(str, rates)) or None
            vals = prefix + [*s.window[1:], s.mean_u,s.mean_d,s.source,len(s.time),count,mode,formula,enc,str(s.log.path),
                             s.signal,int(np.isnan(s.u).sum()),rate,mean_pred,rmse,
                             model_signal if mode != MODES[0] else None]
            summary.append([literal(summary,v) if isinstance(v,str) else v for v in vals])
        wb.save(tmp)
        os.replace(tmp, path)
    finally:
        for sheet in wb:
            if not sheet.closed:
                sheet.close()
        wb.close()
        Path(tmp).unlink(missing_ok=True)

