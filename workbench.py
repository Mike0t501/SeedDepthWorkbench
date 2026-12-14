import copy
import hashlib
import json
import os
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import matplotlib
matplotlib.use("TkAgg")
from matplotlib import rcParams
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from matplotlib.widgets import SpanSelector
from matplotlib.backend_bases import MouseButton
import numpy as np

from analysis_core import (DEFAULT_SPEEDS, MODES, RESEARCH, RUN_ENCODER, SIGNALS, STATIC_ENCODER, STATUS,
                           add_interval, check_profile, choose_model, collect, comparison_segment,
                           default_profile, encoder_line, export, fit, number, other_signal, predict,
                           prediction_stats, prepare_export, read_log, reference, segment)

rcParams.update({"font.family": ["Microsoft YaHei", "DejaVu Sans"], "axes.unicode_minus": False})
GREEN = "#137262"
BLUE = "#376ea4"
INK = "#243936"
SIGNAL_LABELS = {STATUS: "STATUS（均值流）", RESEARCH: "RESEARCH（高频流）"}
LABEL_TO_SIGNAL = {label: key for key, label in SIGNAL_LABELS.items()}
MODE_DESCRIPTIONS = {
    MODES[0]: "使用“批次标定 → 已有检测公式”中手动填写的公式（分车速公式优先）",
    MODES[1]: "基于本批次全部有效区间拟合统一公式：d = b + aU + cv + eUv",
    MODES[2]: "按不同车速分别拟合线性公式：d = b + aU",
}
EXPORT_FORMAT_OPTIONS = (
    ("csv", "标准分析 CSV (.csv)",
     "统一英文标准字段（UTF-8 BOM），推荐用于 AI 滤波选型、Python/SciPy 分析及 Origin 导入，无百万行上限",
     ".csv", [("CSV 表格", "*.csv")]),
    ("xlsx", "Excel 工作簿 (.xlsx)",
     "中文表头与工作表样式，适合人工查阅与 Origin 作图（单表上限 1,048,576 行）",
     ".xlsx", [("Excel 工作簿", "*.xlsx")]),
    ("json", "结构化 JSON (.json)",
     "统一英文标准字段，单文件包含采样率、单位与标定元信息，便于脚本与 AI 直接解析",
     ".json", [("JSON 数据文件", "*.json")]),
)
SUMMARY_HINTS = {
    "csv": "    勾选后除主文件外，另在同目录生成“*_区间汇总.csv”（仅勾汇总时只输出单个文件）",
    "xlsx": "    勾选后在工作簿中附加“区间汇总”工作表；不勾选仅生成“逐点明细”工作表",
    "json": "    勾选后在 JSON 中附加 summary 区间汇总数组",
}


def button(parent, label, fn, **kwargs):
    return ttk.Button(parent, text=label, command=fn, **kwargs)


def pair_text(pairs):
    return "\n".join(f"{k:.17g} = {v:.17g}" for k, v in pairs)


def parse_pairs(text, numeric=True):
    result = {}
    for line in text.strip().splitlines():
        if not line.strip():
            continue
        k, sep, v = line.partition("=")
        if not sep or number(k) is None or (numeric and number(v) is None):
            raise ValueError(f"格式有误，请按“数值 = {'数值' if numeric else '公式'}”填写：{line}")
        k = float(k)
        if k in result:
            raise ValueError(f"左侧数值 {k:g} 重复，请合并或删除重复行。")
        result[k] = float(v) if numeric else v.strip()
    return result


class SpeedDialog(tk.Toplevel):
    def __init__(self, app, log):
        super().__init__(app)
        self.app = app
        self.log = log
        self.title("设置文件车速")
        self.transient(app)
        self.resizable(False, False)
        self.grab_set()

        box = ttk.Frame(self, padding=16)
        box.pack(fill="both", expand=True)
        ttk.Label(box, text=f"文件：{log.path.name}", font=("Microsoft YaHei UI", 10, "bold"),
                  foreground=INK).pack(anchor="w")

        table_speed = app.profile["speeds"].get(log.gear) if (app.profile and log.gear is not None) else None
        if log.gear is not None and table_speed is not None:
            hint = f"已从文件名识别速度档 {log.gear:g} frq（当前档位表对应车速 {table_speed:g} km/h）。如需为该文件单独指定实测车速，请在下方修改："
        elif log.gear is not None:
            hint = f"已从文件名识别速度档 {log.gear:g} frq，但档位表中尚未配置该档车速。可直接填写本文件车速，或在“批次标定 → 档位与车速”中统一添加："
        else:
            hint = "未能从文件名识别规范速度档，请手动填写该趟实验的实际车速（km/h）："
        ttk.Label(box, text=hint, wraplength=420, justify="left").pack(anchor="w", pady=(6, 10))

        row = ttk.Frame(box)
        row.pack(fill="x", pady=(0, 6))
        ttk.Label(row, text="实际车速 (km/h)：").pack(side="left")
        current = log.speed(app.profile)
        self.speed_var = tk.StringVar(value="" if current is None else f"{current:g}")
        entry = ttk.Entry(row, textvariable=self.speed_var, width=18)
        entry.pack(side="left", padx=6)
        entry.focus_set()
        entry.select_range(0, "end")
        entry.bind("<Return>", lambda e: self.confirm())
        self.bind("<Escape>", lambda e: self.destroy())

        ttk.Label(box, text="提示：若需批量修改某档位对应的车速，请点击顶部“批次标定 → 档位与车速”。",
                  foreground="#5c6f6c", wraplength=420, justify="left").pack(anchor="w", pady=(2, 10))

        bar = ttk.Frame(box)
        bar.pack(fill="x")
        if log.manual_speed is not None and log.gear is not None:
            button(bar, "恢复按档位自动换算", self.reset_auto).pack(side="left")
        button(bar, "确定", self.confirm).pack(side="right")
        button(bar, "取消", self.destroy).pack(side="right", padx=(0, 8))

    def confirm(self):
        val = number(self.speed_var.get().strip())
        if val is None or val < 0:
            messagebox.showerror("车速输入有误", "请输入有效的非负数字车速（单位：km/h）。", parent=self)
            return
        self.log.manual_speed = val
        self.app.updated()
        self.destroy()

    def reset_auto(self):
        self.log.manual_speed = None
        self.app.updated()
        self.destroy()


class Calibration(tk.Toplevel):
    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("批次标定与参数设置")
        self.transient(app)
        self.geometry("680x580")
        self.grab_set()
        p = app.profile
        name = ttk.Frame(self, padding=12)
        name.pack(fill="x")
        ttk.Label(name, text="批次名称：").pack(side="left")
        self.name = tk.StringVar(value=p["batch"])
        ttk.Entry(name, textvariable=self.name, width=42).pack(side="left", padx=8)
        book = ttk.Notebook(self)
        book.pack(fill="both", expand=True, padx=12)
        def page(title, hint):
            f = ttk.Frame(book, padding=12)
            book.add(f, text=title)
            ttk.Label(f, text=hint, wraplength=600, justify="left").pack(anchor="w", pady=(0, 8))
            return f
        def editor(f, initial, height):
            e = tk.Text(f, height=height, wrap="word", font=("Consolas", 11), relief="solid", borderwidth=1)
            e.pack(fill="both", expand=True, pady=4)
            e.insert("1.0", initial)
            return e
        def put(e, value):
            e.delete("1.0", "end")
            e.insert("1.0", value)
        f = page("档位与车速", "将文件名中自动解析出的速度档位（例如 50-20-25 中的 25）换算为实际车速（km/h）。每行按“档位 = 车速”填写（如 25 = 3）。默认已填入常用速度档映射表，可按本批次实测值调整；未按规范命名的文件可在主界面单独“设置车速”。")
        self.speeds = editor(f, pair_text(p["speeds"].items()), 8)
        button(f, "恢复默认档位车速表", lambda: put(self.speeds, pair_text(DEFAULT_SPEEDS.items()))).pack(anchor="w")
        f = page("编码器标定", "当日志中不含独立播深报文时，按以下标定点拟合线性关系，将编码器读数换算为参考播深。每行按“编码器读数(counts) = 实测播深(mm)”填写，至少需要 2 组不同位置。")
        self.enc = editor(f, pair_text(p["encoder_points"]), 8)
        bar = ttk.Frame(f)
        bar.pack(fill="x")
        button(bar, "填入试验两点标定", lambda: put(self.enc, pair_text(RUN_ENCODER))).pack(side="left")
        button(bar, "填入中期报告五点标定", lambda: put(self.enc, pair_text(STATIC_ENCODER))).pack(side="left", padx=6)
        f = page("已有检测公式", "仅在导出或对比时选择“已有标定公式”时生效。只需填写等号右侧表达式：U 表示电压（mV），v 表示车速（km/h），输出结果为播深（mm）。支持 +、-、*、/、括号及 **2、**3 幂运算。")
        ttk.Label(f, text="通用公式（适用于所有未单独指定的车速）：").pack(anchor="w")
        self.formula = tk.StringVar(value=p["formula"])
        ttk.Entry(f, textvariable=self.formula).pack(fill="x", pady=6)
        ttk.Label(f, text="分车速专用公式（优先于通用公式，每行格式：车速 = 表达式，例如 4 = 0.05*U - 10）：").pack(anchor="w")
        self.by_speed = editor(f, "\n".join(f"{k:.17g} = {v}" for k, v in p["formulas_by_speed"].items()), 5)
        f = page("报文与时间对齐", "配置 CAN 报文 ID 及电压与参考播深的时间配对参数（JSON 格式）：\n• max_age_s：电压采样向前查找参考播深时允许的最大时间差（秒），超时记为空值\n• research_hz：高频流采样率（Hz），填 null 表示自动识别，短日志可手动填 100 / 250 / 500 / 1000")
        self.wire = editor(f, json.dumps({k: p[k] for k in ("sensor_status_id", "servo_node", "max_age_s", "depth_frame", "research_hz")}, indent=2, ensure_ascii=False), 8)
        ttk.Label(f, text="独立播深报文 depth_frame（无独立报文时填 null）字段：id（报文ID）、offset（起始字节，从0起）、length（1/2/4字节）、endian（little/big）、signed（true/false）、mm_per_unit（缩放比例）；可选 offset_mm、invalid_raw。", wraplength=600, justify="left").pack(anchor="w")
        bar = ttk.Frame(self, padding=12)
        bar.pack(fill="x")
        button(bar, "保存并应用", self.apply).pack(side="right")
        button(bar, "取消", self.destroy).pack(side="right", padx=8)

    def apply(self):
        p = copy.deepcopy(self.app.profile)
        try:
            wire = json.loads(self.wire.get("1.0", "end"))
            for k in ("sensor_status_id", "servo_node", "max_age_s", "depth_frame", "research_hz"):
                p[k] = wire[k]
            p.update(batch=self.name.get().strip(), speeds=parse_pairs(self.speeds.get("1.0", "end")),
                     encoder_points=list(parse_pairs(self.enc.get("1.0", "end")).items()),
                     formula=self.formula.get().strip(), formulas_by_speed=parse_pairs(self.by_speed.get("1.0", "end"), False))
            self.app.apply_profile(check_profile(p))
        except (ValueError, TypeError, KeyError, SyntaxError, OSError) as exc:
            messagebox.showerror("标定设置错误", str(exc), parent=self)
            return
        self.destroy()


class Workbench(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("播深实验分析工具")
        self.geometry("1190x760")
        self.minsize(920,640)
        self.option_add("*Font",("Microsoft YaHei UI",10))
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Treeview",rowheight=27)
        style.configure("TButton",padding=(9,5))
        self.logs = {}
        self.folder = None
        self.profile = None
        self.loading = False
        self.selectors = []
        self.pending_spans = []
        self.time_axes = ()
        self.time_home = None
        self.time_pan = None
        self.time_key = None
        self.active = None
        self.samples = []
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.status = tk.StringVar(value="请先点击右上角“导入日志”，选择同一实验批次的日志文件。")
        self.mode = tk.StringVar(value=MODES[1])
        self.export_format = tk.StringVar(value="csv")
        self.export_with_fit = tk.BooleanVar(value=False)
        self.export_detail = tk.BooleanVar(value=True)
        self.export_summary = tk.BooleanVar(value=False)
        self.signal = tk.StringVar(value=STATUS)
        self.signal_label = tk.StringVar(value=SIGNAL_LABELS[STATUS])
        self.start = tk.StringVar()
        self.end = tk.StringVar()
        self.speed = tk.StringVar()
        self.position = tk.StringVar()
        self.lookup_result = tk.StringVar()
        self.info = tk.StringVar()
        self.model_info = tk.StringVar()
        self.batch_label = tk.StringVar(value="未打开批次")
        top = ttk.Frame(self, padding=(14, 10))
        top.pack(fill="x")
        ttk.Label(top, text="播深实验分析", font=("Microsoft YaHei UI", 17, "bold"), foreground=INK).pack(side="left")
        ttk.Label(top, textvariable=self.batch_label).pack(side="left", padx=16)
        ttk.Label(top, text="电压采样流：").pack(side="left")
        selector = ttk.Combobox(top, textvariable=self.signal_label, values=list(SIGNAL_LABELS.values()),
                                state="readonly", width=18)
        selector.pack(side="left", padx=4)
        selector.bind("<<ComboboxSelected>>", lambda e: self.change_signal())
        for label, cmd in [("导出数据", self.export_dialog), ("批次标定", self.settings), ("导入日志", self.import_dialog)]:
            button(top, label, cmd).pack(side="right", padx=3)
        body = ttk.Panedwindow(self, orient="horizontal")
        body.pack(fill="both", expand=True, padx=10)
        side = ttk.Frame(body, padding=(0, 4, 6, 2))
        body.add(side, weight=0)
        ttk.Label(side, text="当前批次日志（↑/↓ 切换 · 双击改车速）").pack(anchor="w", pady=(0, 5))
        tree_wrap = ttk.Frame(side)
        tree_wrap.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(tree_wrap, columns=("gear", "speed", "n"), selectmode="browse", height=12)
        for c, title, w in [("#0", "文件", 160), ("gear", "档位", 46), ("speed", "车速(km/h)", 76), ("n", "区间", 40)]:
            self.tree.heading(c, text=title)
            self.tree.column(c, width=w, stretch=c == "#0", minwidth=38, anchor="w" if c == "#0" else "center")
        sb = ttk.Scrollbar(tree_wrap, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.on_tree_select())
        self.tree.bind("<Double-1>", lambda e: self.set_speed())
        actions = ttk.Frame(side)
        actions.pack(fill="x", pady=5)
        button(actions, "设置车速", self.set_speed).pack(side="left")
        button(actions, "切换新批次", self.new_batch).pack(side="right")
        self.tabs = ttk.Notebook(body)
        body.add(self.tabs, weight=1)
        self.trace_tab = ttk.Frame(self.tabs, padding=7)
        self.model_tab = ttk.Frame(self.tabs, padding=7)
        self.encoder_tab = ttk.Frame(self.tabs, padding=7)
        for tab, title in [(self.trace_tab, "波形与区间截取"), (self.model_tab, "电压–速度–播深拟合"), (self.encoder_tab, "编码器标定曲线")]:
            self.tabs.add(tab, text=title)
        self.tabs.bind("<<NotebookTabChanged>>", lambda e: self.tab_changed())
        ttk.Label(self.trace_tab, textvariable=self.info).pack(fill="x")
        view = ttk.Frame(self.trace_tab)
        view.pack(fill="x", pady=(3, 0))
        button(view, "放大 +", lambda: self.zoom_time(.75)).pack(side="left", padx=(0, 4))
        button(view, "缩小 −", lambda: self.zoom_time(1 / .75)).pack(side="left", padx=(0, 4))
        button(view, "重置视图", self.reset_time).pack(side="left", padx=(0, 8))
        ttk.Label(view, text="操作提示：滚轮缩放 · 右键拖动平移 · 左键框选后按 Enter 保存（Esc 取消）· ↑/↓ 切换记录").pack(side="left")
        self.fig, self.canvas = self.graph(self.trace_tab)
        for event, handler in [
            ("scroll_event", self.scroll_time), ("button_press_event", self.start_time_pan),
            ("motion_notify_event", self.move_time_pan), ("button_release_event", self.end_time_pan),
        ]:
            self.canvas.mpl_connect(event, handler)
        bar = ttk.Frame(self.trace_tab)
        bar.pack(fill="x", pady=(3, 5))
        ttk.Label(bar, text="起点 (s)").pack(side="left")
        self.start_entry = ttk.Entry(bar, textvariable=self.start, width=14)
        self.start_entry.pack(side="left", padx=4)
        ttk.Label(bar, text="终点 (s)").pack(side="left")
        self.end_entry = ttk.Entry(bar, textvariable=self.end, width=14)
        self.end_entry.pack(side="left", padx=4)
        button(bar, "添加区间 (Enter)", self.add_current).pack(side="left", padx=3)
        button(bar, "删除选中区间", self.remove_current).pack(side="left")
        button(bar, "对比双流预测", self.compare_window).pack(side="left", padx=3)
        win_wrap = ttk.Frame(self.trace_tab)
        win_wrap.pack(fill="x")
        self.windows = ttk.Treeview(win_wrap, columns=("id", "start", "end"), show="headings", height=3, selectmode="browse")
        for c, title in zip(("id", "start", "end"), ("区间编号", "开始时间 (s)", "结束时间 (s，不含终点)")):
            self.windows.heading(c, text=title)
            self.windows.column(c, width=120, anchor="center")
        wsb = ttk.Scrollbar(win_wrap, command=self.windows.yview)
        self.windows.configure(yscrollcommand=wsb.set)
        wsb.pack(side="right", fill="y")
        self.windows.pack(fill="x", expand=True)
        model_bar = ttk.Frame(self.model_tab)
        model_bar.pack(fill="x")
        ttk.Label(model_bar, text="查看车速 (km/h)：").pack(side="left")
        self.speed_select = ttk.Combobox(model_bar, textvariable=self.speed, state="readonly", width=9)
        self.speed_select.pack(side="left", padx=6)
        self.speed_select.bind("<<ComboboxSelected>>", lambda e: self.on_speed_selected())
        ttk.Label(self.model_tab, textvariable=self.model_info, wraplength=740, justify="left").pack(fill="x", pady=4)
        self.mfig, self.mcanvas = self.graph(self.model_tab)
        bar = ttk.Frame(self.encoder_tab)
        bar.pack(fill="x")
        ttk.Label(bar, text="编码器读数 (counts)：").pack(side="left")
        self.position_entry = ttk.Entry(bar, textvariable=self.position, width=17)
        self.position_entry.pack(side="left", padx=5)
        button(bar, "换算播深", self.lookup).pack(side="left")
        ttk.Label(bar, textvariable=self.lookup_result).pack(side="left", padx=8)
        self.efig, self.ecanvas = self.graph(self.encoder_tab)
        footer = ttk.Frame(self, padding=(12, 7))
        footer.pack(fill="x")
        ttk.Label(footer, textvariable=self.status, foreground=GREEN).pack(side="left")
        self._bind_shortcuts()
        self.show_log()

    @staticmethod
    def graph(parent):
        fig = Figure(figsize=(6,3),dpi=100,layout="constrained")
        canvas = FigureCanvasTkAgg(fig,master=parent)
        canvas.get_tk_widget().pack(fill="both",expand=True)
        return fig,canvas

    def profile_path(self):
        token = hashlib.sha256(os.path.normcase(str(self.folder)).encode()).hexdigest()[:20]
        return Path(os.getenv("LOCALAPPDATA") or Path.home()) / "SeedDepthWorkbench" / (token+".json")

    def begin(self, folder):
        self.folder = Path(folder).resolve()
        self.profile = check_profile(default_profile(self.folder))
        self.saved_logs = {}
        state = self.profile_path()
        if state.exists():
            try:
                loaded = json.loads(state.read_text(encoding="utf-8"))
                self.profile = check_profile(loaded["profile"])
                self.saved_logs = loaded.get("logs", {})
            except (OSError, TypeError, ValueError, KeyError, SyntaxError) as exc:
                messagebox.showwarning("批次设置", f"未能恢复上次保存的批次设置，已改用默认设置：{exc}", parent=self)
        self.batch_label.set(f"当前批次：{self.profile['batch']}")
        self.signal.set(self.profile["signal"])
        self.signal_label.set(SIGNAL_LABELS[self.profile["signal"]])

    def save(self):
        if self.folder is None:
            return
        state = self.profile_path()
        state.parent.mkdir(parents=True, exist_ok=True)
        for log in self.logs.values():
            stat = log.path.stat()
            self.saved_logs[log.path.name] = dict(
                gear=log.gear, manual_speed=log.manual_speed,
                intervals=log.intervals, next_id=log.next_id,
                fingerprint=[stat.st_size, stat.st_mtime_ns],
            )
        import tempfile
        with tempfile.NamedTemporaryFile(dir=state.parent, mode="w", encoding="utf8", delete=False) as f:
            tmp = Path(f.name)
            json.dump(dict(profile=self.profile, logs=self.saved_logs), f, ensure_ascii=False, indent=2)
        try:
            os.replace(tmp, state)
        finally:
            tmp.unlink(missing_ok=True)

    def close(self):
        try:
            self.save()
        except OSError as exc:
            if not messagebox.askyesno("保存失败", f"保存当前选段与批次设置时出错：{exc}\n仍要直接关闭窗口吗？", parent=self):
                return
        self.destroy()

    def new_batch(self):
        if self.loading:
            return
        self.save()
        self.logs.clear()
        self.tree.delete(*self.tree.get_children())
        self.active = self.folder = self.profile = None
        self.batch_label.set("未打开批次")
        self.signal.set(STATUS)
        self.signal_label.set(SIGNAL_LABELS[STATUS])
        self.lookup_result.set("")
        self.tabs.select(self.trace_tab)
        self.show_log()
        self.status.set("已清空当前批次，可点击“导入日志”打开新目录。")

    def import_dialog(self):
        if self.loading:
            return
        paths = filedialog.askopenfilenames(
            title="选择同一批次的日志文件（支持多选）", parent=self,
            initialdir=self.folder or None,
            filetypes=[("实验日志", "*.csv *.log *.txt *.tsv"), ("所有文件", "*.*")],
        )
        if paths:
            self.import_files(paths)

    def import_files(self, paths):
        paths = list(dict.fromkeys(Path(x).resolve() for x in paths))
        if not paths or self.loading:
            return
        folders = {x.parent for x in paths}
        if len(folders) != 1 or (self.folder is not None and self.folder not in folders):
            messagebox.showerror("批次目录限制", "同一批次仅支持导入同一文件夹中的日志。如需分析其他文件夹，请先点击左下角“切换新批次”。", parent=self)
            return
        if self.folder is None:
            self.begin(paths[0].parent)
        paths = [p for p in paths if str(p) not in self.logs]
        self.loading = True
        errors = []
        def step(i):
            if i == len(paths):
                self.loading = False
                if not self.logs:
                    self.folder = self.profile = None
                    self.batch_label.set("未打开批次")
                    self.status.set("未成功导入任何日志文件。")
                else:
                    missing = sum(1 for lg in self.logs.values() if lg.speed(self.profile) is None)
                    if missing:
                        self.status.set(f"已导入 {len(self.logs)} 份日志，其中 {missing} 份未识别车速，请选中文件后点击“设置车速”。")
                    else:
                        self.status.set(f"已导入 {len(self.logs)} 份日志，车速已自动识别。↑/↓ 切换记录，左键框选片段后按 Enter 自动保存。")
                    if not self.tree.selection():
                        first = next(iter(self.logs))
                        self.tree.selection_set(first)
                        self.tree.focus(first)
                        self.tree.see(first)
                if errors:
                    messagebox.showwarning("部分文件导入失败", "\n".join(errors[:12]) + (f"\n……共 {len(errors)} 份文件导入失败" if len(errors) > 12 else ""), parent=self)
                return
            path = paths[i]
            self.status.set(f"正在解析 ({i+1}/{len(paths)})：{path.name}")
            try:
                log = read_log(path, self.profile)
                saved = self.saved_logs.get(path.name, {})
                stat = path.stat()
                if saved.get("fingerprint") == [stat.st_size, stat.st_mtime_ns]:
                    if saved.get("gear") is not None:
                        log.gear = saved["gear"]
                    if "manual_speed" in saved:
                        log.manual_speed = saved["manual_speed"]
                    log.intervals = [tuple(w) for w in saved["intervals"]]
                    log.next_id = saved["next_id"]
                key = str(path)
                self.logs[key] = log
                self.tree.insert("", "end", iid=key, text=path.name, values=self.row_values(log))
            except (ValueError, UnicodeError, OSError) as exc:
                errors.append(f"{path.name}：{exc}")
            self.after(1, step, i + 1)
        self.after(0, step, 0)

    def row_values(self, log):
        gear_text = "—" if log.gear is None else f"{log.gear:g}"
        spd = log.speed(self.profile)
        if spd is None:
            speed_text = "待填"
        elif log.manual_speed is not None:
            speed_text = f"{spd:g} (手动)"
        else:
            speed_text = f"{spd:g}"
        return (gear_text, speed_text, len(log.intervals))

    def refresh_tree(self):
        for key, log in self.logs.items():
            if self.tree.exists(key):
                self.tree.item(key, values=self.row_values(log))

    def settings(self):
        if self.loading:
            return
        if self.profile is None:
            messagebox.showinfo("批次标定", "请先导入本批次的日志文件，再调整车速表、编码器标定或报文参数。", parent=self)
            return
        Calibration(self)

    def apply_profile(self, p):
        if any(p[k] != self.profile[k] for k in ("depth_frame", "servo_node", "sensor_status_id", "research_hz")):
            replaced = {}
            for key, old in self.logs.items():
                log = read_log(old.path, p)
                log.gear, log.manual_speed, log.intervals, log.next_id = old.gear, old.manual_speed, old.intervals, old.next_id
                replaced[key] = log
            self.logs = replaced
        self.profile = p
        self.batch_label.set(f"当前批次：{p['batch']}")
        self.lookup_result.set("")
        self.refresh_tree()
        self.save()
        self.show_log()
        self.tab_changed()

    def set_speed(self):
        if self.active is None or self.loading:
            return
        SpeedDialog(self, self.active)

    def change_signal(self):
        selected = LABEL_TO_SIGNAL.get(self.signal_label.get(), STATUS)
        self.signal.set(selected)
        if self.profile is not None:
            self.profile["signal"] = selected
            self.save()
        self.show_log()
        self.tab_changed()
        self.canvas.get_tk_widget().focus_set()

    def on_speed_selected(self):
        self.plot_models()
        self.mcanvas.get_tk_widget().focus_set()

    def _bind_shortcuts(self):
        for widget in (self, self.tree, self.windows):
            widget.bind("<Up>", lambda e: self.on_step_log(-1, e))
            widget.bind("<Down>", lambda e: self.on_step_log(1, e))
            widget.bind("<Return>", self.on_confirm_key)
            widget.bind("<KP_Enter>", self.on_confirm_key)
        for entry in (self.start_entry, self.end_entry):
            entry.bind("<Return>", self.on_confirm_key)
            entry.bind("<KP_Enter>", self.on_confirm_key)
        self.position_entry.bind("<Return>", lambda e: (self.lookup(), "break")[1])
        self.position_entry.bind("<KP_Enter>", lambda e: (self.lookup(), "break")[1])
        self.bind("<Escape>", self.on_escape_key)

    def _shortcut_allowed(self, event=None):
        if self.loading or self.grab_current() is not None:
            return False
        widget = getattr(event, "widget", None)
        if widget is not None:
            if widget.winfo_toplevel() is not self:
                return False
            if widget.winfo_class() == "TCombobox":
                return False
        return True

    def on_tree_select(self):
        key = self.tree.selection()
        target = self.logs.get(key[0]) if key else None
        if target is not self.active:
            self.show_log()

    def step_log(self, delta):
        items = self.tree.get_children()
        if not items:
            return False
        sel = self.tree.selection()
        if sel and sel[0] in items:
            idx = items.index(sel[0])
            next_idx = max(0, min(len(items) - 1, idx + delta))
        else:
            next_idx = 0 if delta >= 0 else len(items) - 1
        target = items[next_idx]
        changed = not sel or sel[0] != target
        self.tree.selection_set(target)
        self.tree.focus(target)
        self.tree.see(target)
        if changed:
            self.show_log()
            log = self.logs.get(target)
            if log is not None:
                self.status.set(f"当前记录 {next_idx + 1} / {len(items)}：{log.path.name}（已保存 {len(log.intervals)} 个区间）")
        return changed

    def on_step_log(self, delta, event=None):
        if not self._shortcut_allowed(event):
            return None
        self.step_log(delta)
        return "break"

    def on_confirm_key(self, event=None):
        if not self._shortcut_allowed(event):
            return None
        if self.tabs.select() != str(self.trace_tab):
            return None
        if self.active is None:
            return "break"
        start_text = self.start.get().strip()
        end_text = self.end.get().strip()
        if start_text and end_text:
            self.add_current()
        else:
            self.status.set("请先在波形图上左键框选截取片段，再按 Enter 自动保存。")
        return "break"

    def on_escape_key(self, event=None):
        if not self._shortcut_allowed(event):
            return None
        if self.tabs.select() == str(self.trace_tab) and (
                self.pending_spans or self.start.get().strip() or self.end.get().strip()):
            self.clear_pending_span(clear_inputs=True)
            self.status.set("已取消当前框选片段。")
            return "break"
        return None

    def show_log(self):
        key = self.tree.selection()
        self.active = self.logs.get(key[0]) if key else None
        view_key = (self.active.path, self.signal.get()) if self.active is not None else None
        previous = (self.time_axes[0].get_xlim() if view_key is not None and
                    view_key == self.time_key and self.time_home is not None and
                    self.time_axes[0].get_xlim() != self.time_home else None)
        self.time_key = view_key
        self.time_home = self.time_pan = None
        self.fig.clear()
        for sel in self.selectors:
            sel.disconnect_events()
        self.selectors.clear()
        self.pending_spans.clear()
        self.start.set("")
        self.end.set("")
        self.windows.delete(*self.windows.get_children())
        a,b = self.fig.subplots(2,1,sharex=True)
        self.time_axes = (a,b)
        a.set_ylabel("采集电压 (mV)")
        b.set_ylabel("参考播深 (mm)")
        b.set_xlabel("日志时间 (s)")
        for ax in (a,b):
            ax.grid(axis="both",alpha=.16)
        log = self.active
        if log is None:
            self.info.set("请在左侧选择一份日志文件，或点击右上角“导入日志”开始分析")
        else:
            d, source = reference(log, self.profile)
            signal = self.signal.get()
            notice = ""
            try:
                voltage = log.signal_data(signal)
            except ValueError as exc:
                voltage = np.empty((0, 2))
                notice = str(exc)
            if not len(voltage):
                a.text(.5, .5, notice or f"当前日志不包含 {signal} 采样数据", transform=a.transAxes, ha="center")
            if signal == RESEARCH and len(voltage):
                rates = " / ".join(map(str, np.unique(log.research["rate_hz"])))
                notice = f"（{rates} Hz，缺样 {log.research['missing'].sum()} 点）"
            for ax, arr, color in [(a, voltage, BLUE), (b, d, GREEN)]:
                if len(arr):
                    if ax is a and signal == RESEARCH:
                        for session in np.unique(log.research["session"]):
                            part = arr[log.research["session"] == session]
                            ax.plot(*part.T, color=color, lw=.85)
                    else:
                        ax.plot(arr[:, 0], arr[:, 1], color=color, lw=.85)
                for _, lo, hi in log.intervals:
                    ax.axvspan(lo, hi, color=GREEN, alpha=.14)
                if len(voltage):
                    self.selectors.append(SpanSelector(ax, self.select_span, "horizontal", useblit=True,
                        props=dict(facecolor="#dea22e", alpha=.35), button=1))
            for n, lo, hi in sorted(log.intervals, key=lambda w: w[1]):
                self.windows.insert("", "end", iid=str(n), values=(n, f"{lo:.7f}", f"{hi:.7f}"))
            speed = log.speed(self.profile)
            if speed is None:
                speed_desc = f"档位 {log.gear:g}（车速待填）" if log.gear is not None else "未识别速度档（请点“设置车速”）"
            elif log.manual_speed is not None:
                speed_desc = f"手动车速 {speed:g} km/h"
            else:
                speed_desc = f"档位 {log.gear:g} → {speed:g} km/h"
            self.info.set(
                f"{log.path.name}   ｜   {speed_desc}   ｜   "
                f"参考播深：{source or '待配置编码器标定'}   ｜   "
                f"{signal} 共 {len(voltage)} 点{notice}"
                + (f"   ｜   跳过 {log.skipped} 条异常记录" if log.skipped else "")
            )
        if log is not None and any(ax.has_data() for ax in self.time_axes):
            self.time_home = a.get_xlim()
            if previous is not None:
                self.set_time_view(*previous)
        self.canvas.draw_idle()

    def set_time_view(self, left, right):
        if self.time_home is None:
            return
        home_left, home_right = self.time_home
        if right-left >= home_right-home_left:
            left,right = self.time_home
        elif left < home_left:
            left,right = home_left,home_left+(right-left)
        elif right > home_right:
            left,right = home_right-(right-left),home_right
        self.time_axes[0].set_xlim(left,right)
        self.canvas.draw_idle()

    def reset_time(self):
        if self.time_home is not None:
            self.set_time_view(*self.time_home)

    def zoom_time(self, factor, anchor=None):
        if self.time_home is None:
            return
        left,right = self.time_axes[0].get_xlim()
        anchor = (left+right)/2 if anchor is None else anchor
        fraction = min(1,max(0,(anchor-left)/(right-left)))
        # Keep a usable 20 ms span even when repeatedly zooming into one sample.
        width = max(min(.02,self.time_home[1]-self.time_home[0]),(right-left)*factor)
        self.set_time_view(anchor-width*fraction,anchor+width*(1-fraction))

    def scroll_time(self,event):
        if event.inaxes in self.time_axes and event.xdata is not None and event.step:
            self.zoom_time(.75**max(-12,min(12,event.step)),event.xdata)

    def start_time_pan(self,event):
        if event.inaxes in self.time_axes:
            self.canvas.get_tk_widget().focus_set()
        if (self.time_home is not None and event.button == MouseButton.RIGHT and
                event.inaxes in self.time_axes and event.x is not None):
            left,right = event.inaxes.get_xlim()
            self.time_pan = (event.x,left,right,event.inaxes.bbox.width)

    def move_time_pan(self,event):
        if self.time_pan is not None and event.x is not None:
            origin,left,right,pixels = self.time_pan
            if pixels > 0:
                shift = (origin-event.x)*(right-left)/pixels
                self.set_time_view(left+shift,right+shift)

    def end_time_pan(self,event):
        if event.button == MouseButton.RIGHT:
            self.time_pan = None

    def clear_pending_span(self, *, clear_inputs=True):
        for patch in self.pending_spans:
            try:
                patch.remove()
            except ValueError:
                pass
        self.pending_spans.clear()
        if clear_inputs:
            self.start.set("")
            self.end.set("")
        if self.time_axes:
            self.canvas.draw_idle()

    def draw_pending_span(self, a, b):
        self.clear_pending_span(clear_inputs=False)
        for ax in self.time_axes:
            self.pending_spans.append(ax.axvspan(a, b, color="#dea22e", alpha=.28))
        self.canvas.draw_idle()

    def select_span(self, a, b):
        if self.active is None:
            return
        lo, hi = self.active.bounds(self.signal.get())
        a, b = max(a, lo), min(b, hi + 0.0000001)
        if b <= a:
            return
        self.start.set(f"{a:.7f}")
        self.end.set(f"{b:.7f}")
        self.draw_pending_span(a, b)
        self.canvas.get_tk_widget().focus_set()
        self.status.set(f"已框选片段 [{a:.4f}, {b:.4f}] s，按 Enter 自动保存该区间（Esc 取消）。")

    def add_current(self):
        if self.active is None or self.loading:
            return False
        start_text = self.start.get().strip()
        end_text = self.end.get().strip()
        if not start_text or not end_text:
            messagebox.showerror("添加区间失败", "请先在波形图上左键框选片段，或输入有效的起点和终点时间（秒）。", parent=self)
            return False
        try:
            start_val, end_val = float(start_text), float(end_text)
        except ValueError:
            messagebox.showerror("添加区间失败", "起点和终点必须为有效数字（单位：秒）。", parent=self)
            return False
        try:
            win = add_interval(self.active, start_val, end_val, self.signal.get())
            name = self.active.path.name
            count = len(self.active.intervals)
            self.updated()
            self.status.set(f"已自动保存 {name} 区间 #{win[0]}（[{win[1]:.4f}, {win[2]:.4f}] s，共 {count} 个区间），可用 ↑/↓ 切换记录。")
            return True
        except ValueError as exc:
            messagebox.showerror("添加区间失败", str(exc), parent=self)
            return False

    def remove_current(self):
        keys = self.windows.selection()
        if self.active is not None and keys:
            self.active.intervals = [w for w in self.active.intervals if w[0] != int(keys[0])]
            self.updated()

    def updated(self):
        self.tree.item(str(self.active.path), values=self.row_values(self.active))
        self.save()
        self.show_log()
        self.tab_changed()

    def compare_window(self):
        if self.active is None or self.loading:
            return
        keys = self.windows.selection()
        windows = [w for w in self.active.intervals if not keys or str(w[0]) == keys[0]]
        if len(windows) != 1:
            messagebox.showinfo("对比双流预测", "请先添加区间，并在下方区间列表中选中要对比的区间。", parent=self)
            return
        p = self.profile
        try:
            primary = segment(self.active, windows[0], p)
            secondary = comparison_segment(primary, p)
        except ValueError as exc:
            messagebox.showinfo("对比双流预测", str(exc), parent=self)
            return
        win = tk.Toplevel(self)
        win.title(f"双流预测对比 — {self.active.path.name}（区间 {windows[0][0]}）")
        win.transient(self)
        win.grab_set()
        win.geometry("860x560")
        bar = ttk.Frame(win, padding=8)
        bar.pack(fill="x")
        ttk.Label(bar, text="换算公式：").pack(side="left")
        compare_mode = tk.StringVar(value=self.mode.get())
        mode = ttk.Combobox(bar, values=MODES, textvariable=compare_mode, state="readonly", width=16)
        mode.pack(side="left", padx=6)
        ttk.Label(bar, text=f"（选用本批拟合公式时，按 {primary.signal} 流拟合系数并应用于两条流）").pack(side="left")
        info = tk.StringVar()
        ttk.Label(win, textvariable=info, wraplength=820, justify="left").pack(anchor="w", padx=10)
        fig, canvas = self.graph(win)
        ref_arr, _ = reference(self.active, p)
        lo, hi = windows[0][1:]
        ref_in = ref_arr[(ref_arr[:, 0] >= lo) & (ref_arr[:, 0] < hi)] if len(ref_arr) else np.empty((0, 2))
        def draw():
            fig.clear()
            ax = fig.subplots()
            try:
                cur_mode = compare_mode.get()
                unified, groups = (None, {}) if cur_mode == MODES[0] else fit(collect(self.logs.values(), p))
                fn, formula = choose_model(cur_mode, primary.speed, p, unified, groups)
                lines = [f"当前公式：d(mm) = {formula}"]
                if len(ref_in):
                    ax.plot(ref_in[:, 0], ref_in[:, 1], lw=1.1, ls="--", color="#666666", alpha=.75, label="参考播深")
                for s, color in [(primary, BLUE), (secondary, GREEN)]:
                    pred = predict(s, fn)
                    parts = np.split(np.arange(len(pred)), np.flatnonzero(np.diff(s.research["session"])) + 1) if s.research is not None else [slice(None)]
                    for i, part in enumerate(parts):
                        ax.plot(s.time[part], pred[part], lw=1, color=color, label=f"{s.signal} 预测" if i == 0 else None)
                    n, mean, rmse = prediction_stats(s, pred)
                    lines.append(f"{s.signal} 流：有效配对 {n} 点  ｜  平均预测播深 {mean:.3f} mm  ｜  均方根误差 RMSE = {rmse:.3f} mm")
                ax.legend()
                info.set("\n".join(lines))
            except (ValueError, ArithmeticError) as exc:
                info.set(str(exc))
            ax.set(xlabel="日志时间 (s)", ylabel="播深 (mm)", xlim=windows[0][1:])
            ax.grid(alpha=.18)
            canvas.draw_idle()
        mode.bind("<<ComboboxSelected>>", lambda e: draw())
        draw()

    def tab_changed(self):
        tab = self.tabs.select()
        if tab == str(self.model_tab):
            self.refresh_models()
        elif tab == str(self.encoder_tab):
            self.plot_encoder()

    def refresh_models(self):
        self.samples = []
        try:
            self.samples = collect(self.logs.values(), self.profile)
        except ValueError as exc:
            self.model_info.set(str(exc))
        speeds = sorted({s.speed for s in self.samples})
        choices = [str(v) for v in speeds]
        self.speed_select.configure(values=choices)
        if self.speed.get() not in choices:
            self.speed.set(choices[0] if choices else "")
        self.plot_models()

    def plot_models(self):
        self.mfig.clear()
        ax = self.mfig.subplots()
        ax.set_xlabel("区间平均电压 U (mV)")
        ax.set_ylabel("参考播深 d (mm)")
        ax.grid(alpha=.18)
        if self.samples and self.speed.get():
            speed = float(self.speed.get())
            uni, groups = fit(self.samples)
            sub = [s for s in self.samples if s.speed == speed]
            us = [s.mean_u for s in sub]
            x = np.linspace(min(us) - 1, max(us) + 1, 120)
            ax.scatter(us, [s.mean_d for s in sub], color=INK, label="实测区间样本", zorder=3)
            lines = [f"本批次共纳入 {len(self.samples)} 个有效区间，其中 {speed:g} km/h 共 {len(sub)} 个区间（U 单位 mV，v 单位 km/h，d 单位 mm）："]
            for name, m, color, style, lack in [
                ("统一公式", uni, BLUE, "-", "样本不足（需覆盖多个不同车速与不同电压区间）"),
                ("分车速公式", groups[speed], GREEN, "--", "样本不足（该车速下至少需要 2 个不同电压区间）"),
            ]:
                if m is None:
                    lines.append(f"• {name}：{lack}")
                else:
                    ax.plot(x, m(x, speed), color=color, ls=style, label=name, lw=1.8)
                    lines.append(f"• {name}：d = {m.formula()}")
            self.model_info.set("\n".join(lines))
            ax.legend()
        self.mcanvas.draw_idle()

    def plot_encoder(self):
        self.efig.clear()
        ax = self.efig.subplots()
        ax.set_xlabel("编码器读数 (counts)")
        ax.set_ylabel("参考播深 (mm)")
        ax.grid(alpha=.2)
        if self.profile and self.profile["encoder_points"]:
            pairs = np.array(self.profile["encoder_points"])
            a, b = encoder_line(pairs)
            x = np.linspace(pairs[:, 0].min(), pairs[:, 0].max())
            ax.plot(x, a * x + b, color=GREEN, label="线性拟合曲线")
            ax.scatter(*pairs.T, color=BLUE, label="实测标定点", zorder=2)
            ax.legend()
        self.ecanvas.draw_idle()

    def lookup(self):
        try:
            if not self.profile or number(self.position.get()) is None:
                raise ValueError("请先导入批次，并输入有效的数字编码器读数。")
            a, b = encoder_line(self.profile["encoder_points"])
            x = float(self.position.get())
            bounds = [p[0] for p in self.profile["encoder_points"]]
            extra = "（提示：已超出标定点范围，为外推结果）" if not min(bounds) <= x <= max(bounds) else ""
            self.lookup_result.set(f"对应播深：{a * x + b:.3f} mm {extra}".strip())
        except ValueError as exc:
            self.lookup_result.set(str(exc))

    def export_dialog(self):
        if self.loading:
            return
        if self.profile is None:
            messagebox.showinfo("无法导出数据", "请先导入本批次的日志文件并添加至少一个区间。", parent=self)
            return
        try:
            preview = collect(self.logs.values(), self.profile, strict=False)
        except ValueError as exc:
            messagebox.showinfo("无法导出数据", str(exc), parent=self)
            return
        cur_sig = self.signal.get()
        alt_sig = other_signal(cur_sig)
        win = tk.Toplevel(self)
        win.title("导出截取数据")
        win.transient(self)
        win.resizable(False, False)
        win.grab_set()
        box = ttk.Frame(win, padding=12)
        box.pack(fill="both", expand=True)
        ttk.Label(
            box,
            text=f"本次将导出 {len(preview)} 个有效区间（当前采样流：{SIGNAL_LABELS[cur_sig]}）。",
            wraplength=580, justify="left",
        ).pack(anchor="w", pady=(0, 6))

        fmt_group = ttk.LabelFrame(box, text="导出文件格式", padding=(10, 5))
        fmt_group.pack(fill="x", pady=(0, 6))
        summary_hint = tk.StringVar()

        def sync_format_hint():
            summary_hint.set(SUMMARY_HINTS[self.export_format.get()])

        for key, title, desc, _, _ in EXPORT_FORMAT_OPTIONS:
            ttk.Radiobutton(
                fmt_group, text=title, variable=self.export_format, value=key, command=sync_format_hint,
            ).pack(anchor="w", pady=(1, 0))
            ttk.Label(fmt_group, text=f"    {desc}", foreground="#526663",
                      wraplength=560, justify="left").pack(anchor="w", pady=(0, 2))

        content_group = ttk.LabelFrame(box, text="导出内容", padding=(10, 5))
        content_group.pack(fill="x", pady=(0, 6))
        table_row = ttk.Frame(content_group)
        table_row.pack(fill="x", pady=(0, 1))
        ttk.Checkbutton(table_row, text="导出逐点明细（默认）", variable=self.export_detail).pack(side="left")
        ttk.Checkbutton(table_row, text="同时导出区间汇总", variable=self.export_summary).pack(side="left", padx=(18, 0))
        ttk.Label(content_group, textvariable=summary_hint, foreground="#526663",
                  wraplength=560, justify="left").pack(anchor="w", pady=(0, 2))
        compare = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            content_group,
            text=f"同时导出 {SIGNAL_LABELS[alt_sig]} 用于双流对比（沿用相同区间边界）",
            variable=compare,
        ).pack(anchor="w", pady=(1, 0))
        sync_format_hint()

        fit_group = ttk.LabelFrame(box, text="拟合与换算算法（可选）", padding=(10, 5))
        fit_group.pack(fill="x", pady=(0, 8))
        mode_buttons = []
        mode_labels = []

        def sync_fit_state():
            enabled = self.export_with_fit.get()
            state = "normal" if enabled else "disabled"
            fg = "#526663" if enabled else "#9aa8a6"
            for rb in mode_buttons:
                rb.configure(state=state)
            for lbl in mode_labels:
                lbl.configure(foreground=fg)

        ttk.Checkbutton(
            fit_group,
            text="附加拟合/换算算法（不勾选则直接导出实测数据，不添加公式和预测列）",
            variable=self.export_with_fit,
            command=sync_fit_state,
        ).pack(anchor="w", pady=(0, 3))
        for name in MODES:
            rb = ttk.Radiobutton(fit_group, text=name, variable=self.mode, value=name)
            rb.pack(anchor="w", padx=(16, 0), pady=(1, 0))
            lbl = ttk.Label(fit_group, text=f"    {MODE_DESCRIPTIONS[name]}", foreground="#526663",
                            wraplength=540, justify="left")
            lbl.pack(anchor="w", padx=(16, 0), pady=(0, 2))
            mode_buttons.append(rb)
            mode_labels.append(lbl)
        sync_fit_state()

        def save_export():
            fmt = self.export_format.get()
            with_fit = self.export_with_fit.get()
            inc_detail = self.export_detail.get()
            inc_summary = self.export_summary.get()
            want_compare = compare.get()
            mode = self.mode.get() if with_fit else None
            try:
                export_samples = collect(self.logs.values(), self.profile, strict=with_fit)
                prepare_export(
                    export_samples, self.profile, mode=mode, compare=want_compare,
                    include_detail=inc_detail, include_summary=inc_summary, fmt=fmt,
                )
            except (ValueError, ArithmeticError, SyntaxError) as exc:
                messagebox.showerror("无法导出", str(exc), parent=win)
                return
            _, label, _, ext, filetypes = next(item for item in EXPORT_FORMAT_OPTIONS if item[0] == fmt)
            prefix = "播深分析" if with_fit else "播深数据"
            stream_tag = ("双流对比" if with_fit else "双流") if want_compare else cur_sig
            path = filedialog.asksaveasfilename(
                parent=win, title=f"保存{label}", defaultextension=ext,
                filetypes=filetypes,
                initialfile=f"{prefix}_{stream_tag}{ext}",
            )
            if not path:
                return
            try:
                written = export(
                    path, export_samples, self.profile, mode=mode, compare=want_compare,
                    include_detail=inc_detail, include_summary=inc_summary, fmt=fmt,
                )
            except (OSError, ValueError, ArithmeticError, SyntaxError) as exc:
                messagebox.showerror("导出失败", str(exc), parent=win)
                return
            names = " + ".join(p.name for p in written)
            kind = mode if with_fit else "纯数据"
            if want_compare:
                self.status.set(f"已导出 {len(export_samples)} 个区间的双流{kind}（共 {len(export_samples) * 2} 条区间记录）→ {names}")
            else:
                self.status.set(f"已导出 {len(export_samples)} 个 {cur_sig} 区间（{kind}）→ {names}")
            win.destroy()

        bar = ttk.Frame(box)
        bar.pack(fill="x")
        button(bar, "选择路径并导出…", save_export).pack(side="right")
        button(bar, "取消", win.destroy).pack(side="right", padx=(0, 8))


if __name__ == "__main__":
    Workbench().mainloop()

