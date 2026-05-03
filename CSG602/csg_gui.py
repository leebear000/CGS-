# -*- coding: utf-8 -*-
"""
CSG-602R 图形化控制界面
=====================================
功能：
  - 串口连接/断开（支持自动扫描COM口）
  - Excel 轨迹文件导入 + 表格预览
  - 速度参数设置（S/F/R，可覆盖Excel中的值）
  - 运行 / 停止 / 回原点
  - 实时进度条 + 串口日志输出
  - 当前位置实时显示

依赖：pip install pandas openpyxl pyserial
运行：python csg_gui.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import serial
import serial.tools.list_ports
import pandas as pd
import time
import queue
import sys

# ─────────────────────────────────────────
#  默认参数
# ─────────────────────────────────────────
DEFAULT_BAUD    = 9600
DEFAULT_S       = 500
DEFAULT_F       = 4000
DEFAULT_R       = 200
POLL_INTERVAL   = 0.25   # 轮询间隔(秒)
MOVE_TIMEOUT    = 60     # 单步超时(秒)

COL_X      = "X_pulse"
COL_Y      = "Y_pulse"
COL_SPEED_S = "speed_S"
COL_SPEED_F = "speed_F"
COL_COMMENT = "comment"

# ─────────────────────────────────────────
#  串口工具函数（与原脚本逻辑一致）
# ─────────────────────────────────────────
def clear_buf(ser):
    ser.reset_input_buffer()
    ser.reset_output_buffer()

def send_cmd(ser, cmd, wait_ms=150):
    clear_buf(ser)
    ser.write((cmd.strip() + "\r\n").encode("ascii"))
    time.sleep(wait_ms / 1000.0)
    resp = ser.read_all().decode("ascii", errors="ignore").strip()
    return resp

def is_ready(resp):
    if not resp:
        return False
    parts = resp.rsplit(",", 2)
    last = parts[-1].strip() if parts else ""
    return "R" in last

def build_M_cmd(x, y):
    xp = f"+P{x}" if x >= 0 else f"-P{abs(x)}"
    yp = f"+P{y}" if y >= 0 else f"-P{abs(y)}"
    if x != 0 and y != 0:
        return f"M:W {xp}{yp}"
    elif x != 0:
        return f"M:1{xp}"
    elif y != 0:
        return f"M:2{yp}"
    return ""

def build_D_cmd(axis, s, f, r=DEFAULT_R):
    return f"D:{axis} S{s}F{f}R{r}"

def parse_position(resp):
    """从 Q: 的回复中提取 (x, y) 坐标"""
    try:
        parts = [p.strip() for p in resp.split(",")]
        if len(parts) >= 2:
            x = int(parts[0])
            y = int(parts[1])
            return x, y
    except:
        pass
    return None, None

# ─────────────────────────────────────────
#  主 GUI 类
# ─────────────────────────────────────────
class CSGApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("CSG-602R 轨迹控制器")
        self.resizable(True, True)
        self.minsize(820, 620)

        # 状态变量
        self.ser = None
        self.df  = None
        self.running = False
        self.stop_flag = False
        self.log_queue = queue.Queue()

        # 配色
        self.BG      = "#1e1e2e"
        self.PANEL   = "#2a2a3e"
        self.ACCENT  = "#7c9cf8"
        self.GREEN   = "#50fa7b"
        self.RED     = "#ff5555"
        self.YELLOW  = "#f1fa8c"
        self.FG      = "#cdd6f4"
        self.BORDER  = "#44475a"
        self.configure(bg=self.BG)

        self._build_ui()
        self._scan_ports()
        self._poll_log()

    # ─── UI 构建 ───────────────────────────
    def _build_ui(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame",       background=self.BG)
        style.configure("Panel.TFrame", background=self.PANEL)
        style.configure("TLabel",       background=self.BG,    foreground=self.FG,    font=("Consolas",10))
        style.configure("Head.TLabel",  background=self.PANEL, foreground=self.ACCENT, font=("Consolas",10,"bold"))
        style.configure("Status.TLabel",background=self.BG,    foreground=self.FG,    font=("Consolas",9))
        style.configure("TButton",      font=("Consolas",10),  padding=4)
        style.configure("Green.TButton",background=self.GREEN, foreground="#1e1e2e",  font=("Consolas",10,"bold"))
        style.configure("Red.TButton",  background=self.RED,   foreground="white",    font=("Consolas",10,"bold"))
        style.configure("TCombobox",    font=("Consolas",10))
        style.configure("TEntry",       font=("Consolas",10))
        style.configure("Treeview",     background=self.PANEL, foreground=self.FG,
                        fieldbackground=self.PANEL, rowheight=22, font=("Consolas",9))
        style.configure("Treeview.Heading", background=self.BORDER, foreground=self.ACCENT,
                        font=("Consolas",9,"bold"))
        style.map("Treeview", background=[("selected","#44475a")])
        style.configure("TProgressbar", troughcolor=self.PANEL, background=self.ACCENT)

        # ── 顶部标题 ──
        tk.Label(self, text="  CSG-602R  轨迹控制器  ",
                 bg=self.ACCENT, fg="#1e1e2e",
                 font=("Consolas",14,"bold"), pady=6).pack(fill=tk.X)

        # ── 主体：左(控制区) + 右(日志区) ──
        body = ttk.Frame(self); body.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)
        body.columnconfigure(0, weight=0, minsize=320)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        left  = ttk.Frame(body, style="TFrame"); left.grid(row=0, column=0, sticky="nsew", padx=(0,6))
        right = ttk.Frame(body, style="TFrame"); right.grid(row=0, column=1, sticky="nsew")

        self._build_left(left)
        self._build_right(right)

        # ── 底部状态栏 ──
        bar = tk.Frame(self, bg=self.BORDER, height=1); bar.pack(fill=tk.X)
        self.status_var = tk.StringVar(value="就绪")
        tk.Label(self, textvariable=self.status_var,
                 bg=self.BG, fg=self.YELLOW,
                 font=("Consolas",9), anchor="w", padx=8).pack(fill=tk.X)

    # ── 左侧面板 ──────────────────────────
    def _build_left(self, parent):
        parent.columnconfigure(0, weight=1)

        # === 串口连接 ===
        f1 = self._section(parent, "串口连接", row=0)
        tk.Label(f1, text="COM口:", bg=self.PANEL, fg=self.FG, font=("Consolas",10)).grid(row=0,column=0,sticky="w",padx=4,pady=3)
        self.com_var = tk.StringVar()
        self.com_cb  = ttk.Combobox(f1, textvariable=self.com_var, width=10, state="readonly")
        self.com_cb.grid(row=0, column=1, sticky="w", padx=4, pady=3)
        ttk.Button(f1, text="🔄刷新", command=self._scan_ports, width=6).grid(row=0,column=2,padx=2)

        tk.Label(f1, text="波特率:", bg=self.PANEL, fg=self.FG, font=("Consolas",10)).grid(row=1,column=0,sticky="w",padx=4,pady=3)
        self.baud_var = tk.StringVar(value=str(DEFAULT_BAUD))
        ttk.Combobox(f1, textvariable=self.baud_var,
                     values=["9600","19200","38400","115200"], width=10,
                     state="readonly").grid(row=1,column=1,sticky="w",padx=4,pady=3)

        self.conn_btn = ttk.Button(f1, text="⚡ 连接", command=self._toggle_connect)
        self.conn_btn.grid(row=1, column=2, padx=2, pady=3)

        tk.Label(f1, text="状态:", bg=self.PANEL, fg=self.FG, font=("Consolas",10)).grid(row=2,column=0,sticky="w",padx=4,pady=3)
        self.conn_status = tk.Label(f1, text="● 未连接", bg=self.PANEL,
                                    fg=self.RED, font=("Consolas",10,"bold"))
        self.conn_status.grid(row=2, column=1, columnspan=2, sticky="w", padx=4)

        # 当前位置
        tk.Label(f1, text="轴1(X):", bg=self.PANEL, fg=self.FG, font=("Consolas",10)).grid(row=3,column=0,sticky="w",padx=4,pady=2)
        self.pos_x = tk.Label(f1, text="—", bg=self.PANEL, fg=self.YELLOW, font=("Consolas",10,"bold"), width=10, anchor="e")
        self.pos_x.grid(row=3, column=1, sticky="w", padx=4)
        tk.Label(f1, text="pulse", bg=self.PANEL, fg=self.FG, font=("Consolas",9)).grid(row=3,column=2,sticky="w")

        tk.Label(f1, text="轴2(Y):", bg=self.PANEL, fg=self.FG, font=("Consolas",10)).grid(row=4,column=0,sticky="w",padx=4,pady=2)
        self.pos_y = tk.Label(f1, text="—", bg=self.PANEL, fg=self.YELLOW, font=("Consolas",10,"bold"), width=10, anchor="e")
        self.pos_y.grid(row=4, column=1, sticky="w", padx=4)
        tk.Label(f1, text="pulse", bg=self.PANEL, fg=self.FG, font=("Consolas",9)).grid(row=4,column=2,sticky="w")

        # === 文件导入 ===
        f2 = self._section(parent, "轨迹文件", row=1)
        self.file_var = tk.StringVar(value="（未选择）")
        tk.Label(f2, textvariable=self.file_var, bg=self.PANEL, fg=self.FG,
                 font=("Consolas",9), wraplength=200, anchor="w").grid(row=0,columnspan=2,sticky="ew",padx=4,pady=2)
        ttk.Button(f2, text="📂 选择文件", command=self._load_file).grid(row=1,column=0,padx=4,pady=4,sticky="ew")
        ttk.Button(f2, text="👁 预览数据", command=self._preview_data).grid(row=1,column=1,padx=4,pady=4,sticky="ew")
        f2.columnconfigure(0, weight=1); f2.columnconfigure(1, weight=1)

        # === 速度设置 ===
        f3 = self._section(parent, "速度设置（覆盖Excel）", row=2)
        lbs = [("起步速 S (pps):", DEFAULT_S),
               ("最高速 F (pps):", DEFAULT_F),
               ("加减速 R (ms):",  DEFAULT_R)]
        self.spd_vars = []
        for i,(lb,dv) in enumerate(lbs):
            tk.Label(f3, text=lb, bg=self.PANEL, fg=self.FG, font=("Consolas",10)).grid(row=i,column=0,sticky="w",padx=4,pady=3)
            v = tk.StringVar(value=str(dv))
            e = ttk.Entry(f3, textvariable=v, width=10); e.grid(row=i,column=1,sticky="w",padx=4,pady=3)
            self.spd_vars.append(v)
        self.override_var = tk.BooleanVar(value=False)
        tk.Checkbutton(f3, text="覆盖Excel中的速度", variable=self.override_var,
                       bg=self.PANEL, fg=self.FG, selectcolor=self.BORDER,
                       activebackground=self.PANEL, font=("Consolas",10)).grid(row=3,columnspan=2,sticky="w",padx=4,pady=2)
        f3.columnconfigure(1, weight=1)

        # === 控制按钮 ===
        f4 = self._section(parent, "控制", row=3)
        self.run_btn  = ttk.Button(f4, text="▶  运 行", style="Green.TButton", command=self._start_run, width=12)
        self.stop_btn = ttk.Button(f4, text="■  停 止", style="Red.TButton",   command=self._stop_run,  width=12, state="disabled")
        self.home_btn = ttk.Button(f4, text="⌂  回原点", command=self._home,    width=12)
        self.run_btn.grid( row=0, column=0, padx=6, pady=6, sticky="ew")
        self.stop_btn.grid(row=0, column=1, padx=6, pady=6, sticky="ew")
        self.home_btn.grid(row=1, column=0, columnspan=2, padx=6, pady=4, sticky="ew")
        f4.columnconfigure(0, weight=1); f4.columnconfigure(1, weight=1)

        # 进度条
        f5 = self._section(parent, "执行进度", row=4)
        self.progress_var = tk.DoubleVar(value=0)
        self.progress_bar = ttk.Progressbar(f5, variable=self.progress_var, maximum=100, length=280)
        self.progress_bar.grid(row=0, columnspan=2, padx=4, pady=4, sticky="ew")
        self.progress_lbl = tk.Label(f5, text="0 / 0", bg=self.PANEL, fg=self.FG, font=("Consolas",10))
        self.progress_lbl.grid(row=1, columnspan=2)
        f5.columnconfigure(0, weight=1)

    # ── 右侧日志区 ────────────────────────
    def _build_right(self, parent):
        parent.rowconfigure(1, weight=3)
        parent.rowconfigure(3, weight=1)
        parent.columnconfigure(0, weight=1)

        # 数据预览
        tk.Label(parent, text="▸ 轨迹数据预览", bg=self.BG, fg=self.ACCENT,
                 font=("Consolas",10,"bold")).grid(row=0, sticky="w", pady=(0,2))

        tree_frame = ttk.Frame(parent)
        tree_frame.grid(row=1, sticky="nsew")
        tree_frame.rowconfigure(0, weight=1); tree_frame.columnconfigure(0, weight=1)

        cols = ("行号", "X_pulse", "Y_pulse", "speed_S", "speed_F", "备注")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", height=12)
        col_widths = [40, 80, 80, 70, 70, 150]
        for c, w in zip(cols, col_widths):
            self.tree.heading(c, text=c)
            self.tree.column(c, width=w, anchor="center")
        sb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        sb.grid(row=0, column=1, sticky="ns")

        # 日志
        tk.Label(parent, text="▸ 串口日志", bg=self.BG, fg=self.ACCENT,
                 font=("Consolas",10,"bold")).grid(row=2, sticky="w", pady=(8,2))

        self.log_box = scrolledtext.ScrolledText(parent, height=10, state="disabled",
                                                  bg="#13131f", fg="#a6e3a1",
                                                  font=("Consolas",9), bd=0,
                                                  insertbackground="white")
        self.log_box.grid(row=3, sticky="nsew")
        self.log_box.tag_config("TX",    foreground="#89b4fa")
        self.log_box.tag_config("RX",    foreground="#a6e3a1")
        self.log_box.tag_config("INFO",  foreground="#cdd6f4")
        self.log_box.tag_config("WARN",  foreground="#f1fa8c")
        self.log_box.tag_config("ERROR", foreground="#ff5555")
        self.log_box.tag_config("OK",    foreground="#50fa7b")

        btn_row = ttk.Frame(parent); btn_row.grid(row=4, sticky="ew", pady=(4,0))
        ttk.Button(btn_row, text="清空日志", command=self._clear_log).pack(side=tk.RIGHT)

    # ─── 辅助：生成带标题的分组框 ──────────
    def _section(self, parent, title, row):
        outer = tk.LabelFrame(parent, text=f"  {title}  ",
                               bg=self.PANEL, fg=self.ACCENT,
                               font=("Consolas",9,"bold"),
                               bd=1, relief="groove",
                               labelanchor="nw")
        outer.grid(row=row, column=0, sticky="ew", padx=2, pady=4)
        outer.columnconfigure(0, weight=1)
        return outer

    # ─── 串口操作 ──────────────────────────
    def _scan_ports(self):
        ports = [p.device for p in serial.tools.list_ports.comports()]
        self.com_cb["values"] = ports
        if ports:
            self.com_var.set(ports[0])
        self._log("INFO", f"扫描到 {len(ports)} 个串口: {', '.join(ports) if ports else '无'}")

    def _toggle_connect(self):
        if self.ser and self.ser.is_open:
            self._disconnect()
        else:
            self._connect()

    def _connect(self):
        port = self.com_var.get()
        baud = int(self.baud_var.get())
        if not port:
            messagebox.showerror("错误", "请先选择COM口"); return
        try:
            self.ser = serial.Serial(port, baudrate=baud,
                                     bytesize=serial.EIGHTBITS,
                                     parity=serial.PARITY_NONE,
                                     stopbits=serial.STOPBITS_ONE,
                                     timeout=2)
            time.sleep(0.3)
            clear_buf(self.ser)
            resp = send_cmd(self.ser, "Q:", 300)
            self._log("RX", f"Q: → {resp}")
            x, y = parse_position(resp)
            self._update_pos(x, y)
            self.conn_status.config(text=f"● 已连接 {port}", fg=self.GREEN)
            self.conn_btn.config(text="断开")
            self._log("OK", f"串口 {port} @ {baud} 连接成功")
            self._set_status(f"已连接 {port} @ {baud}")
            # 开启位置轮询
            self._start_pos_poll()
        except Exception as e:
            messagebox.showerror("连接失败", str(e))
            self._log("ERROR", f"连接失败: {e}")

    def _disconnect(self):
        self._stop_pos_poll()
        if self.ser and self.ser.is_open:
            self.ser.close()
        self.conn_status.config(text="● 未连接", fg=self.RED)
        self.conn_btn.config(text="⚡ 连接")
        self.pos_x.config(text="—"); self.pos_y.config(text="—")
        self._log("INFO", "串口已断开")
        self._set_status("串口已断开")

    # ─── 位置轮询 ──────────────────────────
    def _start_pos_poll(self):
        self._pos_polling = True
        self._do_pos_poll()

    def _stop_pos_poll(self):
        self._pos_polling = False

    def _do_pos_poll(self):
        if not self._pos_polling:
            return
        if self.ser and self.ser.is_open and not self.running:
            try:
                resp = send_cmd(self.ser, "Q:", 80)
                x, y = parse_position(resp)
                self._update_pos(x, y)
            except:
                pass
        self.after(800, self._do_pos_poll)

    def _update_pos(self, x, y):
        self.pos_x.config(text=str(x) if x is not None else "—")
        self.pos_y.config(text=str(y) if y is not None else "—")

    # ─── 文件导入 ──────────────────────────
    def _load_file(self):
        path = filedialog.askopenfilename(
            title="选择轨迹 Excel 文件",
            filetypes=[("Excel 文件","*.xlsx *.xls"), ("所有文件","*.*")])
        if not path:
            return
        try:
            df = pd.read_excel(path)
            if COL_X not in df.columns or COL_Y not in df.columns:
                messagebox.showerror("格式错误",
                    f"Excel 中必须包含列：{COL_X}, {COL_Y}\n"
                    f"当前列：{list(df.columns)}")
                return
            self.df = df
            self.file_var.set(path.split("/")[-1].split("\\")[-1])
            self._refresh_tree()
            self._log("OK", f"已加载：{path}（{len(df)} 行）")
            self._set_status(f"已加载轨迹文件，共 {len(df)} 个点")
        except Exception as e:
            messagebox.showerror("加载失败", str(e))
            self._log("ERROR", f"加载失败: {e}")

    def _refresh_tree(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        if self.df is None:
            return
        for i, row in self.df.iterrows():
            x  = int(row[COL_X]) if COL_X in row.index else "—"
            y  = int(row[COL_Y]) if COL_Y in row.index else "—"
            ss = int(row[COL_SPEED_S]) if COL_SPEED_S in self.df.columns and pd.notna(row.get(COL_SPEED_S,None)) else "—"
            sf = int(row[COL_SPEED_F]) if COL_SPEED_F in self.df.columns and pd.notna(row.get(COL_SPEED_F,None)) else "—"
            cm = row.get(COL_COMMENT, "") if COL_COMMENT in self.df.columns else ""
            self.tree.insert("", "end", values=(i+1, x, y, ss, sf, cm))

    def _preview_data(self):
        if self.df is None:
            messagebox.showinfo("提示", "请先导入 Excel 文件"); return
        self._refresh_tree()

    # ─── 回原点 ────────────────────────────
    def _home(self):
        if not self._check_connected(): return
        ans = messagebox.askyesno("确认",
            "回原点时工作台会运动！\n请确认运动范围内无障碍物。\n\n确认继续吗？")
        if not ans: return
        self._set_buttons_running(homing=True)
        threading.Thread(target=self._home_thread, daemon=True).start()

    def _home_thread(self):
        ser = self.ser
        try:
            self._log("INFO", "═══ 开始回原点 ═══")
            send_cmd(ser, f"D:1 S500F500R100", 150)
            send_cmd(ser, f"D:2 S500F500R100", 150)
            resp = send_cmd(ser, "H:W", 300)
            self._log("TX", f"H:W → {resp}")
            start = time.time()
            while time.time()-start < 90:
                resp = send_cmd(ser, "Q:", 100)
                x, y = parse_position(resp)
                self.after(0, self._update_pos, x, y)
                if is_ready(resp):
                    self._log("OK", f"回原点完成！位置: X={x} Y={y}")
                    self.after(0, self._set_status, f"回原点完成  X={x} Y={y}")
                    break
                time.sleep(POLL_INTERVAL)
            else:
                self._log("WARN", "回原点等待超时")
        except Exception as e:
            self._log("ERROR", f"回原点异常: {e}")
        finally:
            self.after(0, self._set_buttons_idle)

    # ─── 运行轨迹 ──────────────────────────
    def _start_run(self):
        if not self._check_connected(): return
        if self.df is None:
            messagebox.showinfo("提示", "请先导入轨迹文件"); return
        self.stop_flag = False
        self.running   = True
        self._stop_pos_poll()
        self._set_buttons_running()
        threading.Thread(target=self._run_thread, daemon=True).start()

    def _stop_run(self):
        self.stop_flag = True
        self._log("WARN", "用户请求停止，发送减速停止命令...")
        if self.ser and self.ser.is_open:
            try:
                send_cmd(self.ser, "L:W", 100)
            except:
                pass

    def _run_thread(self):
        ser  = self.ser
        df   = self.df
        total = len(df)
        ok    = 0

        # 读速度覆盖设置
        override = self.override_var.get()
        ov_s = self.spd_vars[0].get()
        ov_f = self.spd_vars[1].get()
        ov_r = self.spd_vars[2].get()

        self._log("INFO", f"═══ 开始执行轨迹（共 {total} 点）"
                          + (f"  [速度覆盖 S={ov_s} F={ov_f}]" if override else "") + " ═══")

        for i, row in df.iterrows():
            if self.stop_flag:
                self._log("WARN", "已停止（用户取消）")
                break

            x = int(row[COL_X])
            y = int(row[COL_Y])

            spd_s = ov_s if override else (str(int(row[COL_SPEED_S])) if COL_SPEED_S in df.columns and pd.notna(row.get(COL_SPEED_S)) else ov_s)
            spd_f = ov_f if override else (str(int(row[COL_SPEED_F])) if COL_SPEED_F in df.columns and pd.notna(row.get(COL_SPEED_F)) else ov_f)
            note  = row.get(COL_COMMENT, "") if COL_COMMENT in df.columns else ""

            self._log("INFO", f"▸ [{i+1}/{total}] X={x:+d}  Y={y:+d}  S={spd_s} F={spd_f}  {note}")
            self.after(0, self._set_status, f"执行第 {i+1}/{total} 步  X={x:+d} Y={y:+d}")

            # 设速度
            r1 = send_cmd(ser, build_D_cmd(1, spd_s, spd_f, ov_r), 100)
            self._log("TX", f"D:1 ... → {r1}")
            time.sleep(0.05)
            r2 = send_cmd(ser, build_D_cmd(2, spd_s, spd_f, ov_r), 100)
            self._log("TX", f"D:2 ... → {r2}")
            time.sleep(0.05)

            m_cmd = build_M_cmd(x, y)
            if m_cmd:
                rm = send_cmd(ser, m_cmd, 100)
                self._log("TX", f"{m_cmd} → {rm}")
                time.sleep(0.05)
                rg = send_cmd(ser, "G", 200)
                self._log("TX", f"G → {rg}")

                # 等待完成
                start = time.time()
                while time.time()-start < MOVE_TIMEOUT:
                    if self.stop_flag:
                        break
                    resp = send_cmd(ser, "Q:", 80)
                    xc, yc = parse_position(resp)
                    self.after(0, self._update_pos, xc, yc)
                    if is_ready(resp):
                        ok += 1
                        break
                    time.sleep(POLL_INTERVAL)
                else:
                    self._log("WARN", f"第{i+1}步超时({MOVE_TIMEOUT}s)，强制继续")
            else:
                self._log("INFO", "  (X=Y=0，跳过)")

            # 更新进度条
            pct = (i+1) / total * 100
            self.after(0, self.progress_var.set, pct)
            self.after(0, self.progress_lbl.config, {"text": f"{i+1} / {total}"})
            time.sleep(0.05)

        # 完成
        self.running = False
        self._log("OK" if ok == total else "WARN",
                  f"═══ 执行完毕：成功 {ok}/{total} 点 ═══")
        self.after(0, self._set_status, f"执行完毕  成功 {ok}/{total} 点")
        self.after(0, self._set_buttons_idle)
        self.after(0, self._start_pos_poll)

    # ─── 日志系统 ──────────────────────────
    def _log(self, tag, msg):
        ts = time.strftime("%H:%M:%S")
        self.log_queue.put((tag, f"[{ts}] {msg}\n"))

    def _poll_log(self):
        try:
            while True:
                tag, msg = self.log_queue.get_nowait()
                self.log_box.config(state="normal")
                self.log_box.insert("end", msg, tag)
                self.log_box.see("end")
                self.log_box.config(state="disabled")
        except queue.Empty:
            pass
        self.after(50, self._poll_log)

    def _clear_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.config(state="disabled")

    # ─── 状态管理 ──────────────────────────
    def _set_status(self, msg):
        self.status_var.set(f"  {msg}")

    def _set_buttons_running(self, homing=False):
        self.run_btn.config( state="disabled")
        self.stop_btn.config(state="normal" if not homing else "disabled")
        self.home_btn.config(state="disabled")

    def _set_buttons_idle(self):
        self.run_btn.config( state="normal")
        self.stop_btn.config(state="disabled")
        self.home_btn.config(state="normal")

    def _check_connected(self):
        if not (self.ser and self.ser.is_open):
            messagebox.showwarning("未连接", "请先连接串口！")
            return False
        return True

    def on_close(self):
        self._stop_pos_poll()
        if self.ser and self.ser.is_open:
            self.ser.close()
        self.destroy()


# ─────────────────────────────────────────
if __name__ == "__main__":
    app = CSGApp()
    app.protocol("WM_DELETE_WINDOW", app.on_close)
    app.mainloop()
