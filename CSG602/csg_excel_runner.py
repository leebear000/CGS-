# -*- coding: utf-8 -*-
"""
CSG-602R 串口轨迹自动执行脚本 v3
=====================================
基于 Sigma Koki CSG-602R 官方产品手册 (IFI-22R) 命令集重写

★ 核心修正（对照官方手册第8-9页）：
  1. M 命令只设参数，不直接运动！必须跟 G 命令才驱动！
     正确流程：M:W+P1000-P200  →  G  （先M后G）
  2. D 命令速度格式：D:1 S500 F4000 R100（注意空格！S/F/R之间无空格，轴号后有空格）
  3. Q: 返回格式："100,510000,ACK1,ACK2,ACK3"
     - ACK3 = R（READY）表示可以接受命令
     - ACK3 = B（BUSY）表示正在运动
  4. L:W = 减速停止两轴
  5. H:1 = 轴1回机械原点
  6. R:1 = 设当前位置为逻辑原点

Excel 格式：
  | X_pulse | Y_pulse | speed_S | speed_F | comment |
  |---------|---------|---------|---------|---------|
  注：speed_S=起步速(pps), speed_F=最高速(pps)

依赖：pip install pandas openpyxl pyserial
"""

import pandas as pd
import serial
import time
import sys
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

# ============================================================
# ★ 用户配置区 ★
# ============================================================

#EXCEL_FILE   = r"C:\Users\86181\Desktop\liuliang\trajectory_sample.xlsx"
EXCEL_FILE   = r"C:\Users\86181\Desktop\liuliang\linear.xlsx"
SHEET_NAME   = 0
COL_X        = "X_pulse"
COL_Y        = "Y_pulse"
COL_SPEED_S  = "speed_S"    # 起步速度 (pps)
COL_SPEED_F  = "speed_F"    # 最高速度 (pps)

COM_PORT     = "COM13"
BAUD_RATE    = 9600          # DIP SW: ON/OFF=9600 (工厂默认)
TIMEOUT      = 5             # 串口超时(秒)

DEFAULT_S    = "500"         # 默认起步速度 pps
DEFAULT_F    = "4000"        # 默认最高速度 pps
DEFAULT_R    = "200"         # 默认加减速时间 ms

WAIT_POLL_INTERVAL = 0.25    # 状态轮询间隔(秒)
MOVE_TIMEOUT      = 30       # 单次移动最大等待(秒)

# ============================================================
# CSG-602R 官方命令集（手册第8-9页）
# ============================================================
#
# ┌──────────┬────────────────────────────────────────────┐
# │ 命令      │ 功能说明                                    │
# ├──────────┼────────────────────────────────────────────┤
# │ Q:       │ 查询状态。返回: 座標1,座標2,ACK1,ACK2,ACK3 │
# │ !:       │ 查询状态2(简化)。返回仅 B 或 R              │
# │ M:1+P1000│ 设置轴1正向移1000脉冲(不驱动)               │
# │ M:W+P1000-P200 │ 同时设置轴1+1000, 轴2-200           │
# │ G        │ 执行驱动！(必须跟在M/J后面)                 │
# │ J:1+     │ JOG连续运转(需G触发)，固定500PPS            │
# │ D:1 S500 F4000 R100 │ 设置轴1速度(S=起步,F=最高,R=加减速)│
# │ L:1 / L:W│ 减速停止轴1 / 全部                         │
# │ L:E      │ 急停                                       │
# │ H:1      │ 轴1回机械原点                              │
# │ R:1 / R:W│ 设轴1/全部当前位置为逻辑原点                │
# │ C:10/11  │ 电机Free/Hold                              │
# │ ? :V     │ 查版本号                                   │
# └──────────┴────────────────────────────────────────────┘
#
# 注意事项（来自手册）：
# - D命令中不能有空格（除轴号后的一个空格外）！
# - M/J命令后必须跟 G 才会实际驱动
# - Q返回格式：座標1(10位),座標2(10位),ACK1,ACK2,ACK3
#   ACK3=R=READY(可接受命令), B=BUSY(忙碌)

# ============================================================
# 工具函数
# ============================================================


def clear_buf(ser):
    ser.reset_input_buffer()
    ser.reset_output_buffer()


def send_cmd(ser, cmd: str, wait_ms: float = 150, verbose=True):
    """发送一条指令并读取回复"""
    clear_buf(ser)
    full = cmd.strip() + "\r\n"
    ser.write(full.encode("ascii"))
    time.sleep(wait_ms / 1000.0)
    resp = ser.read_all().decode("ascii", errors="ignore").strip()
    if verbose:
        print(f"  TX: {cmd:<35s} → RX: {resp if resp else '(无响应)'}")
    return resp


def is_ready(resp: str) -> bool:
    """判断是否 READY。
    Q: 返回如 '     100,   510000,K,K,R' 或 '0,' 等
    取最后一个字段（逗号分隔），R=Ready, B=Busy
    """
    if not resp:
        return False
    parts = resp.rsplit(",", 2)  # 从右边分割，取最后几个字段
    last_field = parts[-1].strip() if parts else ""
    return "R" in last_field


def is_busy(resp: str) -> bool:
    """判断是否 BUSY"""
    if not resp:
        return True  # 无响应视为busy
    parts = resp.rsplit(",", 2)
    last_field = parts[-1].strip() if parts else ""
    return "B" in last_field


def wait_until_ready(ser, timeout: float = MOVE_TIMEOUT):
    """轮询直到控制器返回 READY"""
    start = time.time()
    count = 0
    while time.time() - start < timeout:
        count += 1
        resp = send_cmd(ser, "Q:", wait_ms=100, verbose=False)
        if is_ready(resp):
            print(f"  [✓ Ready] 第{count}次轮询确认就绪")
            return True
        if count % 8 == 0:
            print(f"    ... 等待中 ({time.time()-start:.1f}s)")
        time.sleep(WAIT_POLL_INTERVAL)
    print(f"  [✗ Timeout] {timeout}s超时")
    return False


def build_M_cmd(x: int, y: int) -> str:
    """构造 M 相对移动命令（只设置参数，不驱动）"""
    xp = f"+P{x}" if x >= 0 else f"-P{abs(x)}"
    yp = f"+P{y}" if y >= 0 else f"-P{abs(y)}"
    if x != 0 and y != 0:
        return f"M:W {xp}{yp}"
    elif x != 0:
        return f"M:1{xp}"
    elif y != 0:
        return f"M:2{yp}"
    else:
        return ""  # 不需要移动


def build_D_cmd(axis: int, s: str, f: str, r: str = None) -> str:
    """构造 D 速度设置命令。
    格式：D:{axis} S{s}F{f}R{r}
    注意：轴号后有一个空格，S/F/R紧贴数字无空格
    """
    r_val = r or DEFAULT_R
    return f"D:{axis} S{s}F{f}R{r_val}"


# ============================================================
# 主流程
# ============================================================


def run(excel_path, port, baud):

    # ---- 1. 读 Excel ----
    print(f"\n[1] 读取 Excel：{excel_path}")
    df = pd.read_excel(excel_path, sheet_name=SHEET_NAME)
    print(f"  共 {len(df)} 行 | 列：{list(df.columns)}")
    for col in [COL_X, COL_Y]:
        if col not in df.columns:
            print(f"[ERROR] 缺少列 '{col}'！")
            sys.exit(1)

    # ---- 2. 开串口 ----
    print(f"\n[2] 打开串口 {port} @ {baud} bps")
    try:
        ser = serial.Serial(port, baudrate=baud,
                            bytesize=serial.EIGHTBITS,
                            parity=serial.PARITY_NONE,
                            stopbits=serial.STOPBITS_ONE,
                            timeout=TIMEOUT)
        time.sleep(0.3)
        clear_buf(ser)
    except Exception as e:
        print(f"[ERROR] {e}")
        sys.exit(1)

    # ---- 3. 通信测试 ----
    print(f"\n[3] 通信测试 & 初始化")
    print("-" * 50)
    resp = send_cmd(ser, "Q:", wait_ms=300)
    print(f"  解析: 就绪={is_ready(resp)}, 忙碌={is_busy(resp)}")

    # ---- 4. 执行轨迹 ----
    total = len(df)
    ok = 0
    print(f"\n[4] 开始执行轨迹（共 {total} 个点）")
    print("=" * 55)

    for i, row in df.iterrows():
        x = int(row[COL_X])
        y = int(row[COL_Y])

        # 读速度参数
        spd_s = DEFAULT_S
        spd_f = DEFAULT_F
        if COL_SPEED_S in df.columns and pd.notna(row.get(COL_SPEED_S)):
            spd_s = str(int(row[COL_SPEED_S]))
        if COL_SPEED_F in df.columns and pd.notna(row.get(COL_SPEED_F)):
            spd_f = str(int(row[COL_SPEED_F]))

        note = row.get("comment", "")
        print(f"\n  ▸ [{i+1}/{total}] X={x:>7d} Y={y:>7d}  S={spd_s:>5s} F={spd_f:>5s}  │ {note}")

        # ① 设置速度
        d1 = build_D_cmd(1, spd_s, spd_f)
        d2 = build_D_cmd(2, spd_s, spd_f)
        send_cmd(ser, d1)
        time.sleep(0.05)
        send_cmd(ser, d2)
        time.sleep(0.05)

        # ② 设置移动量（M命令，不驱动）
        m_cmd = build_M_cmd(x, y)
        if m_cmd:
            send_cmd(ser, m_cmd)
            time.sleep(0.05)

            # ③ 触发驱动（G命令！）← 关键！
            send_cmd(ser, "G", wait_ms=200)

            # ④ 等待完成
            done = wait_until_ready(ser)
            if done:
                ok += 1
        else:
            print("  (跳过：X=Y=0)")

        time.sleep(0.1)

    # ---- 完成 ----
    print("\n" + "=" * 55)
    print(f"✅ 执行完毕！成功 {ok}/{total} 点")
    ser.close()
    print(f"串口 {port} 已关闭")


# ============================================================
if __name__ == "__main__":
    print("=" * 55)
    print("  CSG-602R 轨迹脚本 v3 — 基于官方手册重写")
    print("  (Sigma Koki Intelligent Driver)")
    print("=" * 55)
    run(EXCEL_FILE, COM_PORT, BAUD_RATE)
