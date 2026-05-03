# -*- coding: utf-8 -*-
"""
CSG-602R 回原点 + 安全测试脚本

使用方法：
  1. 确保工作台没有遮挡物、不会碰撞到东西
  2. 运行本脚本
  3. 观察工作台自动回到机械原点
  4. 回完原点后，坐标应该变成 (0, 0)
  5. 之后就可以正常跑轨迹了
"""
import serial, sys, io, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")

COM = "COM13"
BAUD = 9600

def clear_buf(ser):
    ser.reset_input_buffer()
    ser.reset_output_buffer()

def send(ser, cmd, ms=200):
    clear_buf(ser)
    ser.write((cmd.strip() + "\r\n").encode("ascii"))
    time.sleep(ms / 1000.0)
    r = ser.read_all().decode("ascii", errors="ignore").strip()
    print(f"  TX: {cmd:<30s} -> RX: {r if r else '(none)'}")
    return r

def wait_ready(ser, timeout=60):
    """轮询等待 READY"""
    start = time.time()
    count = 0
    while time.time() - start < timeout:
        count += 1
        r = send(ser, "Q:", 150)
        parts = [p.strip() for p in r.split(",")] if r else []
        ack3 = parts[-1] if len(parts) >= 5 else ""
        if "R" in ack3:
            return True
        if count % 10 == 0:
            print(f"    ... 等待中 ({time.time()-start:.1f}s)", end="\r")
        time.sleep(0.25)
    print(f"\n    超时 {timeout}s")
    return False

print("="*55)
print("  CSG-602R 回原点工具")
print("="*55)

print("\n[!] 注意事项：")
print("  - 请确保工作台运动范围内无障碍物")
print("  - 回原点时工作台会先向一端跑，然后缓慢返回")
print("  - 整个过程可能需要 5-15 秒")

inp = input("\n按 Enter 开始回原点 (输入 q 取消): ")
if inp.strip().lower() == "q":
    print("已取消。")
    sys.exit(0)

print("\n[1] 打开串口...")
ser = serial.Serial(COM, baudrate=BAUD, bytesize=serial.EIGHTBITS,
                    parity=serial.PARITY_NONE, stopbits=serial.STOPBITS_ONE,
                    timeout=5)
time.sleep(0.5)
clear_buf(ser)

print("\n[2] 当前状态:")
send(ser, "Q:", 300)

print("\n[3] 设置回原点速度 (S500 F500 R200)...")
send(ser, "D:1 S500 F500 R100", 150)
time.sleep(0.05)
send(ser, "D:2 S500 F500 R100", 150)
time.sleep(0.05)

print(f"\n[4] ★ 执行双轴同时回机械原点 (H:W) ★")
print("    工作台即将开始运动...")
send(ser, "H:W", 300)

print("\n[5] 等待回原点完成 (最长等 60s)...")
done = wait_ready(ser, timeout=60)

if done:
    print("\n  ✓ 回原点完成！")
else:
    print("\n  ✗ 等待超时")

time.sleep(0.5)
print("\n[6] 最终状态:")
resp = send(ser, "Q:", 300)
if resp:
    parts = [p.strip() for p in resp.split(",")]
    x_pos = parts[0] if len(parts)>0 else "?"
    y_pos = parts[1] if len(parts)>1 else "?"
    ack3   = parts[4] if len(parts)>=5 else "?"
    print(f"  轴1(X): {x_pos}")
    print(f"  轴2(Y): {y_pos}")
    print(f"  状态:   {'READY' if 'R' in ack3 else 'BUSY'}")

    # 验证是否真的回到了原点附近
    try:
        xv = int(x_pos.replace(" ",""))
        yv = int(y_pos.replace(" ",""))
        if abs(xv) < 50 and abs(yv) < 50:
            print("\n  ★ 两轴都已成功回到机械原点附近！现在可以正常跑轨迹了。")
        else:
            print(f"\n  ! 偏差较大 X={xv} Y={y_pos}，可能需要检查接线或传感器")
    except:
        pass

ser.close()
print("\n串口已关闭。")
