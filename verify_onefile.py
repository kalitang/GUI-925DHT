"""
单文件 exe 验证脚本
验证项:
  1. 文件存在且为单个 exe (无附属目录)
  2. --selftest 通过 (计算引擎 + 导出 + 概算 + 项目存取)
  3. GUI 窗口真实显示 (通过 Win32 API 检查窗口可见性)
  4. logs 落在 exe 所在目录 (不是临时解包目录)
"""
import os
import sys
import time
import subprocess
import ctypes
from ctypes import wintypes

PASS = []
FAIL = []


def check(name, got, exp):
    ok = got == exp
    (PASS if ok else FAIL).append((name, got, exp))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: got={got} exp={exp}")


def check_true(name, cond, extra=""):
    ok = bool(cond)
    (PASS if ok else FAIL).append((name, cond, True))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: {extra}")


EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)


def find_visible_windows(pid):
    """找出属于 pid 的可见顶层窗口"""
    user32 = ctypes.windll.user32
    found = []

    def callback(hwnd, lparam):
        wpid = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(wpid))
        if wpid.value == pid and user32.IsWindowVisible(hwnd):
            n = user32.GetWindowTextLengthW(hwnd)
            if n > 0:
                buf = ctypes.create_unicode_buffer(n + 1)
                user32.GetWindowTextW(hwnd, buf, n + 1)
                found.append((hwnd, buf.value))
        return True

    user32.EnumWindows(EnumWindowsProc(callback), 0)
    return found


def find_visible_windows_for_exe(exe_basename):
    """找出所有属于该 exe 名称的可见顶层窗口

    注意: onefile 模式下父进程会退出, 由子进程跑 GUI,
          所以不能只盯启动时的那个 PID。
    """
    user32 = ctypes.windll.user32
    found = []
    pids = set()

    # 先收集所有同名进程的 PID
    try:
        import psutil
    except ImportError:
        psutil = None

    if psutil:
        for p in psutil.process_iter(["pid", "name"]):
            try:
                if p.info["name"] and exe_basename in p.info["name"]:
                    pids.add(p.info["pid"])
            except Exception:
                pass
    else:
        # 无 psutil: 用 tasklist
        try:
            out = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {exe_basename}.exe"],
                                 capture_output=True, text=True, timeout=30).stdout
            for line in out.splitlines():
                parts = line.split()
                if len(parts) >= 2 and parts[0].lower() == exe_basename.lower():
                    try:
                        pids.add(int(parts[1]))
                    except ValueError:
                        pass
        except Exception:
            pass

    def callback(hwnd, lparam):
        wpid = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(wpid))
        if wpid.value in pids and user32.IsWindowVisible(hwnd):
            n = user32.GetWindowTextLengthW(hwnd)
            if n > 0:
                buf = ctypes.create_unicode_buffer(n + 1)
                user32.GetWindowTextW(hwnd, buf, n + 1)
                found.append((hwnd, buf.value, wpid.value))
        return True

    user32.EnumWindows(EnumWindowsProc(callback), 0)
    return found


def main():
    exe_path = sys.argv[1] if len(sys.argv) > 1 else \
        r"F:\户表\户表\唐长江\雨污水管网计算器\dist\市政雨污水管网工程量计算软件.exe"

    exe_dir = os.path.dirname(os.path.abspath(exe_path))

    print("=" * 64)
    print("单文件 exe 验证")
    print("=" * 64)
    print(f"目标: {exe_path}\n")

    # ---------- 1. 文件检查 ----------
    check_true("exe 存在", os.path.isfile(exe_path), exe_path)
    size_mb = os.path.getsize(exe_path) / 1024 / 1024
    check_true("exe 体积合理 (>8MB)", size_mb > 8, f"{size_mb:.1f} MB")

    # 单文件特征: exe 所在目录不应该有 _internal
    check_true("单文件特征 (无 _internal 目录)",
               not os.path.isdir(os.path.join(exe_dir, "_internal")))

    # ---------- 2. --selftest ----------
    print("\n--- 运行 --selftest ---")
    r = subprocess.run([exe_path, "--selftest"], capture_output=True, timeout=180)
    log = os.path.join(exe_dir, "logs", "自检结果.txt")
    selftest_ok = False
    content = ""
    if os.path.isfile(log):
        content = open(log, "r", encoding="utf-8-sig").read()
        selftest_ok = "SELFTEST_PASSED" in content
        print(content)
    else:
        print(f"!! 未找到自检日志: {log}")
    check_true("selftest 通过", selftest_ok, "SELFTEST_PASSED")
    check_true("selftest 含概算检查", "概算造价" in content, "")

    # ---------- 3. logs 落盘位置 ----------
    check_true("logs 落在 exe 同级目录 (非临时解包目录)",
               os.path.isdir(os.path.join(exe_dir, "logs")),
               os.path.join(exe_dir, "logs"))

    # ---------- 4. GUI 窗口显示 ----------
    print("\n--- 启动 GUI 检查窗口显示 ---")
    exe_name = os.path.splitext(os.path.basename(exe_path))[0]
    proc = subprocess.Popen([exe_path])
    windows = []
    # onefile 首次运行需解包, 最多等 60 秒
    for _ in range(60):
        time.sleep(1)
        windows = find_visible_windows_for_exe(exe_name)
        if windows:
            break

    if windows:
        titles = [t for _, t, _ in windows]
        check_true("GUI 窗口可见", True, f"标题: {titles}")
        # 窗口应该有合理尺寸 (不是 0x0 的隐形窗口)
        user32 = ctypes.windll.user32
        big_enough = False
        for hwnd, title, _ in windows:
            rect = wintypes.RECT()
            user32.GetWindowRect(hwnd, ctypes.byref(rect))
            w = rect.right - rect.left
            h = rect.bottom - rect.top
            print(f"    窗口 '{title}' 尺寸: {w}x{h}")
            if w > 500 and h > 400:
                big_enough = True
        check_true("窗口尺寸正常 (>500x400)", big_enough, "")
    else:
        check_true("GUI 窗口可见", False, "未找到可见窗口")

    # 关闭所有该 exe 的进程
    subprocess.run(["taskkill", "/F", "/IM", f"{exe_name}.exe"],
                   capture_output=True, timeout=30)
    try:
        proc.wait(timeout=10)
    except Exception:
        pass

    # ---------- 汇总 ----------
    print("\n" + "=" * 64)
    print(f"通过 {len(PASS)} 项, 失败 {len(FAIL)} 项")
    if FAIL:
        print("失败明细:")
        for n, g, e in FAIL:
            print(f"  - {n}: got={g} exp={e}")
        sys.exit(1)
    print("单文件 exe 验证全部通过 ✓")


if __name__ == "__main__":
    main()
