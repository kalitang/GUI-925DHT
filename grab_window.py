"""抓取指定 exe 的窗口截图 (绕过 cua-driver 的前台限制)"""
import os
import sys
import time
import subprocess
import ctypes
from ctypes import wintypes

user32 = ctypes.windll.user32
gdi32 = ctypes.windll.gdi32
user32.SetProcessDPIAware()

EnumWindowsProc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)


def get_pids(exe_name):
    """获取进程 PID

    注意: tasklist 会把超过 25 字符的映像名截断
          (如 "市政雨污水管网工程量计算软件.exe" → "市政雨污水管网工程量计算")
          所以不能用完整名做 IMAGENAME 过滤, 改用枚举所有进程后前缀匹配。
    """
    pids = set()
    out = subprocess.run(["tasklist", "/FO", "CSV", "/NH"],
                         capture_output=True, text=True, timeout=60).stdout
    key = exe_name.lower()
    for line in out.splitlines():
        parts = [p.strip('"') for p in line.split('","')]
        if len(parts) < 2:
            continue
        name = parts[0].lower()
        # 截断的 tasklist 名也是前缀, 用 startswith 匹配
        if name.startswith(key[:min(len(name), len(key))]) and name[:8] == key[:8]:
            try:
                pids.add(int(parts[1]))
            except ValueError:
                pass
    return pids


def find_window(pids):
    res = []

    def cb(hwnd, lparam):
        wpid = wintypes.DWORD()
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(wpid))
        if wpid.value in pids and user32.IsWindowVisible(hwnd):
            n = user32.GetWindowTextLengthW(hwnd)
            if n > 0:
                buf = ctypes.create_unicode_buffer(n + 1)
                user32.GetWindowTextW(hwnd, buf, n + 1)
                rect = wintypes.RECT()
                user32.GetWindowRect(hwnd, ctypes.byref(rect))
                res.append((hwnd, buf.value,
                            rect.left, rect.top, rect.right, rect.bottom))
        return True

    user32.EnumWindows(EnumWindowsProc(cb), 0)
    return res


def capture(hwnd, left, top, right, bottom, path):
    w, h = right - left, bottom - top
    hdc = user32.GetWindowDC(hwnd)
    mdc = gdi32.CreateCompatibleDC(hdc)
    bmp = gdi32.CreateCompatibleBitmap(hdc, w, h)
    gdi32.SelectObject(mdc, bmp)
    user32.PrintWindow(hwnd, mdc, 2)   # 2 = PW_RENDERFULLCONTENT

    class BITMAPINFOHEADER(ctypes.Structure):
        _fields_ = [("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG),
                    ("biHeight", wintypes.LONG), ("biPlanes", wintypes.WORD),
                    ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
                    ("biSizeImage", wintypes.DWORD), ("biXPelsPerMeter", wintypes.LONG),
                    ("biYPelsPerMeter", wintypes.LONG), ("biClrUsed", wintypes.DWORD),
                    ("biClrImportant", wintypes.DWORD)]

    bi = BITMAPINFOHEADER()
    bi.biSize = ctypes.sizeof(BITMAPINFOHEADER)
    bi.biWidth = w
    bi.biHeight = -h           # 负数 = 自上而下
    bi.biPlanes = 1
    bi.biBitCount = 32
    bi.biCompression = 0

    buf = ctypes.create_string_buffer(w * h * 4)
    gdi32.GetDIBits(mdc, bmp, 0, h, buf, ctypes.byref(bi), 0)

    gdi32.DeleteObject(bmp)
    gdi32.DeleteDC(mdc)
    user32.ReleaseDC(hwnd, hdc)

    # 用 tkinter 存 PNG (PIL 未打包)
    import tkinter as tk
    try:
        from PIL import Image
        img = Image.frombuffer("RGBA", (w, h), buf, "raw", "BGRA", 0, 1)
        img.save(path)
        return True
    except ImportError:
        pass

    # 纯 tkinter: 写 PPM 后用 Edge 转 PNG 太麻烦, 直接写 BMP
    # 改用 ctypes 写 BMP 文件 (简单可靠)
    bmp_path = os.path.splitext(path)[0] + ".bmp"
    with open(bmp_path, "wb") as f:
        off = 14 + 40
        size = w * h * 4
        f.write(b"BM")
        f.write((off + size).to_bytes(4, "little"))
        f.write(b"\0\0\0\0")
        f.write(off.to_bytes(4, "little"))
        f.write((40).to_bytes(4, "little"))
        f.write(w.to_bytes(4, "little"))
        f.write(h.to_bytes(4, "little"))
        f.write((1).to_bytes(2, "little"))
        f.write((32).to_bytes(2, "little"))
        f.write(b"\0" * 24)
        # BMP 自下而上
        row = w * 4
        for y in range(h - 1, -1, -1):
            f.write(buf.raw[y * row:(y + 1) * row])
    print(f"  BMP 已保存: {bmp_path}")
    return True


if __name__ == "__main__":
    exe_name = sys.argv[1] if len(sys.argv) > 1 else "市政雨污水管网工程量计算软件"
    out = sys.argv[2] if len(sys.argv) > 2 else "F:/截图_程序界面.png"

    pids = get_pids(exe_name)
    if not pids:
        print("未找到进程, 先启动程序")
        sys.exit(1)
    print("PIDs:", pids)

    wins = find_window(pids)
    if not wins:
        print("未找到可见窗口")
        sys.exit(1)
    for w in wins:
        print(f"  窗口: {w[1]}  ({w[2]},{w[3]}) - ({w[4]},{w[5]})")
    hwnd, title, l, t, r, b = wins[0]
    capture(hwnd, l, t, r, b, out)
    print("完成")
