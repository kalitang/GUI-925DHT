"""
无窗口启动器: 找到 pythonw.exe 并在本进程隐藏的控制台中启动主程序。
被 启动.bat / 启动软件.vbs 调用, 本文件自身不显示任何窗口。

python launcher.py
"""
import os
import sys
import subprocess


def find_pythonw():
    """按优先级定位 pythonw.exe (无控制台窗口的解释器)"""
    base = sys.base_prefix
    cands = []

    # 1) 当前解释器同目录
    cands.append(os.path.join(base, "pythonw.exe"))
    # 2) 当前解释器父目录 (虚拟环境)
    cands.append(os.path.join(os.path.dirname(sys.executable), "pythonw.exe"))
    # 3) 常见安装位置
    for ver in ("313", "312", "311", "310", "39"):
        local = os.path.expandvars(
            "%LOCALAPPDATA%\\Programs\\Python\\Python{}\\pythonw.exe".format(ver))
        cands.append(local)
        cands.append(os.path.expandvars(
            "%ProgramFiles%\\Python{}\\pythonw.exe".format(ver)))
    # 4) PATH
    for d in os.environ.get("PATH", "").split(os.pathsep):
        if d:
            cands.append(os.path.join(d, "pythonw.exe"))

    for c in cands:
        if c and os.path.isfile(c):
            return c
    return None


def main():
    folder = os.path.dirname(os.path.abspath(__file__))
    # 主程序: 本目录中非 test 开头的 .py
    target = None
    for name in sorted(os.listdir(folder)):
        if not name.endswith(".py"):
            continue
        if name.startswith("test") or name == "launcher.py":
            continue
        target = os.path.join(folder, name)
        break

    if not target:
        try:
            import tkinter.messagebox as mb
            mb.showerror("启动失败",
                         "未找到主程序文件 (目录中应有非 test 开头的 .py 文件)")
        except Exception:
            pass
        return 1

    pyw = find_pythonw()
    if pyw:
        # CREATE_NO_WINDOW = 0x08000000
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        subprocess.Popen([pyw, target], cwd=folder, creationflags=flags)
    else:
        # 找不到 pythonw: 退回 python.exe 并把输出写到日志
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        log = os.path.join(folder, "logs", "启动输出.txt")
        os.makedirs(os.path.dirname(log), exist_ok=True)
        with open(log, "a", encoding="utf-8") as f:
            f.write("=== 启动 %s ===\n" % target)
        with open(log, "a", encoding="utf-8") as f:
            subprocess.Popen([sys.executable, target], cwd=folder,
                             stdout=f, stderr=f, creationflags=flags)
    return 0


if __name__ == "__main__":
    sys.exit(main())
