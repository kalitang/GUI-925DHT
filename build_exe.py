"""
PyInstaller 打包脚本: 生成单个可执行 exe (单文件版)

用法:
    python build_exe.py            # 单文件版 (默认, 便于复制到其他 PC)
    python build_exe.py --onedir   # 目录版 (启动更快)

产物 (单文件版):
    dist/市政雨污水管网工程量计算软件.exe   (单文件, 免安装, 双击即用)
"""
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
MAIN = os.path.join(HERE, "雨污水管网工程量计算.py")
NAME = "市政雨污水管网工程量计算软件"
ICON = os.path.join(HERE, "app.ico")

DIST = os.path.join(HERE, "dist")
BUILD = os.path.join(HERE, "build")

# 单文件模式: 只需复制 1 个 exe 到任何 Windows PC 即可运行
ONEFILE = "--onedir" not in sys.argv


def clean():
    for d in (DIST, BUILD):
        if os.path.isdir(d):
            shutil.rmtree(d, ignore_errors=True)
    spec = os.path.join(HERE, f"{NAME}.spec")
    if os.path.isfile(spec):
        os.remove(spec)


def build():
    # 单文件模式 (onefile): 只需复制 1 个 exe 到任何 Windows PC, 双击即用
    # 目录模式 (onedir): 启动更快, 但需复制整个文件夹
    mode = "--onefile" if ONEFILE else "--onedir"
    cmd = [
        sys.executable, "-m", "PyInstaller",
        mode,                      # 单文件 / 目录
        "--windowed",               # 无控制台窗口 (等价 --noconsole)
        "--clean",
        "--name", NAME,
        "--distpath", DIST,
        "--workpath", BUILD,
        "--specpath", HERE,
    ]
    if ONEFILE:
        # 运行时临时解包到 %TEMP%, 需要 --noconfirm 避免交互提示
        cmd += ["--noconfirm"]
        # 排除不需要的库, 减小单文件体积
        # 注意: 不能排除 distutils / lib2to3 / unittest,
        #       PyInstaller 内置 hook 会与之冲突报 "already imported as ExcludedModule"
        for junk in ("pytest", "setuptools", "pip", "pydoc_data"):
            cmd += ["--exclude-module", junk]

    # 图标 (可选)
    if os.path.isfile(ICON):
        cmd += ["--icon", ICON]

    # 收集依赖
    cmd += ["--hidden-import", "openpyxl"]
    cmd += ["--hidden-import", "openpyxl.cell._writer"]
    cmd += ["--hidden-import", "openpyxl.cell._reader"]
    cmd += ["--hidden-import", "tkinter"]
    cmd += ["--hidden-import", "tkinter.ttk"]
    cmd += ["--hidden-import", "tkinter.filedialog"]
    cmd += ["--hidden-import", "tkinter.messagebox"]
    cmd += ["--hidden-import", "tkinter.font"]
    cmd += ["--hidden-import", "tkinter.constants"]

    # 排除无用模块, 减小体积
    for junk in ("matplotlib", "numpy", "pandas", "scipy", "PIL",
                 "PyQt5", "PySide2", "pytest", "setuptools", "pip"):
        cmd += ["--exclude-module", junk]

    cmd.append(MAIN)

    print("=" * 70)
    print(" 打包命令:")
    print(" " + " ".join(cmd))
    print("=" * 70)

    r = subprocess.run(cmd, cwd=HERE)
    if r.returncode != 0:
        print("\n[失败] PyInstaller 返回码", r.returncode)
        return r.returncode

    if ONEFILE:
        exe = os.path.join(DIST, NAME + ".exe")
        if os.path.isfile(exe):
            size_mb = os.path.getsize(exe) / 1024 / 1024
            print("\n" + "=" * 70)
            print(f"[成功] 单文件版: {exe}")
            print(f"       exe体积: {size_mb:.1f} MB")
            print("       ✓ 只需复制这一个 exe 到任何 Windows PC, 双击即用")
            print("       ✓ 无需安装 Python / 无需配置环境")
            print("       ✓ 首次运行会自动解包到系统临时目录, 稍等 3-5 秒")
            print("=" * 70)
            return 0
        print("\n[失败] 未找到产物:", exe)
        return 1

    exe = os.path.join(DIST, NAME, NAME + ".exe")
    if os.path.isfile(exe):
        size_mb = os.path.getsize(exe) / 1024 / 1024
        # 统计整个目录体积
        total = 0
        for root, dirs, files in os.walk(os.path.join(DIST, NAME)):
            for f in files:
                fp = os.path.join(root, f)
                try:
                    total += os.path.getsize(fp)
                except OSError:
                    pass
        print("\n" + "=" * 70)
        print(f"[成功] 生成目录: {os.path.join(DIST, NAME)}")
        print(f"       主程序: {exe}")
        print(f"       exe体积: {size_mb:.1f} MB   整包: {total/1024/1024:.1f} MB")
        print("       复制整个文件夹到目标 PC, 双击即可运行, 无需安装 Python")
        print("=" * 70)
        return 0

    print("\n[失败] 未找到产物:", exe)
    return 1


if __name__ == "__main__":
    clean()
    sys.exit(build())
