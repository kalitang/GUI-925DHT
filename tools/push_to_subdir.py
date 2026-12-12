# -*- coding: utf-8 -*-
"""
把本项目源码推送到现有 GitHub 仓库的子目录 (走 SSH 通道, 不需要 token)

用法:
    python tools/push_to_subdir.py --repo kalitang/GUI-925DHT --subdir GIS-WSG-Quality

原理:
    1. 浅克隆目标仓库到临时目录 (只取最新一次提交)
    2. 把本项目的源码复制到 <临时目录>/<subdir>/
    3. git add + commit + push (SSH-443 通道)

说明:
    - SSH 公钥已注册在账号上, 推送不需要 token
    - 本地仓库的 .git 不会被碰, 临时目录用完即删
"""
import argparse
import os
import shutil
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 不入库的文件 (与 .gitignore 保持一致)
EXCLUDE_NAMES = {".git", "build", "dist", "dist_onedir备份", "__pycache__",
                 "logs", ".pytest_cache"}
EXCLUDE_SUFFIX = (".pyc", ".pyo", ".exe", ".log")
# .gitignore 里已忽略, 但复制时也要跳过
EXCLUDE_FILES = {"市政雨污水管网工程量计算软件.spec"}


def run(args, cwd=None, timeout=1800):
    r = subprocess.run(args, cwd=cwd, capture_output=True,
                       text=True, timeout=timeout, encoding="utf-8",
                       errors="replace")
    return r.returncode, r.stdout, r.stderr


def copy_src(src, dst):
    """复制源码到目标子目录, 跳过排除项"""
    os.makedirs(dst, exist_ok=True)
    copied = 0
    for item in os.listdir(src):
        if item in EXCLUDE_NAMES or item in EXCLUDE_FILES:
            continue
        s = os.path.join(src, item)
        d = os.path.join(dst, item)
        if os.path.isdir(s):
            # 递归但要跳过 .git 里的子目录
            for sub in os.listdir(s):
                if sub in EXCLUDE_NAMES:
                    continue
                ss = os.path.join(s, sub)
                dd = os.path.join(d, sub)
                if os.path.isdir(ss):
                    shutil.copytree(ss, dd, dirs_exist_ok=True,
                                    ignore=shutil.ignore_patterns(
                                        *EXCLUDE_NAMES, "*.pyc", "*.pyo"))
                    copied += 1
                else:
                    if not ss.endswith(EXCLUDE_SUFFIX):
                        shutil.copy2(ss, dd)
                        copied += 1
        else:
            if item.endswith(EXCLUDE_SUFFIX):
                continue
            shutil.copy2(s, d)
            copied += 1
    return copied


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default="kalitang/GUI-925DHT")
    ap.add_argument("--subdir", default="GIS-WSG-Quality")
    ap.add_argument("--branch", default="main")
    ap.add_argument("--message", default=None)
    args = ap.parse_args()

    remote = f"ssh://git@ssh.github.com:443/{args.repo}.git"

    print("=" * 64)
    print(f" 推送源码到 {args.repo} 的子目录 {args.subdir}/")
    print("=" * 64)

    tmp = tempfile.mkdtemp(prefix="ghpush_")
    try:
        # ---------- 1. 浅克隆 ----------
        print(f"[1/4] 浅克隆 {remote} ...")
        rc, out, err = run(["git", "clone", "--depth", "1", "--branch",
                            args.branch, remote, tmp], timeout=1800)
        if rc != 0:
            print(f"[失败] 克隆失败:\n{err}")
            return 1
        print("      克隆完成")

        # ---------- 2. 复制源码 ----------
        print("[2/4] 复制源码到子目录 ...")
        dst = os.path.join(tmp, *args.subdir.split("/"))
        n = copy_src(HERE, dst)
        print(f"      复制 {n} 个条目")

        # ---------- 3. 提交 ----------
        print("[3/4] 提交 ...")
        rc, out, err = run(["git", "add", "-A", args.subdir], cwd=tmp)
        if rc != 0:
            print(f"[失败] git add 失败:\n{err}")
            return 1

        # 看有没有实际变更
        rc, out, err = run(["git", "status", "--short"], cwd=tmp)
        if not out.strip():
            print("      无变更 (远端已是最新)")
            print("\n完成 ✓")
            return 0

        msg = args.message or (
            f"feat: 新增 {args.subdir} —— 市政雨污水管网施工及工程量自动计算软件\n\n"
            "管段/检查井工程量自动计算 + 概算造价 (海南省市政口径)\n\n"
            "- 沟槽土方挖填、管材节数、包封、垫层、井体装配全口径工程量\n"
            "- 实时联动: 双击表格行编辑即自动重算\n"
            "- 概算造价: 人工机械费 + 辅材费 (主材甲方提供不计费)\n"
            "- 导出 6 种报表: 汇总表/检查井明细/材料清单/计算书/概算造价表/原始数据\n"
            "- 10 套测试共 282 项全部通过\n"
            "- 打包: PyInstaller 单文件版 (--onefile --windowed)")

        rc, out, err = run(["git", "commit", "-m", msg], cwd=tmp)
        if rc != 0:
            print(f"[失败] 提交失败:\n{err}")
            return 1
        print(f"      {out.strip().splitlines()[0]}")

        # ---------- 4. 推送 ----------
        print("[4/4] 推送到远端 (SSH-443) ...")
        rc, out, err = run(["git", "push", "origin", args.branch], cwd=tmp,
                           timeout=3600)
        if rc != 0:
            print(f"[失败] 推送失败:\n{err}")
            return 1
        print("      推送成功")

    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    url = f"https://github.com/{args.repo}/tree/{args.branch}/{args.subdir}"
    print("\n" + "=" * 64)
    print(f" 完成 ✓  {url}")
    print("=" * 64)
    return 0


if __name__ == "__main__":
    sys.exit(main())
