# -*- coding: utf-8 -*-
"""
一键发布到 GitHub: 创建仓库 -> 推送源码 -> 创建 Release 并上传单文件 exe

用法:
    $env:GH_TOKEN = 'github_pat_...'
    python tools/publish.py                       # 默认仓库名/标签
    python tools/publish.py --repo MyRepo        # 自定义仓库名
    python tools/publish.py --tag v1.0.0          # 自定义标签
    python tools/publish.py --skip-release        # 只建仓库+推代码, 不传 exe

前置条件:
    - token 需有 Administration: Read and write (建仓库)
      + Contents: Read and write (推代码/建 Release)
    - git 远程已指向 ssh://git@ssh.github.com:443/<owner>/<repo>.git

说明:
    源码通过 SSH 推送 (已注册的公钥), 不消耗 token 权限;
    token 只用于 REST API 的建仓库和 Release 上传。
"""
import argparse
import json
import os
import subprocess
import sys
import urllib.error
import urllib.request

OWNER = "kalitang"
DEFAULT_REPO = "GUI-925DHT"
DEFAULT_SUBDIR = "GIS-WSG-Quality"   # 源码放在仓库的哪个子目录
DEFAULT_TAG = "v1.0.0"
API = "https://api.github.com"


def api(method, path, token, payload=None, raw=False):
    url = path if path.startswith("http") else API + path
    headers = {
        "Authorization": f"Bearer {token}",
        "User-Agent": "hermes-publish",
        "Accept": "application/vnd.github+json",
    }
    data = None
    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            body = r.read()
            return r.status, (body if raw else json.loads(body or b"{}"))
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", "replace")
        try:
            body = json.loads(body)
        except Exception:
            pass
        return e.code, body
    except urllib.error.URLError as e:
        return 0, str(e)


def git(*args, cwd=None):
    r = subprocess.run(["git"] + list(args), cwd=cwd,
                       capture_output=True, text=True, timeout=300)
    return r.returncode, r.stdout, r.stderr


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo", default=DEFAULT_REPO)
    ap.add_argument("--tag", default=DEFAULT_TAG)
    ap.add_argument("--skip-release", action="store_true")
    ap.add_argument("--desc", default="")
    args = ap.parse_args()

    token = os.environ.get("GH_TOKEN") or os.environ.get("GITHUB_TOKEN")
    if not token:
        print("[错误] 请先设置 token:  $env:GH_TOKEN = 'github_pat_...'")
        sys.exit(1)

    repo_full = f"{OWNER}/{args.repo}"
    print("=" * 64)
    print(f" 发布目标: {repo_full}    标签: {args.tag}")
    print("=" * 64)

    # ---------- 1. 确认 token 可用 ----------
    st, body = api("GET", "/user", token)
    if st != 200:
        print(f"[失败] token 无效 (HTTP {st}): {body}")
        print("       请检查 token 是否过期/被撤销")
        sys.exit(1)
    login = body.get("login")
    print(f"[OK] token 有效, 账号: {login}")

    # ---------- 2. 创建仓库 (如不存在) ----------
    st, body = api("GET", f"/repos/{repo_full}", token)
    if st == 200:
        print(f"[OK] 仓库已存在: {repo_full} (private={body.get('private')})")
    else:
        st, body = api("POST", "/user/repos", token, {
            "name": args.repo,
            "description": args.desc or "市政雨污水管网施工及工程量自动计算软件",
            "private": False,
            "auto_init": False,
        })
        if st not in (200, 201):
            print(f"[失败] 创建仓库失败 (HTTP {st}): {body}")
            print("       token 需要 Administration: Read and write")
            sys.exit(1)
        print(f"[OK] 仓库已创建: {repo_full}")

    # ---------- 3. 设置 SSH 远程并推送 ----------
    remote = f"ssh://git@ssh.github.com:443/{OWNER}/{args.repo}.git"
    _, _, _ = git("remote", "remove", "origin")
    rc, _, err = git("remote", "add", "origin", remote)
    if rc != 0:
        print(f"[失败] 添加远程失败: {err}")
        sys.exit(1)
    print(f"[OK] 远程: {remote}")

    rc, out, err = git("push", "-u", "origin", "main")
    if rc != 0:
        print(f"[失败] 推送失败:\n{err}")
        sys.exit(1)
    print("[OK] 源码已推送 (branch: main)")

    # ---------- 4. 打标签并推送 ----------
    rc, _, _ = git("tag", "-a", args.tag, "-m", f"{args.tag} release")
    if rc != 0:
        # 标签已存在, 删掉重建
        git("tag", "-d", args.tag)
        git("tag", "-a", args.tag, "-m", f"{args.tag} release")
    rc, _, err = git("push", "origin", args.tag)
    if rc != 0:
        print(f"[警告] 标签推送失败: {err}")
    else:
        print(f"[OK] 标签已推送: {args.tag}")

    # ---------- 5. 创建 Release 并上传 exe ----------
    if args.skip_release:
        print("[跳过] Release (--skip-release)")
        return 0

    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    exe = os.path.join(here, "dist", "市政雨污水管网工程量计算软件.exe")
    if not os.path.isfile(exe):
        print(f"[跳过] 未找到 exe: {exe}")
        return 0

    body_md = f"""## 市政雨污水管网施工及工程量自动计算软件 {args.tag}

单文件 exe, 双击即用, 无需安装 Python。

### 下载
| 文件 | 说明 |
|---|---|
| `市政雨污水管网工程量计算软件.exe` | 单文件免安装版 ({os.path.getsize(exe)/1024/1024:.1f} MB) |

### 功能
- 管段/检查井录入, 双击表格行实时联动重算
- 沟槽土方挖填、管材节数、包封、垫层、井体装配全口径工程量
- 钢筋/爬梯/抹灰面积/材料用量换算
- 概算造价 (人工+机械费 + 辅材费, 主材甲方提供不计费)
- 导出: 工程量汇总表 / 检查井明细 / 材料清单 / 计算书 / 概算造价表 / 原始数据

### 计算口径 (海南省)
- 沟槽底宽 = 管道外部两侧各外扩 350mm (默认 1660mm, 可手改)
- 管段外部直径 = 公称直径 + 壁厚x2
- 包封仅施做管段顶部 (矩形截面), 侧边至沟槽边为原槽浇筑
- 放坡: 深度<=1.2m 不放坡, >1.2m 按 1、2类土 K=0.50
- 井深 = 完成面标高 - 开挖底标高 + 0.200
- 爬梯间距 45cm: N = ceil(井深 / 0.45)

---

(c) 2026 唐长江 · 五指山市
"""

    st, rel = api("GET", f"/repos/{repo_full}/releases/tags/{args.tag}", token)
    if st != 200:
        st, rel = api("POST", f"/repos/{repo_full}/releases", token, {
            "tag_name": args.tag,
            "name": f"市政雨污水管网工程量计算软件 {args.tag}",
            "body": body_md,
            "draft": False,
            "prerelease": False,
        })
        if st not in (200, 201):
            print(f"[失败] 创建 Release 失败 (HTTP {st}): {body if False else rel}")
            sys.exit(1)
        print(f"[OK] Release 已创建: {rel.get('html_url')}")

    # 上传资产
    upload_url = rel.get("upload_url", "").split("{")[0]
    fname = os.path.basename(exe)
    existing = {a["name"] for a in rel.get("assets", [])}
    if fname in existing:
        print(f"[跳过] 资产已存在: {fname}")
    else:
        boundary = "----HermesBoundary" + "x" * 16
        ctype = "application/octet-stream"
        with open(exe, "rb") as f:
            payload = b"".join([
                f"--{boundary}\r\n".encode(),
                f'Content-Disposition: form-data; name="name"; filename="{fname}"\r\n'.encode(),
                f"Content-Type: {ctype}\r\n\r\n".encode(),
                f.read(),
                f"\r\n--{boundary}--\r\n".encode(),
            ])
        headers = {
            "Authorization": f"Bearer {token}",
            "User-Agent": "hermes-publish",
            "Content-Type": f"multipart/form-data; boundary={boundary}",
            "Content-Length": str(len(payload)),
        }
        req = urllib.request.Request(
            upload_url, data=payload, headers=headers, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=600) as r:
                print(f"[OK] 资产上传成功: {fname} (HTTP {r.status})")
        except urllib.error.HTTPError as e:
            print(f"[失败] 上传失败 (HTTP {e.code}): {e.read().decode('utf-8','replace')[:300]}")
            sys.exit(1)

    # ---------- 6. 回读验证 ----------
    st, rel = api("GET", f"/repos/{repo_full}/releases/tags/{args.tag}", token)
    ok = st == 200 and any(a["name"] == fname and a["size"] > 0 for a in rel.get("assets", []))
    print("\n" + "=" * 64)
    if st == 200:
        print(f"Release: {rel.get('html_url')}")
        for a in rel.get("assets", []):
            print(f"  资产: {a['name']}  {a['size']/1024/1024:.1f} MB")
            print(f"  下载: {a['browser_download_url']}")
    st2, rp = api("GET", f"/repos/{repo_full}", token)
    if st2 == 200:
        print(f"仓库: {rp['html_url']}  private={rp['private']}")
    print("=" * 64)
    print("发布完成 ✓" if ok else "资产验证失败, 请手动检查")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
