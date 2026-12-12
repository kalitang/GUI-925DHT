# -*- coding: utf-8 -*-
"""探测 PAT 对目标仓库的真实写权限。

用法：
    $env:GH_TOKEN = 'github_pat_...'
    python probe_perm.py kalitang/GUI-925DHT

输出逐项结果：哪一项需要哪个 scope、当前是否具备。
判定规则：GET /user 通过但所有 POST 都是 403 → token 是只读的。

注意：写探针（POST git/refs / POST releases）若遇到真的有写权限的
token，会真的创建一个名为 probe-perm-delete-me 的 tag 和一个名为
probe 的 release。跑完请清理：
    DELETE /repos/<o>/<r>/git/refs/tags/probe-perm-delete-me
    DELETE /repos/<o>/<r>/releases/<id>
只想做只读检查时设 PROBE_WRITE=0。
"""
import json
import os
import sys
import urllib.error
import urllib.request

TOKEN = os.environ["GH_TOKEN"]
REPO = sys.argv[1] if len(sys.argv) > 1 else "owner/repo"
API = "https://api.github.com"

H = {
    "Authorization": f"Bearer {TOKEN}",
    "User-Agent": "hermes",
    "Accept": "application/vnd.github+json",
}


def probe(label, method, url, payload=None):
    headers = dict(H)
    data = None
    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
        headers["Content-Type"] = "application/json"
    try:
        with urllib.request.urlopen(
                urllib.request.Request(url, data=data, headers=headers, method=method),
                timeout=30) as r:
            print(f"{label:34s} -> {r.status} OK")
            return r.status, r.read()
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", "replace")
        try:
            msg = json.loads(raw).get("message", "")
        except Exception:
            msg = raw[:120]
        print(f"{label:34s} -> {e.code} {msg}")
        return e.code, raw.encode()


base = f"{API}/repos/{REPO}"

print(f"repo = {REPO}\n")
probe("GET /user  (token 有效性)", "GET", f"{API}/user")
probe("GET /user/keys  (SSH key 权限)", "GET", f"{API}/user/keys")
probe("GET tags  (读)", "GET", f"{base}/tags")
probe("GET releases  (读)", "GET", f"{base}/releases")

# 写探针：若 token 真的有写权限，这两个调用会成功并留下痕迹。
# 探针创建的 tag 名是 probe-perm-delete-me，release 名是 probe。
if os.environ.get("PROBE_WRITE", "1") != "0":
    probe("POST git/refs  (需 Contents:write)", "POST", f"{base}/git/refs",
          {"ref": "refs/tags/probe-perm-delete-me", "sha": "HEAD"})
    probe("POST releases  (需 Contents:write)", "POST", f"{base}/releases",
          {"tag_name": "probe-perm-delete-me", "name": "probe", "body": "x"})
else:
    print("写探针已跳过 (PROBE_WRITE=0)")

print("""
判定：
  - GET /user 200 + 所有 POST 403 "Resource not accessible by personal
    access token"  =>  token 只读。需要加 Repository permissions ->
    Contents: Read and write。
  - git push (SSH) 成功  =>  源码可用 SSH 通道推送，不受 PAT scope 限制。
  - POST git/refs 403 但 git push origin <tag> 成功  =>  tag 仍可通过
    SSH 推送预建，release 创建页会预选中该 tag。
""")
