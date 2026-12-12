# -*- coding: utf-8 -*-
"""
发布 GitHub Release 并上传构建产物附件。

用法（PowerShell）：
    $env:GH_TOKEN = 'github_pat_...'
    python gh_release.py v1.1.0 "dist\\app.exe" "app.apk"

前置条件：PAT 对目标仓库具备 Contents: Read and write 权限。
脚本是幂等的：同 tag 的 release 已存在则复用并更新标题/正文，
同名附件已存在则跳过；重复运行安全。

用法（Python 内部调用）：
    import gh_release
    gh_release.publish("owner/repo", "v1.1.0", ["dist/app.exe", "app.apk"],
                       title="...", body="...")
"""
import json
import os
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

API = "https://api.github.com"


def _api(token, method, url, payload=None, raw_body=None, content_type=None,
         expect_json=True, timeout=300):
    headers = {
        "Authorization": f"Bearer {token}",
        "User-Agent": "hermes",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    data = None
    if payload is not None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        headers["Content-Type"] = "application/json; charset=utf-8"
    elif raw_body is not None:
        data = raw_body
        headers["Content-Type"] = content_type
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        out = r.read()
        return r.status, (json.loads(out.decode("utf-8")) if expect_json else out)


def publish(repo, tag, assets, title="", body="", token=None):
    """repo: 'owner/name'. assets: list of local file paths."""
    token = token or os.environ["GH_TOKEN"]
    base = f"{API}/repos/{repo}"

    # 1) 复用或创建 release
    _, releases = _api(token, "GET", f"{base}/releases")
    rel = next((r for r in releases if r.get("tag_name") == tag), None)
    if rel is None:
        _, rel = _api(token, "POST", f"{base}/releases", payload={
            "tag_name": tag,
            "target_commitish": "main",
            "name": title or tag,
            "body": body,
            "draft": False,
            "prerelease": False,
        })
        print(f"RELEASE_CREATED id={rel['id']}")
    else:
        _, rel = _api(token, "PATCH", f"{base}/releases/{rel['id']}", payload={
            "name": title or tag,
            "body": body,
            "draft": False,
            "prerelease": False,
        })
        print(f"RELEASE_UPDATED id={rel['id']}")

    # 2) 上传附件
    upload_url = rel["upload_url"].split("{")[0]
    existing = {a["name"] for a in rel.get("assets", [])}
    for path in assets:
        name = os.path.basename(path)
        if name in existing:
            print(f"SKIP (exists) {name}")
            continue
        size = os.path.getsize(path)
        print(f"UPLOAD {name}  {size / 1048576:.1f} MB ...", flush=True)
        t0 = time.time()
        with open(path, "rb") as f:
            data = f.read()
        url = f"{upload_url}?name={urllib.parse.quote(name)}"
        st, _ = _api(token, "POST", url, raw_body=data,
                     content_type="application/octet-stream", expect_json=False)
        print(f"  -> HTTP {st}  {time.time() - t0:.0f}s")

    # 3) 读回校验（201 不等于可下载）
    _, rel = _api(token, "GET", f"{base}/releases/tags/{tag}")
    print("\n=== VERIFY ===")
    print(f"url   : {rel['html_url']}")
    print(f"tag   : {rel['tag_name']}  draft={rel['draft']}  prerelease={rel['prerelease']}")
    print(f"assets: {len(rel['assets'])}")
    for a in rel["assets"]:
        print(f"  - {a['name']}  {a['size'] / 1048576:.1f} MB  {a['browser_download_url']}")
    return rel


def main():
    if len(sys.argv) < 4:
        print(__doc__)
        sys.exit(1)
    repo, tag = sys.argv[1], sys.argv[2]
    title = sys.argv[3]
    body = ""
    if len(sys.argv) > 4 and os.path.isfile(sys.argv[4]):
        body = open(sys.argv[4], encoding="utf-8").read()
        assets = sys.argv[5:]
    else:
        assets = sys.argv[4:]
    publish(repo, tag, assets, title=title, body=body)


if __name__ == "__main__":
    main()
