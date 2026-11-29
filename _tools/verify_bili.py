# -*- coding: utf-8 -*-
"""Verify bilibili video URLs: fetch page, extract title/author/duration/desc/pubdate/views."""
import json
import re
import sys
import urllib.request

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")


def fetch(url):
    req = urllib.request.Request(url, headers={
        "User-Agent": UA,
        "Accept-Language": "zh-CN,zh;q=0.9",
        "Referer": "https://www.bilibili.com/",
    })
    with urllib.request.urlopen(req, timeout=30) as r:
        raw = r.read()
        enc = (r.headers.get("Content-Encoding") or "").lower()
    if enc == "gzip" or raw[:2] == b"\x1f\x8b":
        import gzip
        raw = gzip.decompress(raw)
    elif enc == "deflate":
        import zlib
        raw = zlib.decompress(raw, -zlib.MAX_WBITS)
    return raw.decode("utf-8", "ignore")


def field(state, key, default=""):
    m = re.search(r'"%s":("(?:[^"\\]|\\.)*"|\d+)' % key, state)
    if not m:
        return default
    v = m.group(1)
    if v.startswith('"'):
        try:
            return json.loads(v)
        except Exception:
            return v.strip('"')
    return v


def verify(url):
    page = fetch(url)
    t = re.search(r"<title>(.*?)</title>", page, re.S)
    state = ""
    m = re.search(r"window\.__INITIAL_STATE__\s*=\s*(\{.*?\});\(function", page, re.S)
    if m:
        state = m.group(1)
    return {
        "url": url,
        "page_title": t.group(1).strip() if t else "",
        "title": field(state, "title"),
        "desc": field(state, "desc")[:400],
        "author": field(state, "name"),
        "duration": field(state, "duration"),
        "pubdate": field(state, "pubdate"),
        "view": field(state, "view"),
        "ok": bool(t),
    }


if __name__ == "__main__":
    urls = json.load(open(sys.argv[1], encoding="utf-8-sig"))
    res = []
    for u in urls:
        try:
            res.append(verify(u))
        except Exception as e:
            res.append({"url": u, "error": repr(e)})
    json.dump(res, open(sys.argv[2], "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    for r in res:
        print(json.dumps(r, ensure_ascii=False))
