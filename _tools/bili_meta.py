# -*- coding: utf-8 -*-
"""Fetch and print bilibili metadata for a list of BVIDs via the public view API."""
import json
import re
import sys
import time
import urllib.request

UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")


def api(bvid):
    url = "https://api.bilibili.com/x/web-interface/view?bvid=" + bvid
    req = urllib.request.Request(url, headers={
        "User-Agent": UA, "Referer": "https://www.bilibili.com/"})
    raw = urllib.request.urlopen(req, timeout=25).read()
    if raw[:2] == b"\x1f\x8b":
        import gzip
        raw = gzip.decompress(raw)
    return json.loads(raw.decode("utf-8"))


def main(bvids, ofile):
    out = []
    for b in bvids:
        try:
            d = api(b)
            v = d.get("data") or {}
            rec = {
                "bvid": b,
                "code": d.get("code"),
                "title": v.get("title"),
                "author": (v.get("owner") or {}).get("name"),
                "duration_s": v.get("duration"),
                "pubdate": time.strftime("%Y-%m-%d", time.localtime(v.get("pubdate", 0))) if v.get("pubdate") else "",
                "view": (v.get("stat") or {}).get("view"),
                "desc": (v.get("desc") or "")[:500],
                "url": "https://www.bilibili.com/video/" + b,
            }
            out.append(rec)
            print(json.dumps(rec, ensure_ascii=False, indent=1))
        except Exception as e:
            print(json.dumps({"bvid": b, "error": repr(e)}, ensure_ascii=False))
        time.sleep(1.2)
    with open(ofile, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main(sys.argv[1].split(","), sys.argv[2])
