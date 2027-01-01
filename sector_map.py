"""8개 관심 업종 → 종목 매핑 (네이버 금융 테마). docs/sector_map.json 을 7일마다 다시 만든다.

한 테마라도 받지 못하면 기존 파일을 그대로 쓴다(일부만 빠진 매핑으로 바꾸지 않는다).
"""
import json
import os
import re
import time
import urllib.request
from datetime import datetime

# 업종 → 네이버 테마 번호 (2027-01-01 테마 목록에서 이름을 보고 고름)
THEMES = {
    "반도체": [155, 12, 14, 307, 536, 533, 547, 608, 557],
    "로봇": [505, 587],
    "에너지": [205, 191, 188, 386, 329, 123, 229, 178],
    "보안": [55, 234],
    "양자": [426],
    "이차전지": [64],
    "바이오": [241, 376, 540, 172],
    "AI·SW": [529, 276, 545, 543, 576],
}
NAMES = list(THEMES)
MAX_AGE_D = 7
CODE = re.compile(r"[0-9][0-9A-Z]{5}")


def _fetch(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=15) as r:
        return json.loads(r.read())


def build(fetch=_fetch, pause=0.0):
    out = {}
    for i, name in enumerate(NAMES):
        for no in THEMES[name]:
            got = 0
            for page in range(1, 6):
                rows = fetch(f"https://m.stock.naver.com/api/stocks/theme/{no}?page={page}&pageSize=100").get("stocks") or []
                for r in rows:
                    code = str(r.get("itemCode") or "")
                    if CODE.fullmatch(code) and i not in out.setdefault(code, []):
                        out[code].append(i)
                got += len(rows)
                time.sleep(pause)
                if len(rows) < 100:
                    break
            if not got:
                raise ValueError(f"테마 {no}({name}) 종목 없음")
    return out


def load(path, now, fetch=_fetch, pause=0.0):
    old = None
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            old = json.load(f)
        if (now.date() - datetime.strptime(old["generated_at"][:10], "%Y-%m-%d").date()).days < MAX_AGE_D and old["names"] == NAMES:
            return old
    try:
        new = {"generated_at": now.strftime("%Y-%m-%d %H:%M:%S KST"), "names": NAMES, "map": build(fetch, pause)}
    except Exception as e:
        print(f"[sector_map] 갱신 실패, 기존 값 사용: {type(e).__name__}: {e}")
        return old or {"names": NAMES, "map": {}}
    with open(path, "w", encoding="utf-8") as f:
        json.dump(new, f, ensure_ascii=False, separators=(",", ":"))
    return new
