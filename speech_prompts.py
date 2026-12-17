"""주요 인사 발언 — claude -p 프롬프트·JSON 스키마·드라이런 고정 응답.

기사 텍스트는 항상 <data> 블록 안의 JSON으로만 넣는다. JSON 안의 '<'는 \\u003c로 바꿔
기사 제목이 </data>를 흉내 내 블록 밖으로 나가지 못하게 한다.
"""
import json
import re

from core.claude_cli import SYSTEM_GUARD

_STR_ARR = {"type": "array", "items": {"type": "string"}}

CLASSIFY_SCHEMA = {
    "type": "object", "required": ["results"],
    "properties": {"results": {"type": "array", "items": {
        "type": "object",
        "required": ["key", "relevant", "market_moving", "topics", "confidence", "same_as_recent"],
        "properties": {"key": {"type": "string"}, "relevant": {"type": "boolean"},
                       "market_moving": {"type": "boolean"}, "topics": _STR_ARR,
                       "confidence": {"type": "number"}, "same_as_recent": {"type": "boolean"}}}}},
}

CARD_SCHEMA = {
    "type": "object",
    "required": ["headline", "summary", "key_numbers", "checkpoints", "themes", "tickers"],
    "properties": {"headline": {"type": "string"}, "summary": _STR_ARR, "key_numbers": _STR_ARR,
                   "checkpoints": _STR_ARR, "themes": _STR_ARR, "tickers": _STR_ARR},
}

DIGEST_SCHEMA = {
    "type": "object", "required": ["sections", "checkpoints"],
    "properties": {"sections": {"type": "array", "items": {
        "type": "object", "required": ["speaker", "lines"],
        "properties": {"speaker": {"type": "string"}, "lines": _STR_ARR}}},
        "checkpoints": _STR_ARR},
}

SYSTEM = SYSTEM_GUARD + "\n너는 금융 뉴스 편집자다. 한국어로 간결하게 쓴다."

CLASSIFY_TASK = """<data> 안의 events는 주요 인사 관련 뉴스 사건 목록이다. 사건마다 판정하라.
- relevant: speaker 본인의 실제 발언·결정·공식 행보인가 (단순 언급·일정 공지·가십이면 false)
  기사의 주체가 다른 인물·기관이면(예: ECB·BOJ 기사에 Fed가 비교로만 언급) relevant=false, market_moving=false
- market_moving: 금리·관세·제재·환율·재정·반도체 수출통제·전쟁·휴전·정상회담 합의처럼 시장을 움직일 내용인가
- topics: 주제 키워드(한국어, 최대 4개)
- confidence: market_moving 판정의 확신도 0~1
- same_as_recent: recent_sent에 있는 같은 speaker의 이미 보낸 헤드라인과 같은 발언·사건이면 true
results에는 사건마다 key를 입력 그대로 넣는다."""

CARD_TASK = """<data>의 titles·desc만 근거로 한국어 카드를 써라.
- headline: 40자 이내
- summary: 3~4줄, 줄마다 80자 이내
- key_numbers: 원문에 있는 숫자만 단위와 함께 (없으면 빈 배열)
- checkpoints: 앞으로 확인할 일정·변수 2~3개
- themes: 관련 투자 테마 2~4개
- tickers: 관련 한국·미국 종목·ETF 2~5개
원문에 없는 숫자·날짜를 만들지 마라. 원문 문장을 길게 옮기지 마라."""

DIGEST_TASK = """<data>의 speakers는 직전 정리본 이후 인물별 사건 목록이다.
- sections: 인물마다 {speaker: 입력의 speaker 그대로, lines: 2~3줄 요약}
- checkpoints: 오늘의 체크포인트 3~5개
원문에 없는 숫자·날짜를 만들지 마라."""


def build_prompt(task: str, data: dict) -> str:
    payload = json.dumps(data, ensure_ascii=False).replace("<", "\\u003c").replace(">", "\\u003e")
    return f"{task}\n\n<data>\n{payload}\n</data>"


def extract_data(prompt: str) -> dict:
    m = re.search(r"<data>\n(.*)\n</data>", prompt, re.S)
    return json.loads(m.group(1)) if m else {}


def dry_llm(prompt: str, *, model: str, schema: dict, system: str):
    """--dry-run 고정 응답: 전부 통과, 카드는 원문 제목 기반."""
    data = extract_data(prompt)
    props = schema["properties"]
    if "results" in props:
        return {"results": [{"key": e["key"], "relevant": True, "market_moving": True,
                             "topics": ["드라이런"], "confidence": 0.9, "same_as_recent": False}
                            for e in data.get("events", [])]}
    if "headline" in props:
        t = (data.get("titles") or [""])[0]
        return {"headline": t[:40], "summary": [t[:80], "드라이런 고정 응답"], "key_numbers": [],
                "checkpoints": ["드라이런"], "themes": ["드라이런"], "tickers": []}
    return {"sections": [{"speaker": s["speaker"], "lines": [e["title"][:80] for e in s["events"][:2]]}
                         for s in data.get("speakers", [])], "checkpoints": ["드라이런"]}
