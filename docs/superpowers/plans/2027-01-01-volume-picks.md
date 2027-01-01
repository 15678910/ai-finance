# 거래량 돌파 후보 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:executing-plans.

**Goal:** 장중 후보와 저녁 확정 목록을 대시보드에 보이고 성적을 쌓는다.
**Architecture:** 규칙은 순수 함수(`core/volume_rules.py`, 같은 규칙의 JS 판 `docs/volume_picks_view.js`), 수집은 `volume_picks.py`(KRX 객체 주입), 중계 서버는 필드만 추가.
**Tech Stack:** Python 3.13, pykrx, 바닐라 JS, pytest + node.
**Spec:** `docs/superpowers/specs/2027-01-01-volume-picks-design.md`

## Global Constraints
- 시총 ≥ 0.5조, 거래량 2배, 윗꼬리 30%/50%, 이격 1.15, 5일 20%, 시간 곡선은 스펙 값. Python과 JS 결과가 같아야 한다.
- 문자열은 모두 이스케이프. 새 네트워크 대상은 기존 중계 서버와 네이버 테마 API뿐이다.
- pytest는 파이프 없이 종료 코드를 본다.

## Review Focus
1. 휴장일 거래량 0 표를 거래일로 세지 않는다 → Task 2 `test_holiday_zero_table_is_skipped`
2. 수급이 아직 없으면 확정하지 않고 기존 파일을 둔다 → Task 2 `test_missing_flow_keeps_old_file`
3. 기준일이 오래된 채로 장중 판정 → Task 3 `test_stale_base_is_reported`
4. 휴장일에 전 거래일 시세를 오늘 후보로 표시 → Task 3 `test_quote_from_another_day_is_ignored`
5. 액면분할일의 가격 불연속 → Task 2 `test_split_day_is_skipped`

### Task 1: 규칙 — `core/volume_rules.py`, `tests/test_volume_rules.py`
Produces: `baseline(o,h,l,c,v) -> dict|None` (마지막 봉까지로 다음 날 기준값 `s19,s59,c1,m20,m60,v20,v1,c5,pk,pkd`), `judge(base, o,h,l,c,v) -> {signal, avoid:[str], vol_x, vol_prev_x, lines:[20,60], dist20, wick, broke_peak}|None`, `classify(j, f, i, p) -> "confirmed"|"waiting"|"avoid"|None`.
- [ ] 시험 작성 → 실패 확인 → 구현 → 통과 → 커밋
### Task 2: 수집기 — `volume_picks.py`, `sector_map.py`, `tests/test_volume_picks.py`; `.bat` 등록, `freshness_monitor.py` 등록
Produces: `docs/volume_picks.json` `{generated_at, as_of, confirmed, waiting, avoid, stats, history, sectors, base:{as_of,stocks}}`.
- [ ] 시험 → 실패 → 구현 → 통과 → 실제 실행(`--seed 35`) → 커밋
### Task 3: 화면 — `naver-stock-proxy-worker.js`(open/high/low/close/change/volume 추가, 코드 형식·개수 제한), `docs/volume_picks_view.js`, `docs/index.html`, `tests/test_volume_picks_view.py`
Produces: `VolumePicks.judge`, `evaluate(base, quotes, now)`, `render(state)`, `start(opts)`.
- [ ] 시험(Python 규칙과 일치 포함) → 실패 → 구현 → 통과 → 브라우저 확인(기존 국내 종목 클릭 포함) → 커밋
### Task 4: 전체 시험, 코드·보안 리뷰, PR, 병합, 공개 사이트 확인
