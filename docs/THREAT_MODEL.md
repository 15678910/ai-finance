# 위협 모델 (THREAT_MODEL)

**목적**: ai-finance(자동화 시장 분석·모니터링) 프로젝트의 자산(asset)·위협(threat)·완화(mitigation)를 명문화. CLAUDE.md PART 10 자산.

**갱신 원칙**: 도메인 변경·새 위협 발견 시 즉시 업데이트. `tests/test_threat_scenarios.py`와 1:1 대응.

---

## 1. 시스템 개요

- **도메인**: GitHub Actions 기반 24/7 자동 시장 분석, AI 포트폴리오 분석, Telegram 실시간 알림 (시뮬레이션/분석 전용 — 자동 매매 절대 금지)
- **기술 스택**: Python, GitHub Actions (CI/CD), GitHub Pages (대시보드), Telegram Bot API, DART API, defusedxml
- **배포 환경**: GitHub Actions (자동화), GitHub Pages (정적 대시보드)
- **사용자 클래스**: anonymous(대시보드 조회자) / operator(GitHub Secrets 접근 가능한 운영자)

---

## 2. 자산 (Asset Inventory)

| ID | 자산 | 민감도 | 우선순위 | 위치 |
|----|----|------|---------|----|
| A1 | TELEGRAM_BOT_TOKEN | Critical | C | GitHub Secrets |
| A2 | DART_API_KEY | High | C | GitHub Secrets |
| A3 | Claude API Key (AI 분석용) | High | C | GitHub Secrets |
| A4 | 분석 상태 파일 (docs/*.json, *_state.json) | Medium | I | GitHub Pages / docs/ |
| A5 | GitHub Pages 대시보드 (dashboard.html) | Low | A | GitHub Pages |
| A6 | 포트폴리오 분석 결과 (투자 시그널) | Medium | I | docs/ JSON 파일 |

---

## 3. 신뢰 경계 (Trust Boundaries)

| 경계 | 외부 (untrusted) | 내부 (trusted) | 검증 메커니즘 |
|------|---------------|-------------|------------|
| B1 | 익명 대시보드 조회자 | GitHub Actions runner | GitHub Secrets (runner 전용) |
| B2 | GitHub Actions | Telegram Bot API | TELEGRAM_BOT_TOKEN 환경변수 |
| B3 | GitHub Actions | DART API | DART_API_KEY 환경변수 |
| B4 | GitHub Actions | Claude API | Claude API Key 환경변수 |

---

## 4. 위협 카탈로그 (Threat Catalog)

### A. 인증·세션 (Auth & Session)

| ID | 위협 | 자산 | 가능성 | 영향 | 완화 | 회귀 테스트 |
|----|----|----|------|----|----|----------|
| T-A1 | GitHub Actions 권한 과다 부여 (GITHUB_TOKEN 쓰기 권한) | A4, A5 | Med | High | workflow permissions 최소 권한 설정 (read/write 분리) | test_a1_github_token_scope |
| T-A2 | GitHub Actions workflow 외부 PR injection | A1~A3 | Low | Critical | pull_request_target 사용 시 secrets 접근 차단 | test_a2_workflow_injection |

### B. 권한·Scope

| ID | 위협 | 자산 | 가능성 | 영향 | 완화 | 회귀 테스트 |
|----|----|----|------|----|----|----------|
| T-B1 | 대시보드 JSON 직접 조작 (GitHub Pages 정적 파일 위조) | A4, A6 | Low | Med | GitHub Pages: GitHub Actions runner만 push 가능 (branch protection) | test_b1_dashboard_json_tampering |
| T-B2 | Telegram Bot 외부 메시지 스푸핑 | A1 | Low | Med | Bot chat_id 화이트리스트 검증 | test_b2_telegram_spoof |

### C. Secret·Credential

| ID | 위협 | 자산 | 가능성 | 영향 | 완화 | 회귀 테스트 |
|----|----|----|------|----|----|----------|
| T-C1 | TELEGRAM_BOT_TOKEN / DART_API_KEY GitHub Secrets 누출 | A1, A2 | Med | Critical | GitHub Secrets 전용, 로그 마스킹, 코드 하드코딩 금지 | test_c1_no_secrets_in_logs |
| T-C2 | 분석 스크립트에 하드코딩된 API 키 | A2, A3 | Low | Critical | git grep 정기 검사 + lint | test_c2_no_hardcoded_api_keys |
| T-C3 | GitHub Actions 로그에 시크릿 출력 | A1~A3 | Med | High | `::add-mask::` 적용 또는 로그 출력 시 변수 직접 참조 금지 | test_c3_secret_log_masking |

### D. Input·Injection

| ID | 위협 | 자산 | 가능성 | 영향 | 완화 | 회귀 테스트 |
|----|----|----|------|----|----|----------|
| T-D1 | XML 외부 엔티티(XXE) — DART XML 파싱 | A2, A4 | Low (이미 완화) | High | defusedxml 라이브러리 사용 (이미 적용) | test_d1_xxe_dart_xml |
| T-D2 | Claude API prompt injection (분석 보고서 생성) | A3, A6 | Med | Med | 시스템 프롬프트 격리, 외부 데이터 샌드박싱 | test_d2_prompt_injection |
| T-D3 | RSS 피드 악성 콘텐츠 파싱 | A4 | Low | Med | feedparser 안전 파싱, HTML 이스케이프 | test_d3_rss_malicious_content |
| T-D4 | 대시보드 stored XSS: 수집 JSON(뉴스 제목·RSS·DART·SAO 메타데이터 등)이 `docs/index.html`의 innerHTML 템플릿에 그대로 삽입됨 | A5 | Med | High | 전역 `h()`가 HTML 이스케이프(null→'N/A'). 데이터 URL은 `h(safeUrl(x))`(http(s)·상대경로만), 인라인 on*="" 핸들러에 넘기는 문자열은 `jsArg(x)`. 2026-12-08 적용 | 브라우저 수동 검증(주입 페이로드 11종 미실행) |
| T-D5 | 서드파티 CDN 스크립트 변조(chart.js·vis-network·d3·topojson·versor). 버전 고정·SRI·CSP가 없어 CDN이 뚫리면 이스케이프와 무관하게 XSS | A5 | Low | High | 미적용 → 6장 DEFER | — |
| T-D6 | 주요 인사 발언 요약(`speech_monitor.py`): RSS 기사 제목·설명의 프롬프트 주입 → `claude -p`가 거짓 카드·거짓 숫자를 만들어 텔레그램으로 발송 | A1, A6 | Med | Med | 기사 텍스트는 `<data>` JSON 블록에만(`<`·`>`를 \u003c로 이스케이프해 블록 탈출 차단), 시스템 프롬프트 고정 문구, `--tools ""`·`--strict-mcp-config`·`--setting-sources ""`·`--safe-mode`(사용자 CLAUDE.md·플러그인·훅·claude-mem 미로드, 2026-12-18 `--debug` 로그로 확인)·`--disable-slash-commands`·`disableAllHooks`·레포 밖 빈 작업 폴더, `--json-schema`+자체 스키마 검사, 항목 200자 제한, 카드·정리본 모든 필드에서 원문에 없는 숫자·링크처럼 보이는 항목(URL·모든 TLD 도메인·`[.]`/전각 점 우회·punycode·@핸들) 삭제(`sanitize_card`·`filter_lines`·`has_link_like`, 텔레그램 자동 링크 차단), 카드 끝 "자동 요약·참고용" | test_d6_prompt_injection_text_stays_data, test_speech_monitor.py::test_invented_numbers_removed_from_sent_card |
| T-D7 | 텔레그램 HTML 모드 주입·피싱 링크: 기사/모델 문자열이 `<a href>` 등으로 해석되거나 `javascript:` 링크가 카드에 실림 | A1 | Med | Med | 모든 동적 텍스트 `html.escape(quote=True)`, 링크는 `safe_link`(http(s)+호스트)만, 4096자 초과 시 줄 단위로 빼서 태그 짝 유지. 대시보드는 `h()`·`h(safeUrl())` | test_d7_telegram_html_injection, test_speech_card.py |
| T-D8 | 구독 `claude -p` 대신 종량제 과금(`ANTHROPIC_API_KEY` 상속) 또는 `claude.cmd` 경유 cmd.exe 인자 재해석 | A2 | Low | Med | 자식 env에서 `ANTHROPIC*`·`CLAUDE*` 전부 제거, `--bare` 금지, Windows에서는 `claude.exe`만 허용(`.cmd`/`.bat`은 모든 OS에서 거부), 프롬프트는 stdin | test_d8_no_api_key_or_cmd_in_child |

### E. Data Integrity

| ID | 위협 | 자산 | 가능성 | 영향 | 완화 | 회귀 테스트 |
|----|----|----|------|----|----|----------|
| T-E1 | 분석 상태 파일 사후 조작 (투자 시그널 위조) | A4, A6 | Low | High | GitHub 커밋 히스토리 + branch protection | test_e1_state_file_tampering |
| T-E2 | HMM 레짐 감지 모델 입력 데이터 오염 | A6 | Low | Med | 입력 데이터 범위 검증 | test_e2_hmm_input_validation |

### F. Rate / Abuse

| ID | 위협 | 자산 | 가능성 | 영향 | 완화 | 회귀 테스트 |
|----|----|----|------|----|----|----------|
| T-F1 | GitHub Actions 분당 과다 실행 (cron 오설정) | A1~A3 | Low | High | cron 스케줄 검토, Actions 실행 횟수 모니터링 | test_f1_actions_overcall |
| T-F2 | Telegram Bot 스팸 알림 (무한 알림 루프) | A1 | Med | Med | 중복 알림 방지 로직 (*_state.json deduplication) | test_f2_telegram_spam |
| T-F3 | 발언 요약 알림 폭주·구독 사용량 소진(첫 실행 백로그, 카드 무한 재시도, git 고장 시 15분마다 운영 알림) | A1 | Med | Low | 실행당 분류 25·카드 5·`BUDGET_S` 600, 넘친 건 `deferred`, 발행 3시간 넘은 건 즉시 알림 안 함, 카드 3회 실패 시 포기, 같은 운영 알림 6시간 1회, 잠금 파일. 24시간 10건 초과 시 로그 경고 | test_f3_speech_caps, test_speech_monitor.py |
| T-F4 | 공개 시세 중계 서버(Cloudflare Worker, CORS `*`, 인증 없음)를 제3자가 남용하거나 코드 값으로 다른 주소를 부르게 함 | A1 | Low | Low | 종목코드 형식 `[0-9][0-9A-Z]{5}`만 통과, 호출당 100개 상한, 대상 호스트 고정. 호출 횟수 제한은 없음(무료 한도 초과 시 시세만 멈춤, 수락) | tests/test_volume_picks_view.py |

### G. Domain-Specific (금융 분석 무결성)

| ID | 위협 | 자산 | 가능성 | 영향 | 완화 | 회귀 테스트 |
|----|----|----|------|----|----|----------|
| T-G1 | AI 분석 결과 오류 → 잘못된 매수 시그널 Telegram 발송 | A1, A6 | High | High | 시뮬레이션 전용 면책 문구 필수, 자동 매매 절대 금지 (README) | test_g1_false_buy_signal_disclaimer |
| T-G2 | 가치 스크리너 결과 의도적 편향 (종목 조작) | A6 | Low | High | 알고리즘 파라미터 버전 관리 + 검증 | test_g2_screener_bias |
| T-G3 | 분석 결과를 실제 투자 결정에 사용 (설계 오용) | A6 | Med | Med | README 주의사항 명시, 분석 결과에 시뮬레이션 워터마크 | test_g3_investment_misuse_prevention |

---

## 5. 완화 매트릭스 (Mitigation Matrix)

| 위협 | Layer 1 (예방) | Layer 2 (탐지) | Layer 3 (복구) |
|------|------------|------------|------------|
| T-C1 | GitHub Secrets 전용 | Actions 로그 감사 | 토큰 rotate |
| T-D1 | defusedxml 사용 | XML 파싱 에러 로그 | 피드 소스 차단 |
| T-F2 | state 파일 deduplication | 알림 횟수 모니터링 | Bot 임시 비활성화 |
| T-G1 | 면책 문구 + 자동 매매 차단 | 시그널 이상 탐지 | 분석 결과 취소 알림 |
| T-A2 | PR 권한 분리 | workflow 실행 감사 | Secrets rotate |
| T-D6 | `<data>` 격리 + 도구 없는 `claude -p` + 숫자 검증 | 카드 면책 문구, `speech_digest.json` 공개 기록 | 상태의 사건을 다시 알리지 않음(수동 정정 메시지) |

---

## 6. 미결 위협 (Open / DEFER)

| ID | 위협 | 사유 | 예상 시간 | 우선순위 |
|----|----|----|---------|------|
| T-A1 | GitHub Actions 최소 권한 감사 | 다수 workflow 점검 필요 | 2h | High |
| T-B2 | Telegram chat_id 화이트리스트 | 미구현 | 1h | Med |
| T-C3 | 로그 마스킹 (`::add-mask::`) 전수 적용 | 다수 스크립트 점검 | 3h | High |
| T-E1 | branch protection rule 설정 | GitHub 설정 레벨 | 0.5h | Med |
| T-D5 | CDN 스크립트 버전 고정 + `integrity`/`crossorigin` + CSP `<meta>` (MEDIUM, 2026-12-08 security-review) | vis-network가 unpkg 최신 버전을 따라감. 고정 버전 선정과 회귀 확인 필요. 인라인 핸들러 약 760개라 CSP는 `'unsafe-inline'` 없이 불가 | 2h | Med |
| T-D4r | 숫자 필드(가격·비율 등)는 h() 없이 삽입됨(잔여 위험). innerHTML 재주입(소스 패널 복제)은 `cloneNode`로 교체 권장 | 수집기가 숫자로 파싱해 기록하므로 현재 위험 낮음 | 1h | Low |
| T-K1 | (해소 2027-01-01) KRX 계정 잠금(로그인 실패 누적) | KRX가 통계를 로그인 없이 열어 수집기에서 로그인을 제거함. `core/krx.py`가 pykrx를 부르기 전에 `KRX_ID`/`KRX_PW`를 비우므로 값이 PC에 남아 있어도 전송·출력되지 않음 | - | - |
| T-D6b | 분류는 25건 1회 배치라 심은 기사 하나가 같은 배치의 실제 발언을 relevant/market_moving=false로 바꿀 수 있고, 그 사건은 재분류되지 않음 (MEDIUM, 2026-12-18 security-review) | 공식 출처를 별도 배치로 분류하거나 공식 출처는 relevant를 강제. 구독 사용량이 배치 수만큼 늘어 보류 | 1h | Med |
| T-F3b | 즉시 알림 하드 상한 없음(이론상 5건×96회/일) (MEDIUM) | 사용자 결정(스펙 "하드 상한은 두지 않음, 10건/일 넘으면 confidence 상향"). 24h 10건 초과 시 로그 경고만 | 0.5h | Low |
| T-S1 | `speech_monitor.bat`과 `update_kospi_valuation.bat`이 같은 체크아웃에서 18:30에 겹치면 git index 잠금·공유 stash 충돌 가능. 공용 stash 목록의 pop이 다른 stash를 꺼낼 수 있음 (MEDIUM) | 기존 KRX .bat과 같은 노출. 마스터 외 브랜치·사람 커밋이 있으면 push 생략(2026-12-18 적용). 근본 해결은 자동 커밋 전용 worktree. 잔여(LOW, 재검토): push 가드는 메시지 어디든 `[automated]`가 든 커밋을 자동 커밋으로 본다(cmd `for /f` 안에서 따옴표 있는 정규식이 깨져 고정 문자열 사용) | 2h | Med |
| T-S2 | 공개 상태 파일·커밋 시각으로 PC 가동 시간이 드러남, 지난 헤드라인(모델 생성)이 다음 분류 프롬프트에 다시 들어감 (LOW) | 다음 마일스톤에 상태 파일 비공개화 검토 | 1h | Low |

---

## 7. 위협-자산 매트릭스 (heat map)

| 자산 \ 위협 | T-A2 | T-C1 | T-C3 | T-D1 | T-E1 | T-G1 | T-G3 |
|----------|------|------|------|------|------|------|------|
| A1 (Bot Token) | 🔴 | 🔴 | 🔴 | - | - | 🟠 | - |
| A2 (DART Key) | 🔴 | 🔴 | 🟠 | 🟠 | - | - | - |
| A3 (Claude Key) | 🔴 | 🟠 | 🟠 | 🟠 | - | - | - |
| A4 (상태 파일) | - | - | - | 🟠 | 🟠 | - | - |
| A5 (대시보드) | - | - | - | - | 🟠 | - | - |
| A6 (투자 시그널) | - | - | - | - | 🔴 | 🔴 | 🟠 |

범례: 🔴 Critical/High · 🟠 Medium · 🟡 Low

---

## 8. 변경 이력

| 날짜 | 변경 | 작성 |
|------|----|----|
| 2026-05-30 | 초기 작성 — Glasswing 영감 P1-D, defusedxml XXE 완화 반영 | P1-D |
| 2026-11-16 | T-K1 추가: KRX 로그인 사전 점검, 잠금 중 작업 비활성화 | Claude |
| 2026-12-08 | T-D4 완화(대시보드 stored XSS: h() 이스케이프, safeUrl, jsArg), T-D5·T-D4r DEFER 등록 | Claude |
| 2026-12-18 | T-D6~T-D8·T-F3 추가: 주요 인사 발언 요약(`speech_monitor.py`, 사용자 PC의 구독 `claude -p`). security-review(opus) HIGH 1(`--safe-mode` 추가로 수정)·MEDIUM 2 수정(카드 전 필드 검사, .bat 공개 push 가드), MEDIUM 3·LOW DEFER(T-D6b·T-F3b·T-S1·T-S2) | Claude |
| 2027-01-01 | T-K1 해소: KRX 로그인 제거 | Claude |
| 2027-01-01 | T-F4 추가: 거래량 돌파 후보(`volume_picks.py`, `sector_map.py`, 장중 폴링)와 시세 중계 서버 필드·입력 형식 변경 | Claude |
