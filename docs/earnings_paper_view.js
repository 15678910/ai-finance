/* 실적 급증 모의 기록(earnings_paper.json) — 돈 없이 규칙을 기록한 결과를 그대로 보인다. 판정은 모두 earnings_paper.py 가 한다. */
(function (root) {
  'use strict';
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const ok = v => typeof v === 'number' && isFinite(v);
  const pct = (v, unit) => !ok(v) ? '–' : `<span style="color:${v > 0 ? '#22c55e' : v < 0 ? '#f87171' : 'var(--text-muted)'};font-family:var(--font-mono);">${v > 0 ? '+' : ''}${(v * 100).toFixed(1)}${unit || '%'}</span>`;
  const won = v => ok(v) ? Math.round(v).toLocaleString('en-US') : '–';
  const day = d => esc(String(d || '').slice(5).replace('-', '/'));
  const NEED = 100;   // 이보다 적으면 평균이 우연에 크게 흔들린다

  function stock(t) {
    const code = /^[0-9A-Z]{6}$/.test(t.code) ? t.code : '';
    return `<a href="https://finance.naver.com/item/main.naver?code=${code}" target="_blank" rel="noopener" style="color:var(--text-primary);text-decoration:none;font-weight:600;">${esc(t.name)}</a>`
      + `<div style="font-size:0.52rem;color:var(--text-muted);">${esc(t.y)}년 ${esc(t.q)}분기 · 발표 ${day(t.date)}</div>`;
  }
  function table(head, rows) {
    const cell = (tag, x, i) => `<${tag} style="padding:5px 6px;text-align:${i ? 'right' : 'left'};font-size:${tag === 'th' ? '0.54' : '0.6'}rem;${tag === 'th' ? 'color:var(--text-muted);font-weight:500;' : ''}white-space:nowrap;">${x}</${tag}>`;
    return `<div style="overflow-x:auto;"><table style="width:100%;border-collapse:collapse;"><thead><tr>${head.map((x, i) => cell('th', x, i)).join('')}</tr></thead><tbody>${rows.map(r => `<tr style="border-top:1px solid var(--border);">${r.map((x, i) => cell('td', x, i)).join('')}</tr>`).join('')}</tbody></table></div>`;
  }
  const block = (title, body) => `<div style="margin-top:12px;"><div style="font-size:0.62rem;font-weight:700;margin-bottom:4px;">${title}</div>${body}</div>`;
  const note = t => `<div style="font-size:0.58rem;color:var(--text-muted);padding:4px 0;">${t}</div>`;
  const card = (k, v, sub) => `<div style="flex:1 1 130px;border:1px solid var(--border);border-radius:8px;padding:8px 10px;"><div style="font-size:0.54rem;color:var(--text-muted);">${k}</div><div style="font-size:0.9rem;font-weight:700;">${v}</div><div style="font-size:0.52rem;color:var(--text-muted);">${sub}</div></div>`;

  function render(d) {
    const hold = d.rule.hold, by = s => d.trades.filter(t => t.status === s);
    const wait = by('대기'), open = by('보유'), done = by('종료'), late = by('제외');
    const sum = (k, s, empty) => card(k, s.n ? pct(s.mean, '%p') : '–', s.n ? `${s.n}건 · 중앙 ${pct(s.median, '%p')} · 시장을 이긴 비율 ${Math.round(s.win * 100)}%` : empty);
    const result = list => table(['종목', '매수일', '매수가', '현재가', '보유일', '수익', '시장 평균', '초과(비용 뺌)'],
      list.map(t => [stock(t), day(t.entry_day), won(t.entry), won(t.price), `${esc(t.days)}/${hold}`, pct(t.ret), pct(t.bench), pct(t.excess, '%p')]));
    const verdict = d.closed.n >= NEED ? '' : ` 끝난 기록이 ${NEED}건이 되기 전에는 평균이 우연에 크게 흔들립니다(현재 ${d.closed.n}건).`;
    return `<section class="section-wrap" id="earnings-paper-section">
      <div class="section-label" style="color:#22d3ee;">🧪 실적 급증 모의 기록 <span style="font-size:0.56rem;color:#f59e0b;border:1px solid #f59e0b;border-radius:6px;padding:0 5px;margin-left:6px;">모의 · 매수 추천 아님</span></div>
      <div class="glass-card" style="padding:14px 16px;">
      <div style="font-size:0.58rem;color:var(--text-muted);margin-bottom:8px;">${esc(d.started)}부터 기록 · 시세 기준 ${esc(d.as_of)} · 읽은 발표 ${d.events}건 중 실적 급증 ${d.hits}건</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        ${sum('끝난 기록의 초과수익', d.closed, `첫 결과는 첫 매수 ${hold}거래일 뒤`)}
        ${sum('진행 중', d.open, '진행 중인 기록 없음')}
        ${card('과거 검증 (2022~26년)', pct(0.036, '%p'), '698건 · 중앙 -1.9%p · 시장을 이긴 비율 45%')}
      </div>
      ${block(`반응 대기 ${d.waiting.length}`, d.waiting.length ? table(['종목', '이익 증가 / 시총'], d.waiting.map(t => [stock(t), pct(t.s)])) : note('실적이 크게 늘었고 시장 반응을 기다리는 종목이 없습니다. 4분기 실적은 대부분 1월 말~2월에 나옵니다.'))}
      ${wait.length ? block(`다음 거래일 시가에 기록 ${wait.length}`, table(['종목', '이익 증가 / 시총', '발표 반응(시장 대비)'], wait.map(t => [stock(t), pct(t.s), pct(t.rx, '%p')]))) : ''}
      ${open.length ? block(`진행 중 ${open.length}`, result(open)) : ''}
      ${done.length ? block(`끝난 기록 ${done.length}`, result(done)) : ''}
      ${late.length ? block(`성적에서 뺀 신호 ${late.length}`, table(['종목', '이유'], late.map(t => [stock(t), esc(t.reason)]))) : ''}
      <div style="font-size:0.54rem;color:var(--text-muted);margin-top:10px;line-height:1.5;">규칙(고정): 시총 5,000억 이상 종목 가운데 영업이익이 작년 같은 분기보다 늘어난 금액을 시총으로 나눈 값이 최근 1년 발표의 상위 20%이고, 발표 다음 거래일까지 시장 평균보다 더 오른 종목. 그다음 거래일 시가에 산 것으로 적고 ${hold}거래일째 종가에 끝냅니다. 비용 0.3%를 뺍니다. 시장 평균은 같은 날 같은 조건 종목 전체의 평균입니다.
      과거 검증은 미리 정한 합격선을 넘지 못했습니다(t 1.95, 기준 2.6). 계산 오류를 고치고 다시 돌린 값이라 처음 본 결과가 아닙니다. 평균은 플러스지만 절반 넘는 종목이 시장보다 못했고, 상장폐지 종목이 빠져 실제보다 좋게 나왔을 수 있습니다.${verdict}</div>
      </div></section>`;
  }

  // 이 파일은 작아서 앞 섹션보다 먼저 도착한다 — 붙을 자리가 생길 때까지 최대 15초 기다린다
  function start(d, rebuildNav, tries) {
    const old = document.getElementById('earnings-paper-section'), html = render(d);
    if (old) { old.outerHTML = html; return; }
    const left = tries == null ? 30 : tries, at = i => document.getElementById(i);
    const anchor = at('volume-picks-section') || (left <= 0 && (at('market-gate-section') || at('market-cap-tracker-section')));
    if (!anchor && left > 0) { setTimeout(() => start(d, rebuildNav, left - 1), 500); return; }
    const box = document.createElement('div'); box.innerHTML = html;
    if (anchor) anchor.insertAdjacentElement('afterend', box.firstElementChild);
    else (document.getElementById('app') || document.body).appendChild(box.firstElementChild);
    if (rebuildNav) rebuildNav();
  }
  const api = { render, start };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.EarningsPaper = api;
})(typeof window !== 'undefined' ? window : globalThis);
