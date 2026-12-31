/* 2027 예측 채점표 — 데이터: forecast_2027.json (손으로 판정 입력)
 * outcome: null(미정) | true(적중) | false(빗나감) | "void"(판정 불가, 채점 제외)
 * 판정할 때는 resolved_on(YYYY-MM-DD)과 evidence(https 링크)를 함께 적는다. */
(function (root) {
  'use strict';

  const COIN = 0.25; // 모두 50%로 찍었을 때의 점수

  // 확률 점수(브라이어): (확률 - 결과)^2 평균. 0이 완벽, 낮을수록 좋다.
  function score(items) {
    const done = items.filter(i => i.outcome === true || i.outcome === false);
    if (!done.length) return { n: 0, hits: 0, expected: 0, brier: null };
    const hits = done.filter(i => i.outcome).length;
    const expected = done.reduce((s, i) => s + i.prob / 100, 0);
    const brier = done.reduce((s, i) => s + Math.pow(i.prob / 100 - (i.outcome ? 1 : 0), 2), 0) / done.length;
    return { n: done.length, hits, expected, brier };
  }

  function status(item, today) {
    if (item.outcome === true) return 'hit';
    if (item.outcome === false) return 'miss';
    if (item.outcome === 'void') return 'void';
    if (item.outcome != null) return 'bad'; // "true" 같은 오타가 조용히 채점에서 빠지지 않게 드러낸다
    // 기한이 미국 날짜인 항목이 많아, 한국 날짜로 하루 여유를 둔 뒤 '판정 필요'로 바꾼다.
    const grace = new Date(Date.parse(item.deadline) + 86400000).toISOString().slice(0, 10);
    return today > grace ? 'due' : 'open';
  }

  function kstToday(now) {
    return new Date((now || Date.now()) + 9 * 3600 * 1000).toISOString().slice(0, 10);
  }

  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g,
    c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const link = (u, text) => /^https:\/\//.test(u || '')
    ? `<a href="${esc(u)}" target="_blank" rel="noopener noreferrer" style="color:#22d3ee;">${esc(text)}</a>` : '';

  const BADGE = {
    hit: ['적중', '#4ade80'], miss: ['빗나감', '#f87171'], void: ['판정 불가', '#94a3b8'],
    bad: ['입력 오류', '#f87171'], due: ['판정 필요', '#fbbf24'], open: ['대기', '#94a3b8'],
  };

  function verdict(s) {
    if (!s.n) return '아직 판정된 예측이 없습니다.';
    const d = s.brier - COIN;
    const cmp = Math.abs(d) < 0.005 ? '모두 50%로 찍은 것과 비슷' : d < 0 ? '모두 50%로 찍은 것보다 나음' : '모두 50%로 찍은 것보다 못함';
    return `${s.n}건 판정, ${s.hits}건 적중 (확률대로면 ${s.expected.toFixed(1)}건) · 확률 점수 ${s.brier.toFixed(3)} → ${cmp}${s.n < 5 ? ' (표본이 적어 참고만)' : ''}`;
  }

  function rowHtml(i, today) {
    const [label, color] = BADGE[status(i, today)];
    return `<div style="padding:8px 2px;border-bottom:1px solid rgba(255,255,255,0.05);">
      <div style="display:flex;align-items:center;gap:8px;">
        <span style="min-width:42px;font-size:0.8rem;font-weight:800;font-family:var(--font-mono);color:var(--text-bright);">${esc(i.prob)}%</span>
        <span style="flex:1;min-width:0;font-size:0.74rem;font-weight:600;color:var(--text-bright);">${esc(i.title)}</span>
        <span style="font-size:0.62rem;font-family:var(--font-mono);color:var(--text-muted);white-space:nowrap;">~${esc(i.deadline.slice(5).replace('-', '/'))}</span>
        <span style="font-size:0.6rem;font-weight:700;color:${color};background:${color}1c;border-radius:10px;padding:2px 8px;white-space:nowrap;">${label}</span>
      </div>
      <div style="font-size:0.62rem;color:var(--text-muted);line-height:1.5;margin:3px 0 0 50px;">${esc(i.rule)}${i.basis ? `<br>확률 근거: ${esc(i.basis)}` : ''}${i.resolved_on ? `<br>판정 ${esc(i.resolved_on)} ${link(i.evidence, '근거')}` : ''}</div>
    </div>`;
  }

  function html(d, today) {
    const groups = d.groups.map(g => {
      const src = (g.sources || []).map((u, n) => link(u, `출처${n + 1}`)).join(' · ');
      const items = g.items.slice().sort((a, b) => a.deadline.localeCompare(b.deadline));
      return `<div style="margin-top:14px;">
        <div style="font-size:0.78rem;font-weight:700;color:#f472b6;">${esc(g.name)} <span style="font-size:0.62rem;font-weight:400;color:var(--text-muted);">${g.items.length}건</span></div>
        <div style="font-size:0.62rem;color:var(--text-muted);line-height:1.5;margin:2px 0;">${esc(g.desc)} ${src}</div>
        <div data-score="${esc(g.id)}" style="font-size:0.68rem;color:var(--text);margin:5px 0;">${esc(verdict(score(g.items)))}</div>
        ${items.map(i => rowHtml(i, today)).join('')}
      </div>`;
    }).join('');
    return `<section class="section-wrap" id="forecast-2027-section">
      <div class="section-label" style="color:#f472b6;">🗳️ ${esc(d.title)} <span style="font-size:0.62rem;color:var(--text-muted);">(등록 ${esc(d.registered_on)})</span></div>
      <div class="glass-card" style="padding:14px 16px;">
        <div style="font-size:0.66rem;color:#fbbf24;line-height:1.5;">⚠️ ${esc(d.note)}</div>
        ${groups}
        <div style="font-size:0.6rem;color:var(--text-muted);margin-top:10px;line-height:1.5;">확률 점수는 0에 가까울수록 좋고, 모두 50%로 찍으면 0.250입니다.</div>
      </div>
    </section>`;
  }

  function render(d, now) {
    if (!d || !Array.isArray(d.groups)) return;
    const out = html(d, kstToday(now));
    const old = document.getElementById('forecast-2027-section');
    if (old) { old.outerHTML = out; return; }
    // 다른 카드보다 먼저 도착할 수 있어 예측 카드가 없으면 #app 끝에 붙인다.
    const anchor = document.getElementById('prediction-quality-section') || document.getElementById('prediction-log-section');
    if (anchor) anchor.insertAdjacentHTML('afterend', out);
    else (document.getElementById('app') || document.body).insertAdjacentHTML('beforeend', out);
  }

  const api = { score, status, kstToday, verdict, html, render, esc, link, BADGE };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ForecastScorecard = api;
})(this);
