/* 해마다 쌓는 예측 채점표 — 데이터: forecast_yearly.json (손으로 판정 입력)
 * 새해에는 years 배열에 그 해 묶음을 더한다. 지난해 확률·기한·기준은 고치지 않는다.
 * prob=우리 확률, rival_prob=비교 상대 확률, easy=결과가 뻔한 문제(양쪽 모두 95% 이상이거나 5% 이하, 따로 집계)
 * deadline=사건 마감, check_from=통계가 나와 판정할 수 있는 날. outcome 규칙은 forecast_scorecard.js와 같다. */
(function (root) {
  'use strict';
  const S = typeof module !== 'undefined' && module.exports ? require('./forecast_scorecard.js') : root.ForecastScorecard;
  const { esc, link, BADGE } = S;

  const asRival = items => items.map(i => ({ prob: i.rival_prob, outcome: i.outcome }));
  const status = (i, today) => S.status({ outcome: i.outcome, deadline: i.check_from || i.deadline }, today);

  // 확률대별로 '말한 확률'과 '실제로 일어난 비율'을 비교한다.
  function calibration(items) {
    const bins = [0, 20, 40, 60, 80].map(lo => ({ lo, hi: lo + 20, n: 0, hits: 0, sum: 0 }));
    items.filter(i => i.outcome === true || i.outcome === false).forEach(i => {
      const b = bins[Math.min(4, Math.floor(i.prob / 20))];
      b.n++; b.sum += i.prob; if (i.outcome) b.hits++;
    });
    return bins.map(b => ({ lo: b.lo, hi: b.hi, n: b.n, said: b.n ? b.sum / b.n : null, actual: b.n ? 100 * b.hits / b.n : null }));
  }

  function compare(items, name) {
    const us = S.score(items), them = S.score(asRival(items));
    if (!us.n) return `아직 판정된 예측이 없습니다. (${items.length}건 대기)`;
    const d = us.brier - them.brier;
    const who = Math.abs(d) < 0.005 ? '비슷함' : d < 0 ? '우리가 앞섬' : `${name} 쪽이 앞섬`;
    return `${us.n}건 판정, ${us.hits}건 일어남 · 확률 점수 우리 ${us.brier.toFixed(3)} / ${name} ${them.brier.toFixed(3)} → ${who}${us.n < 5 ? ' (표본이 적어 참고만)' : ''}`;
  }

  const small = 'font-size:0.62rem;color:var(--text-muted);line-height:1.5;';
  const num = (v, color) => `<span style="width:46px;flex:none;text-align:right;font-size:0.76rem;font-weight:800;font-family:var(--font-mono);color:${color};">${esc(v)}%</span>`;

  function rowHtml(i, today) {
    const [label, color] = BADGE[status(i, today)];
    const src = (i.sources || []).map((u, n) => link(u, `출처${n + 1}`)).filter(Boolean).join(' · ');
    const check = i.check_from ? ` · ${esc(i.check_from)}부터 판정` : '';
    return `<details style="border-bottom:1px solid rgba(255,255,255,0.05);padding:7px 0;">
      <summary style="display:flex;align-items:center;gap:8px;cursor:pointer;list-style:none;">
        ${num(i.prob, '#f472b6')}${num(i.rival_prob, 'var(--text-muted)')}
        <span style="flex:1;min-width:0;font-size:0.74rem;font-weight:600;line-height:1.4;color:var(--text-bright);">${esc(i.title)}</span>
        <span style="font-size:0.6rem;font-weight:700;color:${color};background:${color}1c;border-radius:10px;padding:2px 8px;white-space:nowrap;">${label}</span>
      </summary>
      <div style="${small}margin:4px 0 2px;">마감 ${esc(i.deadline)}${check}<br>기준: ${esc(i.rule)}<br>우리 확률 근거: ${esc(i.basis)} ${src}${i.resolved_on ? `<br>판정 ${esc(i.resolved_on)} ${link(i.evidence, '근거')}` : ''}</div>
    </details>`;
  }

  function yearHtml(y, today) {
    const name = y.rival.name;
    const byDate = y.items.slice().sort((a, b) => a.deadline.localeCompare(b.deadline));
    const block = (title, desc, items, key) => items.length ? `<div style="margin-top:14px;">
        <div style="font-size:0.78rem;font-weight:700;color:#f472b6;">${title} <span style="font-size:0.62rem;font-weight:400;color:var(--text-muted);">${items.length}건</span></div>
        <div style="${small}">${desc}</div>
        <div data-yearly-score="${esc(y.year)}-${key}" style="font-size:0.68rem;color:var(--text);margin:5px 0;">${esc(compare(items, name))}</div>
        <div style="display:flex;gap:8px;font-size:0.6rem;color:var(--text-muted);"><span style="width:46px;text-align:right;">우리</span><span style="width:46px;text-align:right;">${esc(name)}</span><span>눌러서 기준과 근거 보기</span></div>
        ${items.map(i => rowHtml(i, today)).join('')}
      </div>` : '';
    return `<div data-year="${esc(y.year)}" style="margin-top:12px;">
      <div style="font-size:0.84rem;font-weight:800;color:var(--text-bright);">${esc(y.year)}년 <span style="font-size:0.62rem;font-weight:400;color:var(--text-muted);">등록 ${esc(y.registered_on)} · 비교 상대: ${link(y.rival.url, y.rival.title)}</span></div>
      <div style="${small}color:#fbbf24;">⚠️ ${esc(y.note)}</div>
      ${block('실력을 겨루는 예측', '이 점수로 우리와 상대를 비교합니다.', byDate.filter(i => !i.easy), 'main')}
      ${block('결과가 뻔한 예측', '양쪽 모두 95% 이상이거나 5% 이하로 본 문제입니다. 점수가 부풀지 않게 따로 셉니다.', byDate.filter(i => i.easy), 'easy')}
    </div>`;
  }

  function totalHtml(years) {
    const all = years.flatMap(y => y.items).filter(i => !i.easy);
    const s = S.score(all);
    const rows = calibration(all).map(b => `<tr><td style="padding:3px 6px 3px 0;">${b.lo}~${b.hi}%${b.hi < 100 ? ' 미만' : ''}</td><td style="text-align:right;padding:3px 6px;">${b.n}건</td><td style="text-align:right;padding:3px 6px;">${b.n ? b.said.toFixed(0) + '%' : '–'}</td><td style="text-align:right;padding:3px 0;">${b.n ? b.actual.toFixed(0) + '%' : '–'}</td></tr>`).join('');
    return `<div style="margin-top:8px;">
      <div style="font-size:0.78rem;font-weight:700;color:#f472b6;">여러 해 누적 <span style="font-size:0.62rem;font-weight:400;color:var(--text-muted);">${years.length}개 연도 · 뻔한 예측 제외</span></div>
      <div data-yearly-score="total" style="font-size:0.68rem;color:var(--text);margin:5px 0;">${s.n ? `${s.n}건 판정, ${s.hits}건 일어남 (우리 확률대로라면 ${s.expected.toFixed(1)}건) · 확률 점수 ${s.brier.toFixed(3)}` : '아직 판정된 예측이 없습니다.'}</div>
      <table style="width:100%;border-collapse:collapse;font-size:0.66rem;color:var(--text);font-variant-numeric:tabular-nums;">
        <thead><tr style="color:var(--text-muted);"><th style="text-align:left;font-weight:400;">우리가 말한 확률</th><th style="text-align:right;font-weight:400;padding:0 6px;">판정</th><th style="text-align:right;font-weight:400;padding:0 6px;">평균 확률</th><th style="text-align:right;font-weight:400;">실제 비율</th></tr></thead>
        <tbody>${rows}</tbody></table>
      <div style="${small}">평균 확률과 실제 비율이 비슷할수록 확률을 잘 매긴 것입니다. 한 칸에 10건은 쌓여야 믿을 만합니다.</div>
    </div>`;
  }

  function html(d, today) {
    const years = d.years.slice().sort((a, b) => b.year - a.year);
    return `<section class="section-wrap" id="forecast-yearly-section">
      <div class="section-label" style="color:#f472b6;">📅 ${esc(d.title)}</div>
      <div class="glass-card" style="padding:14px 16px;">
        ${totalHtml(years)}
        ${years.map(y => yearHtml(y, today)).join('')}
        <div style="font-size:0.6rem;color:var(--text-muted);margin-top:10px;line-height:1.5;">확률 점수는 0에 가까울수록 좋고, 모두 50%로 찍으면 0.250입니다.</div>
      </div>
    </section>`;
  }

  function render(d, now) {
    if (!d || !Array.isArray(d.years)) return;
    const out = html(d, S.kstToday(now));
    const old = document.getElementById('forecast-yearly-section');
    if (old) { old.outerHTML = out; return; }
    const anchor = document.getElementById('forecast-2027-section') || document.getElementById('prediction-quality-section');
    if (anchor) anchor.insertAdjacentHTML('afterend', out);
    else (document.getElementById('app') || document.body).insertAdjacentHTML('beforeend', out);
  }

  const api = { status, calibration, compare, html, render };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ForecastYearly = api;
})(this);
