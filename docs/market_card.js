/* 오늘의 시장 상황 — 이미 수집한 다섯 가지 자료를 고정된 기준으로 좋음·보통·주의로 읽는다. 기준은 tests/test_market_card.py 와 함께 고친다. */
(function (root) {
  'use strict';
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const ok = (...v) => v.every(x => typeof x === 'number' && isFinite(x));
  const DAY = 86400000;
  const DAILY_MAX = 8;     // 일별 자료: 명절 연휴까지 허용
  const MONTHLY_MAX = 85;  // 월별 수출: 그 달 1일부터. 11월 값은 다음 값이 나오는 1월 중순까지 정상
  const ymd = s => { const m = /^(\d{4})-(\d{2})(?:-(\d{2}))?/.exec(String(s || '')); return m ? `${m[1]}-${m[2]}-${m[3] || '01'}` : ''; };
  const fresh = (s, now, max) => { const d = ymd(s); return !!d && (now - new Date(d + 'T00:00:00+09:00')) / DAY <= max; };
  const md = s => ymd(s).slice(5).replace('-', '/');
  const jo = v => `${v > 0 ? '+' : v < 0 ? '−' : ''}${Math.abs(v / 1e6).toFixed(1)}조`;   // 백만원 → 조원
  const level = (a, b) => a && b ? 'good' : a || b ? 'mid' : 'bad';

  function judge(src, now) {
    const s = src || {}, rows = [];
    const add = (key, name, have, isFresh, date, make) => {
      const r = { key, name, date, state: 'none', value: '자료 없음', read: '이번 판단에서 뺐습니다', next: '' };
      if (have && !isFresh) r.value = '오래된 자료';
      if (have && isFresh) Object.assign(r, make());
      rows.push(r);
    };

    const b = s.breadth || {}, w = b.breadth || {}, p50 = w.pct_above_50, p200 = w.pct_above_200;
    add('breadth', '시장 폭', ok(p50, p200), fresh(b.as_of, now, DAILY_MAX), md(b.as_of), () => ({
      state: level(p50 >= 50, p200 >= 50),
      value: `50일선 위 ${p50.toFixed(1)}% · 200일선 위 ${p200.toFixed(1)}%`,
      read: `단기는 ${p50 >= 50 ? '오르는 종목이 더 많고' : '약한 종목이 더 많고'}, 장기는 ${p200 >= 50 ? '강한 편' : '아직 약함'}`,
      next: '둘 다 50% 이상이면 좋음, 둘 다 아래면 주의' }));

    const k = (b.index || {}).KOSPI || {}, flags = typeof k.above_50dma === 'boolean' && typeof k.above_200dma === 'boolean';
    add('trend', '코스피 추세', ok(k.close, k.drawdown_from_high_pct) && flags, fresh(k.date, now, DAILY_MAX), md(k.date), () => ({
      state: level(k.above_50dma, k.above_200dma),
      value: `${Math.round(k.close).toLocaleString('en-US')} · 1년 고점보다 ${Math.abs(k.drawdown_from_high_pct).toFixed(0)}% 낮음`,
      read: `50일선 ${k.above_50dma ? '위' : '아래'}, 200일선 ${k.above_200dma ? '위' : '아래'}`,
      next: '두 평균선 위면 좋음, 둘 다 아래면 주의' }));

    const f = s.flow || {}, m = (f.markets || {}).kospi || {}, f5 = (m.summary_5d || {}).foreign, f20 = (m.summary_20d || {}).foreign, fd = ((m.rows || [])[0] || {}).date;
    add('foreign', '외국인 수급', ok(f5, f20) && (m.rows || []).length >= 20, !f.stale && fresh(fd, now, DAILY_MAX), md(fd), () => ({
      state: f20 > 0 ? 'good' : f5 > 0 ? 'mid' : 'bad',
      value: `20일 ${jo(f20)} · 최근 5일 ${jo(f5)} 원`,
      read: f20 > 0 ? (f5 < 0 ? '20일로는 샀지만 최근에는 파는 중' : '사는 중') : f5 > 0 ? '최근 사기 시작' : f5 / 5 > f20 / 20 ? '팔고 있지만 속도는 줄어듦' : '파는 속도가 줄지 않음',
      next: '20일 합계가 플러스면 좋음, 둘 다 마이너스면 주의' }));

    const pick = id => ((s.credit || {}).results || []).find(r => r.id === id) || {};
    const h = pick('BAMLH0A0HYM2'), t = pick('DGS10');
    const v = h.latest_value, mid = h.median_1y, limit = Math.min(5, h.max_1y);
    add('credit', '미국 신용 위험', ok(v, mid, h.max_1y), fresh(h.latest_date, now, DAILY_MAX), md(h.latest_date), () => ({
      state: v >= limit ? 'bad' : v <= mid ? 'good' : 'mid',
      value: `위험 회사채 가산금리 ${v.toFixed(2)}%p${ok(t.latest_value) ? ` · 10년 금리 ${t.latest_value.toFixed(2)}%` : ''}`,
      read: v >= h.max_1y ? '최근 1년 중 가장 높음' : v >= 5 ? '5%p 이상으로 위험을 크게 보는 수준' : v <= mid ? '평소보다 낮아 안정적' : '위기는 아니지만 평소보다 높음',
      next: mid < limit ? `${mid.toFixed(2)} 이하면 좋음, ${limit.toFixed(2)} 이상이면 주의` : `${limit.toFixed(2)} 이상이면 주의, 그 아래면 좋음` }));

    const e = (s.trade || {}).summary || {}, period = (s.trade || {}).period, g = (s.world || {}).generated_at;
    const x = ((s.world || {}).all_markets || []).find(r => r.ticker === '^SOX') || {};
    // 수집기는 반도체 품목이 없으면 다른 최대 품목을 summary 에 넣는다
    const isChip = String(e.headline_label || '').includes('반도체'), exportFresh = fresh(period, now, MONTHLY_MAX);
    add('chip', '반도체 경기', ok(e.total_export_bn, e.yoy_pct, x.current, x.high_52w) && x.high_52w > 0 && isChip,
      exportFresh && fresh(g, now, DAILY_MAX), md(exportFresh ? g : period), () => {
      const off = (1 - x.current / x.high_52w) * 100, up = e.yoy_pct > 0, near = x.current >= x.high_52w * 0.8;
      return {
        state: level(up, near),
        value: `${Number(ymd(period).slice(5, 7))}월 반도체 수출 ${Math.round(e.total_export_bn)}억 달러 · 미국 반도체지수 1년 고점${off < 0.5 ? ' 부근' : `보다 ${off.toFixed(0)}% 낮음`}`,
        read: up ? (near ? '수출과 주가가 모두 좋음' : '수출은 늘었지만 주가는 크게 내려온 상태') : (near ? '주가는 버티지만 수출이 줄어듦' : '수출과 주가가 모두 약함'),
        next: '반도체 수출이 1년 전보다 늘고 지수가 고점의 80% 이상이면 좋음, 둘 다 아니면 주의' };
    });

    const n = st => rows.filter(r => r.state === st).length;
    const title = rows[0].state === 'none' ? '판단 보류'
      : p50 >= 50 ? (p200 >= 50 ? '상승이 넓게 퍼진 시장' : '장기 약세 속 단기 반등')
        : (p200 >= 50 ? '장기 강세 속 단기 조정' : '약한 종목이 더 많은 시장');
    return { title, rows, good: n('good'), mid: n('mid'), bad: n('bad'), none: n('none') };
  }

  const LOOK = { good: ['좋음', '#22c55e'], mid: ['보통', '#f59e0b'], bad: ['주의', '#f87171'], none: ['제외', '#94a3b8'] };
  function render(src, now) {
    const d = judge(src, now);
    const row = r => {
      const [word, color] = LOOK[r.state];
      return `<div style="display:flex;gap:10px;align-items:baseline;flex-wrap:wrap;padding:8px 0;border-top:1px solid var(--border);">
        <span style="flex:0 0 42px;text-align:center;font-size:0.6rem;font-weight:700;color:${color};border:1px solid ${color};border-radius:6px;padding:1px 0;">${word}</span>
        <span style="flex:0 0 104px;font-size:0.7rem;font-weight:700;">${r.name}</span>
        <span style="flex:1 1 240px;min-width:0;font-size:0.68rem;">${esc(r.value)}<span style="display:block;font-size:0.6rem;color:var(--text-muted);margin-top:2px;">${esc(r.read)}${r.date ? ` · ${esc(r.date)} 기준` : ''}</span></span>
        ${r.next ? `<span style="flex:1 1 200px;min-width:0;font-size:0.56rem;color:var(--text-muted);">${esc(r.next)}</span>` : ''}
      </div>`;
    };
    return `<section class="section-wrap" id="market-card-section">
      <div class="section-label" style="color:#22d3ee;">🧭 오늘의 시장 상황</div>
      <div class="glass-card" style="padding:14px 16px;">
      <div style="display:flex;gap:12px;align-items:baseline;flex-wrap:wrap;margin-bottom:10px;">
        <span style="font-size:1.05rem;font-weight:800;">${d.title}</span>
        <span style="font-size:0.62rem;color:var(--text-muted);">좋음 ${d.good} · 보통 ${d.mid} · 주의 ${d.bad}${d.none ? ` · 제외 ${d.none}` : ''}</span>
      </div>
      ${d.rows.map(row).join('')}
      <div style="font-size:0.56rem;color:var(--text-muted);margin-top:8px;line-height:1.5;">큰 제목은 시장 폭(시총 상위 약 800종목)만으로 정합니다. 외국인 수급은 코스피 시총 상위 400종목 합계입니다. 지금 상태를 읽는 표이며, 기준선이 앞으로의 수익을 맞히는지는 검증하지 않았습니다. 매수·매도 신호가 아닙니다.</div>
      </div></section>`;
  }

  // breadth 는 index.html 이 이미 받은 것을 넘겨받고(200KB), 나머지 작은 파일만 직접 받는다
  function start(breadth, rebuildNav) {
    const get = n => fetch(`./${n}.json?v=` + Date.now(), { cache: 'no-store' }).then(r => r.ok ? r.json() : null).catch(() => null);
    return Promise.all(['market_investor_breakdown', 'credit_spread', 'trade_data', 'overseas_market'].map(get)).then(([flow, credit, trade, world]) => {
      const box = document.createElement('div');
      box.innerHTML = render({ breadth, flow, credit, trade, world }, new Date());
      const old = document.getElementById('market-card-section'), app = document.getElementById('app') || document.body;
      const first = app.querySelector('.section-wrap');
      if (old) old.replaceWith(box.firstElementChild);
      else if (first) first.parentNode.insertBefore(box.firstElementChild, first);
      else app.appendChild(box.firstElementChild);
      if (rebuildNav) rebuildNav();
    }).catch(e => console.error('market card', e));
  }
  const api = { judge, render, start };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.MarketCard = api;
})(typeof window !== 'undefined' ? window : globalThis);
