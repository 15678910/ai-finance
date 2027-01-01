/* 거래량 돌파 후보 — 저녁 확정(volume_picks.json)과 장중 후보(중계 서버 시세)를 한 섹션에 보인다.
 * judge()는 core/volume_rules.py 와 같은 규칙이다. 한쪽을 고치면 다른 쪽도 고친다(tests/test_volume_picks_view.py 가 비교). */
(function (root) {
  'use strict';
  const VOL_X = 2, WICK_OK = 0.3, WICK_BAD = 0.5, DIST_MAX = 1.15, SURGE_5D = 1.2;
  // 시각별 누적 거래량 비중 — 국내 60종목 354일치 분봉의 중앙값(2026-12-21~30)
  const CURVE = [[570, .126], [585, .174], [600, .217], [630, .293], [660, .366], [690, .424], [720, .479], [750, .531], [780, .584],
    [810, .641], [840, .709], [870, .781], [900, .862], [919, .935], [930, 1]];
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const num = v => Number(v).toLocaleString('en-US');

  function share(hm) {
    const t = +hm.slice(0, 2) * 60 + +hm.slice(2);
    if (t < CURVE[0][0]) return 0;
    for (let i = 1; i < CURVE.length; i++) {
      const [a, x] = CURVE[i - 1], [b, y] = CURVE[i];
      if (t < b) return x + (y - x) * (t - a) / (b - a);
    }
    return 1;
  }

  function judge(b, o, h, l, c, v) {
    if (!b || ![o, h, l, c, v].every(x => x > 0)) return null;
    const m20 = (b.s19 + c) / 20, m60 = (b.s59 + c) / 60, rng = h - l;
    const wick = rng > 0 ? (h - Math.max(o, c)) / rng : 0, volX = v / b.v20, prevX = v / b.v1;
    const lines = [[20, b.m20, m20], [60, b.m60, m60]].filter(([, before, now]) => b.c1 <= before && c > now).map(x => x[0]);
    const dist = c / m20, surge = c / b.c5, avoid = [], pct = x => (x >= 1 ? '+' : '') + Math.round((x - 1) * 100) + '%';
    if (volX >= VOL_X) {
      if (c < o && wick >= WICK_BAD) avoid.push('대량 거래에 윗꼬리가 긴 음봉');
      if (dist >= DIST_MAX || surge >= SURGE_5D) avoid.push(`이미 급등 (20일선 대비 ${pct(dist)}, 5일 ${pct(surge)})`);
    }
    return {
      signal: volX >= VOL_X && prevX >= VOL_X && c > o && wick <= WICK_OK && lines.length > 0 && !avoid.length,
      avoid, lines, vol_x: Math.round(volX * 100) / 100, vol_prev_x: Math.round(prevX * 100) / 100,
      dist20: Math.round((dist - 1) * 1000) / 10, wick: Math.round(wick * 100), broke_peak: c > b.pk,
    };
  }

  // now = {date:'YYYY-MM-DD', hm:'HHMM'} (KST). status: ok · early · closed · settled · stale · relay
  function evaluate(base, quotes, now) {
    const out = { status: 'ok', candidates: [], avoid: [], checked: 0, hm: now.hm };
    const end = status => Object.assign(out, { status });
    if (base.as_of >= now.date) return end('settled');
    const codes = Object.keys(quotes).filter(c => Object.prototype.hasOwnProperty.call(base.stocks, c));
    if (!codes.length) return end('error');
    if (codes.every(c => quotes[c].volume === undefined)) return end('relay');
    const today = codes.filter(c => String(quotes[c].at || '').slice(0, 10) === now.date);
    if (!today.length) return end('closed');
    const part = share(now.hm);
    if (!part) return end('early');
    let off = 0;
    for (const code of today) {
      const q = quotes[code], b = base.stocks[code], prev = q.close / (1 + q.change / 100);
      if (!(Math.abs(prev / b.c1 - 1) <= 0.01)) { off++; continue; }
      const j = judge(b, q.open, q.high, q.low, q.close, q.volume / part);
      if (!j) continue;
      out.checked++;
      const row = Object.assign(j, { code, name: b.n, market: b.m, mcap_b: b.cap, sectors: b.s, close: q.close, chg: q.change, live: true, now_x: Math.round(q.volume / b.v20 * 100) / 100 });
      if (row.avoid.length) out.avoid.push(row); else if (row.signal) out.candidates.push(row);
    }
    if (off > today.length / 2) return Object.assign(end('stale'), { candidates: [], avoid: [] });
    out.candidates.sort((a, b) => b.vol_x - a.vol_x);
    return out;
  }

  const MSG = {
    wait: '장중 시세를 받는 중입니다.',
    off: '장중(평일 09:30~)에 대시보드를 열어 두면 1분마다 후보를 찾습니다.',
    early: '09:30부터 판정합니다. 개장 직후에는 하루 거래량을 추정하기 어렵습니다.',
    closed: '오늘 체결된 시세가 없습니다(개장 전 또는 휴장일).',
    settled: '오늘 저녁 확정이 끝났습니다. ‘저녁 확정’ 탭을 보세요.',
    stale: '기준 데이터가 오래되어 장중 판정을 멈췄습니다. PC의 18:30 수집이 빠졌는지 확인하세요.',
    relay: '중계 서버가 거래량을 보내지 않습니다. Cloudflare에서 naver-stock-proxy-worker.js 를 재배포하면 켜집니다.',
    error: '중계 서버에서 시세를 받지 못했습니다. 1분 뒤 다시 시도합니다.',
  };
  const signed = (v, unit, d) => `<span style="color:${v > 0 ? '#22c55e' : v < 0 ? '#f87171' : 'var(--text-muted)'};font-family:var(--font-mono);">${v > 0 ? '+' : ''}${d == null ? num(v) : Number(v).toFixed(d)}${unit}</span>`;
  const eok = v => signed(Math.round(v / 1e8), '억');
  const chip = (t, col) => `<span style="font-size:0.52rem;color:${col};border:1px solid ${col};border-radius:6px;padding:0 5px;margin-right:4px;white-space:nowrap;">${esc(t)}</span>`;

  function rowHtml(r, d, s) {
    const td = (x, a) => `<td style="padding:5px 6px;text-align:${a || 'right'};font-size:0.6rem;">${x}</td>`;
    const tags = [r.both ? chip('외국인·기관 동반', '#22c55e') : '', r.broke_peak ? chip('3개월 매물대 위', '#22d3ee') : '',
      ...(r.sectors || []).map(i => chip(d.sectors[i], '#a78bfa'))].join('');
    const flow = r.live ? '<span style="color:var(--text-muted);">마감 후 확인</span>' : `외 ${eok(r.foreign)} · 기 ${eok(r.inst)} · 개 ${eok(r.indiv)}`;
    const code = /^[0-9][0-9A-Z]{5}$/.test(r.code) ? r.code : '', open = s.picked === r.code;
    const main = `<tr onclick="VolumePicks.pick('${code}')" style="cursor:pointer;border-bottom:1px solid rgba(255,255,255,0.05);">
      ${td(`<b style="color:var(--text-bright);">${esc(r.name)}</b> <span style="font-size:0.5rem;color:var(--text-muted);">${code} · ${esc(r.market)} · ${Number(r.mcap_b).toFixed(1)}조</span><div style="margin-top:2px;">${tags}</div>${r.avoid.map(x => `<div style="color:#f87171;font-size:0.54rem;">⚠ ${esc(x)}</div>`).join('')}`, 'left')}
      ${td(num(r.close))}${td(signed(r.chg, '%', 1))}
      ${td(`${r.vol_x.toFixed(1)}배${r.live ? `<div style="font-size:0.5rem;color:var(--text-muted);">하루 추정 · 현재 ${r.now_x.toFixed(1)}배</div>` : ''}`)}
      ${td(r.lines.length ? r.lines.map(n => n + '일선').join('·') + ' 돌파' : '—')}${td(signed(r.dist20, '%', 1))}${td(flow)}</tr>`;
    if (!open) return main;
    const chart = typeof root.__mgTvChart === 'function' ? root.__mgTvChart(r.code) : '차트는 시장폭 게이트 섹션이 로드된 뒤 표시됩니다.';
    return main + `<tr><td colspan="7" style="padding:6px;font-size:0.56rem;">${chart}</td></tr>`;
  }

  function historyHtml(d) {
    const cell = (h, n) => h['r' + n] == null ? '대기' : `${signed(h['r' + n], '%', 1)} <span style="font-size:0.5rem;color:var(--text-muted);">초과 ${signed(h['x' + n], '%p', 1)}</span>`;
    return (d.history || []).map(h => `<tr style="border-bottom:1px solid rgba(255,255,255,0.05);font-size:0.6rem;"><td style="padding:4px 6px;">${esc(h.date)}${h.seeded ? ' <span style="font-size:0.5rem;color:var(--text-muted);">소급</span>' : ''}</td>
      <td style="padding:4px 6px;">${esc(h.name)}${h.both ? ' ' + chip('동반', '#22c55e') : ''}</td><td style="padding:4px 6px;text-align:right;">${cell(h, 5)}</td><td style="padding:4px 6px;text-align:right;">${cell(h, 10)}</td></tr>`).join('');
  }

  function render(d, s) {
    const live = s.live || { status: 'off', candidates: [], avoid: [] }, tab = s.tab || 'confirmed';
    const has = r => s.sector == null || s.sector < 0 || (r.sectors || []).includes(s.sector);
    const lists = { live: live.candidates, confirmed: d.confirmed, waiting: d.waiting, avoid: d.avoid.concat(live.avoid) };
    const btn = (on, label, act) => `<button onclick="${act}" style="font-size:0.58rem;padding:3px 9px;border-radius:9px;cursor:pointer;border:1px solid ${on ? '#22d3ee' : 'rgba(255,255,255,0.15)'};background:${on ? 'rgba(34,211,238,0.15)' : 'transparent'};color:${on ? '#22d3ee' : 'var(--text-muted)'};">${esc(label)}</button>`;
    const names = { live: '장중 후보', confirmed: '저녁 확정', waiting: '수급 미충족', avoid: '회피', history: '성적' };
    const tabs = Object.keys(names).map(k => btn(tab === k, names[k] + (lists[k] ? ' ' + lists[k].filter(has).length : ''), `VolumePicks.set('tab','${k}')`)).join('');
    const sectors = [[-1, '전체 업종']].concat(d.sectors.map((n, i) => [i, n])).map(([i, n]) => btn((s.sector == null ? -1 : s.sector) === i, n, `VolumePicks.set('sector',${i})`)).join('');
    const stat = (n, from) => { const x = (from || d.stats)['d' + n]; return x && x.n ? `${n}일 뒤 중앙값 ${signed(x.median, '%', 1)}, 시장 대비 ${signed(x.excess, '%p', 1)}, 시장을 이긴 비율 ${x.win}% (${x.n}건)` : `${n}일 뒤 기록 없음`; };
    const old = d.stats.seeded, seeded = old && old.d5 && old.d5.n ? `<div style="font-size:0.54rem;color:var(--text-muted);">소급 참고: ${stat(5, old)}<br>${stat(10, old)}<br>소급분은 지금 시총으로 과거 종목을 골라 실제와 차이가 날 수 있습니다.</div>` : '';
    const th = (t, i) => `<th style="padding:4px 6px;text-align:${i ? 'right' : 'left'};font-size:0.54rem;color:var(--text-muted);font-weight:500;">${t}</th>`;
    let body;
    if (tab === 'history') {
      body = `<table style="width:100%;border-collapse:collapse;"><thead><tr>${['확정일', '종목'].map(t => th(t, 0)).join('')}${['5일 뒤', '10일 뒤'].map(t => th(t, 1)).join('')}</tr></thead><tbody>${historyHtml(d)}</tbody></table>`;
    } else {
      const rows = lists[tab].filter(has);
      const note = tab === 'live' && live.status !== 'ok' ? MSG[live.status] : rows.length ? '' : '조건에 맞는 종목이 없습니다.';
      body = (tab === 'live' && live.status === 'ok' ? `<div style="font-size:0.54rem;color:var(--text-muted);margin-bottom:4px;">${esc(live.hm.slice(0, 2) + ':' + live.hm.slice(2))} 기준 · ${live.checked}종목 확인 · 1분마다 갱신</div>` : '')
        + (note ? `<div style="padding:12px;font-size:0.62rem;color:var(--text-muted);text-align:center;">${esc(note)}</div>`
          : `<table style="width:100%;border-collapse:collapse;min-width:680px;"><thead><tr>${['종목', '가격', '등락', '거래량 (20일 평균 대비)', '이평선', '20일선 이격', '수급'].map(th).join('')}</tr></thead><tbody>${rows.map(r => rowHtml(r, d, s)).join('')}</tbody></table>`);
    }
    return `<section class="section-wrap" id="volume-picks-section">
      <div class="section-label" style="color:#22d3ee;">📊 거래량 돌파 후보 <span style="font-size:0.6rem;color:var(--text-muted);">확정 기준일 ${esc(d.as_of)} · 갱신 ${esc(d.generated_at)}</span></div>
      <div class="glass-card" style="padding:14px 16px;">
        <div style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:6px;">${tabs}</div>
        <div style="display:flex;gap:5px;flex-wrap:wrap;margin-bottom:8px;">${sectors}</div>
        <div style="font-size:0.6rem;margin-bottom:8px;line-height:1.6;color:var(--text);">지금까지 성적: ${stat(5)}<br>${stat(10)}${seeded}</div>
        <div style="overflow-x:auto;">${body}</div>
        <div style="font-size:0.54rem;color:var(--text-muted);margin-top:9px;line-height:1.5;">관찰 목록이며 매수 신호가 아닙니다. 시총 5,000억 이상에서 거래량이 전일과 20일 평균의 2배 이상, 윗꼬리가 짧은 양봉, 20일선이나 60일선 첫 돌파를 모두 만족한 종목입니다. 저녁 확정은 그날 외국인이나 기관이 순매수한 종목만 남깁니다.</div>
      </div></section>`;
  }

  // ── 화면 연결 ──
  const st = { tab: 'confirmed', sector: -1, live: null, picked: null };
  let data = null, rebuildNav = null, proxy = '', timer = null, busy = false, loaded = 0, doneDay = '';
  function draw() {
    if (!data) return;
    const old = document.getElementById('volume-picks-section'), html = render(data, st);
    if (old) { old.outerHTML = html; return; }
    const box = document.createElement('div'); box.innerHTML = html;
    const anchor = ['market-gate-section', 'market-cap-tracker-section'].map(i => document.getElementById(i)).find(Boolean);
    if (anchor) anchor.insertAdjacentElement('afterend', box.firstElementChild);
    else (document.getElementById('app') || document.body).appendChild(box.firstElementChild);
    if (rebuildNav) rebuildNav();
  }
  function kst() {
    const t = new Date(Date.now() + 9 * 3600e3).toISOString();
    return { date: t.slice(0, 10), hm: t.slice(11, 13) + t.slice(14, 16), day: new Date(Date.now() + 9 * 3600e3).getUTCDay() };
  }
  // 밤새 열어 둔 탭은 기준값이 어제 것이다 — 날짜가 바뀌었거나, 기준이 오래됐거나, 저녁 확정이 나올 시간이면 10분에 한 번 다시 받는다
  async function reload(now) {
    const day = new Date(loaded + 9 * 3600e3).toISOString().slice(0, 10), stale = st.live && st.live.status === 'stale';
    const due = data.base.as_of < now.date && (stale || now.hm >= '1830');
    if (day === now.date && !(due && Date.now() - loaded >= 600e3)) return;
    loaded = Date.now();
    try {
      const r = await fetch('./volume_picks.json?v=' + loaded, { cache: 'no-store' }), d = r.ok ? await r.json() : null;
      if (d && d.base && d.base.as_of > data.base.as_of) { data = d; st.live = null; draw(); }
    } catch (e) { /* 다음 차례에 다시 받는다 */ }
  }
  async function poll() {
    const now = kst();
    if (busy || document.hidden || now.day === 0 || now.day === 6 || now.hm < '0900' || now.hm >= '2000') return;
    await reload(now);
    if (data.base.as_of >= now.date) { st.live = evaluate(data.base, {}, now); draw(); return; }
    if (now.hm < '0930') { st.live = { status: 'early', candidates: [], avoid: [] }; draw(); return; }
    if (doneDay === now.date) return;              // 휴장일이거나 마감 뒤 마지막 판정이 끝났다
    busy = true;
    try {
      const codes = Object.keys(data.base.stocks), quotes = {};
      for (let i = 0; i < codes.length; i += 60) {
        const r = await fetch(proxy + '?codes=' + codes.slice(i, i + 60).join(','), { cache: 'no-store' });
        if (!r.ok) throw new Error('relay ' + r.status);
        const part = await r.json();
        Object.assign(quotes, part);
        const first = Object.values(part);
        if (i === 0 && first.length && first.every(q => q.volume === undefined)) break;   // 구버전 중계 서버면 나머지를 부르지 않는다
      }
      st.live = evaluate(data.base, quotes, kst());
      if (st.live.status === 'closed' || (st.live.status === 'ok' && now.hm >= '1540')) doneDay = now.date;
    } catch (e) {
      st.live = { status: 'error', candidates: [], avoid: [] };
    } finally { busy = false; }
    draw();
  }
  function start(d, relayUrl, onInsert) {
    if (!d || !d.base) return;
    data = d; proxy = relayUrl; rebuildNav = onInsert; loaded = Date.now();
    draw();
    if (proxy && !timer) { poll(); timer = setInterval(poll, 60000); }
  }
  function set(key, value) { st[key] = value; st.picked = null; draw(); }
  function pick(code) {
    st.picked = st.picked === code ? null : code;
    if (st.picked && root.__mgLoadCharts) root.__mgLoadCharts(code, draw);
    draw();
  }
  const api = { judge, evaluate, render, share, start, set, pick };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.VolumePicks = api;
})(typeof window !== 'undefined' ? window : globalThis);
