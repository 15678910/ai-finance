/* 포트폴리오 쏠림·동반 하락 점검 — 계산만 한다. 보유종목은 받은 자리(브라우저)에서만 쓰고 보내거나 저장하지 않는다.
 * 시세: stock_charts.json 의 {code: {d:[날짜], c:[종가]}} (국내 시총 상위, 최근 60거래일) */
(function (root) {
  'use strict';

  const MIN_OBS = 40;          // 이보다 겹치는 거래일이 적으면 계산하지 않는다
  const MAX_MOVE = 0.31;       // 국내 가격제한폭(30%) 밖의 변화는 분할·병합 등으로 보고 뺀다
  const BASKET = ['005930', '000660'];
  const SHOCKS = [10, 20, 30];
  const HIGH_CORR = 0.6;
  const NONE = '미분류';

  // 손으로 정한 분류. 없는 종목은 '미분류'로 드러낸다.
  const THEMES = {
    '반도체·AI 부품': { '005930': '삼성전자', '005935': '삼성전자우', '000660': 'SK하이닉스', '402340': 'SK스퀘어', '042700': '한미반도체', '009150': '삼성전기', '007660': '이수페타시스', '058470': '리노공업', '222800': '심텍', '353200': '대덕전자', '039030': '이오테크닉스', '403870': 'HPSP', '240810': '원익IPS', '036930': '주성엔지니어링', '000990': 'DB하이텍', '031980': '피에스케이홀딩스', '319660': '피에스케이', '095340': 'ISC', '281820': '케이씨텍', '095610': '테스', '064760': '티씨케이', '357780': '솔브레인', '131290': '티에스이', '080220': '제주반도체', '007810': '코리아써키트', '440110': '파두', '030530': '원익홀딩스' },
    '전력기기·원전': { '010120': 'LS ELECTRIC', '267260': 'HD현대일렉트릭', '298040': '효성중공업', '062040': '산일전기', '103590': '일진전기', '001440': '대한전선', '006260': 'LS', '000500': '가온전선', '229640': 'LS에코에너지', '034020': '두산에너빌리티', '052690': '한전기술' },
    '2차전지': { '373220': 'LG에너지솔루션', '006400': '삼성SDI', '003670': '포스코퓨처엠', '247540': '에코프로비엠', '086520': '에코프로', '450080': '에코프로머티', '066970': '엘앤에프', '020150': '롯데에너지머티리얼즈', '078600': '대주전자재료' },
    '방산': { '012450': '한화에어로스페이스', '272210': '한화시스템', '047810': '한국항공우주', '079550': 'LIG디펜스앤에어로스페이스', '064350': '현대로템' },
    '조선': { '329180': 'HD현대중공업', '009540': 'HD한국조선해양', '042660': '한화오션', '010140': '삼성중공업', '443060': 'HD현대마린솔루션', '082740': '한화엔진' },
    '자동차': { '005380': '현대차', '005385': '현대차우', '005387': '현대차2우B', '000270': '기아', '012330': '현대모비스', '018880': '한온시스템', '204320': 'HL만도' },
    '금융': { '105560': 'KB금융', '055550': '신한지주', '086790': '하나금융지주', '316140': '우리금융지주', '138040': '메리츠금융지주', '024110': '기업은행', '323410': '카카오뱅크', '032830': '삼성생명', '000810': '삼성화재', '005830': 'DB손해보험', '006800': '미래에셋증권', '071050': '한국금융지주', '005940': 'NH투자증권', '016360': '삼성증권', '039490': '키움증권', '138930': 'BNK금융지주', '175330': 'JB금융지주' },
    '바이오': { '207940': '삼성바이오로직스', '068270': '셀트리온', '196170': '알테오젠', '326030': 'SK바이오팜', '000250': '삼천당제약', '128940': '한미약품', '000100': '유한양행', '028300': 'HLB', '009420': '한올바이오파마', '302440': 'SK바이오사이언스', '298380': '에이비엘바이오', '141080': '리가켐바이오', '087010': '펩트론' },
    '인터넷·게임': { '035420': 'NAVER', '035720': '카카오', '259960': '크래프톤', '036570': 'NC', '251270': '넷마블', '263750': '펄어비스', '181710': 'NHN' },
    '로봇': { '277810': '레인보우로보틱스', '454910': '두산로보틱스', '108490': '로보티즈', '058610': '에스피지' },
  };
  const THEME_OF = Object.create(null);   // 백업 파일의 코드가 'constructor' 같은 값이어도 안전하게
  Object.keys(THEMES).forEach(t => Object.keys(THEMES[t]).forEach(c => { THEME_OF[c] = t; }));

  // 일별 수익률. 키에 앞뒤 날짜를 함께 넣어, 거래정지 등으로 구간이 다른 날끼리 비교하지 않는다.
  function returns(ch) {
    const out = new Map();
    if (!ch || !Array.isArray(ch.d) || !Array.isArray(ch.c)) return out;
    for (let i = 1; i < ch.c.length; i++) {
      if (!(ch.c[i - 1] > 0) || !(ch.c[i] > 0)) continue;
      if (ch.v && ch.v[i] === 0) continue;   // 거래정지일의 0% 는 실제 움직임이 아니다
      const r = ch.c[i] / ch.c[i - 1] - 1;
      if (Math.abs(r) <= MAX_MOVE) out.set(ch.d[i - 1] + '|' + ch.d[i], r);
    }
    return out;
  }

  // x 가 1% 움직일 때 y 의 움직임(beta)과 상관(r). 표본이 모자라거나 움직임이 없으면 null.
  function relate(x, y) {
    const a = [], b = [];
    x.forEach((v, k) => { if (y.has(k)) { a.push(v); b.push(y.get(k)); } });
    const n = a.length;
    if (n < MIN_OBS) return null;
    const ma = a.reduce((s, v) => s + v, 0) / n, mb = b.reduce((s, v) => s + v, 0) / n;
    let sab = 0, saa = 0, sbb = 0;
    for (let i = 0; i < n; i++) { const p = a[i] - ma, q = b[i] - mb; sab += p * q; saa += p * p; sbb += q * q; }
    if (saa < 1e-12 || sbb < 1e-12) return null;
    return { r: sab / Math.sqrt(saa * sbb), beta: sab / saa, n };
  }

  function basketReturns(charts) {
    const legs = BASKET.map(c => returns(charts[c])), out = new Map();
    legs[0].forEach((v, k) => { if (legs.every(l => l.has(k))) out.set(k, legs.reduce((s, l) => s + l.get(k), 0) / legs.length); });
    return out.size >= MIN_OBS ? out : null;
  }

  function analyze(rows, charts) {
    charts = charts || {};
    const by = new Map(), unpriced = [];
    (rows || []).forEach(r => {
      if (r.val == null || !isFinite(r.val)) { unpriced.push({ code: r.code, name: r.name }); return; }
      if (!(r.val > 0)) return;
      const cur = by.get(r.code);
      if (cur) cur.val += r.val; else by.set(r.code, { code: r.code, name: r.name, val: r.val });
    });
    const items = [...by.values()].sort((a, b) => b.val - a.val);
    const total = items.reduce((s, x) => s + x.val, 0);
    const basket = basketReturns(charts), ret = Object.create(null);
    items.forEach(x => {
      x.w = x.val / total;
      x.theme = THEME_OF[x.code] || NONE;
      ret[x.code] = returns(charts[x.code]);
      const rel = basket && relate(basket, ret[x.code]);
      x.beta = rel ? rel.beta : null;
    });

    const tw = Object.create(null);
    items.forEach(x => { tw[x.theme] = (tw[x.theme] || 0) + x.w; });
    const themes = Object.keys(tw).map(name => ({ name, w: tw[name] })).sort((a, b) => b.w - a.w);

    const pairs = [];
    items.forEach((x, i) => items.slice(i + 1).forEach(y => {
      const rel = relate(ret[x.code], ret[y.code]);
      if (rel) pairs.push({ a: x.code, b: y.code, an: x.name, bn: y.name, r: rel.r, w: x.w + y.w });
    }));
    pairs.sort((a, b) => b.r - a.r);

    const measured = items.filter(x => x.beta != null), mv = measured.reduce((s, x) => s + x.val, 0);
    // 반대로 움직인 종목의 이익은 더하지 않고(최소 0), 손실은 전액까지만 센다.
    const scenarios = mv > 0 ? SHOCKS.map(shock => {
      const loss = measured.reduce((s, x) => s + x.val * Math.min(1, Math.max(0, x.beta) * shock / 100), 0);
      return { shock, loss, rate: loss / mv };
    }) : null;
    const dates = (charts[BASKET[0]] || {}).d || [];
    return {
      total, items, themes, pairs, scenarios, unpriced,
      effectiveN: total ? 1 / items.reduce((s, x) => s + x.w * x.w, 0) : 0,
      avgCorr: pairs.length ? pairs.reduce((s, p) => s + p.r, 0) / pairs.length : null,
      coverage: total ? mv / total : 0,
      unmeasured: items.filter(x => x.beta == null).map(x => ({ code: x.code, name: x.name })),
      asof: dates[dates.length - 1] || null, loaded: dates.length > 0,
    };
  }

  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
  const pct = v => Math.round(v * 100) + '%';
  const won = v => Math.round(v).toLocaleString('ko-KR');
  const MUTED = 'color:var(--text-muted);', MONO = 'font-family:var(--font-mono);';

  function bar(label, w, note) {
    return `<div style="display:flex;align-items:center;gap:8px;font-size:0.62rem;margin:3px 0;">
      <span style="flex:0 0 104px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--text-bright);" title="${esc(label)}">${esc(label)}</span>
      <span style="flex:1;height:7px;border-radius:4px;background:rgba(255,255,255,0.06);overflow:hidden;"><span style="display:block;height:100%;width:${(w * 100).toFixed(1)}%;background:#60a5fa;border-radius:4px;"></span></span>
      <span style="flex:0 0 38px;text-align:right;${MONO}">${pct(w)}</span>${note == null ? '' : `<span style="flex:0 0 72px;text-align:right;${MONO}${MUTED}">${note}</span>`}</div>`;
  }
  const box = (title, body) => `<div style="padding:9px 11px;background:rgba(255,255,255,0.03);border-radius:8px;"><div style="font-size:0.62rem;font-weight:700;color:var(--text-bright);margin-bottom:5px;">${title}</div>${body}</div>`;
  const note = t => `<div style="font-size:0.54rem;${MUTED}margin-top:5px;line-height:1.6;">${t}</div>`;

  function html(a) {
    const names = l => l.map(x => esc(x.name || x.code)).join(', ');
    const unpriced = a.unpriced.length ? note(`현재가가 없어 비중에서도 뺀 종목: ${names(a.unpriced)}`) : '';
    if (!a.total) return `<div style="font-size:0.64rem;${MUTED}padding:8px 2px;">현재가가 있는 보유 종목이 없습니다. 💼 보유·매매 탭에서 종목을 추가하면 쏠림을 계산합니다.</div>${unpriced}`;

    const top = a.items[0];
    const head = `<div style="font-size:0.66rem;line-height:1.7;margin-bottom:8px;">가장 큰 종목은 <b>${esc(top.name)}</b> ${pct(top.w)}, 가장 큰 테마는 <b>${esc(a.themes[0].name)}</b> ${pct(a.themes[0].w)}입니다. 비중만 보면 <b>같은 금액으로 ${a.effectiveN.toFixed(1)}종목</b>을 가진 것과 비슷합니다(종목 간 상관은 반영하지 않은 값).</div>`;

    const scen = a.scenarios ? `<table style="width:100%;border-collapse:collapse;font-size:0.62rem;"><thead><tr style="${MUTED}font-size:0.54rem;"><th style="text-align:left;font-weight:500;padding:2px 0;">대형 반도체 하락</th><th style="text-align:right;font-weight:500;">추정 손실(원)</th><th style="text-align:right;font-weight:500;">손실률</th></tr></thead><tbody>${a.scenarios.map(s =>
      `<tr style="border-top:1px solid rgba(255,255,255,0.05);"><td style="padding:4px 0;">−${s.shock}%</td><td style="text-align:right;${MONO}color:#f87171;">${s.loss ? '−' : ''}${won(s.loss)}</td><td style="text-align:right;${MONO}color:#f87171;">${s.rate ? '−' : ''}${(s.rate * 100).toFixed(1)}%</td></tr>`).join('')}</tbody></table>
      ${note(`삼성전자·SK하이닉스 평균이 이만큼 떨어질 때, 각 종목이 최근 60거래일에 함께 움직인 정도(민감도)대로 떨어진다고 가정한 값입니다. 보유 평가액의 <b>${pct(a.coverage)}</b>만 계산에 들어갔고, 손실률도 그 금액 기준입니다. 반도체와 반대로 움직인 종목은 이익을 더하지 않고 손실 0으로 셉니다.`)}`
      : `<div style="font-size:0.62rem;${MUTED}">${a.loaded ? '거래일이 모자라거나 시세 이력이 있는 종목이 없어 계산하지 못했습니다.' : '시세 이력을 받지 못했습니다. <button onclick="__pfRiskRetry()" style="font-size:0.6rem;background:rgba(96,165,250,0.16);color:#60a5fa;border:none;border-radius:5px;padding:3px 9px;cursor:pointer;">다시 받기</button>'}</div>`;
    const missing = a.unmeasured.length ? note(`계산에서 빠진 종목(손실이 없다는 뜻이 아님): ${names(a.unmeasured)}`) : '';

    const high = a.pairs.filter(p => p.r >= HIGH_CORR);
    const corr = a.pairs.length ? `<div style="font-size:0.62rem;margin-bottom:4px;">평균 상관 <b style="${MONO}">${a.avgCorr.toFixed(2)}</b> · ${HIGH_CORR} 이상으로 같이 움직인 쌍 <b>${high.length}</b>/${a.pairs.length}</div>${a.pairs.slice(0, 6).map(p =>
      `<div style="display:flex;gap:8px;font-size:0.62rem;padding:3px 0;border-top:1px solid rgba(255,255,255,0.05);"><span style="flex:1;">${esc(p.an)} · ${esc(p.bn)}</span><span style="${MUTED}">합산 비중 ${pct(p.w)}</span><b style="${MONO}width:38px;text-align:right;color:${p.r >= HIGH_CORR ? '#fbbf24' : 'var(--text)'};">${p.r.toFixed(2)}</b></div>`).join('')}${note('1에 가까울수록 같은 날 같은 방향으로 움직였습니다. 상관이 높은 순 최대 6쌍.')}`
      : `<div style="font-size:0.62rem;${MUTED}">시세 이력이 있는 종목이 2개 이상일 때 표시합니다.</div>`;

    return `${head}<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:10px;align-items:start;">
      ${box('반도체가 급락하면', scen + missing)}
      ${box('테마 비중', a.themes.map(t => bar(t.name, t.w)).join('') + note('분류는 손으로 정한 주요 종목 목록입니다. 목록에 없으면 미분류로 표시합니다.'))}
      ${box('종목 비중과 반도체 민감도', a.items.slice(0, 12).map(x => bar(x.name, x.w, x.beta == null ? '—' : x.beta.toFixed(2) + '배')).join('') + (a.items.length > 12 ? note(`비중이 큰 12종목만 표시(전체 ${a.items.length}종목)`) : ''))}
      ${box('같이 움직인 종목', corr)}
    </div>${unpriced}${note(`시세 이력 ${esc(a.asof || '없음')} 기준. 과거 움직임으로 만든 가정이며 예측이나 매매 권유가 아닙니다. 실제 급락 때는 종목들이 평소보다 더 함께 떨어져 손실이 커질 수 있습니다. 이 계산은 브라우저 안에서만 하며 수량·금액을 보내지 않습니다. 다만 실시간 시세 기능은 이 계산과 별개로 보유 종목코드를 시세 프록시에 보냅니다.`)}`;
  }

  const api = { analyze, html, THEMES };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.PortfolioRisk = api;
})(this);
