/* 공매도 표의 대차잔고 표시 — loan_balance.json(KOFIA, 로컬 수집)에서 종목 한 개의 칸과 추이 문구를 만든다.
 * 색은 같은 표의 다른 열과 같다(늘면 초록, 줄면 빨강). 좋고 나쁨이 아니라 증감 방향이다. */
(function (root) {
  'use strict';

  const isNum = v => typeof v === 'number' && isFinite(v);
  const find = (d, code) => {
    const s = d && d.stocks && Object.prototype.hasOwnProperty.call(d.stocks, code) ? d.stocks[code] : null;
    return s && isNum(s.balance) ? s : null;
  };
  const man = v => Math.round(v / 1e4).toLocaleString('en-US');
  const shares = v => v >= 1e4 ? man(v) + '만주' : v.toLocaleString('en-US') + '주';
  const won = m => m >= 1e6 ? (m / 1e6).toFixed(1) + '조원' : Math.round(m / 100).toLocaleString('en-US') + '억원';   // m = 백만원
  const chg = (label, v) => isNum(v)
    ? `${label} <span style="color:${v > 0 ? '#22c55e' : v < 0 ? '#f87171' : 'var(--text-muted)'};font-family:var(--font-mono);">${v > 0 ? '+' : ''}${v.toFixed(1)}%</span>` : '';

  function cell(d, code) {
    const s = find(d, code);
    if (!s) return '—';
    const sub = [chg('5일', s.chg5_pct), chg('20일', s.chg20_pct)].filter(Boolean).join(' · ');
    return `<span style="font-family:var(--font-mono);"${isNum(s.amount) ? ` title="잔고 금액 ${won(s.amount)}"` : ''}>${shares(s.balance)}</span>`
      + (sub ? `<div style="font-size:0.48rem;color:var(--text-muted);white-space:nowrap;">${sub}</div>` : '');
  }

  function trend(d, code) {
    const s = find(d, code);
    const pts = s && Array.isArray(s.series) ? s.series.filter(isNum) : [];
    if (pts.length < 2) return '';
    const small = Math.max(...pts) < 1e5;   // 작은 잔고는 만주로 반올림하면 변화가 사라진다
    return `대차잔고 추이(${small ? '주' : '만주'}): ${pts.slice(-10).map(v => small ? v.toLocaleString('en-US') : man(v)).join(' → ')}`;
  }

  const api = { cell, trend };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.LoanBalanceView = api;
})(this);
