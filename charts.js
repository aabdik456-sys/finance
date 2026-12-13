/**
 * charts.js – small hand-written SVG charts (no library). Colours come from CSS variables so light/dark follow the theme.
 * Every mark that has a number carries data-tip="line|line" which app.js turns into a hover/tap tooltip.
 */
(function (root) {
  'use strict';
  var TAU = Math.PI * 2;

  /* ---------- formatting ---------- */
  function gbp(n, d) {
    if (n === null || n === undefined || isNaN(n)) return '–';
    var neg = n < 0, v = Math.abs(n);
    var s = v.toLocaleString('en-GB', { minimumFractionDigits: d === undefined ? 2 : d, maximumFractionDigits: d === undefined ? 2 : d });
    return (neg ? '-' : '') + '£' + s;
  }
  function gbp0(n) { return gbp(n, 0); }
  function pct(n) { return Math.round(n * 100) + '%'; }
  function dmy(d) { return d ? ('0' + d.getUTCDate()).slice(-2) + '/' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '/' + d.getUTCFullYear() : ''; }
  function dm(d) { var M = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']; return d ? d.getUTCDate() + ' ' + M[d.getUTCMonth()] : ''; }
  function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
  function tip(lines) { return ' data-tip="' + esc(lines.join('|')) + '"'; }
  function svg(w, h, label, inner, cls) {
    return '<svg viewBox="0 0 ' + w + ' ' + h + '" role="img" aria-label="' + esc(label) + '" class="' + (cls || '') + '" preserveAspectRatio="xMidYMid meet">' + inner + '</svg>';
  }
  var STATUS_VAR = { GREEN: 'var(--ok)', AMBER: 'var(--warn)', RED: 'var(--bad)', PENDING: 'var(--ink-faint)' };
  var STATUS_ICON = { GREEN: '✓', AMBER: '▲', RED: '✕', PENDING: '…' };

  /* ---------- pace dial: outer ring = time through the period, inner ring = allowance spent ---------- */
  function dial(o) {
    var S = 280, c = S / 2, r1 = 128, r2 = 100, w1 = 9, w2 = 22;
    var C1 = TAU * r1, C2 = TAU * r2;
    var tp = Math.max(0, Math.min(1, o.timePct)), sp = Math.max(0, Math.min(1, o.spendPct));
    var col = STATUS_VAR[o.status] || 'var(--ink-faint)';
    var notchA = tp * TAU - Math.PI / 2, nx1 = c + (r2 - w2 / 2 - 5) * Math.cos(notchA), ny1 = c + (r2 - w2 / 2 - 5) * Math.sin(notchA),
      nx2 = c + (r2 + w2 / 2 + 5) * Math.cos(notchA), ny2 = c + (r2 + w2 / 2 + 5) * Math.sin(notchA);
    var inner =
      '<circle cx="' + c + '" cy="' + c + '" r="' + r1 + '" class="trk" stroke-width="' + w1 + '"/>' +
      '<circle cx="' + c + '" cy="' + c + '" r="' + r1 + '" class="arc time" stroke-width="' + w1 + '" pathLength="100" stroke-dasharray="' + (tp * 100) + ' 100" style="--len:' + (tp * 100) + '" transform="rotate(-90 ' + c + ' ' + c + ')"' +
      tip(['Time through the period', o.timeText]) + '/>' +
      '<circle cx="' + c + '" cy="' + c + '" r="' + r2 + '" class="trk" stroke-width="' + w2 + '"/>' +
      '<circle cx="' + c + '" cy="' + c + '" r="' + r2 + '" class="arc" style="stroke:' + col + ';--len:' + (sp * 100) + '" stroke-width="' + w2 + '" pathLength="100" stroke-dasharray="' + (sp * 100) + ' 100" transform="rotate(-90 ' + c + ' ' + c + ')"' +
      tip(['Allowance spent', o.spendText]) + '/>' +
      (o.showNotch ? '<line x1="' + nx1.toFixed(1) + '" y1="' + ny1.toFixed(1) + '" x2="' + nx2.toFixed(1) + '" y2="' + ny2.toFixed(1) + '" class="notch"/>' : '');
    return svg(S, S, o.label, inner, 'dial');
  }

  /* ---------- donut ---------- */
  function donut(o) {
    var S = 220, c = S / 2, r = 78, sw = 30, C = TAU * r, total = o.items.reduce(function (s, i) { return s + i.value; }, 0);
    var inner = '<circle cx="' + c + '" cy="' + c + '" r="' + r + '" class="trk" stroke-width="' + sw + '"/>';
    if (total > 0) {
      var off = 0, gap = o.items.length > 1 ? 3 : 0;
      o.items.forEach(function (it) {
        var len = it.value / total * C;
        inner += '<circle cx="' + c + '" cy="' + c + '" r="' + r + '" fill="none" stroke-width="' + sw + '" style="stroke:' + it.color + '" stroke-dasharray="' + Math.max(0, len - gap) + ' ' + C +
          '" stroke-dashoffset="' + (-off) + '" transform="rotate(-90 ' + c + ' ' + c + ')"' + tip([it.name, gbp(it.value) + ' · ' + pct(it.value / total)]) + ' class="seg"/>';
        off += len;
      });
    }
    return svg(S, S, o.label, inner, 'donut');
  }

  /* ---------- goal ring ---------- */
  function ring(o) {
    var S = 120, c = S / 2, r = 46, sw = 11, C = TAU * r, p = Math.max(0, Math.min(1, o.pct));
    var inner = '<circle cx="' + c + '" cy="' + c + '" r="' + r + '" class="trk" stroke-width="' + sw + '"/>' +
      '<circle cx="' + c + '" cy="' + c + '" r="' + r + '" class="arc" stroke-width="' + sw + '" style="stroke:' + o.color + '" stroke-dasharray="' + (p * C) + ' ' + C + '" transform="rotate(-90 ' + c + ' ' + c + ')"' + tip(o.tip) + '/>';
    return svg(S, S, o.label, inner, 'ring');
  }

  /* ---------- shared axes ---------- */
  /* chart widths: app.js measures each chart's real container on a first pass, then renders again at that width (so text is never scaled) */
  var CW = { w: [], i: 0 };
  function cw() { var v = CW.w[CW.i++]; return v ? Math.max(260, Math.round(v)) : 640; }
  function niceMax(v) { var p = Math.pow(10, Math.floor(Math.log10(v || 1))), f = v / p, s = [1, 1.2, 1.5, 2, 2.5, 3, 4, 5, 6, 8, 10]; for (var k = 0; k < s.length; k++) if (f <= s[k] + 1e-9) return s[k] * p; return 10 * p; }
  function _unused(v) { var p = Math.pow(10, Math.floor(Math.log10(v || 1))), f = v / p; return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p; }

  /* ---------- Monzo spend per period against allowance and the amber limit ---------- */
  function spendBars(o) {
    var W = cw(), H = 250, L = 46, R = 10, T = 14, B = 30, n = o.data.length;
    var maxV = Math.max(o.amber * 1.12, Math.max.apply(null, o.data.map(function (d) { return d.spent; })) * 1.12), ymax = niceMax(maxV);
    var iw = W - L - R, ih = H - T - B, slot = iw / Math.max(n, 1), bw = Math.min(46, slot * 0.62);
    function y(v) { return T + ih - v / ymax * ih; }
    var g = '';
    [0, 0.5, 1].forEach(function (f) { var v = ymax * f; g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(v) + '" y2="' + y(v) + '" class="gl"/><text x="' + (L - 8) + '" y="' + (y(v) + 4) + '" class="ax" text-anchor="end">' + gbp0(v) + '</text>'; });
    o.data.forEach(function (d, i) {
      var x = L + slot * i + (slot - bw) / 2, h = Math.max(1, d.spent / ymax * ih), col = STATUS_VAR[d.status];
      g += '<path d="M' + x + ' ' + (y(0)) + 'v' + (-(h - 4)) + 'a4 4 0 0 1 4 -4h' + (bw - 8) + 'a4 4 0 0 1 4 4v' + (h - 4) + 'z" style="fill:' + col + '" class="bar' + (d.current ? ' cur' : '') + '"' +
        tip([d.label, 'Spent ' + gbp(d.spent), 'Allowance ' + gbp(d.allowance), (d.spent > d.allowance ? 'Over by ' + gbp(d.spent - d.allowance) : 'Under by ' + gbp(d.allowance - d.spent)), STATUS_ICON[d.status] + ' ' + d.status.toLowerCase()]) + '/>' +
        '<text x="' + (x + bw / 2) + '" y="' + (H - 10) + '" class="ax' + (d.current ? ' curtxt' : '') + '" text-anchor="middle">' + esc(slot < 56 ? String(d.label).split(' ')[0] : d.label) + '</text>';
    });
    g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(o.allowance) + '" y2="' + y(o.allowance) + '" class="ref dash"/><text x="' + (L + 4) + '" y="' + (y(o.allowance) + 14) + '" class="ax ref-t">Allowance ' + gbp0(o.allowance) + '</text>';
    g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(o.amber) + '" y2="' + y(o.amber) + '" class="ref dot"/><text x="' + (L + 4) + '" y="' + (y(o.amber) - 5) + '" class="ax ref-w">Limit ' + gbp0(o.amber) + '</text>';
    return svg(W, H, o.label, g, 'chart');
  }

  /* ---------- over / under the Monzo allocation, per period ---------- */
  function varianceBars(o) {
    var W = cw(), H = 200, L = 46, R = 10, T = 14, B = 30, n = o.data.length;
    var m = Math.max(40, Math.max.apply(null, o.data.map(function (d) { return Math.abs(d.diff); }))) * 1.15, ymax = niceMax(m);
    var iw = W - L - R, ih = H - T - B, slot = iw / Math.max(n, 1), bw = Math.min(46, slot * 0.62), mid = T + ih / 2;
    function y(v) { return mid - v / ymax * (ih / 2); }
    var g = '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + mid + '" y2="' + mid + '" class="axis0"/>' +
      '<text x="' + (L - 8) + '" y="' + (T + 8) + '" class="ax" text-anchor="end">+' + gbp0(ymax) + '</text><text x="' + (L - 8) + '" y="' + (T + ih) + '" class="ax" text-anchor="end">-' + gbp0(ymax) + '</text>' +
      '<text x="' + (W - R) + '" y="' + (T + 8) + '" class="ax ref-t" text-anchor="end">Over allocation</text><text x="' + (W - R) + '" y="' + (T + ih) + '" class="ax ref-t" text-anchor="end">Under allocation</text>';
    o.data.forEach(function (d, i) {
      var x = L + slot * i + (slot - bw) / 2, hh = Math.max(1, Math.abs(d.diff) / ymax * (ih / 2)), over = d.diff > 0;
      var yy = over ? mid - hh : mid;
      g += '<rect x="' + x + '" y="' + yy + '" width="' + bw + '" height="' + hh + '" rx="3" style="fill:' + (over ? 'var(--bad)' : 'var(--ok)') + '" class="bar' + (d.current ? ' cur' : '') + '"' +
        tip([d.label, (over ? 'Over by ' : 'Under by ') + gbp(Math.abs(d.diff)), 'Planned Monzo allocation ' + gbp(d.plan), 'Spent ' + gbp(d.spent)]) + '/>' +
        '<text x="' + (x + bw / 2) + '" y="' + (H - 10) + '" class="ax' + (d.current ? ' curtxt' : '') + '" text-anchor="middle">' + esc(slot < 56 ? String(d.label).split(' ')[0] : d.label) + '</text>';
    });
    return svg(W, H, o.label, g, 'chart');
  }

  /* ---------- what was put into Halifax per period against the target ---------- */
  function savingsBars(o) {
    var W = cw(), H = 220, L = 52, R = 10, T = 14, B = 30, n = o.data.length;
    var ymax = niceMax(Math.max(o.target * 1.15, Math.max.apply(null, o.data.map(function (d) { return d.saved; })) * 1.1));
    var iw = W - L - R, ih = H - T - B, slot = iw / Math.max(n, 1), bw = Math.min(46, slot * 0.62);
    function y(v) { return T + ih - v / ymax * ih; }
    var g = '';
    [0, 0.5, 1].forEach(function (f) { var v = ymax * f; g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(v) + '" y2="' + y(v) + '" class="gl"/><text x="' + (L - 8) + '" y="' + (y(v) + 4) + '" class="ax" text-anchor="end">' + gbp0(v) + '</text>'; });
    o.data.forEach(function (d, i) {
      var x = L + slot * i + (slot - bw) / 2, h = Math.max(1, d.saved / ymax * ih), col = STATUS_VAR[d.status] || STATUS_VAR.PENDING;
      g += '<path d="M' + x + ' ' + y(0) + 'v' + (-(h - 4)) + 'a4 4 0 0 1 4 -4h' + (bw - 8) + 'a4 4 0 0 1 4 4v' + (h - 4) + 'z" style="fill:' + col + '" class="bar' + (d.current ? ' cur' : '') + '"' +
        tip([d.label, 'Saved ' + gbp(d.saved), 'Target ' + gbp(o.target), STATUS_ICON[d.status] + ' ' + d.status.toLowerCase()]) + '/>' +
        '<text x="' + (x + bw / 2) + '" y="' + (H - 10) + '" class="ax' + (d.current ? ' curtxt' : '') + '" text-anchor="middle">' + esc(slot < 56 ? String(d.label).split(' ')[0] : d.label) + '</text>';
    });
    g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(o.target) + '" y2="' + y(o.target) + '" class="ref dash"/><text x="' + (W - R) + '" y="' + (y(o.target) - 5) + '" class="ax ref-t" text-anchor="end">Target ' + gbp0(o.target) + '</text>';
    return svg(W, H, o.label, g, 'chart');
  }

  /* ---------- spending through this period, day by day, against an even pace ---------- */
  function burn(o) {
    var W = cw(), H = 230, L = 46, R = 12, T = 14, B = 28, total = o.total;
    var ymax = niceMax(Math.max(o.amber * 1.08, (o.cum.length ? o.cum[o.cum.length - 1] : 0) * 1.15));
    var iw = W - L - R, ih = H - T - B;
    function x(day) { return L + (day / total) * iw; }
    function y(v) { return T + ih - v / ymax * ih; }
    var g = '';
    [0, 0.5, 1].forEach(function (f) { var v = ymax * f; g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(v) + '" y2="' + y(v) + '" class="gl"/><text x="' + (L - 8) + '" y="' + (y(v) + 4) + '" class="ax" text-anchor="end">' + gbp0(v) + '</text>'; });
    g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(o.allowance) + '" y2="' + y(o.allowance) + '" class="ref dash"/><text x="' + (L + 4) + '" y="' + (y(o.allowance) + 14) + '" class="ax ref-t">Allowance ' + gbp0(o.allowance) + '</text>';
    g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(o.amber) + '" y2="' + y(o.amber) + '" class="ref dot"/><text x="' + (L + 4) + '" y="' + (y(o.amber) - 5) + '" class="ax ref-w">Limit ' + gbp0(o.amber) + '</text>';
    g += '<line x1="' + x(0) + '" y1="' + y(0) + '" x2="' + x(total) + '" y2="' + y(o.allowance) + '" class="pace"/>';
    if (o.cum.length) {
      var d = 'M' + x(0) + ' ' + y(0);
      o.cum.forEach(function (v, i) { d += 'L' + x(i + 1) + ' ' + y(v); });
      var last = o.cum[o.cum.length - 1], lx = x(o.cum.length);
      g += '<path d="' + d + '" class="line" style="stroke:' + (o.color || 'var(--acc-monzo)') + '"/>' +
        '<circle cx="' + lx + '" cy="' + y(last) + '" r="5" style="fill:' + (o.color || 'var(--acc-monzo)') + '" class="dotm"' + tip(['Day ' + o.cum.length + ' of ' + total, 'Spent so far ' + gbp(last)]) + '/>';
    }
    [1, Math.round(total / 2), total].forEach(function (dd) { g += '<text x="' + x(dd) + '" y="' + (H - 8) + '" class="ax" text-anchor="middle">Day ' + dd + '</text>'; });
    return svg(W, H, o.label, g, 'chart');
  }

  /* ---------- Gatehouse growth projection ---------- */
  function projection(o) {
    var W = cw(), H = 180, L = 52, R = 12, T = 14, B = 28, n = o.values.length - 1;
    var ymax = niceMax(Math.max(o.goal * 1.05, o.values[n] * 1.05)), iw = W - L - R, ih = H - T - B;
    function x(m) { return L + m / n * iw; }
    function y(v) { return T + ih - v / ymax * ih; }
    var g = '';
    [0, 0.5, 1].forEach(function (f) { var v = ymax * f; g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(v) + '" y2="' + y(v) + '" class="gl"/><text x="' + (L - 8) + '" y="' + (y(v) + 4) + '" class="ax" text-anchor="end">' + gbp0(v) + '</text>'; });
    g += '<line x1="' + L + '" x2="' + (W - R) + '" y1="' + y(o.goal) + '" y2="' + y(o.goal) + '" class="ref dash"/><text x="' + (W - R) + '" y="' + (y(o.goal) - 5) + '" class="ax ref-t" text-anchor="end">Goal ' + gbp0(o.goal) + '</text>';
    var d = ''; o.values.forEach(function (v, i) { d += (i ? 'L' : 'M') + x(i) + ' ' + y(v); });
    g += '<path d="' + d + '" class="line" style="stroke:var(--acc-gatehouse)"/><circle cx="' + x(0) + '" cy="' + y(o.values[0]) + '" r="5" style="fill:var(--acc-gatehouse)"' + tip(['Now', gbp(o.values[0])]) + '/>';
    [0, 12, 24, 36].forEach(function (m) { if (m <= n) g += '<text x="' + x(m) + '" y="' + (H - 8) + '" class="ax" text-anchor="' + (m === 0 ? 'start' : m === 36 ? 'end' : 'middle') + '">' + (m === 0 ? 'Now' : '+' + m + ' months') + '</text>'; });
    return svg(W, H, o.label, g, 'chart');
  }

  root.FMCharts = { dial: dial, donut: donut, ring: ring, spendBars: spendBars, varianceBars: varianceBars, savingsBars: savingsBars, burn: burn, projection: projection,
    CW: CW, gbp: gbp, gbp0: gbp0, pct: pct, dmy: dmy, dm: dm, esc: esc, STATUS_ICON: STATUS_ICON };
})(window);
