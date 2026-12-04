(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ParcelCheck = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';
  const MAX_CENTS = 100000000000;
  function money(value) {
    if (value === null || value === undefined || String(value).trim() === '') return { error: '金额为空' };
    let s = String(value).normalize('NFKC').trim().replace(/^[¥￥]\s*/, '');
    if (!/^-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{1,2})?$/.test(s)) return { error: '金额须为数字且最多两位小数' };
    s = s.replace(/,/g, '');
    const neg = s.startsWith('-');
    const [a, b = ''] = s.replace(/^-/, '').split('.');
    const cents = Number(a) * 100 + Number(b.padEnd(2, '0'));
    if (!Number.isSafeInteger(cents) || cents > MAX_CENTS) return { error: '金额超出本工具支持范围' };
    return { cents: neg ? -cents : cents };
  }
  function identifier(value, upper = true) {
    if (value === null || value === undefined) return { error: '运单号为空' };
    if (typeof value === 'number' && (!Number.isSafeInteger(value) || Math.abs(value) >= 1e15)) return { error: '长单号为数字，可能已丢失精度；请从原系统导出文本单号' };
    let s = String(value).normalize('NFKC').trim().replace(/^'/, '');
    if (!s) return { error: '运单号为空' };
    if (/^[+-]?\d+(?:\.\d+)?[eE][+-]?\d+$/.test(s)) return { error: '单号为科学计数法；请从原系统导出文本单号' };
    if (s.length > 120 || /[\s\x00-\x1f]/.test(s)) return { error: '运单号包含空白或过长，请核实原始值' };
    return { id: upper ? s.toUpperCase() : s };
  }
  function parseDelimited(text) {
    text = String(text).replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
    if (!text.trim()) throw new Error('没有可读取的数据');
    const first = text.split('\n')[0];
    const delimiter = first.includes('\t') ? '\t' : ',';
    const rows = []; let row = [], cell = '', quoted = false, closed = false;
    const pushCell = () => { row.push(cell); cell = ''; closed = false; };
    const pushRow = () => { pushCell(); rows.push(row); row = []; };
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (quoted) {
        if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else { quoted = false; closed = true; } }
        else cell += c;
      } else if (c === '"') {
        if (cell || closed) throw new Error('CSV 引号格式错误，请从表格重新导出');
        quoted = true;
      } else if (c === delimiter) pushCell();
      else if (c === '\n') pushRow();
      else { if (closed && c.trim()) throw new Error('CSV 引号后的内容格式错误'); if (!closed) cell += c; }
    }
    if (quoted) throw new Error('CSV 引号未闭合');
    if (cell || row.length || closed) pushRow();
    return rows;
  }
  function csvCell(v) {
    let s = String(v ?? '');
    if (/^[\s]*[=+\-@]/.test(s) || /^\d{12,}$/.test(s) || /^0\d+$/.test(s)) s = "'" + s;
    return '"' + s.replace(/"/g, '""') + '"';
  }
  function csv(rows) { return '\uFEFF' + rows.map(r => r.map(csvCell).join(',')).join('\r\n'); }
  function format(cents) { return cents === null || cents === undefined ? '—' : (cents / 100).toFixed(2); }
  function safeAdd(a, b) {
    const n = a + b;
    if (!Number.isSafeInteger(n)) throw new Error('金额合计超出精确计算范围，请拆分账单');
    return n;
  }
  function reconcile(shipping, billing, options = {}) {
    const tolerance = options.tolerance ?? 1;
    if (!Number.isInteger(tolerance) || tolerance < 0) throw new Error('容差须为非负金额');
    const groups = new Map(), issues = [];
    const add = (rows, side, amountRequired) => {
      rows.forEach((row, i) => {
        const line = row.line ?? i + 2;
        const raw = row.id;
        const parsed = identifier(raw, options.upper !== false);
        const carrier = String(row.carrier ?? '').normalize('NFKC').trim();
        const errors = [];
        if (parsed.error) errors.push(parsed.error);
        if (options.useCarrier && !carrier) errors.push('快递公司为空');
        const amount = amountRequired ? money(row.amount) : { cents: null };
        if (amount.error) errors.push(amount.error);
        if (errors.length) issues.push({ side, line, id: String(raw ?? ''), value: String(row.amount ?? ''), reason: errors.join('；') });
        if (parsed.error || (options.useCarrier && !carrier)) return;
        const key = JSON.stringify([options.useCarrier ? carrier : '', parsed.id]);
        if (!groups.has(key)) groups.set(key, { id: parsed.id, carrier: options.useCarrier ? carrier : '', shipping: [], billing: [] });
        groups.get(key)[side].push({ line, cents: amount.error ? null : amount.cents, valid: !amount.error, raw: String(raw), value: String(row.amount ?? '') });
      });
    };
    add(shipping, 'shipping', !!options.compareAmounts);
    add(billing, 'billing', true);
    const results = [];
    for (const group of groups.values()) {
      const s = group.shipping, b = group.billing;
      const flags = [], labels = [];
      const flag = (code, label) => { flags.push(code); labels.push(label); };
      if (!s.length) flag('unmatched', '账单有记录，发货表未匹配');
      if (!b.length) flag('unmatched', '发货表有记录，账单未匹配');
      if (s.length > 1) flag('multiple', '发货表同单号多行，暂不比较应核金额');
      if (b.length > 1) flag('multiple', '账单同单号多行，可能含附加费或冲抵');
      if (s.some(x => !x.valid) || b.some(x => !x.valid)) flag('data', '金额格式有误，需先修正');
      const billed = b.length && b.every(x => x.valid) ? b.reduce((sum, x) => safeAdd(sum, x.cents), 0) : null;
      const expected = options.compareAmounts && s.length === 1 && s[0].valid ? s[0].cents : null;
      const delta = expected !== null && billed !== null ? safeAdd(billed, -expected) : null;
      if (delta !== null && Math.abs(delta) > tolerance) flag('amount', delta > 0 ? '账单合计高于应核金额' : '账单合计低于应核金额');
      results.push({ ...group, flags, labels, expected, billed, delta, status: flags.length ? '待复核' : '已匹配' });
    }
    results.sort((a, b) => Number(!!b.flags.length) - Number(!!a.flags.length) || a.id.localeCompare(b.id, 'zh-CN'));
    return {
      results, issues,
      stats: { shippingRows: shipping.length, billingRows: billing.length, total: results.length,
        matched: results.filter(x => x.shipping.length && x.billing.length).length,
        pending: results.filter(x => x.flags.length).length,
        amount: results.filter(x => x.flags.includes('amount')).length,
        issues: issues.length,
        unassigned: issues.filter(x => /单号|快递公司为空/.test(x.reason)).length },
      options: { ...options, tolerance }
    };
  }
  function demo() {
    return {
      shipping: [['运单号', '应核运费'], ['ZT0001', '5.00'], ['ZT0002', '6.00'], ['ZT0003', '8.00'], ['SF0004', '12.00'], ['SF0005', '10.00'], ['SF0005', '10.00'], ['00001234', '4.00'], ['123456789012345678', '8.00'], ['ZT0006', '3.00']],
      billing: [['物流单号', '结算金额'], ['ZT0001', '5.00'], ['ZT0002', '7.50'], ['ZT0003', '8.00'], ['ZT0003', '2.00'], ['SF0004', '12.00'], ['SF0004', '-2.00'], ['SF0005', '10.00'], ['00001234', '4.00'], ['123456789012345678', '8.00'], ['UNKNOWN9', '5.00'], ['1.234E+17', '6.00']]
    };
  }
  return { money, identifier, parseDelimited, csv, format, reconcile, demo };
});
