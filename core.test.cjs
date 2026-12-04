const assert = require('node:assert/strict');
const test = require('node:test');
const P = require('./core.js');
test('金额用整数分，合法千分位、退款及边界', () => {
  assert.equal(P.money('1,234.56').cents, 123456); assert.equal(P.money('¥0.10').cents, 10); assert.equal(P.money('-2.00').cents, -200);
  for (const v of ['', '1,2', '0.001', 'NaN', '=1+1', Infinity, '10000000000000000']) assert.ok(P.money(v).error, v);
});
test('单号保留前导零/长文本，拒绝丢失精度与科学计数法', () => {
  assert.equal(P.identifier(' 00001234 ').id, '00001234'); assert.equal(P.identifier('123456789012345678').id, '123456789012345678');
  assert.ok(P.identifier(123456789012345678).error); assert.ok(P.identifier('1.23E+17').error); assert.equal(P.identifier('sf01').id, 'SF01');
});
test('CSV 引号换行、BOM、中文与非法引号', () => {
  assert.deepEqual(P.parseDelimited('\uFEFF单号,备注\r\n0001,"a,b\n""c"""'), [['单号', '备注'], ['0001', 'a,b\n"c"']]);
  assert.deepEqual(P.parseDelimited('单号\t金额\n001\t3'), [['单号', '金额'], ['001', '3']]);
  assert.throws(() => P.parseDelimited('a,b\n"x'), /引号/);
  assert.throws(() => P.parseDelimited('a,b\n"x"bad,2'), /引号/);
});
test('独立合成样本：多费用、冲抵、重复发货、缺失、长号', () => {
  const d = P.demo(); const map = a => a.slice(1).map((r, i) => ({ id: r[0], amount: r[1], line: i + 2 }));
  const r = P.reconcile(map(d.shipping), map(d.billing), { compareAmounts: true, tolerance: 1 });
  assert.deepEqual(r.stats, { shippingRows: 9, billingRows: 11, total: 9, matched: 7, pending: 6, amount: 3, issues: 1, unassigned: 1 });
  const byId = Object.fromEntries(r.results.map(x => [x.id, x]));
  assert.equal(byId.ZT0003.billed, 1000); assert.equal(byId.ZT0003.delta, 200);
  assert.equal(byId.SF0004.billed, 1000); assert.equal(byId.SF0004.delta, -200);
  assert.equal(byId.SF0005.expected, null); assert.equal(byId.SF0005.delta, null);
  assert.ok(byId.ZT0006.flags.includes('unmatched')); assert.ok(byId.UNKNOWN9.flags.includes('unmatched'));
  assert.equal(byId['00001234'].status, '已匹配');
});
test('容差与取消金额比较，不把缺值当零', () => {
  const s = [{ id: 'a', amount: '.01' }], b = [{ id: 'a', amount: '0.02' }];
  assert.equal(P.reconcile(s, b, {}).stats.amount, 0);
  const r = P.reconcile([{ id: 'a', amount: '0.01' }], b, { compareAmounts: true, tolerance: 1 });
  assert.equal(r.stats.amount, 0);
  assert.equal(P.reconcile([{ id: 'a', amount: '' }], b, { compareAmounts: true }).results[0].delta, null);
  assert.equal(P.reconcile([{ id: 'a', amount: '0.01' }], b, { compareAmounts: true, tolerance: 0 }).stats.amount, 1);
});
test('同号不同承运商分组，非法金额阻断合计', () => {
  const s = [{ id: '1', carrier: '甲', amount: '1' }, { id: '1', carrier: '乙', amount: '2' }];
  const b = [{ id: '1', carrier: '甲', amount: '1' }, { id: '1', carrier: '乙', amount: 'oops' }];
  const r = P.reconcile(s, b, { useCarrier: true, compareAmounts: true });
  assert.equal(r.results.length, 2); assert.equal(r.stats.issues, 1); assert.equal(r.results.find(x => x.carrier === '乙').billed, null);
});
test('导出避免CSV公式执行及长单号数值转换', () => {
  const text = P.csv([['=HYPERLINK("a")', '+cmd', '@SUM(1)', '0001', '123456789012345678']]);
  assert.ok(text.includes("'=HYPERLINK")); assert.ok(text.includes("'+cmd")); assert.ok(text.includes("'0001"));
});
test('两万条独立匹配，零差额，保持精确分计算', () => {
  const s = Array.from({ length: 20000 }, (_, i) => ({ id: 'T' + i, amount: '0.30' }));
  const r = P.reconcile(s, s.map(x => ({ ...x })), { compareAmounts: true, tolerance: 0 });
  assert.equal(r.stats.matched, 20000); assert.equal(r.stats.pending, 0); assert.equal(r.results[19999].delta, 0);
});
