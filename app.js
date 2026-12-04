(() => {
  'use strict';
  const P = ParcelCheck, $ = id => document.getElementById(id);
  const state = { shipping: null, billing: null, report: null, filter: 'pending', page: 0, demo: false };
  const seq = { shipping: 0, billing: 0 };
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const notify = (message, error = false) => { $('notice').hidden = false; $('notice').className = error ? 'error' : ''; $('notice').textContent = message; };
  function invalidate() { state.report = null; $('results-section').hidden = true; $('run').disabled = !state.shipping || !state.billing; }
  function checkGrid(grid) {
    if (!grid.length) throw new Error('文件中没有可读取的数据');
    if (grid.length > 20021) throw new Error('最多支持 20,000 行数据及 20 行前置标题，请拆分表格');
    if (grid.some(r => r.length > 256)) throw new Error('列数超过 256，请仅保留需要的列');
    if (grid.reduce((n, r) => n + r.length, 0) > 600000) throw new Error('表格单元格过多，请仅保留运单号、金额和快递公司列');
  }
  function setGrid(side, grid, filename, book = null, sheet = '', header = 1) {
    checkGrid(grid);
    state[side] = { grid, filename, book, sheet, header, mapping: {} };
    renderConfig(side, true);
    invalidate();
  }
  function headers(side) { const s = state[side]; return s.grid[s.header - 1] || []; }
  function dataRows(side) {
    const s = state[side];
    return s.grid.slice(s.header).map((values, i) => ({ values, line: s.header + i + 1 })).filter(r => r.values.some(x => String(x ?? '').trim()));
  }
  function guess(h, type) {
    const patterns = { id: /^(运单号|快递单号|物流单号|邮件号|单号|trackingnumber|trackingno|waybill|waybillno)$/, carrier: /^(快递公司|物流公司|承运商|快递品牌|carrier)$/, amountShipping: /^(应核运费|应核金额|预估运费|预计运费|应付运费|expected|expectedamount|运费)$/, amountBilling: /^(结算金额|账单金额|运费合计|应付金额|实收金额|实际运费|金额|运费|amount|billedamount)$/ };
    return h.findIndex(x => patterns[type].test(String(x).replace(/[\s_（）()]/g, '').toLowerCase()));
  }
  function options(h, selected, optionalLabel) {
    return `<option value="-1">${optionalLabel}</option>` + h.map((x, i) => `<option value="${i}" ${i === selected ? 'selected' : ''}>${i + 1} · ${esc(x || '空表头')}</option>`).join('');
  }
  function renderConfig(side, auto = false) {
    const s = state[side], h = headers(side), rows = dataRows(side);
    if (auto) s.mapping = { id: guess(h, 'id'), amount: guess(h, side === 'shipping' ? 'amountShipping' : 'amountBilling'), carrier: -1 };
    const config = $(side + '-config'); config.hidden = false;
    $(side + '-count').textContent = `${rows.length.toLocaleString()} 行`;
    const sheetOptions = s.book ? s.book.SheetNames.map(n => `<option ${n === s.sheet ? 'selected' : ''}>${esc(n)}</option>`).join('') : '<option>当前数据</option>';
    config.innerHTML = `<div class="filename">已读取：${esc(s.filename)}</div><div class="config-grid"><label>工作表<select id="${side}-sheet" ${s.book ? '' : 'disabled'}>${sheetOptions}</select></label><label>表头所在行<input id="${side}-header" type="number" min="1" max="20" value="${s.header}"></label><label>运单号列 · 必选<select id="${side}-id">${options(h, s.mapping.id, '请选择运单号列')}</select></label><label>${side === 'shipping' ? '应核金额列 · 可选' : '账单金额列 · 必选'}<select id="${side}-amount">${options(h, s.mapping.amount, side === 'shipping' ? '不比较金额，仅核对单号' : '请选择账单金额列')}</select></label><label>快递公司列 · 可选<select id="${side}-carrier">${options(h, s.mapping.carrier, '同批单号唯一，不区分快递')}</select></label></div><div class="preview"><table><thead><tr>${h.slice(0, 6).map(x => `<th>${esc(x)}</th>`).join('')}</tr></thead><tbody>${rows.slice(0, 3).map(r => `<tr>${h.slice(0, 6).map((_, i) => `<td>${esc(r.values[i])}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
    $(side + '-header').addEventListener('change', e => {
      const n = Number(e.target.value);
      if (!Number.isInteger(n) || n < 1 || n > 20 || n > s.grid.length) { e.target.value = s.header; notify('表头行须在 1–20 之间且存在于表格中。', true); return; }
      s.header = n; renderConfig(side, true); invalidate();
    });
    $(side + '-sheet').addEventListener('change', e => { try { s.sheet = e.target.value; s.grid = readSheet(s.book, s.sheet); s.header = 1; renderConfig(side, true); invalidate(); } catch (err) { notify(err.message, true); invalidate(); } });
    ['id', 'amount', 'carrier'].forEach(role => $(side + '-' + role).addEventListener('change', e => { s.mapping[role] = Number(e.target.value); invalidate(); }));
  }
  function readSheet(book, name) {
    const sheet = book.Sheets[name];
    if (!sheet || !sheet['!ref']) throw new Error('工作表为空');
    const range = XLSX.utils.decode_range(sheet['!fullref'] || sheet['!ref']);
    if (range.e.r >= 20021 || range.e.c >= 256 || (range.e.r + 1) * (range.e.c + 1) > 600000) throw new Error('工作表范围过大，请移除多余空行空列，或拆分数据');
    // raw preserves numeric cell types, allowing long-number precision issues to be flagged.
    const grid = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '', blankrows: true, range: 0 });
    for (let r = 0; r < grid.length; r++) for (let c = 0; c < grid[r].length; c++) {
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      // Preserve explicit Excel zero-padding for short IDs, without converting unsafe long numbers.
      if (cell && cell.t === 'n' && Math.abs(cell.v) < 1e15 && /^0+$/.test(cell.z || '') && cell.w) grid[r][c] = cell.w;
    }
    checkGrid(grid); return grid;
  }
  async function readFile(side, file) {
    if (!file) return;
    const token = ++seq[side];
    state[side] = null; invalidate(); $(side + '-config').hidden = true; $(side + '-count').textContent = '读取中…';
    try {
      if (file.size > 10 * 1024 * 1024) throw new Error('单个文件最多 10 MB，请先拆分');
      const ext = file.name.split('.').pop().toLowerCase();
      if (!['csv', 'xlsx', 'xls'].includes(ext)) throw new Error('支持 .xlsx、.xls 和 .csv 文件');
      const buf = await file.arrayBuffer(); if (seq[side] !== token) return;
      let grid, book = null, name = '', suffix = '';
      if (ext === 'csv') {
        let text;
        try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); suffix = ' · UTF-8'; }
        catch (_) { text = new TextDecoder('gb18030', { fatal: true }).decode(buf); suffix = ' · GB18030'; }
        grid = P.parseDelimited(text);
      } else {
        book = XLSX.read(buf, { type: 'array', cellNF: true, cellText: true, sheetRows: 20022 });
        name = book.SheetNames[0]; grid = readSheet(book, name);
      }
      state.demo = false; setGrid(side, grid, file.name + suffix, book, name);
      notify('文件已在本机读取。请核对表头行和列对应关系；公式按文件已保存的值读取，不重新计算。');
    } catch (err) { $(side + '-count').textContent = '读取失败'; notify(err.message || '文件读取失败，请检查格式', true); }
  }
  function mapped(side) {
    const s = state[side]; if (!s) throw new Error('请先导入两份表格');
    const m = s.mapping;
    if (m.id < 0) throw new Error(`请选择${side === 'shipping' ? '发货表' : '快递账单'}的运单号列`);
    if (side === 'billing' && m.amount < 0) throw new Error('请选择账单金额列');
    const selected = Object.values(m).filter(n => n >= 0);
    if (new Set(selected).size !== selected.length) throw new Error('运单号、金额、快递公司应选择不同列');
    const rows = dataRows(side);
    if (!rows.length) throw new Error('表头下方没有有效数据，请检查表头行');
    if (rows.length > 20000) throw new Error('每份表最多支持 20,000 行数据');
    return rows.map(r => ({ id: r.values[m.id], amount: m.amount >= 0 ? r.values[m.amount] : undefined, carrier: m.carrier >= 0 ? r.values[m.carrier] : '', line: r.line }));
  }
  function run(scroll = true) {
    try {
      const shipping = mapped('shipping'), billing = mapped('billing');
      const t = P.money($('tolerance').value);
      if (t.error || t.cents < 0) throw new Error('容差须为非负金额，最多两位小数');
      const sc = state.shipping.mapping.carrier >= 0, bc = state.billing.mapping.carrier >= 0;
      if (sc !== bc) throw new Error('使用快递公司区分单号时，两份表都需要选择快递公司列；名称须一致');
      state.report = P.reconcile(shipping, billing, { tolerance: t.cents, upper: $('upper').checked, useCarrier: sc, compareAmounts: state.shipping.mapping.amount >= 0 });
      state.filter = 'pending'; state.page = 0; $('search').value = '';
      renderReport();
      notify(state.demo ? '当前为合成示例数据，包含金额差异、多行记录、未匹配单号和科学计数法问题；不是实际客户案例。' : '复核完成。差异只是核实线索，请结合账期、费用类型和原始凭证确认。');
      if (scroll) $('results-section').scrollIntoView({ block: 'start', behavior: 'smooth' });
    } catch (err) { invalidate(); notify(err.message, true); }
  }
  function renderReport() {
    const report = state.report, n = report.stats;
    $('results-section').hidden = false;
    $('result-kind').textContent = state.demo ? 'DEMO / 合成示例，非真实账单' : 'REVIEW / 本轮结果';
    $('stats').innerHTML = [[n.matched, '两表匹配运单', '按选定单号字段核对', ''], [n.pending, '待复核运单', '存在一项或多项提示', 'attention'], [n.amount, '金额不一致', '差额绝对值大于容差', ''], [n.issues, '数据问题行', '详见下方问题明细', '']].map(([value, label, hint, cls]) => `<div class="stat ${cls}"><span>${label}</span><strong>${value.toLocaleString()}</strong><small>${hint}</small></div>`).join('');
    $('result-context').textContent = `发货表 ${n.shippingRows} 行 · 账单 ${n.billingRows} 行 · 可识别运单 ${n.total} 个 · 容差 ¥${P.format(report.options.tolerance)}。${report.options.compareAmounts ? '差额 = 账单合计 − 应核金额。' : '未选择应核金额列，本轮不判断金额差异。'}${n.unassigned ? ` ${n.unassigned} 行因单号/快递公司问题未参与匹配。` : ''}多行记录不直接判定为重复扣费。`;
    $('issues-box').hidden = !report.issues.length;
    $('issues-box').open = !!report.issues.length;
    $('issues-title').textContent = `数据问题 · ${report.issues.length} 行需检查`;
    $('issues-body').innerHTML = report.issues.slice(0, 100).map(x => `<tr><td>${x.side === 'shipping' ? '发货表' : '快递账单'}</td><td>${x.line}</td><td class="track">${esc(x.id || '（空）')}</td><td>${esc(x.reason)}</td></tr>`).join('');
    $('issues-more').textContent = report.issues.length > 100 ? '页面显示前100行，完整问题明细见导出的Excel。' : '更正原文件后重新导入并生成清单。';
    renderTable();
  }
  function filtered() {
    if (!state.report) return [];
    const q = $('search').value.toLowerCase().trim();
    return state.report.results.filter(r => (state.filter === 'all' || (state.filter === 'pending' ? r.flags.length : r.flags.includes(state.filter))) && (!q || (r.id + ' ' + r.carrier).toLowerCase().includes(q)));
  }
  function renderTable() {
    const rows = filtered(); state.page = Math.min(state.page, Math.max(0, Math.ceil(rows.length / 50) - 1));
    document.querySelectorAll('[data-filter]').forEach(b => { b.classList.toggle('active', b.dataset.filter === state.filter); b.setAttribute('aria-pressed', b.dataset.filter === state.filter ? 'true' : 'false'); });
    $('result-body').innerHTML = rows.slice(state.page * 50, state.page * 50 + 50).map(r => `<tr><td><span class="track">${esc(r.id)}</span><span class="carrier">${esc(r.carrier || '未区分快递公司')}</span></td><td class="num">${P.format(r.expected)}</td><td class="num">${P.format(r.billed)}</td><td class="num ${r.flags.includes('amount') ? 'delta' : ''}">${r.delta !== null && r.delta > 0 ? '+' : ''}${P.format(r.delta)}</td><td>${r.labels.length ? r.labels.map(x => `<span class="flag">${esc(x)}</span>`).join('') : '<span class="flag good">所选项目已匹配</span>'}<span class="row-ref">发货行 ${r.shipping.map(x => x.line).join('、') || '—'} / 账单行 ${r.billing.map(x => x.line).join('、') || '—'}</span></td></tr>`).join('') || '<tr><td colspan="5" class="empty">当前筛选下没有记录。可切换“全部”或检查下方数据问题。</td></tr>';
    $('page-info').textContent = `${rows.length} 条记录 · 第 ${state.page + 1} / ${Math.max(1, Math.ceil(rows.length / 50))} 页`;
    $('prev').disabled = state.page === 0; $('next').disabled = (state.page + 1) * 50 >= rows.length;
  }
  function exportRows(rows) {
    return [['运单号', '快递公司', '状态', '应核金额(元)', '账单合计(元)', '差额(元)', '复核提示', '发货原表行', '账单原表行'], ...rows.map(r => [r.id, r.carrier, r.status, r.expected === null ? '' : P.format(r.expected), r.billed === null ? '' : P.format(r.billed), r.delta === null ? '' : P.format(r.delta), r.labels.join('；'), r.shipping.map(x => x.line).join('、'), r.billing.map(x => x.line).join('、')])];
  }
  function workbook(arrays) {
    const wb = XLSX.utils.book_new();
    for (const [name, rows] of arrays) {
      // Write every cell as text: preserve identifiers and prevent spreadsheet formula execution.
      const ws = XLSX.utils.aoa_to_sheet(rows.map(row => row.map(v => String(v ?? ''))));
      ws['!cols'] = (rows[0] || []).map((_, i) => ({ wch: i === 0 ? 26 : i >= 6 ? 42 : 20 }));
      ws['!autofilter'] = { ref: ws['!ref'] || 'A1' };
      XLSX.utils.book_append_sheet(wb, ws, name);
    }
    return XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  }
  function download(blob, name) {
    const url = URL.createObjectURL(blob), a = document.createElement('a'); a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 10000);
  }
  ['shipping', 'billing'].forEach(side => {
    $(side + '-file').addEventListener('change', e => { readFile(side, e.target.files[0]); e.target.value = ''; });
    $(side + '-read').addEventListener('click', () => { try { const text = $(side + '-paste').value; if (text.length > 10000000) throw new Error('粘贴内容过大，请拆分'); ++seq[side]; const grid = P.parseDelimited(text); state.demo = false; setGrid(side, grid, '粘贴数据'); notify('已读取粘贴内容，请核对列对应关系。'); } catch (err) { notify(err.message, true); } });
    const drop = $(side + '-drop');
    drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('dragging'); });
    drop.addEventListener('dragleave', () => drop.classList.remove('dragging'));
    drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('dragging'); if (e.dataTransfer.files.length > 1) { notify('每个区域一次只导入一份表。', true); return; } readFile(side, e.dataTransfer.files[0]); });
  });
  $('demo').addEventListener('click', () => { const d = P.demo(); ++seq.shipping; ++seq.billing; setGrid('shipping', d.shipping, '合成示例 · 发货表'); setGrid('billing', d.billing, '合成示例 · 快递账单'); state.demo = true; run(); });
  $('downloadDemo').addEventListener('click', () => { const d = P.demo(); download(new Blob([workbook([['发货表', d.shipping], ['快递账单', d.billing]])], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), '逐票-合成示例.xlsx'); });
  $('run').addEventListener('click', () => run());
  $('upper').addEventListener('change', invalidate); $('tolerance').addEventListener('input', invalidate);
  $('reset').addEventListener('click', () => {
    ++seq.shipping; ++seq.billing; state.shipping = null; state.billing = null; state.demo = false;
    ['shipping', 'billing'].forEach(side => { $(side + '-config').innerHTML = ''; $(side + '-config').hidden = true; $(side + '-count').textContent = '尚未导入'; $(side + '-paste').value = ''; $(side + '-file').value = ''; });
    invalidate(); notify('本轮数据已清空。已下载的文件保留在你的电脑中。');
  });
  document.querySelectorAll('[data-filter]').forEach(b => b.addEventListener('click', () => { state.filter = b.dataset.filter; state.page = 0; renderTable(); }));
  $('search').addEventListener('input', () => { state.page = 0; renderTable(); });
  $('prev').addEventListener('click', () => { state.page--; renderTable(); }); $('next').addEventListener('click', () => { state.page++; renderTable(); });
  $('exportCsv').addEventListener('click', () => { if (!state.report) return; download(new Blob([P.csv(exportRows(filtered()))], { type: 'text/csv;charset=utf-8' }), '逐票-当前筛选.csv'); notify('已导出当前筛选结果。CSV会对长单号和公式样式文本添加文本标记；需要完整结果及数据问题请导出Excel。'); });
  $('exportXlsx').addEventListener('click', () => {
    if (!state.report) return;
    const r = state.report;
    const issues = [['来源', '原表行号', '原始单号', '原始金额', '问题'], ...r.issues.map(x => [x.side === 'shipping' ? '发货表' : '快递账单', x.line, x.id, x.value, x.reason])];
    const notes = [['项目', '说明'], ['数据性质', state.demo ? '合成示例，非客户案例' : '用户本机导入'], ['生成时间', new Date().toLocaleString('zh-CN')], ['发货来源', state.shipping.filename], ['发货工作表及表头行', `${state.shipping.sheet || '粘贴/CSV'} / ${state.shipping.header}`], ['账单来源', state.billing.filename], ['账单工作表及表头行', `${state.billing.sheet || '粘贴/CSV'} / ${state.billing.header}`], ['发货列对应', JSON.stringify(state.shipping.mapping)], ['账单列对应', JSON.stringify(state.billing.mapping)], ['列编号说明', '从0开始；-1表示未选择'], ['金额容差(元)', P.format(r.options.tolerance)], ['单号区分大小写', r.options.upper ? '否' : '是'], ['快递公司联合匹配', r.options.useCarrier ? '是，名称须一致' : '否，要求同批单号唯一'], ['金额比对', r.options.compareAmounts ? '已选择应核金额列' : '未启用'], ['计算方法', '账单同单号多行相加；发货同单号多行不计算应核金额；差额=账单合计-应核金额'], ['用途', '差异为核实线索，不直接认定错收或可追回款项'], ['边界', '不核算首续重等运费合同规则；不计算公式，仅使用保存值；金额和单号以文本导出'], ['匹配前提', '同一账期、币种和快递范围；数据未被截断'], ['导出范围', '包含全部可识别运单与全部数据问题，不受页面筛选影响']];
    download(new Blob([workbook([['完整复核结果', exportRows(r.results)], ['数据问题', issues], ['复核说明', notes]])], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), '逐票-完整复核报告.xlsx');
    notify('完整Excel已导出，包含全部运单、数据问题和复核说明。');
  });
})();
