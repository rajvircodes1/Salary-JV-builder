// Salary JV builder - core logic (no DOM). Needs the SheetJS global XLSX.
(function (G) {
  const NB = ' ';
  const norm = s => String(s == null ? '' : s).replace(/ /g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
  const num = v => { const n = typeof v === 'number' ? v : parseFloat(String(v == null ? '' : v).replace(/,/g, '')); return isFinite(n) ? n : 0; };
  const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const idOf = v => String(v == null ? '' : v).trim().replace(/\.0+$/, '');
  const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];

  const DEFAULTS = {
    coa: 'IDCB',
    payableAccount: '29999999',
    // pay register column -> GL account (columns from Gross up to, not including, Net)
    components: {
      main: [
        { col: 'Gross', gl: '52100000', name: 'Salary A/c' },
        { col: 'Agency Fee', gl: '51000012', name: 'Commission/ Brokerage expenses' },
        { col: 'Variable Allowance', gl: '52100000', name: 'Salary A/c' },
        { col: 'Other earnings - SRP', gl: '50002003', name: 'Salary - incentives - SRP' },
        { col: 'Other deductions', gl: '52100000', name: 'Salary A/c' },
        { col: 'Staff Advance Recovery Client', gl: '52100000', name: 'Salary A/c (to confirm)' }
      ],
      offcycle: [
        { col: 'Gross', gl: '52100000', name: 'Salary A/c' },
        { col: 'Incentives', gl: '22010109', name: 'Provision for Incentive' }
      ]
    },
    fallbackGl: '52100000',
    // one profile per payroll group; code is the unique key. Matching is on file name + register header, in this order.
    groups: [
      { code: 'QUALITY', name: 'IDMM Quality', sheet: 'Quality', match: 'quality', tagging: 'employee', cc: '', cc2: '', client: '',
        refMain: 'IDMM Quality Salary - {Month} {Year}', refOff: 'IDMM Quality Incentives - {Month} {Year}', remark: '{client}{cc}{cc2}' },
      { code: 'ENBD_HYBRID', name: 'ENBD Hybrid', sheet: 'ENBD Hybrid', match: 'enbd hybrid|enbd_hybrid|3ps', tagging: 'fixed', cc: 'Head office Cost', cc2: 'ENBD Hybrid', client: '',
        refMain: 'ENBD Salary Expense Hybrid Model - {Month} {Year}', refOff: 'ENBD Hybrid Incentives - {Month} {Year}', remark: 'IDMM ENBD Hybrid Salary-{Month} {Year}' },
      { code: 'EIB_HYBRID', name: 'EIB Hybrid', sheet: 'EIB Hybrid', match: 'eib hybrid|eib_hybrid', tagging: 'fixed', cc: 'Head office Cost', cc2: 'EIB HYBRID', client: 'Emirates Islamic Bank (IDCB)',
        refMain: 'EIB Salary Expense Hybrid Model - {Month} {Year}', refOff: 'EIB Hybrid Incentives - {Month} {Year}', remark: 'IDMM EIB Hybrid Salary-{Month} {Year}' },
      { code: 'NITIN_DDM', name: 'Nitin DDM', sheet: 'JV', match: 'ddm|nitin', tagging: 'fixed', cc: 'Nitin - DDM', cc2: 'Nitin - DDM', client: '@bank',
        refMain: 'Salary Expense - DDM {Month} {Year}', refOff: 'Incentives - DDM {Month} {Year}', remark: 'Nitin {bank} Salary Cost' },
      { code: 'MERIDIAN', name: 'Meridian', sheet: 'Meridian', match: 'meridian', tagging: 'employee', cc: '', cc2: '', client: '',
        refMain: 'IDMM Meridian Salary - {Month} {Year}', refOff: 'IDMM Meridian Incentives - {Month} {Year}', remark: '{client}{cc}{cc2}' },
      { code: 'MEYDAN', name: 'Meydan', sheet: 'Meydan', match: 'meydan', tagging: 'employee', cc: '', cc2: '', client: '',
        refMain: 'IDMM Meydan Salary - {Month} {Year}', refOff: 'IDMM Meydan Incentives - {Month} {Year}', remark: '{client}{cc}{cc2}' },
      { code: 'IDMM', name: 'IDMM', sheet: 'IDMM', match: 'idmm|innovation driven marketing', tagging: 'employee', cc: '', cc2: '', client: '',
        refMain: 'IDMM Salary - {Month} {Year}', refOff: 'IDMM Off-cycle Incentives - {Month} {Year}', remark: '{client}{cc}{cc2}' }
    ],
    reference: { main: 'IDMM Salary - {Month} {Year}', offcycle: 'IDMM Off-cycle Incentives - {Month} {Year}' },
    processClient: {
      'ENBD': 'Emirates NBD (IDCB)', 'FAB': 'FIRST ABUDHABI  BANK  (IDMM )', 'CBD': 'CBD (IDCB)',
      'EIB': 'Emirates Islamic Bank (IDCB)', 'DIB': 'Dubai Islamic Bank (IDCB)', 'RAK': 'RAK Bank',
      'SIB': 'Sharjah Islamic Bank', 'AAFAQ': 'Aafaq Islamic Finance PSC', 'HSBC': 'IDMM - HSBC',
      'ADIB': 'IDMM - Abu Dhabi Islamic Bank PJSC', 'UAB': 'IDMM - United Arab Emirates PJSC',
      'SME LOANS': 'IDMM - WIO BANK PJSC', 'SME ACCOUNTS': 'IDMM - WIO BANK PJSC'
    },
    // used when COSTNAME is blank: SBU -> CostCenter, Location -> city, Business unit + Product -> CostCenter2
    sbuCC: {
      'ASAD': 'ASAD', 'ASAD 1': 'ASAD - 1', 'ASAD 2': 'Asad - 2', 'ASIF KHAN': 'ASIF KHAN', 'AMIR SHORA': 'AMIR', 'HONEY ARORA': 'HONEY ARORA',
      'IMRAN KHAN': 'IMRAN KHAN', 'IMRAN SHAIKH': 'Imran Shaikh', 'KISHOR': 'Kishor', 'MANGESH': 'MANGESH', 'MASROOR': 'MASROOR',
      'MASROOR 1': 'MASROOR-1', 'MINU': 'Minu', 'NADEEM': 'NADEEM', 'NAYEEM': 'Nayeem', 'OVAIS': 'OVAIS', 'RICKY': 'Ricky',
      'SAYED FAHAD': 'SAYED FAHAD', 'SHADAB': 'Shadab', 'SHADAB KHAN': 'SHADAB KHAN', 'SIDDHARTHA': 'Sidhartha', 'VIRENDRA': 'VIRENDRA',
      'FAHAD ANSARI': 'FAHAD AL ANZARI', 'AYMAN': 'Toufique', 'TOUFIQUE': 'Toufique'
    },
    // last automatic step for sales staff: business unit head as CostCenter
    buHead: { 'MINU': 'Minu', 'SIDDHARTHA': 'Sidhartha' },
    learnShare: 0.6,
    locationCity: { 'AL GURG TOWER 3': 'DXB', 'BUSINESS VILLAGE': 'DXB', 'AL DURRAH (GARHOUD)': 'DXB', 'CITY AVENUE': 'DXB', 'MERCADO': 'AUH', 'AL QARATH': 'AUH' },
    buDefault: {
      'CORPORATE': ['Head office Cost', 'Head office Cost'], 'HEAD OFFICE': ['Head office Cost', 'Head office Cost'],
      'RISHI': ['Rishi Tandom', 'Rishi Tandom'], 'TOUFIQUE': ['Toufique', 'Toufique']
    }
  };

  // ---------- employee report ----------
  function parseEmployeeReport(wb) {
    const ws = wb.Sheets[wb.SheetNames[0]];
    const a = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true });
    const hi = a.findIndex(r => r.some(c => norm(c) === 'cardnumber'));
    if (hi < 0) throw new Error('No "CardNumber" column found in the employee report.');
    const h = a[hi].map(norm), ix = k => h.indexOf(k);
    const need = ['cardnumber', 'employee code', 'employment status', 'business unit', 'process', 'costname'];
    const miss = need.filter(k => ix(k) < 0);
    if (miss.length) throw new Error('Employee report is missing columns: ' + miss.join(', '));
    const rank = { 'active': 0, 'serving notice period': 1, 'inactive': 2, 'absconding': 3, 'exited': 4, 'not joined': 5 };
    const best = {};
    for (const r of a.slice(hi + 1)) {
      const card = idOf(r[ix('cardnumber')]);
      if (!card) continue;
      const g = k => ix(k) < 0 ? '' : String(r[ix(k)] == null ? '' : r[ix(k)]).trim();
      const row = [card, idOf(r[ix('employee code')]), g('employment status'), g('business unit'), g('sbu'), g('process'), g('product'), g('location'), String(r[ix('costname')] || '')];
      const k = rank[norm(row[2])] ?? 9;
      if (!best[card] || k < best[card].k) best[card] = { k, row };
    }
    return Object.values(best).map(x => x.row);
  }

  function mergeEmployeeRows(baseRows, uploadedRows) {
    const rows = [], byCard = new Map();
    const addOrReplace = row => {
      const card = idOf(row && row[0]);
      if (card && byCard.has(card)) rows[byCard.get(card)] = row;
      else {
        if (card) byCard.set(card, rows.length);
        rows.push(row);
      }
    };
    for (const row of baseRows || []) addOrReplace(row);
    for (const row of uploadedRows || []) addOrReplace(row);
    return rows;
  }

  function indexEmployees(rows) {
    const m = new Map();
    for (const r of rows) m.set(r[0], { card: r[0], code: r[1], status: r[2], bu: r[3], sbu: r[4], process: r[5], product: r[6], location: r[7], costname: r[8] });
    return m;
  }

  // ---------- pay register ----------
  function parseRegister(wb, fileName) {
    const sn = wb.SheetNames.find(n => norm(n) === 'payregister') || wb.SheetNames[0];
    const a = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: '', raw: true });
    const hi = a.findIndex(r => r.some(c => norm(c) === 'empid'));
    if (hi < 0) throw new Error(fileName + ': no "EmpID" header row found.');
    const head = a[hi].map(c => String(c).trim());
    const h = head.map(norm), ix = k => h.indexOf(norm(k));
    const iG = ix('Gross'), iN = ix('Net');
    if (iG < 0 || iN < 0 || iN < iG) throw new Error(fileName + ': needs "Gross" and "Net" columns.');
    const compCols = head.slice(iG, iN);
    const type = ix('Basic') >= 0 ? 'main' : 'offcycle';
    const rows = [];
    let totalRow = null;
    for (const r of a.slice(hi + 1)) {
      const idc = r[ix('EmpID')];
      const ti = r.findIndex(c => norm(c) === 'total');
      if (ti >= 0) { totalRow = r.slice(ti + 1); continue; }
      if (idc === '' || isNaN(Number(idc))) continue;
      const comps = {};
      compCols.forEach((c, k) => { comps[c] = num(r[iG + k]); });
      rows.push({
        id: idOf(idc), name: String(r[ix('Name')] || '').trim(), dept: String(r[ix('Department')] || ''),
        empCC: String(r[ix('EmpCostCenter')] || ''), comps, net: num(r[iN]),
        remarks: ix('Add/Ded Remarks') >= 0 ? String(r[ix('Add/Ded Remarks')] || '') : ''
      });
    }
    const first = a[hi + 1] || [];
    const year = num(first[ix('Year')]) || null;
    const month = String(first[ix('Month')] || '').trim();
    const tv = totalRow ? totalRow.find(v => v !== '' && !isNaN(Number(v))) : undefined;
    const regTotal = tv === undefined ? null : num(tv);
    const headText = a.slice(0, hi).map(r => r.filter(c => c !== '').join(' ')).join(' ');
    return { file: fileName, sheet: sn, type, compCols, rows, year, month, regTotal, headText };
  }

  // ---------- tagging ----------
  // SBU -> CostCenter learned from employees of the same SBU that do have a COSTNAME
  function learnSbu(emp, costMap, share) {
    const tally = {};
    for (const e of emp.values()) {
      const m = e.costname && costMap.get(norm(e.costname));
      if (!m || !m.cc || !e.sbu) continue;
      const k = e.sbu.trim().toUpperCase();
      (tally[k] = tally[k] || {})[m.cc] = (tally[k][m.cc] || 0) + 1;
    }
    const out = {};
    for (const [k, t] of Object.entries(tally)) {
      const tot = Object.values(t).reduce((a, b) => a + b, 0);
      const [cc, n] = Object.entries(t).sort((a, b) => b[1] - a[1])[0];
      if (tot >= 3 && n / tot >= share) out[k] = { cc, n, tot };
    }
    return out;
  }

  function tagEmployee(id, emp, cfg, overrides, costMap, learned) {
    const o = overrides[id];
    const e = emp.get(id);
    const t = { client: '', cc: '', cc2: '', source: '', issues: [], review: '', e };
    if (!e && !o) { t.issues.push('Not in employee report'); }
    if (e) {
      t.client = cfg.processClient[String(e.process).trim().toUpperCase()] || '';
      const m = costMap.get(norm(e.costname));
      const U = x => String(x || '').trim().toUpperCase();
      if (e.costname && m && m.cc && m.cc2) { t.cc = m.cc; t.cc2 = m.cc2; t.source = 'COSTNAME'; }
      else {
        const d = cfg.buDefault[U(e.bu)];
        const pre = { 'MINU': 'Minu', 'SIDDHARTHA': 'Sidharth' }[U(e.bu)];
        const city = cfg.locationCity[U(e.location)];
        const kind = /LOAN/.test(U(e.product)) ? 'Loans' : /CARD/.test(U(e.product)) ? 'Cards' : '';
        const sm = cfg.sbuCC[U(e.sbu)];
        const lr = learned && learned[U(e.sbu)];
        const head = (cfg.buHead || {})[U(e.bu)];
        const cc2 = pre && city && kind ? pre + ' ' + kind + (pre === 'Minu' && kind === 'Loans' && city === 'AUH' ? NB + ' ' : ' ') + '- ' + city : '';
        if (cc2 && sm) { t.cc = sm; t.cc2 = cc2; t.source = 'SBU + product + location'; }
        else if (cc2 && lr) {
          t.cc = lr.cc; t.cc2 = cc2; t.source = 'SBU team majority';
          t.review = lr.n + ' of ' + lr.tot + ' in SBU ' + e.sbu + ' have CostCenter ' + lr.cc;
        } else if (cc2 && head) {
          t.cc = head; t.cc2 = cc2; t.source = 'Business unit head';
          t.review = 'SBU "' + e.sbu + '" not mapped; tagged to ' + head;
        } else if (d) { t.cc = d[0]; t.cc2 = d[1]; t.source = 'Business unit rule'; }
        else {
          const why = [];
          if (!sm && !lr && !head) why.push('SBU "' + e.sbu + '"');
          if (!city) why.push('location "' + e.location + '"');
          if (!kind) why.push('product "' + e.product + '"');
          t.issues.push((e.costname ? 'COSTNAME "' + e.costname + '" not mapped' : 'No COSTNAME') + (why.length ? '; cannot use ' + why.join(', ') : ''));
        }
      }
    }
    if (o) {
      if (o.client != null) t.client = o.client;
      if (o.cc) t.cc = o.cc;
      if (o.cc2) t.cc2 = o.cc2;
      t.source = 'Saved fix'; t.review = ''; t.issues = (t.cc && t.cc2) ? [] : ['Cost centre still blank'];
    }
    return t;
  }

  function detectGroup(reg, groups) {
    const hay = norm(reg.file + ' ' + (reg.headText || ''));
    for (const g of groups) {
      const words = String(g.match || '').split('|').map(norm).filter(Boolean);
      if (words.some(w => hay.includes(w))) return g.code;
    }
    return '';
  }

  function lastDay(year, month) {
    const m = MONTHS.findIndex(x => norm(x) === norm(month));
    return m < 0 || !year ? null : new Date(year, m + 1, 0);
  }

  // ---------- build JV ----------
  function build(registers, emp, cfg, overrides, costMap) {
    const detail = [], exceptions = [], reviews = [], jvs = [];
    const learned = learnSbu(emp, costMap, cfg.learnShare || 0.6);
    const jvCount = {};
    const fill = (tpl, o) => String(tpl || '').replace(/\{(\w+)\}/g, (m, k) => o[k] != null ? o[k] : '');
    for (const reg of registers) {
      const grp = (cfg.groups || []).find(g => g.code === reg.group) || { code: reg.group || 'IDMM', name: reg.group || 'IDMM', sheet: 'IDMM', tagging: 'employee', remark: '{client}{cc}{cc2}' };
      const jvNo = jvCount[grp.code] = (jvCount[grp.code] || 0) + 1;
      const comps = cfg.components[reg.type] || [];
      const glOf = c => (comps.find(x => norm(x.col) === norm(c)) || {}).gl;
      const unknownCols = reg.compCols.filter(c => !glOf(c));
      const ref = fill(reg.type === 'main' ? (grp.refMain || cfg.reference.main) : (grp.refOff || cfg.reference.offcycle), { Month: reg.month, Year: reg.year || '' });
      const groups = new Map();
      let netSum = 0;
      for (const r of reg.rows) {
        let t;
        if (grp.tagging === 'fixed') {
          const e = emp.get(r.id);
          const bank = e ? String(e.process || '').trim().toUpperCase() : '';
          t = { cc: grp.cc, cc2: grp.cc2, client: grp.client === '@bank' ? (cfg.processClient[bank] || '') : (grp.client || ''),
                source: 'Group rule (' + grp.code + ')', issues: [], review: '', e, bank };
        } else {
          t = tagEmployee(r.id, emp, cfg, overrides, costMap, learned);
          t.bank = t.e ? String(t.e.process || '').trim().toUpperCase() : '';
        }
        const compSum = r2(Object.values(r.comps).reduce((s, v) => s + v, 0));
        if (Math.abs(compSum - r.net) > 0.01) t.issues.push('Components ' + compSum.toFixed(2) + ' do not add to Net ' + r.net.toFixed(2));
        netSum += r.net;
        for (const [c, v] of Object.entries(r.comps)) {
          if (!v) continue;
          const gl = glOf(c) || cfg.fallbackGl;
          const k = [gl, t.client, t.cc, t.cc2, /\{bank\}/.test(grp.remark || '') ? t.bank : ''].join('|');
          groups.set(k, (groups.get(k) || 0) + v);
        }
        const row = { group: grp.code, jv: jvNo, register: reg.type === 'main' ? 'Main payroll' : 'Off-cycle', file: reg.file, id: r.id, name: r.name, dept: r.dept,
          bu: t.e ? t.e.bu : '', sbu: t.e ? t.e.sbu : '', location: t.e ? t.e.location : '', product: t.e ? t.e.product : '', process: t.e ? t.e.process : '', costname: t.e ? t.e.costname : '', status: t.e ? t.e.status : '',
          client: t.client, cc: t.cc, cc2: t.cc2, source: t.source, review: t.review, net: r.net, comps: r.comps, issues: t.issues };
        detail.push(row);
        if (t.issues.length) exceptions.push(row);
        else if (t.review) reviews.push(row);
      }
      const date = lastDay(reg.year, reg.month);
      const lines = [];
      const keys = [...groups.keys()].sort();
      for (const k of keys) {
        const amt = r2(groups.get(k));
        if (!amt) continue;
        const [gl, client, cc, cc2, bank] = k.split('|');
        const rm = fill(grp.remark || '{client}{cc}{cc2}', { client, cc, cc2, bank: bank || client, Month: reg.month, Year: reg.year || '', group: grp.name });
        lines.push({ jv: jvNo, gl, client, cc, cc2, dr: amt > 0 ? amt : null, cr: amt < 0 ? -amt : null, remarks: rm || ref });
      }
      const drSum = r2(lines.reduce((s, l) => s + (l.dr || 0) - (l.cr || 0), 0));
      lines.push({ jv: jvNo, gl: cfg.payableAccount, client: '', cc: '', cc2: '', dr: drSum < 0 ? -drSum : null, cr: drSum > 0 ? drSum : null, remarks: ref });
      jvs.push({ group: grp.code, groupName: grp.name, sheet: grp.sheet || grp.code, jv: jvNo, type: reg.type, file: reg.file, ref, date, year: reg.year, month: reg.month, lines,
        netSum: r2(netSum), payable: drSum, regTotal: reg.regTotal, employees: reg.rows.length, unknownCols });
    }
    return { jvs, detail, exceptions, reviews, learned };
  }

  // ---------- write Bulk JV workbook ----------
  function writeWorkbook(resAll, cfg, groupCode) {
    const res = groupCode ? { jvs: resAll.jvs.filter(j => j.group === groupCode), detail: resAll.detail.filter(d => d.group === groupCode) } : resAll;
    const sheetName = String((res.jvs[0] && res.jvs[0].sheet) || 'JV').replace(/[\\\/?*\[\]:]/g, ' ').slice(0, 31);
    const H = ['JV#', 'COA', 'FYear', 'DocDate', 'EventDate', 'Code', 'Reference', 'DRAmount', 'CRAmount', 'GLAccount', 'ClientContract', 'Employee', 'CostCenter', 'CostCenter2', 'Remarks', 'Flag'];
    const aoa = [H];
    for (const j of res.jvs) {
      for (const l of j.lines) {
        aoa.push([j.jv, cfg.coa, 'FY ' + (j.year || ''), j.date, j.date, null, j.ref, l.dr, l.cr, Number(l.gl), l.client || null, null, l.cc || null, l.cc2 || null, l.remarks, null]);
      }
    }
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true });
    for (let R = 1; R < aoa.length; R++) for (const C of [3, 4]) { const a = XLSX.utils.encode_cell({ r: R, c: C }); if (ws[a]) ws[a].z = 'yyyy-mm-dd'; }
    ws['!cols'] = [6, 6, 9, 11, 11, 6, 34, 13, 13, 11, 30, 9, 18, 22, 48, 6].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, ws, sheetName);

    const compNames = [...new Set(res.detail.flatMap(d => Object.keys(d.comps)))];
    const dh = ['Group', 'JV#', 'Register', 'EmpID', 'Name', 'Department', 'Business unit', 'SBU', 'Product', 'Location', 'Process', 'COSTNAME', 'Employment status', 'ClientContract', 'CostCenter', 'CostCenter2', 'Tagged by', ...compNames, 'Net', 'Issues', 'Please review'];
    const da = [dh, ...res.detail.map(d => [d.group, d.jv, d.register, d.id, d.name, d.dept, d.bu, d.sbu, d.product, d.location, d.process, d.costname, d.status, d.client, d.cc, d.cc2, d.source, ...compNames.map(c => d.comps[c] ?? null), d.net, d.issues.join('; '), d.review || ''])];
    const ws2 = XLSX.utils.aoa_to_sheet(da);
    ws2['!cols'] = dh.map((x, i) => ({ wch: i === 4 ? 28 : i >= 13 && i <= 15 ? 24 : 13 }));
    XLSX.utils.book_append_sheet(wb, ws2, sheetName === 'Employee tagging' ? 'Tagging' : 'Employee tagging');

    const ca = [['JV#', 'Register file', 'Reference', 'Employees', 'Net total (register rows)', 'Register total row', 'Salary Payable credit', 'Debits', 'Credits', 'Balanced', 'Columns with no GL set']];
    for (const j of res.jvs) {
      const dr = r2(j.lines.reduce((s, l) => s + (l.dr || 0), 0)), cr = r2(j.lines.reduce((s, l) => s + (l.cr || 0), 0));
      ca.push([j.jv, j.file, j.ref, j.employees, j.netSum, j.regTotal, j.payable, dr, cr, Math.abs(dr - cr) < 0.005 ? 'Yes' : 'NO', j.unknownCols.join(', ')]);
    }
    const ws3 = XLSX.utils.aoa_to_sheet(ca);
    ws3['!cols'] = [6, 34, 40, 10, 18, 16, 18, 14, 14, 9, 30].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, ws3, 'Checks');
    return XLSX.write(wb, { bookType: 'xlsx', type: 'array', cellDates: true });
  }

  function costMapFrom(list) {
    const m = new Map();
    for (const x of list) m.set(norm(x.costname), { cc: x.cc, cc2: x.cc2 });
    return m;
  }

  G.SalJV = { DEFAULTS, norm, r2, parseEmployeeReport, mergeEmployeeRows, indexEmployees, parseRegister, detectGroup, build, writeWorkbook, costMapFrom, MONTHS };
})(typeof window !== 'undefined' ? window : globalThis);
