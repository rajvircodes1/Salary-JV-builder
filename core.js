// Salary JV builder - core logic (no DOM). Needs the SheetJS global XLSX.
(function (G) {
  const NB = ' ';
  const norm = s => String(s == null ? '' : s).replace(/ /g, ' ').replace(/\s+/g, ' ').trim().toLowerCase();
  const num = v => { const n = typeof v === 'number' ? v : parseFloat(String(v == null ? '' : v).replace(/,/g, '')); return isFinite(n) ? n : 0; };
  const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
  const idOf = v => String(v == null ? '' : v).trim().replace(/\.0+$/, '');
  const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];

  const DEFAULTS = {
    version: 3,
    coa: 'IDCB',
    payableAccount: '29999999',
    provisionAccount: '22010109',
    // pay register column -> GL account (columns from Gross up to, not including, Net).
    // Checked against the Aug-Oct 2026 posted JVs: salary = Net less agency fee and airfare.
    components: {
      main: [
        { col: 'Gross', gl: '52100000', name: 'Salary A/c' },
        { col: 'Agency Fee', gl: '51000012', name: 'Commission/ Brokerage expenses' },
        { col: 'Airfare Payout', gl: '50001006', name: 'Air fare' },
        { col: 'Leave Payout - SRP', gl: '50001008', name: 'Leave salary' },
        { col: 'Incentives', gl: '50002003', name: 'Salary - incentives - SRP' },
        { col: 'Reimb Expenses - SRP', gl: '52000020', name: 'Reimbursement / office admin' },
        { col: 'Variable Allowance', gl: '52100000', name: 'Salary A/c' },
        { col: 'Other earnings - SRP', gl: '52100000', name: 'Salary A/c' },
        { col: 'Arrear Earnings - SRP', gl: '52100000', name: 'Salary A/c' },
        { col: 'Other deductions', gl: '52100000', name: 'Salary A/c' },
        { col: 'Visa Deduction - IA', gl: '52100000', name: 'Salary A/c' },
        { col: 'Staff Advance Recovery Client', gl: '52100000', name: 'Salary A/c' },
        { col: 'Staff Advance CLIENT', gl: '52100000', name: 'Salary A/c (to confirm)' }
      ],
      offcycle: [
        { col: 'Gross', gl: '52100000', name: 'Salary A/c' },
        { col: 'Incentives', gl: '50002003', name: 'Salary - incentives - SRP' }
      ]
    },
    fallbackGl: '52100000',
    glLabel: { '52100000': 'Salary', '51000012': 'Agency fee', '50002003': 'Incentive', '50001006': 'Air fare', '50001008': 'Leave Salary', '52000020': 'office admin Exp' },
    // one profile per payroll; code is the unique key. A register is matched on file name, then title rows, then its staff.
    // offMode: 'provision' = incentive expense against 22010109, then 22010109 paid out to Salary Payable (IDMM style)
    //          'direct'    = incentive expense straight to Salary Payable (hybrid and DDM style)
    groups: [
      { code: 'BACK_OFFICE', name: 'Back Office', sheet: 'Sheet1', match: 'back office|backoffice', tagging: 'employee', costnameFirst: true, offMode: 'direct', mainOnly: true,
        buOverride: { 'CORPORATE': ['DXB Support IDCB', 'DXB Support IDCB'] },
        refMain: 'IDMM Back Office Salary {Mon} {YY}', refOff: 'IDMM Back Office Incentives {Mon} {YY}', remark: '{client}{cc}{cc2}' },
      { code: 'BOU', name: 'BOU', sheet: 'Sheet1', match: 'bou|bank on us', tagging: 'fixed', cc: 'Head office Cost', cc2: 'Head office Cost', client: '', offMode: 'direct',
        refMain: 'IDMM BOU Salary Exp {Mon} {YY}', refOff: 'IDMM BOU Salary Exp {Mon} {YY}', remark: '{ref}' },
      { code: 'QUALITY', name: 'IDMM Quality', sheet: 'Quality', match: 'quality', tagging: 'employee', offMode: 'provision',
        refMain: 'IDMM Quality Salary {Mon} {YY}', refOff: 'IDMM Quality Incentives - {Mon} {YY}', remark: '{client}{cc}{cc2}' },
      { code: 'ENBD_HYBRID', name: 'ENBD Hybrid', sheet: 'Sheet1', match: 'enbd hybrid|enbd_hybrid|3ps|idmm enbd|payregister idmm enbd', tagging: 'fixed', cc: 'Head office Cost', cc2: 'ENBD Hybrid', client: 'Emirates NBD (IDCB)', offMode: 'direct',
        refMain: 'ENBD  Salary Expense Hybrid Model {Mon} {YY}', refOff: 'ENBD  Salary Expense Hybrid Model {Mon} {YY}', remark: 'ENBD {gllabel} Expense Hybrid Model {Mon} {YY}' },
      { code: 'EIB_HYBRID', name: 'EIB Hybrid', sheet: 'Sheet1', match: 'eib hybrid|eib_hybrid|hybrid payregister|hybrid pay register', tagging: 'fixed', cc: 'Head office Cost', cc2: 'EIB HYBRID', client: 'Emirates Islamic Bank (IDCB)', offMode: 'direct',
        refMain: 'EIB  Salary Expense Hybrid Model {Mon} {YY}', refOff: 'EIB  Salary Expense Hybrid Model {Mon} {YY}', remark: 'EIB {gllabel} Expense Hybrid Model {Mon} {YY}' },
      { code: 'NITIN_DDM', name: 'Nitin DDM', sheet: 'Sheet1', match: 'ddm|nitin', tagging: 'fixed', cc: 'Nitin - DDM', cc2: 'Nitin - DDM', client: '@bank', offMode: 'direct', payableTagged: true,
        refMain: 'Salary Expense -  DDM {Mon} {YY}', refOff: 'Salary Expense -  DDM {Mon} {YY}', remark: 'Nitin {bank} {gllabel}' },
      { code: 'MERIDIAN', name: 'Meridian', sheet: 'Meridian', match: 'meridian', tagging: 'employee', offMode: 'provision',
        refMain: 'IDMM Meridian MOL Salary {Month} {YY}', refOff: 'IDMM Meridian Offcycle Incentive {Month} {YY}', refOff2: 'IDMM Meridian Incentive batch 16 -30 {Month} {YY}', remark: '{client}{cc}{cc2}' },
      { code: 'MEYDAN', name: 'Meydan', sheet: 'Meydan', match: 'meydan|dmm_', tagging: 'employee', offMode: 'provision',
        refMain: 'IDMM Meydan Salary {Mon} {YY}', refOff: 'IDMM Meydan Offcycle Incentive {Month} {YY}', refOff2: 'IDMM Meydan Incentives {Mon} {YY}', remark: '{client}{cc}{cc2}' },
      { code: 'IDMM', name: 'IDMM', sheet: 'Sheet1', match: 'idmm|mol|innovation driven marketing', tagging: 'employee', offMode: 'provision',
        refMain: 'IDMM First Batch Salary {Mon} {YY}', refOff: 'IDMM First Batch Incentives - {Mon} {YY}', refOff2: 'IDMM Second Batch Incentives - {Mon} {YY}', remark: '{client}{cc}{cc2}' }
    ],
    reference: { main: 'IDMM First Batch Salary {Mon} {YY}', offcycle: 'IDMM First Batch Incentives - {Mon} {YY}' },
    // Process (bank) -> ClientContract, from Client&CC list-2025
    processClient: {
      'ADCB': 'ADCB (IDCB)', 'CBD': 'CBD (IDCB)', 'ENBD': 'Emirates NBD (IDCB)', 'RAK': 'RAK Bank', 'SCB': 'SCB (IDCB)',
      'DIB': 'Dubai Islamic Bank (IDCB)', 'EIB': 'Emirates Islamic Bank (IDCB)', 'HILAL': 'Al Hilal Bank PJSC', 'FAB': 'FIRST ABUDHABI  BANK  (IDMM )',
      'UAB': 'IDMM - United Arab Emirates PJSC', 'ADIB': 'IDMM - Abu Dhabi Islamic Bank PJSC', 'HSBC': 'IDMM - HSBC', 'DEEM': 'DEEM  Finance  (IDCB)',
      'SIB': 'Sharjah Islamic Bank', 'WIO': 'IDMM - WIO BANK PJSC', 'AAFAQ': 'Aafaq Islamic Finance PSC',
      'SME LOANS': 'IDMM - WIO BANK PJSC', 'SME ACCOUNTS': 'IDMM - WIO BANK PJSC'
    },
    // SBU (sales manager) -> CostCenter, from Client&CC list-2025 plus names used in the Aug-Oct JVs
    sbuCC: {
      'ASAD': 'ASAD', 'ASAD 1': 'ASAD - 1', 'ASAD 2': 'Asad - 2', 'ASIF KHAN': 'ASIF KHAN', 'AMIR SHORA': 'AMIR', 'AMIR': 'AMIR', 'HONEY ARORA': 'Honey Arora',
      'IMRAN KHAN': 'IMRAN KHAN', 'IMRAN SHAIKH': 'Imran Shaikh', 'KISHOR': 'Kishor', 'MANGESH': 'MANGESH', 'MOHAMMED SALMAN JAVED': 'MANGESH', 'MASROOR': 'MASROOR',
      'MASROOR 1': 'MASROOR-1', 'MASOROR 1': 'MASROOR-1', 'MASROOR 2': 'MASROOR-2', 'MINU': 'Minu', 'NADEEM': 'NADEEM', 'NAYEEM': 'Nayeem', 'OVAIS': 'OVAIS', 'RICKY': 'Ricky',
      'SAYED FAHAD': 'SAYED FAHAD', 'SHADAB': 'Shadab', 'SHADAB KHAN': 'SHADAB KHAN', 'SIDDHARTHA': 'Sidhartha', 'SIDDHARTHA 1': 'Sidhartha - 1', 'VIRENDRA': 'VIRENDRA',
      'FAHAD ANSARI': 'FAHAD AL ANZARI', 'VENKAT': 'VENKAT', 'VINOD': 'VINOD', 'NISHANT': 'NISHANT', 'TAMER': 'Tamer', 'DEEPAK': 'DEEPAK', 'RISHI': 'Rishi Tandom',
      'MOHASIN': 'Mohasin', 'SHAGEESH': 'Mohasin', 'SAJISH': 'Minu', 'SAJISH SIVANKUTTY': 'Minu', 'AYMAN': 'Toufique', 'TOUFIQUE': 'Toufique'
    },
    buHead: { 'MINU': 'Minu', 'SIDDHARTHA': 'Sidhartha', 'TOUFIQUE': 'Toufique', 'RISHI': 'Rishi Tandom' },
    locationCity: { 'AL GURG TOWER 3': 'DXB', 'BUSINESS VILLAGE': 'DXB', 'AL DURRAH (GARHOUD)': 'DXB', 'AL DURRAH': 'DXB', 'CITY AVENUE': 'DXB', 'DUBAI': 'DXB',
      'MERCADO': 'AUH', 'AL QARATH': 'AUH', 'ABU DHABI': 'AUH' },
    // Business unit + product + city -> CostCenter2 (sales teams)
    teamCC2: {
      'MINU|CARDS|AUH': 'Minu Cards - AUH', 'MINU|CARDS|DXB': 'Minu Cards - DXB', 'MINU|LOANS|AUH': 'Minu Loans' + NB + ' - AUH', 'MINU|LOANS|DXB': 'Minu Loans - DXB',
      'SIDDHARTHA|CARDS|AUH': 'Sidharth Cards - AUH', 'SIDDHARTHA|CARDS|DXB': 'Sidharth Cards - DXB', 'SIDDHARTHA|LOANS|AUH': 'Sidharth Loans - AUH', 'SIDDHARTHA|LOANS|DXB': 'Sidharth Loans - DXB'
    },
    // business units booked to one cost centre whatever the SM
    buDefault: {
      'CORPORATE': ['Head office Cost', 'Head office Cost'], 'HEAD OFFICE': ['Head office Cost', 'Head office Cost'],
      'RISHI': ['Rishi Tandom', 'Rishi Tandom'], 'TOUFIQUE': ['Toufique', 'Toufique'], 'DXB SUPPORT': ['DXB Support IDCB', 'DXB Support IDCB']
    },
    // Salary Register workbooks (B1 / B2 tabs): Entity or Sponsor Company -> JV group
    entityGroup: { 'IDES': 'IDMM', 'IDMM': 'IDMM', 'IES': 'IDMM', 'SMS': 'IDMM', 'DMM': 'MEYDAN', 'MEYDAN': 'MEYDAN', 'MERIDIAN': 'MERIDIAN' },
    corporateProducts: ['CORPORATE', 'COMPLIANCE', 'HR', 'ADMIN', 'FINANCE', 'IT', 'STRATEGY', 'OPERATIONS'],
    learnShare: 0.6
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
    const iG = ix('Gross'), iN = ix('Net') >= 0 ? ix('Net') : ix('Total');
    if (iG < 0 || iN < 0 || iN < iG) throw new Error(fileName + ': needs "Gross" and "Net" columns.');
    const compCols = head.slice(iG, iN);
    // off-cycle registers carry incentives only (no agency fee, no Basic)
    const has = c => compCols.some(x => norm(x) === norm(c));
    const type = ix('Basic') >= 0 || has('Agency Fee') || !has('Incentives') ? 'main' : 'offcycle';
    const rows = [];
    let totalRow = null;
    for (const r of a.slice(hi + 1)) {
      const idc = r[ix('EmpID')];
      const ti = r.findIndex(c => norm(c) === 'total');
      if (ti >= 0) { totalRow = { rest: r.slice(ti + 1), net: r[iN] }; continue; }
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
    const tv = !totalRow ? undefined : (totalRow.net !== '' && totalRow.net != null && !isNaN(Number(totalRow.net))) ? totalRow.net : totalRow.rest.find(v => v !== '' && !isNaN(Number(v)));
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

  // ---------- Salary Register workbook (B1 / B2 tabs) ----------
  // B1 tab: "ON CYCLE - 1 to 15" = salary (MOL), "Off Cycle - 1 to 15" = first incentive batch.
  // B2 tab: "Offcycle - 16 to 30" = second incentive batch. Each tab is split by Entity / Sponsor Company.
  // batch comes from the tab name (OCT_B1, Nov - B2) or, for split files with a plain tab name, from the file name (OCT-B2-DMM.xlsx)
  function isBatchWorkbook(wb, fileName) {
    return wb.SheetNames.some(n => (batchOf(n) || batchOf(fileName || '', true)) && /on cycle|off ?cycle/i.test(JSON.stringify((XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, range: 0, defval: '' }) || []).slice(0, 4))));
  }
  function batchOf(name, anywhere) {
    const n = String(name).toUpperCase().replace(/\.XLSX?$/, '').replace(/[^A-Z0-9]+/g, ' ').trim();
    const m = anywhere ? n.match(/(?:^| |\d)B([12])(?: |$)/) : n.match(/(?:^| )B([12])$/);
    return m ? 'B' + m[1] : '';
  }
  function monthYearOf(text) {
    const t = String(text).toLowerCase();
    let mi = -1, pos = 1e9, end = -1;
    MONTHS.forEach((m, i) => {
      const re = new RegExp('(^|[^a-z])(' + m.toLowerCase() + '|' + m.slice(0, 4).toLowerCase() + '|' + m.slice(0, 3).toLowerCase() + ')(?![a-z])', 'g');
      let x;
      while ((x = re.exec(t))) { const p = x.index + x[1].length; if (p < pos) { pos = p; mi = i; end = p + x[2].length; } }
    });
    let year = null;
    const y4 = t.match(/20\d\d/);
    if (y4) year = Number(y4[0]);
    else if (end >= 0) { const y2 = t.slice(end).match(/^[\s'_-]*(\d\d)(?!\d)/); if (y2) year = 2000 + Number(y2[1]); }
    return { month: mi >= 0 ? MONTHS[mi] : '', year };
  }
  function parseBatchWorkbook(wb, fileName, cfg) {
    const out = [];
    const fileMY = monthYearOf(fileName);
    for (const name of wb.SheetNames) {
      const batch = batchOf(name) || batchOf(fileName, true);
      if (!batch) continue;
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '' });
      const hi = aoa.findIndex((r, i) => i < 10 && r.some(c => norm(c) === 'erp id'));
      if (hi < 0) continue;
      const head = aoa[hi].map(c => String(c).trim());
      const find = (...names) => { for (const n of names) { const i = head.findIndex(h => norm(h) === norm(n)); if (i >= 0) return i; } return -1; };
      const findRe = re => head.findIndex(h => re.test(h));
      const iId = find('ERP ID'), iCode = find('Emp Code'), iName = find('Emp Name'), iEnt = find('Entity', 'Sponsor Company'), iDept = find('Department');
      const iSbu = find('SBU'), iBu = find('Business UNIT'), iProc = find('Process'), iProd = find('Product'), iLoc = find('LOC', 'State', 'Location');
      const cols = batch === 'B1'
        ? [{ i: findRe(/^on cycle\s*-?\s*1\s*to\s*15$/i), type: 'main', label: 'Salary (on cycle 1-15)' },
           { i: findRe(/^off\s*cycle\s*-?\s*1\s*to\s*15$/i), type: 'offcycle', label: 'Incentive (off cycle 1-15)' }]
        : [{ i: findRe(/^off\s*cycle\s*-?\s*16\s*to\s*3[01]$/i), type: 'offcycle', label: 'Incentive (off cycle 16-30)' }];
      if (cols.every(c => c.i < 0)) continue;
      const sm = monthYearOf(name);
      const my = { month: sm.month || fileMY.month, year: sm.year || fileMY.year || new Date().getFullYear() };
      const num = v => { const n = Number(String(v).replace(/,/g, '').trim()); return isFinite(n) ? n : 0; };
      for (const c of cols) {
        if (c.i < 0) continue;
        const byGroup = new Map();
        for (const r of aoa.slice(hi + 1)) {
          const amt = r2(num(r[c.i]));
          if (!amt) continue;
          // ERP ID joins to the employee report; new staff without one are kept under their Emp Code
          let id = String(r[iId] == null ? '' : r[iId]).trim().replace(/\.0+$/, '');
          if (!/\d/.test(id)) id = iCode >= 0 ? String(r[iCode]).trim() : '';
          if (!id) continue;
          const ent = String(iEnt >= 0 ? r[iEnt] : '').trim().toUpperCase();
          const code = (cfg.entityGroup || {})[ent] || 'IDMM';
          if (!byGroup.has(code)) byGroup.set(code, { rows: [], ents: new Set(), tags: new Map() });
          const g = byGroup.get(code);
          g.ents.add(ent || 'blank');
          g.rows.push({ ent: ent || 'BLANK', id, name: iName >= 0 ? String(r[iName]).trim() : '', dept: iDept >= 0 ? String(r[iDept]).trim() : '', empCC: '', net: amt,
            comps: c.type === 'main' ? { 'Gross': amt } : { 'Incentives': amt } });
          g.tags.set(id, { card: id, code: '', status: '', bu: iBu >= 0 ? String(r[iBu]).trim() : '', sbu: iSbu >= 0 ? String(r[iSbu]).trim() : '',
            process: iProc >= 0 ? String(r[iProc]).trim() : '', product: iProd >= 0 ? String(r[iProd]).trim() : '', location: iLoc >= 0 ? String(r[iLoc]).trim() : '', costname: '', fromRegister: true });
        }
        for (const [code, g] of byGroup) {
          out.push({ priority: filePriority(fileName), file: fileName + ' · ' + name + ' · ' + c.label + (byGroup.size > 1 ? ' · ' + [...g.ents].join('/') : ''), sourceFile: fileName, sheet: name, batch,
            type: c.type, month: my.month, year: my.year, headText: '', rows: g.rows, compCols: c.type === 'main' ? ['Gross'] : ['Incentives'],
            regTotal: r2(g.rows.reduce((s, x) => s + x.net, 0)), presetGroup: code, ents: [...g.ents], groupWhy: 'Entity ' + [...g.ents].join(', ') + ' in ' + name, tags: g.tags, label: batch + ' ' + c.label });
        }
      }
    }
    if (!out.length) throw new Error(fileName + ': no B1 / B2 tab with ON CYCLE / Off Cycle columns found.');
    return out;
  }

  function productKind(p, cfg) {
    const u = String(p || '').trim().toUpperCase();
    if (/HYBRID/.test(u)) return 'HYBRID';
    if ((cfg.corporateProducts || []).includes(u)) return 'CORP';
    if (/LOAN/.test(u) || u === 'SME ACCOUNTS') return 'LOANS';
    if (/CARD/.test(u) || u === 'MANAGEMENT' || u === 'SALES') return 'CARDS';
    if (u === 'ALL') return 'ALL';
    return '';
  }

  // Tagging, in this order (the same steps as the manual JV working sheets, Aug-Oct 2026):
  // saved fix > agency-fee-only staff > business unit rule (Corporate, DXB Support, Toufique, Rishi)
  // > sales rule: SM -> CostCenter, BU + product + city -> CostCenter2, Process -> ClientContract > COSTNAME > exception
  function tagEmployee(id, emp, cfg, overrides, costMap, learned, opts) {
    opts = opts || {};
    const U = x => String(x || '').replace(/ /g, ' ').replace(/\s+/g, ' ').trim().toUpperCase();
    const o = overrides[id];
    const e = emp.get(id);
    const t = { client: '', cc: '', cc2: '', source: '', issues: [], review: '', e };
    if (o) {
      t.client = o.client || ''; t.cc = o.cc || ''; t.cc2 = o.cc2 || ''; t.source = 'Saved fix';
      if (!(t.cc && t.cc2)) t.issues.push('Cost centre still blank');
      return t;
    }
    if (opts.agencyOnly) { t.cc = 'DXB Support IDCB'; t.cc2 = 'DXB Support IDCB'; t.source = 'Agency fee only (no salary paid)'; return t; }
    if (!e) { t.issues.push('Not in master data (employee report) - pick the tagging once'); return t; }
    const bank = U(e.process), bu = U(e.bu), sbu = U(e.sbu);
    t.client = cfg.processClient[bank] || '';
    const cm = e.costname ? costMap.get(norm(e.costname)) : null;
    const byCostname = cm && cm.cc && cm.cc2;
    const kind = productKind(e.product, cfg);
    const city = cfg.locationCity[U(e.location)] || '';
    const head = (cfg.buHead || {})[bu];
    if (opts.costnameFirst) {
      if (head && sbu === 'MANAGEMENT') { t.cc = head; t.cc2 = 'BS Head Cost'; t.source = 'Business head (BS Head Cost)'; return t; }
      if (byCostname) { t.cc = cm.cc; t.cc2 = cm.cc2; t.source = 'COSTNAME'; return t; }
    }
    const d = (opts.buOverride || {})[bu] || cfg.buDefault[bu];
    if (d) { t.cc = d[0]; t.cc2 = d[1]; t.source = 'Business unit rule (' + e.bu + ')'; if (bu === 'DXB SUPPORT') t.client = ''; return t; }
    if (head) {
      if (kind === 'HYBRID') {
        t.cc = bank === 'EIB' ? 'EIB HYBRID' : 'ENBD Hybrid'; t.cc2 = 'Head office Cost'; t.source = 'Hybrid product';
        return t;
      }
      const cc = cfg.sbuCC[sbu] || '';
      const k = kind === 'ALL' ? 'CARDS' : kind;
      const cc2 = kind === 'CORP' ? 'Head office Cost' : (cfg.teamCC2 || {})[bu + '|' + k + '|' + city] || '';
      t.cc = cc; t.cc2 = cc2; t.source = 'SM + business unit + product + location';
      if (kind === 'ALL') t.review = 'Product "ALL" taken as Cards';
      const miss = [];
      if (!cc) miss.push('SM "' + e.sbu + '" is not in the cost centre list');
      if (!cc2) miss.push('no team for ' + e.bu + ' / ' + (e.product || 'blank product') + ' / ' + (e.location || 'blank location'));
      if (!t.client && cc && opts.teamBank && opts.teamBank[cc]) {
        t.client = cfg.processClient[opts.teamBank[cc]] || '';
        t.review = 'Process "' + (e.process || '') + '" is not a bank - client taken from most of the ' + cc + ' team (' + opts.teamBank[cc] + ')';
      }
      if (!t.client) miss.push('Process "' + (e.process || '') + '" is not a bank');
      if (miss.length && byCostname) {
        if (!cc) t.cc = cm.cc;
        if (!cc2) t.cc2 = cm.cc2;
        t.source += ' + COSTNAME';
        if (!t.client) { t.issues.push(miss[miss.length - 1]); return t; }
        t.review = miss.join('; ') + ' - filled from COSTNAME';
        return t;
      }
      if (miss.length) t.issues.push(miss.join('; '));
      return t;
    }
    if (byCostname) { t.cc = cm.cc; t.cc2 = cm.cc2; t.source = 'COSTNAME'; t.review = 'Business unit "' + e.bu + '" has no rule - tagged from COSTNAME'; return t; }
    t.issues.push('Business unit "' + (e.bu || '') + '" has no rule and no usable COSTNAME');
    return t;
  }

  // Picks the JV group from the register itself: file name, then the register's title rows,
  // then its staff: known staff lists per payroll, then what most of its staff have in common in the employee report.
  // The default group (IDMM) only wins when nothing more specific fits.
  function detectGroup(reg, groups, emp, staff) {
    const list = groups || [];
    const def = list.find(g => g.code === 'IDMM') || list[list.length - 1] || { code: 'IDMM' };
    const specific = list.filter(g => g !== def);
    const words = g => String(g.match || '').split('|').map(norm).filter(Boolean);
    const hit = (g, text) => words(g).some(w => text.includes(w));
    const file = norm(reg.file);
    let g = specific.find(x => hit(x, file));
    if (g) return { code: g.code, why: 'from the file name' };
    const head = norm(reg.headText || '');
    g = specific.find(x => hit(x, head));
    if (g) return { code: g.code, why: 'from the register title' };
    const n = (reg.rows || []).length;
    if (n && staff) {
      let best = null;
      for (const x of specific) {
        if (x.mainOnly && reg.type === 'offcycle') continue;
        const set = staff[x.code];
        if (!set || !set.size) continue;
        const k = reg.rows.filter(r => set.has(r.id)).length;
        if (k / n >= 0.5 && (!best || k > best.k)) best = { code: x.code, k };
      }
      if (best) return { code: best.code, why: Math.round(100 * best.k / n) + '% of staff are on its staff list' };
    }
    if (n) {
      const votes = {}; let found = 0;
      for (const r of reg.rows) {
        const e = emp && emp.get ? emp.get(r.id) : null;
        if (e) found++;
        const text = norm([r.dept, r.empCC, e && e.bu, e && e.sbu, e && e.process, e && e.product, e && e.costname].filter(Boolean).join(' '));
        const m = specific.find(x => !(x.mainOnly && reg.type === 'offcycle') && hit(x, text));
        if (m) votes[m.code] = (votes[m.code] || 0) + 1;
      }
      const top = Object.entries(votes).sort((a, b) => b[1] - a[1])[0];
      if (top && found && top[1] / found >= 0.5) return { code: top[0], why: Math.round(100 * top[1] / found) + '% of staff belong to it' };
    }
    return { code: def.code, why: hit(def, file) ? 'from the file name' : hit(def, head) ? 'from the register title' : 'main payroll (no other group fits)' };
  }

  function lastDay(year, month) {
    const m = MONTHS.findIndex(x => norm(x) === norm(month));
    return m < 0 || !year ? null : new Date(year, m + 1, 0);
  }
  function tokens(reg) {
    const m = MONTHS.findIndex(x => norm(x) === norm(reg.month));
    return { Month: reg.month, Year: reg.year || '', Mon: m >= 0 ? MONTHS[m].slice(0, 3) : reg.month, YY: reg.year ? String(reg.year).slice(-2) : '' };
  }

  // Which split file to trust: entity files (DMM, Meridian, Inno, IDMM ...) are the ones paid, then an "All" file, then copies.
  function filePriority(name) {
    const n = String(name).toLowerCase();
    if (/copy|\(\d+\)/.test(n)) return 0;
    if (/(^|[^a-z])(dmm|meydan|meridian|inno|idmm|ides|ies|sms)([^a-z]|$)/.test(n)) return 2;
    return 1;
  }
  // All batch files loaded are merged into one register per JV group + batch + column + month.
  // Within it, each Entity / Sponsor Company is taken from the highest-priority files that hold it
  // (entity files over the All file, All over copies); staff found in two of those files are counted once.
  function mergeBatches(list) {
    const keyOf = r => [r.presetGroup, r.batch, r.type, r.month, r.year].join('|');
    const groups = new Map();
    for (const r of list) { const k = keyOf(r); if (!groups.has(k)) groups.set(k, []); groups.get(k).push(r); }
    const out = [];
    for (const [k, regs] of groups) {
      const ents = new Set(regs.flatMap(r => r.rows.map(x => x.ent)));
      const seen = new Map(), rows = [], tags = new Map(), usedF = new Set(), skipF = new Set();
      let same = 0, diff = 0;
      const cand = [];
      regs.forEach((r, order) => r.rows.forEach(x => cand.push({ x, r, order })));
      for (const ent of ents) {
        const holders = regs.filter(r => r.rows.some(x => x.ent === ent));
        const top = Math.max(...holders.map(r => r.priority || 0));
        for (const r of holders) if ((r.priority || 0) !== top) skipF.add(r.sourceFile);
        for (const c of cand) if (c.x.ent === ent && (c.r.priority || 0) === top) c.keep = true;
      }
      // the same person in two kept files (e.g. moved sponsor between versions): the higher-priority file wins
      cand.filter(c => c.keep).sort((a, b) => (b.r.priority || 0) - (a.r.priority || 0) || a.order - b.order).forEach(({ x, r }) => {
        usedF.add(r.sourceFile);
        if (!seen.has(x.id)) { seen.set(x.id, x.net); rows.push(x); if (r.tags && r.tags.get(x.id)) tags.set(x.id, r.tags.get(x.id)); return; }
        if (Math.abs(seen.get(x.id) - x.net) < 0.01) same++; else diff++;
      });
      const notUsed = [...skipF].filter(f => !usedF.has(f)), partly = [...skipF].filter(f => usedF.has(f));
      let why = 'From ' + [...usedF].join(', ');
      if (notUsed.length) why += ' · not used: ' + notUsed.join(', ') + ' (entity files loaded instead)';
      if (partly.length) why += ' · ' + partly.join(', ') + ' used only for entities with no entity file';
      if (same + diff) why += ' · ' + (same + diff) + ' staff in two files, counted once' + (diff ? ' (' + diff + ' with a different amount - entity file kept, check)' : '');
      why += ' · Entity ' + [...ents].join(', ');
      const r0 = regs[0];
      out.push(Object.assign({}, r0, { file: r0.label + ' · ' + r0.presetGroup, sources: [...usedF], rows, tags,
        regTotal: r2(rows.reduce((s, x) => s + x.net, 0)), groupWhy: why, conflicts: diff, mergeKey: k }));
    }
    return out;
  }

  // ---------- build JV ----------
  // teams: optional Map EmpID -> bank code, for payrolls whose staff are not in the employee report (DDM)
  function build(registers, emp, cfg, overrides, costMap, teams) {
    const detail = [], exceptions = [], reviews = [], jvs = [];
    const jvCount = {};
    const fill = (tpl, o) => String(tpl || '').replace(/\{(\w+)\}/g, (m, k) => o[k] != null ? o[k] : '');
    const bsAccounts = new Set([cfg.payableAccount, cfg.provisionAccount]);
    const U = x => String(x || '').trim().toUpperCase();
    // most common bank per SM team, used for managers whose Process is not a bank (e.g. MANAGEMENT)
    const tally = {};
    for (const e of emp.values()) {
      const cc = cfg.sbuCC[U(e.sbu)], b = U(e.process);
      if (!cc || !cfg.processClient[b]) continue;
      (tally[cc] = tally[cc] || {})[b] = (tally[cc][b] || 0) + 1;
    }
    const teamBank = Object.fromEntries(Object.entries(tally).map(([cc, t]) => [cc, Object.entries(t).sort((a, b) => b[1] - a[1])[0][0]]));
    for (const reg of registers) {
      const grp = (cfg.groups || []).find(g => g.code === reg.group) || { code: reg.group || 'IDMM', name: reg.group || 'IDMM', sheet: 'Sheet1', tagging: 'employee', remark: '{client}{cc}{cc2}', offMode: 'provision' };
      const jvNo = jvCount[grp.code] = (jvCount[grp.code] || 0) + 1;
      const comps = cfg.components[reg.type] || [];
      const glOf = c => (comps.find(x => norm(x.col) === norm(c)) || {}).gl;
      const unknownCols = reg.compCols.filter(c => !glOf(c));
      const tk = tokens(reg);
      const ref = fill(reg.type === 'main' ? (grp.refMain || cfg.reference.main) : (reg.batch === 'B2' && grp.refOff2 ? grp.refOff2 : (grp.refOff || cfg.reference.offcycle)), tk);
      // Salary Register tabs carry their own tags: used when the employee is not in the employee report
      const empR = reg.tags ? { get: id => { const e = emp.get(id); return e && e.bu ? e : (reg.tags.get(id) || e); }, values: () => emp.values() } : emp;
      const groups = new Map();
      let netSum = 0;
      for (const r of reg.rows) {
        let t = { client: '', cc: '', cc2: '', source: '', issues: [], review: '', e: null, bank: '' };
        if (grp.tagging === 'fixed') {
          const e = emp.get(r.id);
          const o = overrides[r.id];
          let bank = (teams && teams.get(r.id)) || (e ? U(e.process) : '');
          let client = grp.client === '@bank' ? (cfg.processClient[U(bank)] || '') : (grp.client || '');
          const issues = [];
          if (o && o.client) { client = o.client; bank = bank || client; }
          if (grp.client === '@bank' && !client) issues.push('No bank (team) for this employee - pick the client once');
          t = { cc: grp.cc, cc2: grp.cc2, client, source: o && o.client ? 'Saved fix (client)' : 'Group rule (' + grp.code + ')', issues, review: '', e, bank: U(bank) };
        }
        // Same as the manual working: every item with its own account is taken as it is, and salary is
        // Net less those items (so deductions the payroll capped or carried forward do not distort the JV).
        const parts = {};
        for (const [c, v] of Object.entries(r.comps)) {
          const gl = glOf(c) || cfg.fallbackGl;
          if (!v || gl === cfg.fallbackGl) continue;
          parts[gl] = (parts[gl] || 0) + v;
        }
        const salary = r2(r.net - Object.values(parts).reduce((s, v) => s + v, 0));
        if (salary) parts[cfg.fallbackGl] = (parts[cfg.fallbackGl] || 0) + salary;
        if (grp.tagging !== 'fixed') {
          const agencyOnly = reg.type === 'main' && !salary && (parts['51000012'] || 0) > 0;
          t = tagEmployee(r.id, empR, cfg, overrides, costMap, null, { agencyOnly, costnameFirst: !!grp.costnameFirst, buOverride: grp.buOverride, teamBank });
          if (t.e && t.e.fromRegister && t.source && t.source !== 'Saved fix') t.source += ' (tags from register)';
          t.bank = t.e ? U(t.e.process) : '';
        }
        if (salary < -0.01 && !reg.tags) t.review = (t.review ? t.review + '; ' : '') + 'Salary is negative (' + salary.toFixed(2) + ') - check deductions';
        netSum += r.net;
        for (const [gl, v] of Object.entries(parts)) {
          const k = [gl, t.client, t.cc, t.cc2, /\{bank\}/.test(grp.remark || '') ? t.bank : ''].join('|');
          groups.set(k, (groups.get(k) || 0) + v);
        }
        const row = { group: grp.code, jv: jvNo, register: reg.label || (reg.type === 'main' ? 'Main payroll' : 'Off-cycle'), file: reg.file, id: r.id, name: r.name, dept: r.dept,
          bu: t.e ? t.e.bu : '', sbu: t.e ? t.e.sbu : '', location: t.e ? t.e.location : '', product: t.e ? t.e.product : '', process: t.e ? t.e.process : (t.bank || ''), costname: t.e ? t.e.costname : '', status: t.e ? t.e.status : '',
          client: t.client, cc: t.cc, cc2: t.cc2, source: t.source, review: t.review, net: r.net, comps: r.comps, issues: t.issues };
        detail.push(row);
        if (t.issues.length) exceptions.push(row);
        else if (t.review) reviews.push(row);
      }
      const date = lastDay(reg.year, reg.month);
      const lines = [];
      const keys = [...groups.keys()].sort();
      let incentive = 0;
      for (const k of keys) {
        const amt = r2(groups.get(k));
        if (!amt) continue;
        const [gl, client, cc, cc2, bank] = k.split('|');
        const bs = bsAccounts.has(gl);
        const rm = fill(grp.remark || '{client}{cc}{cc2}', Object.assign({ client, cc, cc2, bank: bank || client, group: grp.name, ref, gllabel: (cfg.glLabel || {})[gl] || '' }, tk));
        lines.push({ jv: jvNo, gl, client: bs ? '' : client, cc: bs ? '' : cc, cc2: bs ? '' : cc2, dr: amt > 0 ? amt : null, cr: amt < 0 ? -amt : null, remarks: rm || ref });
        if (reg.type === 'offcycle' && gl === '50002003') incentive += amt;
      }
      incentive = r2(incentive);
      const pc = grp.payableTagged ? { client: '', cc: grp.cc || '', cc2: grp.cc2 || '' } : { client: '', cc: '', cc2: '' };
      if (reg.type === 'offcycle' && (grp.offMode || 'provision') === 'provision' && incentive) {
        // expense against the provision, then the provision paid out through Salary Payable
        lines.push({ jv: jvNo, gl: cfg.provisionAccount, client: '', cc: '', cc2: '', dr: incentive < 0 ? -incentive : null, cr: incentive > 0 ? incentive : null, remarks: ref });
        lines.push({ jv: jvNo, gl: cfg.provisionAccount, client: '', cc: '', cc2: '', dr: incentive > 0 ? incentive : null, cr: incentive < 0 ? -incentive : null, remarks: fill('Provision for Incentives - {Mon} {YY}', tk) });
      }
      const drSum = r2(lines.reduce((s, l) => s + (l.dr || 0) - (l.cr || 0), 0));
      lines.push(Object.assign({ jv: jvNo, gl: cfg.payableAccount, dr: drSum < 0 ? -drSum : null, cr: drSum > 0 ? drSum : null, remarks: ref }, pc));
      jvs.push({ group: grp.code, groupName: grp.name, sheet: grp.sheet || grp.code, jv: jvNo, type: reg.type, file: reg.file, ref, date, year: reg.year, month: reg.month, lines,
        netSum: r2(netSum), payable: drSum, regTotal: reg.regTotal, employees: reg.rows.length, unknownCols });
    }
    return { jvs, detail, exceptions, reviews, learned: {} };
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

  const VERSION = '11';
  G.SalJV = { VERSION, DEFAULTS, mergeBatches, filePriority, isBatchWorkbook, parseBatchWorkbook, monthYearOf, norm, r2, parseEmployeeReport, indexEmployees, parseRegister, detectGroup, tagEmployee, productKind, build, writeWorkbook, costMapFrom, MONTHS };
})(typeof window !== 'undefined' ? window : globalThis);
