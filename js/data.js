/* data.js: data model, browser storage, sample data, and the mapping between the app's data and Excel sheets.
   No screens here. The sheet names and columns match database/schema.sql. */
(function (root) {
  'use strict';

  const STORAGE_KEY = 'milky-logbook-db-v2';
  const SHEET_ORDER = ['Users', 'Employees', 'Attendance', 'Sales', 'SaleRemitters', 'MaterialPurchases', 'AuditLog'];
  const SHEET_COLUMNS = {
    Users: ['id', 'username', 'password_hash', 'new_password', 'full_name', 'role', 'active'],
    Employees: ['id', 'full_name', 'position', 'daily_rate', 'active'],
    Attendance: ['id', 'employee_id', 'work_date', 'status', 'time_in', 'time_out', 'recorded_by'],
    Sales: ['id', 'sale_date', 'sale_time', 'transaction_type', 'quantity', 'unit_price', 'total', 'recorded_by'],
    SaleRemitters: ['sale_id', 'employee_id'],
    MaterialPurchases: ['id', 'purchase_date', 'material', 'quantity', 'unit_price', 'amount', 'employee_id', 'recorded_by'],
    AuditLog: ['at', 'user_name', 'action']
  };

  const z = n => String(n).padStart(2, '0');
  const ymd = d => d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate());
  const addDays = n => { const d = new Date(); d.setDate(d.getDate() + n); return ymd(d); };
  const round2 = n => Math.round((n + Number.EPSILON) * 100) / 100;

  /* Passwords are stored as a SHA-256 hash, never as typed. This is fine for a single-browser demo.
     A real server should use a salted hash such as scrypt (see database/schema.sql). */
  async function hashPassword(plain) {
    try {
      const buf = await crypto.subtle.digest('SHA-256', new TextEncoder().encode('logbook:' + plain));
      return Array.from(new Uint8Array(buf)).map(b => b.toString(16).padStart(2, '0')).join('');
    } catch (e) {
      return 'p:' + btoa(unescape(encodeURIComponent(plain)));
    }
  }

  /* ---------- storage (this browser only) ---------- */
  function loadDb() {
    try { const raw = localStorage.getItem(STORAGE_KEY); return raw ? JSON.parse(raw) : null; } catch (e) { return null; }
  }
  function saveDb(db) {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify(db)); return true; } catch (e) { return false; }
  }

  /* ---------- sample data (same rows as database/schema.sql; dates are relative to today) ---------- */
  async function makeSample() {
    const adminHash = await hashPassword('admin123'), userHash = await hashPassword('user123');
    const d = n => addDays(-n);
    const db = {
      users: [
        { id: 1, username: 'admin', passwordHash: adminHash, fullName: 'Administrator', role: 'admin', active: true },
        { id: 2, username: 'maria', passwordHash: userHash, fullName: 'Maria Santos', role: 'user', active: true },
        { id: 3, username: 'juan', passwordHash: userHash, fullName: 'Juan Dela Cruz', role: 'user', active: true }
      ],
      employees: [
        { id: 1, name: 'Maria Santos', position: 'Cashier', rate: 500, active: true },
        { id: 2, name: 'Juan Dela Cruz', position: 'Helper', rate: 450, active: true },
        { id: 3, name: 'Pedro Reyes', position: 'Technician', rate: 600, active: true }
      ],
      attendance: [], sales: [], purchases: [],
      audit: [{ at: new Date().toISOString(), by: 'Administrator', text: 'Sample database created' }]
    };
    // [employee, days ago, status, time in, time out, recorded by user]
    [[1, 5, 'in', '07:52', '17:03', 2], [2, 5, 'in', '08:05', '17:10', 2], [3, 5, 'in', '08:00', '17:30', 2],
     [1, 4, 'in', '07:55', '17:00', 2], [2, 4, 'in', '08:10', '17:05', 2], [3, 4, 'absent', '', '', 2],
     [1, 3, 'in', '07:50', '17:02', 2], [2, 3, 'absent', '', '', 2], [3, 3, 'in', '08:02', '17:25', 2],
     [1, 2, 'in', '07:58', '17:04', 2], [2, 2, 'in', '08:00', '17:00', 2], [3, 2, 'in', '07:59', '17:20', 2],
     [1, 1, 'in', '07:53', '17:01', 2], [2, 1, 'in', '08:07', '17:12', 2], [3, 1, 'in', '08:01', '17:28', 2]
    ].forEach((r, i) => db.attendance.push({ id: i + 1, empId: r[0], date: d(r[1]), status: r[2], in: r[3], out: r[4], by: r[5] }));
    // [days ago, time, transaction, qty, unit price, recorded by user, remitting employees]
    [[4, '09:30', 'Aircon cleaning', 3, 800, 2, [1]], [4, '14:15', 'Freon charging', 1, 1500, 3, [2]],
     [3, '10:05', 'Aircon installation', 1, 4500, 2, [1, 3]], [2, '11:20', 'Car aircon cleaning', 2, 1200, 3, [2]],
     [2, '15:40', 'Aircon repair', 1, 2200, 2, [3]], [1, '09:10', 'Hose repair', 2, 650, 3, [1]]
    ].forEach((r, i) => db.sales.push({ id: i + 1, date: d(r[0]), time: r[1], item: r[2], qty: r[3], price: r[4], by: r[5], empIds: r[6] }));
    // [days ago, material, qty, unit price, person in charge, recorded by user]
    [[4, 'Freon R410A', 2, 1800, 1, 2], [3, 'Copper tube', 3, 350, 2, 3], [2, 'Hose clamp', 10, 25, 3, 2]
    ].forEach((r, i) => db.purchases.push({ id: i + 1, date: d(r[0]), material: r[1], qty: r[2], price: r[3], empId: r[4], by: r[5] }));
    return db;
  }

  /* ---------- app data to sheet rows ---------- */
  function dbToSheets(db) {
    return {
      Users: db.users.map(u => ({ id: u.id, username: u.username, password_hash: u.passwordHash, new_password: '', full_name: u.fullName, role: u.role, active: u.active ? 1 : 0 })),
      Employees: db.employees.map(e => ({ id: e.id, full_name: e.name, position: e.position, daily_rate: e.rate, active: e.active ? 1 : 0 })),
      Attendance: db.attendance.map(a => ({ id: a.id, employee_id: a.empId, work_date: a.date, status: a.status, time_in: a.in || '', time_out: a.out || '', recorded_by: a.by })),
      Sales: db.sales.map(s => ({ id: s.id, sale_date: s.date, sale_time: s.time || '', transaction_type: s.item, quantity: s.qty, unit_price: s.price, total: round2(s.qty * s.price), recorded_by: s.by })),
      SaleRemitters: db.sales.reduce((rows, s) => rows.concat(s.empIds.map(id => ({ sale_id: s.id, employee_id: id }))), []),
      MaterialPurchases: db.purchases.map(p => ({ id: p.id, purchase_date: p.date, material: p.material, quantity: p.qty, unit_price: p.price, amount: round2(p.qty * p.price), employee_id: p.empId, recorded_by: p.by })),
      AuditLog: db.audit.slice().reverse().map(a => ({ at: a.at, user_name: a.by, action: a.text }))
    };
  }

  /* ---------- sheet rows to app data, with checks ---------- */
  const text = v => (v == null ? '' : String(v)).trim();
  const num = v => {
    const t = text(v).replace(/[,\s₱]/g, '');
    if (t === '') return null;
    const n = Number(t);
    return Number.isFinite(n) ? n : null;
  };
  const flag = (v, fallback) => {
    const t = text(v).toLowerCase();
    if (t === '') return fallback;
    return ['1', 'true', 'yes', 'y'].includes(t);
  };
  function normDate(v) {
    const t = text(v);
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(t);
    if (!m) { const us = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t); if (us) m = [null, us[3], us[1], us[2]]; }
    if (!m) return '';
    const y = +m[1], mo = +m[2], da = +m[3], dt = new Date(y, mo - 1, da);
    if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== da) return '';
    return y + '-' + z(mo) + '-' + z(da);
  }
  function normTime(v) {
    const t = text(v).toUpperCase();
    const m = /^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/.exec(t);
    if (!m) return '';
    let h = +m[1]; const mi = +m[2];
    if (m[3] === 'PM' && h < 12) h += 12;
    if (m[3] === 'AM' && h === 12) h = 0;
    if (h > 23 || mi > 59) return '';
    return z(h) + ':' + z(mi);
  }
  const keyRow = row => { const o = {}; Object.keys(row).forEach(k => { o[k.trim().toLowerCase().replace(/\s+/g, '_')] = row[k]; }); return o; };
  const blank = r => Object.keys(r).every(k => text(r[k]) === '');

  async function sheetsToDb(sheets, hash) {
    const errors = [], warnings = [];
    const err = (sheet, i, msg) => { if (errors.length < 25) errors.push(sheet + ', row ' + (i + 2) + ': ' + msg); };
    const get = name => (sheets[name] || []).map(keyRow).map((r, i) => ({ r, i })).filter(x => !blank(x.r));
    if (!sheets.Users) errors.push('The workbook has no "Users" sheet.');
    if (!sheets.Employees) errors.push('The workbook has no "Employees" sheet.');
    if (errors.length) return { db: null, errors, warnings };

    const db = { users: [], employees: [], attendance: [], sales: [], purchases: [], audit: [] };
    const nextId = list => list.reduce((m, x) => Math.max(m, x.id), 0) + 1;
    const idOf = (r, key, list) => { const n = num(r[key]); return n != null && n > 0 ? Math.floor(n) : nextId(list); };

    for (const { r, i } of get('Users')) {
      const username = text(r.username), fullName = text(r.full_name), role = text(r.role).toLowerCase();
      if (!username) { err('Users', i, 'username is empty.'); continue; }
      if (db.users.some(u => u.username.toLowerCase() === username.toLowerCase())) { err('Users', i, 'username "' + username + '" is used twice.'); continue; }
      if (!fullName) { err('Users', i, 'full_name is empty.'); continue; }
      if (role !== 'admin' && role !== 'user') { err('Users', i, 'role must be admin or user.'); continue; }
      let passwordHash = text(r.password_hash);
      if (text(r.new_password)) passwordHash = await hash(text(r.new_password));
      if (!passwordHash) { err('Users', i, 'needs a password_hash or a new_password.'); continue; }
      db.users.push({ id: idOf(r, 'id', db.users), username, passwordHash, fullName, role, active: flag(r.active, true) });
    }
    if (!db.users.some(u => u.role === 'admin' && u.active)) errors.push('Users: at least one active admin is needed to sign in.');

    for (const { r, i } of get('Employees')) {
      const name = text(r.full_name), rate = num(r.daily_rate);
      if (!name) { err('Employees', i, 'full_name is empty.'); continue; }
      if (rate == null || rate < 0) { err('Employees', i, 'daily_rate must be a number, 0 or more.'); continue; }
      db.employees.push({ id: idOf(r, 'id', db.employees), name, position: text(r.position), rate, active: flag(r.active, true) });
    }
    const hasEmp = id => db.employees.some(e => e.id === id);
    const hasUser = id => db.users.some(u => u.id === id);
    const recorder = (r, sheet, i) => {
      const id = num(r.recorded_by);
      if (id != null && hasUser(id)) return id;
      if (warnings.length < 25) warnings.push(sheet + ', row ' + (i + 2) + ': recorded_by is not a known user, so the first user was used.');
      return db.users.length ? db.users[0].id : 0;
    };

    for (const { r, i } of get('Attendance')) {
      const empId = num(r.employee_id), date = normDate(r.work_date), status = text(r.status).toLowerCase();
      if (empId == null || !hasEmp(empId)) { err('Attendance', i, 'employee_id ' + text(r.employee_id) + ' is not in the Employees sheet.'); continue; }
      if (!date) { err('Attendance', i, 'work_date must look like 2026-11-25.'); continue; }
      if (status !== 'in' && status !== 'absent') { err('Attendance', i, 'status must be in or absent.'); continue; }
      const tin = normTime(r.time_in), tout = normTime(r.time_out);
      if (status === 'in' && !tin) { err('Attendance', i, 'time_in is needed when status is in (example 08:00).'); continue; }
      if (db.attendance.some(a => a.empId === empId && a.date === date)) { err('Attendance', i, 'this employee already has a record on ' + date + '.'); continue; }
      db.attendance.push({ id: idOf(r, 'id', db.attendance), empId, date, status, in: status === 'in' ? tin : '', out: status === 'in' ? tout : '', by: recorder(r, 'Attendance', i) });
    }

    const remitters = {};
    for (const { r, i } of get('SaleRemitters')) {
      const sid = num(r.sale_id), eid = num(r.employee_id);
      if (eid == null || !hasEmp(eid)) { err('SaleRemitters', i, 'employee_id ' + text(r.employee_id) + ' is not in the Employees sheet.'); continue; }
      (remitters[sid] = remitters[sid] || []).push(eid);
    }
    for (const { r, i } of get('Sales')) {
      const date = normDate(r.sale_date), time = normTime(r.sale_time), item = text(r.transaction_type), qty = num(r.quantity), price = num(r.unit_price);
      if (!date) { err('Sales', i, 'sale_date must look like 2026-11-25.'); continue; }
      if (!item) { err('Sales', i, 'transaction_type is empty.'); continue; }
      if (qty == null || qty <= 0) { err('Sales', i, 'quantity must be more than 0.'); continue; }
      if (price == null || price < 0) { err('Sales', i, 'unit_price must be a number, 0 or more.'); continue; }
      const id = idOf(r, 'id', db.sales), empIds = Array.from(new Set(remitters[id] || []));
      if (!empIds.length && warnings.length < 25) warnings.push('Sales, row ' + (i + 2) + ': no remitting employee listed in SaleRemitters.');
      db.sales.push({ id, date, time, item, qty, price, empIds, by: recorder(r, 'Sales', i) });
    }

    for (const { r, i } of get('MaterialPurchases')) {
      const date = normDate(r.purchase_date), material = text(r.material), qty = num(r.quantity), price = num(r.unit_price), empId = num(r.employee_id);
      if (!date) { err('MaterialPurchases', i, 'purchase_date must look like 2026-11-25.'); continue; }
      if (!material) { err('MaterialPurchases', i, 'material is empty.'); continue; }
      if (qty == null || qty <= 0) { err('MaterialPurchases', i, 'quantity must be more than 0.'); continue; }
      if (price == null || price < 0) { err('MaterialPurchases', i, 'unit_price must be a number, 0 or more.'); continue; }
      if (empId == null || !hasEmp(empId)) { err('MaterialPurchases', i, 'employee_id ' + text(r.employee_id) + ' is not in the Employees sheet.'); continue; }
      db.purchases.push({ id: idOf(r, 'id', db.purchases), date, material, qty, price, empId, by: recorder(r, 'MaterialPurchases', i) });
    }

    for (const { r } of get('AuditLog')) db.audit.push({ at: text(r.at), by: text(r.user_name), text: text(r.action) });
    db.audit.reverse(); // the sheet lists oldest first; the app keeps newest first

    return { db: errors.length ? null : db, errors, warnings };
  }

  /* ---------- report workbook (weekly salary, daily sales, daily materials, daily summary with formulas) ---------- */
  const PESO = '"₱"#,##0.00';
  const serial = s => { const [y, m, d] = s.split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000); };
  const shift = (s, n) => { const [y, m, d] = s.split('-').map(Number); return ymd(new Date(y, m - 1, d + n)); };
  const cDate = s => ({ t: 'n', v: serial(s), z: 'yyyy-mm-dd' });
  const cNum = (v, z) => ({ t: 'n', v, z });
  const cFormula = (f, v, z) => ({ t: 'n', f, v, z });
  const prettyDate = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d).toLocaleDateString('en-PH', { month: 'short', day: 'numeric', year: 'numeric' }); };

  /* opts: { weekStart: 'YYYY-MM-DD' (a Monday), from, to } -> [{ name, aoa, cols }] */
  function buildReports(db, opts) {
    const empName = id => (db.employees.find(e => e.id === id) || {}).name || 'Unknown';
    const userName = id => (db.users.find(u => u.id === id) || {}).fullName || 'Unknown';
    const { weekStart, from, to } = opts, weekEnd = shift(weekStart, 6);
    const asc = (a, b) => (a.date + ' ' + (a.time || '')).localeCompare(b.date + ' ' + (b.time || '')) || a.id - b.id;
    const sales = db.sales.filter(s => s.date >= from && s.date <= to).sort(asc);
    const buys = db.purchases.filter(p => p.date >= from && p.date <= to).sort(asc);
    const days = [];
    for (let d = from; d <= to && days.length < 400; d = shift(d, 1)) days.push(d);

    // Daily Sales: header in row 1, entries from row 2
    const sRows = sales.map((s, i) => { const r = i + 2; return [cDate(s.date), s.time || '', s.item, s.empIds.map(empName).join(', '), cNum(s.qty), cNum(s.price, PESO), cFormula('E' + r + '*F' + r, round2(s.qty * s.price), PESO), userName(s.by)]; });
    const sLast = Math.max(sales.length + 1, 2), sTotal = round2(sales.reduce((t, s) => t + s.qty * s.price, 0));
    const dailySales = { name: 'Daily Sales', cols: [12, 8, 26, 28, 8, 14, 16, 18],
      aoa: [['Date', 'Time', 'Transaction', 'Remitted by', 'Qty', 'Unit price', 'Total', 'Recorded by']].concat(sRows, [[], ['Total', '', '', '', '', '', cFormula('SUM(G2:G' + sLast + ')', sTotal, PESO), '']]) };

    // Daily Materials: header in row 1, entries from row 2
    const mRows = buys.map((p, i) => { const r = i + 2; return [cDate(p.date), p.material, cNum(p.qty), cNum(p.price, PESO), cFormula('C' + r + '*D' + r, round2(p.qty * p.price), PESO), empName(p.empId), userName(p.by)]; });
    const mLast = Math.max(buys.length + 1, 2), mTotal = round2(buys.reduce((t, p) => t + p.qty * p.price, 0));
    const dailyMaterials = { name: 'Daily Materials', cols: [12, 26, 8, 14, 16, 22, 18],
      aoa: [['Date', 'Material', 'Qty', 'Unit price', 'Amount', 'Person in charge', 'Recorded by']].concat(mRows, [[], ['Total', '', '', '', cFormula('SUM(E2:E' + mLast + ')', mTotal, PESO), '', '']]) };

    // Daily Summary: sales and materials deduction per day, computed from the two sheets above
    const sumRows = days.map((d, i) => {
      const r = i + 2, sv = round2(sales.filter(s => s.date === d).reduce((t, s) => t + s.qty * s.price, 0)), mv = round2(buys.filter(p => p.date === d).reduce((t, p) => t + p.qty * p.price, 0));
      return [cDate(d),
        cFormula("SUMIFS('Daily Sales'!$G$2:$G$" + sLast + ",'Daily Sales'!$A$2:$A$" + sLast + ',A' + r + ')', sv, PESO),
        cFormula("SUMIFS('Daily Materials'!$E$2:$E$" + mLast + ",'Daily Materials'!$A$2:$A$" + mLast + ',A' + r + ')', mv, PESO),
        cFormula('B' + r + '-C' + r, round2(sv - mv), PESO)];
    });
    const dl = days.length + 1;
    const dailySummary = { name: 'Daily Summary', cols: [14, 18, 22, 18],
      aoa: [['Date', 'Sales', 'Materials deduction', 'Net income']].concat(sumRows, [[], ['Total', cFormula('SUM(B2:B' + dl + ')', sTotal, PESO), cFormula('SUM(C2:C' + dl + ')', mTotal, PESO), cFormula('SUM(D2:D' + dl + ')', round2(sTotal - mTotal), PESO)], [], ['Sales come from the Daily Sales sheet and materials deduction from the Daily Materials sheet. Net income = sales - materials deduction.']]) };

    // Weekly Salary: days present x daily rate
    const emps = db.employees.map(e => {
      const recs = db.attendance.filter(a => a.empId === e.id && a.date >= weekStart && a.date <= weekEnd);
      return { e, present: recs.filter(a => a.status === 'in').length, absent: recs.filter(a => a.status === 'absent').length, any: recs.length > 0 };
    }).filter(x => x.e.active || x.any);
    const wRows = emps.map((x, i) => { const r = i + 5; return [x.e.name, x.e.position, cNum(x.present), cNum(x.absent), cNum(x.e.rate, PESO), cFormula('C' + r + '*E' + r, round2(x.present * x.e.rate), PESO)]; });
    const wLast = Math.max(emps.length + 4, 5);
    const wPay = round2(emps.reduce((t, x) => t + x.present * x.e.rate, 0));
    const weeklySalary = { name: 'Weekly Salary', cols: [24, 16, 14, 14, 16, 18],
      aoa: [['Weekly Salary Report'], ['Week', prettyDate(weekStart) + ' to ' + prettyDate(weekEnd)], [], ['Employee', 'Position', 'Days present', 'Days absent', 'Daily rate', 'Weekly salary']].concat(wRows,
        [[], ['Total', '', cFormula('SUM(C5:C' + wLast + ')', emps.reduce((t, x) => t + x.present, 0)), cFormula('SUM(D5:D' + wLast + ')', emps.reduce((t, x) => t + x.absent, 0)), '', cFormula('SUM(F5:F' + wLast + ')', wPay, PESO)], [], ['Weekly salary = days present x daily rate. Only days marked Absent count as absent.']]) };

    return [dailySummary, weeklySalary, dailySales, dailyMaterials];
  }

  /* Weekly attendance for salary computation. opts: { weekStart: 'YYYY-MM-DD' (a Monday) } -> [{ name, aoa, cols }] */
  function buildWeeklyAttendance(db, opts) {
    const weekStart = opts.weekStart, weekEnd = shift(weekStart, 6);
    const dates = Array.from({ length: 7 }, (_, i) => shift(weekStart, i));
    const dayLabel = d => { const [y, m, da] = d.split('-').map(Number); return new Date(y, m - 1, da).toLocaleDateString('en-US', { weekday: 'short' }) + ' ' + z(m) + '-' + z(da); };
    const recs = db.attendance.filter(a => a.date >= weekStart && a.date <= weekEnd);
    const emps = db.employees.filter(e => e.active || recs.some(a => a.empId === e.id));
    const rowOf = (e, i) => {
      const r = i + 5, cells = dates.map(d => { const a = recs.find(x => x.empId === e.id && x.date === d); return a ? (a.status === 'in' ? 'IN' : 'Absent') : ''; });
      const present = cells.filter(c => c === 'IN').length, absent = cells.filter(c => c === 'Absent').length;
      return [e.name, e.position].concat(cells, [cFormula('COUNTIF(C' + r + ':I' + r + ',"IN")', present), cFormula('COUNTIF(C' + r + ':I' + r + ',"Absent")', absent), cNum(e.rate, PESO), cFormula('J' + r + '*L' + r, round2(present * e.rate), PESO)]);
    };
    const body = emps.map(rowOf), last = Math.max(emps.length + 4, 5);
    const sum = (col, idx) => cFormula('SUM(' + col + '5:' + col + last + ')', body.reduce((t, r) => t + r[idx].v, 0), idx === 12 ? PESO : undefined);
    const grid = { name: 'Weekly Attendance', cols: [24, 16, 11, 11, 11, 11, 11, 11, 11, 14, 14, 14, 18],
      aoa: [['Weekly Attendance for Salary'], ['Week', prettyDate(weekStart) + ' to ' + prettyDate(weekEnd)], [],
        ['Employee', 'Position'].concat(dates.map(dayLabel), ['Days present', 'Days absent', 'Daily rate', 'Weekly salary'])].concat(body,
        [[], ['Total', '', '', '', '', '', '', '', '', sum('J', 9), sum('K', 10), '', sum('M', 12)], [],
         ['IN = present, Absent = marked absent, blank = not recorded. Weekly salary = days present x daily rate. Change a cell to IN or Absent and the days and salary update.']]) };

    const log = recs.slice().sort((a, b) => empNameOf(db, a.empId).localeCompare(empNameOf(db, b.empId)) || a.date.localeCompare(b.date)).map(a => {
      let hours = '';
      if (a.status === 'in' && a.in && a.out) { const [h1, m1] = a.in.split(':').map(Number), [h2, m2] = a.out.split(':').map(Number), d = (h2 * 60 + m2) - (h1 * 60 + m1); if (d >= 0) hours = cNum(round2(d / 60), '0.00'); }
      return [empNameOf(db, a.empId), cDate(a.date), a.status === 'in' ? 'IN' : 'Absent', a.status === 'in' ? a.in : '', a.status === 'in' ? (a.out || 'On duty') : '', hours];
    });
    const timeLog = { name: 'Time Log', cols: [24, 12, 10, 10, 10, 14], aoa: [['Employee', 'Date', 'Status', 'Time in', 'Time out', 'Hours worked']].concat(log) };
    return [grid, timeLog];
  }
  const empNameOf = (db, id) => (db.employees.find(e => e.id === id) || {}).name || 'Unknown';

  const api = { buildWeeklyAttendance, buildReports, STORAGE_KEY, SHEET_ORDER, SHEET_COLUMNS, ymd, addDays, round2, hashPassword, loadDb, saveDb, makeSample, dbToSheets, sheetsToDb, normDate, normTime };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.LB = api;
})(typeof window !== 'undefined' ? window : globalThis);
