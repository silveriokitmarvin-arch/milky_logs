/* app.js: screens and actions. Needs data.js and excel.js loaded first. */
(function () {
  'use strict';
  const { ymd, addDays, round2, hashPassword, loadDb, saveDb, makeSample, dbToSheets, sheetsToDb, buildReports, buildWeeklyAttendance, SHEET_ORDER, SHEET_COLUMNS } = window.LB;

  let db = null, session = null, tab = null;
  let editSaleId = null, editEmpId = null, resetArmed = false, importResult = null, importError = null;
  const F = { from: addDays(-6), to: ymd(new Date()), emp: 'all', week: '' };
  let saveFailed = false;

  const TXNS = ['Aircon installation', 'Aircon repair', 'Aircon cleaning', 'Car aircon cleaning', 'Freon charging', 'Hose repair', 'Other'];
  const TABS = {
    user: [['attendance', 'Record attendance'], ['sales', 'Record sales'], ['materials', 'Purchased Material']],
    admin: [['sales', 'Sales'], ['deduction', 'Materials deduction'], ['attendance', 'Employee attendance'], ['employees', 'Register employees'], ['excel', 'Excel data']]
  };

  /* ---------- small helpers ---------- */
  const $ = s => document.querySelector(s);
  const z = n => String(n).padStart(2, '0');
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const peso = n => '₱' + Number(n || 0).toLocaleString('en-PH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const todayStr = () => ymd(new Date());
  const nowT = () => { const d = new Date(); return z(d.getHours()) + ':' + z(d.getMinutes()); };
  const nextId = list => list.reduce((m, x) => Math.max(m, x.id), 0) + 1;
  const save = () => { if (!saveDb(db)) saveFailed = true; };
  let toastTimer;
  function toast(msg, bad) {
    const t = $('#toast'); t.textContent = msg; t.className = 'toast' + (bad ? ' bad' : ''); t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, 3000);
  }

  const empById = id => db.employees.find(e => e.id === id);
  const empName = id => (empById(id) || {}).name || 'Unknown';
  const userName = id => (db.users.find(u => u.id === id) || {}).fullName || 'Unknown';
  const remitNames = s => s.empIds.map(empName).join(', ') || '—';
  const activeEmps = () => db.employees.filter(e => e.active);
  const saleTotal = s => s.qty * s.price;
  const purchaseAmount = p => p.qty * p.price;
  const log = text => { db.audit.unshift({ at: new Date().toISOString(), by: session.name, text }); db.audit = db.audit.slice(0, 60); };
  const byDateDesc = (a, b) => b.date.localeCompare(a.date);
  const byDateTime = (a, b) => (b.date + ' ' + (b.time || '')).localeCompare(a.date + ' ' + (a.time || '')) || (b.id - a.id);
  const inRange = d => (!F.from || d >= F.from) && (!F.to || d <= F.to);
  function hoursOf(a) {
    if (a.status !== 'in' || !a.in || !a.out) return null;
    const [h1, m1] = a.in.split(':').map(Number), [h2, m2] = a.out.split(':').map(Number);
    const d = (h2 * 60 + m2) - (h1 * 60 + m1);
    return d >= 0 ? d / 60 : null;
  }
  const fmtH = h => h == null ? '—' : h.toFixed(2) + ' h';
  const dateObj = d => new Date(d + 'T00:00:00');
  const addToDate = (d, n) => { const t = dateObj(d); t.setDate(t.getDate() + n); return ymd(t); };
  const weekStart = d => addToDate(d, -((dateObj(d).getDay() + 6) % 7));
  const fmtD = d => dateObj(d).toLocaleDateString('en-PH', { month: 'short', day: 'numeric' });

  const table = (head, rows, foot) => `<div class="tw"><table><thead><tr>${head.map(h => `<th class="${h[1] || ''}">${h[0]}</th>`).join('')}</tr></thead><tbody>${rows.length ? rows.join('') : `<tr><td class="empty" colspan="${head.length}">Nothing recorded yet.</td></tr>`}</tbody>${foot ? `<tfoot>${foot}</tfoot>` : ''}</table></div>`;
  const tile = (k, v, main) => `<div class="tile${main ? ' main' : ''}"><div class="k">${k}</div><div class="v">${v}</div></div>`;
  const checks = (name, list, picked, legend) => `<fieldset class="checks"><legend>${legend}</legend>${list.length ? list.map(e => `<label class="check"><input type="checkbox" name="${name}" value="${e.id}"${picked.includes(e.id) ? ' checked' : ''}> ${esc(e.name)}</label>`).join('') : '<span class="muted small">No employees yet. The admin registers them first.</span>'}</fieldset>`;
  const checked = name => Array.from(document.querySelectorAll(`input[name="${name}"]:checked`)).map(c => Number(c.value));

  function filterBar(withEmp) {
    return `<div class="card"><form id="fFilter" class="fields" style="align-items:end">
      <label>From<input type="date" id="ffrom" value="${F.from}"></label>
      <label>To<input type="date" id="fto" value="${F.to}"></label>
      ${withEmp ? `<label>Employee<select id="femp"><option value="all">All employees</option>${db.employees.map(e => `<option value="${e.id}" ${F.emp === String(e.id) ? 'selected' : ''}>${esc(e.name)}</option>`).join('')}</select></label>` : ''}
      <div class="actions"><button class="btn" type="submit">Apply</button></div></form></div>`;
  }
  function bindFilter() {
    $('#fFilter').onsubmit = e => {
      e.preventDefault();
      F.from = $('#ffrom').value; F.to = $('#fto').value;
      if ($('#femp')) F.emp = $('#femp').value;
      if (F.from && F.to && F.from > F.to) { toast('The From date is after the To date.', true); return; }
      render();
    };
  }

  /* ---------- shell, login ---------- */
  function render() {
    const app = $('#app');
    if (!session) { app.innerHTML = loginHTML(); bindLogin(); return; }
    const tabs = TABS[session.role];
    if (!tab || !tabs.some(t => t[0] === tab)) tab = tabs[0][0];
    app.innerHTML = `
      <div class="bar">
        <div class="brand"><img class="logo-icon" src="public/logo-icon.png" alt="Milky Marketing logo"><div><h1 style="font-size:18px">Milky Marketing</h1><div class="muted small">Aircon Services · ${session.role === 'admin' ? 'Admin view' : 'Recording'}</div></div></div>
        <div class="who"><span>${esc(session.name)}</span><span class="chip">${session.role === 'admin' ? 'Admin' : 'User'}</span><button class="btn ghost sm" id="logout" type="button">Log out</button></div>
      </div>
      <nav class="tabs" aria-label="Sections">${tabs.map(t => `<button class="tab" type="button" data-tab="${t[0]}" ${t[0] === tab ? 'aria-current="page"' : ''}>${t[1]}</button>`).join('')}</nav>
      <section id="view" class="stack"></section>
      <p class="muted small" style="margin-top:24px">${saveFailed ? 'This browser blocks saving, so entries disappear when you close the page. Use Export to Excel to keep them.' : 'Entries are saved in this browser. Admins can back them up with Export to Excel.'}</p>`;
    $('#logout').onclick = () => { session = null; tab = null; render(); };
    app.querySelectorAll('[data-tab]').forEach(b => b.onclick = () => { tab = b.dataset.tab; editSaleId = null; editEmpId = null; render(); });
    VIEWS[session.role][tab]();
  }

  function loginHTML() {
    return `<div class="login"><form id="loginForm" class="card login-card" autocomplete="on">
      <img class="logo-full" src="public/logo-640.png" alt="Milky Marketing Aircon Services">
      <h1 style="font-size:18px;text-align:center">Sales and Attendance Logbook</h1>
      <label>Sign in as<select id="role"><option value="admin">Admin</option><option value="user" selected>User</option></select></label>
      <label>User name<input id="username" autocomplete="username" required></label>
      <label>Password<input id="password" type="password" autocomplete="current-password" required></label>
      <label class="check"><input type="checkbox" id="showPass"> Show password</label>
      <p class="err" id="loginErr" role="alert"></p>
      <button class="btn" type="submit">Log in</button>
    </form></div>`;
  }
  function bindLogin() {
    $('#showPass').onchange = e => { $('#password').type = e.target.checked ? 'text' : 'password'; };
    $('#loginForm').onsubmit = async e => {
      e.preventDefault();
      const u = $('#username').value.trim().toLowerCase(), role = $('#role').value, h = await hashPassword($('#password').value);
      const user = db.users.find(x => x.active && x.username.toLowerCase() === u && x.passwordHash === h && x.role === role);
      if (!user) { $('#loginErr').textContent = 'Wrong user name, password or role. Check all three and try again.'; return; }
      session = { id: user.id, name: user.fullName, role: user.role };
      tab = null; render();
    };
  }

  /* ---------- user: attendance ---------- */
  function markAtt(empId, kind) {
    const date = todayStr();
    let rec = db.attendance.find(a => a.empId === empId && a.date === date);
    if (!rec) { rec = { id: nextId(db.attendance), empId, date, status: 'in', in: '', out: '', by: session.id }; db.attendance.push(rec); }
    rec.by = session.id;
    if (kind === 'in') { rec.status = 'in'; rec.in = nowT(); rec.out = ''; }
    else if (kind === 'absent') { rec.status = 'absent'; rec.in = ''; rec.out = ''; }
    else if (kind === 'out') { rec.out = nowT(); }
    save();
  }
  function vUserAttendance() {
    const date = todayStr(), emps = activeEmps();
    const rec = id => db.attendance.find(a => a.empId === id && a.date === date);
    const st = emps.map(e => { const a = rec(e.id); return a ? a.status : 'none'; });
    const nIn = st.filter(x => x === 'in').length, nAb = st.filter(x => x === 'absent').length;
    const long = new Date().toLocaleDateString('en-PH', { weekday: 'long', year: 'numeric', month: 'long', day: 'numeric' });
    const rows = emps.map((e, i) => {
      const a = rec(e.id), s = st[i];
      const chip = s === 'in' ? '<span class="chip">IN</span>' : s === 'absent' ? '<span class="chip warn">Absent</span>' : '<span class="chip off">Not marked</span>';
      return `<tr><td>${esc(e.name)}<div class="muted small">${esc(e.position)}</div></td><td>${chip}</td><td>${s === 'in' ? a.in : '—'}</td><td>${s === 'in' && a.out ? a.out : '—'}</td>
        <td><div class="actions" style="justify-content:flex-end"><button class="btn sm" type="button" data-att="in" data-emp="${e.id}" ${s === 'in' ? 'disabled' : ''}>IN</button><button class="btn ghost sm" type="button" data-att="absent" data-emp="${e.id}" ${s === 'absent' ? 'disabled' : ''}>Absent</button>${s === 'in' && !a.out ? `<button class="btn ghost sm" type="button" data-att="out" data-emp="${e.id}">Time out</button>` : ''}</div></td></tr>`;
    });
    $('#view').innerHTML = `
      <div class="tiles">${tile('IN today', nIn, true)}${tile('Absent', nAb)}${tile('Not marked yet', emps.length - nIn - nAb)}</div>
      <div class="card"><h2>Attendance for ${esc(long)}</h2><p class="muted small">Press IN to record the time now. Press Absent if the employee did not come in.</p>
        ${table([['Employee'], ['Status'], ['Time in'], ['Time out'], ['']], rows)}</div>`;
    $('#view').querySelectorAll('[data-att]').forEach(b => b.onclick = () => {
      const kind = b.dataset.att, id = Number(b.dataset.emp), name = empName(id);
      markAtt(id, kind);
      toast(kind === 'in' ? name + ' is IN at ' + nowT() + '.' : kind === 'out' ? name + ' timed out at ' + nowT() + '.' : name + ' is marked Absent.');
      render();
    });
  }

  /* ---------- user: sales ---------- */
  function vUserSales() {
    const mine = db.sales.filter(s => s.by === session.id).sort(byDateTime);
    const recent = mine.slice(0, 10);
    const editing = editSaleId ? recent.find(s => s.id === editSaleId) : null;
    if (!editing) editSaleId = null;
    const emps = activeEmps();
    const rowHTML = s => {
      if (editing && s.id === editing.id) {
        const known = TXNS.includes(s.item);
        const extra = s.empIds.filter(id => !emps.some(e => e.id === id)).map(empById).filter(Boolean);
        return `<tr style="background:var(--accent-soft)"><td>${s.date}</td><td>${s.time || '—'}</td>
          <td><div class="stack" style="gap:6px;min-width:170px"><select id="etxn" aria-label="Transaction">${TXNS.map(t => `<option${(known ? s.item : 'Other') === t ? ' selected' : ''}>${t}</option>`).join('')}</select><input id="eother" aria-label="Other transaction" placeholder="Type the transaction" value="${known ? '' : esc(s.item)}" ${known ? 'hidden' : ''}></div></td>
          <td><div class="stack" style="gap:4px;min-width:150px">${emps.concat(extra).map(e => `<label class="check"><input type="checkbox" name="eemp" value="${e.id}"${s.empIds.includes(e.id) ? ' checked' : ''}> ${esc(e.name)}</label>`).join('')}</div></td>
          <td class="num"><input id="eqty" type="number" min="1" step="any" value="${s.qty}" style="width:84px" aria-label="Quantity"></td>
          <td class="num">${peso(s.price)}</td><td class="num">${peso(saleTotal(s))}</td>
          <td class="num"><div class="actions" style="justify-content:flex-end;flex-wrap:nowrap"><button class="btn sm" type="button" id="saveEdit">Save</button><button class="btn ghost sm" type="button" id="cancelEdit">Cancel</button></div></td></tr>`;
      }
      return `<tr><td>${s.date}</td><td>${s.time || '—'}</td><td>${esc(s.item)}</td><td>${esc(remitNames(s))}</td><td class="num">${s.qty}</td><td class="num">${peso(s.price)}</td><td class="num">${peso(saleTotal(s))}</td><td class="num"><button class="btn ghost sm" type="button" data-edit="${s.id}">Edit</button></td></tr>`;
    };
    $('#view').innerHTML = `
      <div class="card"><h2>Record sales</h2>
        <form id="fSale"><div class="fields">
          <label>Date<input type="date" id="sdate" value="${todayStr()}" required></label>
          <label>Transaction<select id="stxn" required><option value="">Select transaction</option>${TXNS.map(t => `<option>${t}</option>`).join('')}</select></label>
          <label id="sotherWrap" hidden>Other transaction<input id="sother" placeholder="Type the transaction"></label>
          ${checks('semp', emps, [], 'Employees who remitted (check all that apply)')}
          <label>Quantity<input type="number" id="sqty" min="1" step="any" value="1" required></label>
          <label>Unit price (₱)<input type="number" id="sprice" min="0" step="0.01" required></label></div>
          <p class="muted small" id="stotal" style="margin:0"></p>
          <div class="actions"><button class="btn" type="submit">Save sale</button></div></form></div>
      <div class="card"><h3 style="margin-bottom:4px">Your recent sales</h3><p class="muted small" style="margin:0 0 10px">Newest first. Press Edit to change the transaction, who remitted, or the quantity.</p>${table([['Date'], ['Time'], ['Transaction'], ['Remitted by'], ['Qty', 'num'], ['Unit price', 'num'], ['Total', 'num'], ['']], recent.map(rowHTML))}</div>`;
    const upd = () => { $('#stotal').textContent = 'Sale total: ' + peso((+$('#sqty').value || 0) * (+$('#sprice').value || 0)); };
    $('#stxn').onchange = () => {
      const other = $('#stxn').value === 'Other';
      $('#sotherWrap').hidden = !other; $('#sother').required = other;
      if (other) $('#sother').focus();
    };
    ['sqty', 'sprice'].forEach(id => $('#' + id).oninput = upd); upd();
    $('#fSale').onsubmit = e => {
      e.preventDefault();
      const txn = $('#stxn').value === 'Other' ? $('#sother').value.trim() : $('#stxn').value;
      if (!txn) { toast('Type the transaction.', true); return; }
      const ids = checked('semp');
      if (!ids.length) { toast('Check at least one employee who remitted.', true); return; }
      db.sales.push({ id: nextId(db.sales), date: $('#sdate').value, time: nowT(), item: txn, qty: +$('#sqty').value, price: +$('#sprice').value, empIds: ids, by: session.id });
      save(); toast('Sale saved.'); render();
    };
    $('#view').querySelectorAll('[data-edit]').forEach(b => b.onclick = () => { editSaleId = Number(b.dataset.edit); render(); });
    if (editing) {
      $('#etxn').onchange = () => { const o = $('#etxn').value === 'Other'; $('#eother').hidden = !o; if (o) $('#eother').focus(); };
      $('#cancelEdit').onclick = () => { editSaleId = null; render(); };
      $('#saveEdit').onclick = () => {
        const txn = $('#etxn').value === 'Other' ? $('#eother').value.trim() : $('#etxn').value, qty = +$('#eqty').value, ids = checked('eemp');
        if (!txn) { toast('Type the transaction.', true); return; }
        if (!(qty > 0)) { toast('Quantity must be more than zero.', true); return; }
        if (!ids.length) { toast('Check at least one employee who remitted.', true); return; }
        const before = editing.item + ', ' + remitNames(editing) + ', qty ' + editing.qty + ', ' + peso(saleTotal(editing));
        editing.item = txn; editing.empIds = ids; editing.qty = qty;
        log('Edited sale on ' + editing.date + ' (was ' + before + '; now ' + txn + ', ' + remitNames(editing) + ', qty ' + qty + ', ' + peso(saleTotal(editing)) + ')');
        editSaleId = null; save(); toast('Sale updated.'); render();
      };
    }
  }

  /* ---------- user: purchased material ---------- */
  function vUserMaterials() {
    const emps = activeEmps();
    const mine = db.purchases.filter(p => p.by === session.id).sort((a, b) => byDateDesc(a, b) || b.id - a.id);
    const names = Array.from(new Set(db.purchases.map(p => p.material)));
    $('#view').innerHTML = `
      <div class="card"><h2>Purchased Material</h2><p class="muted small">The amount of each purchase is deducted from sales automatically. The admin sees it under Materials deduction.</p>
        <form id="fPur"><div class="fields">
          <label>Date<input type="date" id="pdate" value="${todayStr()}" required></label>
          <label>Material<input id="pmat" list="plist" required></label><datalist id="plist">${names.map(n => `<option value="${esc(n)}">`).join('')}</datalist>
          <label>Quantity<input type="number" id="pqty" min="0.01" step="any" value="1" required></label>
          <label>Price per unit (₱)<input type="number" id="pprice" min="0" step="0.01" required></label>
          <label>Person in charge<select id="pemp" required><option value="">Select employee</option>${emps.map(e => `<option value="${e.id}">${esc(e.name)}</option>`).join('')}</select></label></div>
          <p class="muted small" id="ptotal" style="margin:0"></p>
          <div class="actions"><button class="btn" type="submit">Save purchase</button></div></form></div>
      <div class="card"><h3 style="margin-bottom:10px">Your recent purchases</h3>${table([['Date'], ['Material'], ['Qty', 'num'], ['Price', 'num'], ['Amount', 'num'], ['Person in charge']], mine.slice(0, 10).map(p => `<tr><td>${p.date}</td><td>${esc(p.material)}</td><td class="num">${p.qty}</td><td class="num">${peso(p.price)}</td><td class="num">${peso(purchaseAmount(p))}</td><td>${esc(empName(p.empId))}</td></tr>`))}</div>`;
    const upd = () => { $('#ptotal').textContent = 'Deducted from sales: ' + peso((+$('#pqty').value || 0) * (+$('#pprice').value || 0)); };
    ['pqty', 'pprice'].forEach(id => $('#' + id).oninput = upd); upd();
    $('#fPur').onsubmit = e => {
      e.preventDefault();
      db.purchases.push({ id: nextId(db.purchases), date: $('#pdate').value, material: $('#pmat').value.trim(), qty: +$('#pqty').value, price: +$('#pprice').value, empId: Number($('#pemp').value), by: session.id });
      save(); toast('Purchase saved and deducted from sales.'); render();
    };
  }

  /* ---------- admin: sales and deduction ---------- */
  function vAdminSales() {
    const rows = db.sales.filter(s => inRange(s.date)).sort(byDateTime);
    const total = rows.reduce((t, s) => t + saleTotal(s), 0);
    $('#view').innerHTML = filterBar(false) + `<div class="tiles">${tile('Sales total', peso(total), true)}${tile('Entries', rows.length)}${tile('Average per entry', peso(rows.length ? total / rows.length : 0))}</div>
      <div class="card">${table([['Date'], ['Time'], ['Transaction'], ['Remitted by'], ['Qty', 'num'], ['Unit price', 'num'], ['Total', 'num'], ['Recorded by']], rows.map(s => `<tr><td>${s.date}</td><td>${s.time || '—'}</td><td>${esc(s.item)}</td><td>${esc(remitNames(s))}</td><td class="num">${s.qty}</td><td class="num">${peso(s.price)}</td><td class="num">${peso(saleTotal(s))}</td><td>${esc(userName(s.by))}</td></tr>`))}</div>`;
    bindFilter();
  }
  function vAdminDeduction() {
    const sales = db.sales.filter(s => inRange(s.date)), buys = db.purchases.filter(p => inRange(p.date)).sort((a, b) => byDateDesc(a, b) || b.id - a.id);
    const days = {};
    sales.forEach(x => { const d = days[x.date] = days[x.date] || { sales: 0, cost: 0 }; d.sales += saleTotal(x); });
    buys.forEach(x => { const d = days[x.date] = days[x.date] || { sales: 0, cost: 0 }; d.cost += purchaseAmount(x); });
    const keys = Object.keys(days).sort().reverse();
    const tS = keys.reduce((t, k) => t + days[k].sales, 0), tC = keys.reduce((t, k) => t + days[k].cost, 0);
    $('#view').innerHTML = filterBar(false) + `<div class="tiles">${tile('Sales total', peso(tS))}${tile('Materials deduction', peso(tC))}${tile('Net income', peso(tS - tC), true)}</div>
      <div class="card"><h3 style="margin-bottom:10px">By day</h3>${table([['Date'], ['Sales', 'num'], ['Materials deduction', 'num'], ['Net', 'num']], keys.map(k => `<tr><td>${k}</td><td class="num">${peso(days[k].sales)}</td><td class="num">${peso(days[k].cost)}</td><td class="num">${peso(days[k].sales - days[k].cost)}</td></tr>`))}
        <p class="muted small" style="margin:10px 0 0">Materials deduction = quantity × price of every purchased material recorded on that day.</p></div>
      <div class="card"><h3 style="margin-bottom:10px">Purchased materials</h3>${table([['Date'], ['Material'], ['Qty', 'num'], ['Price', 'num'], ['Amount', 'num'], ['Person in charge'], ['Recorded by']], buys.map(p => `<tr><td>${p.date}</td><td>${esc(p.material)}</td><td class="num">${p.qty}</td><td class="num">${peso(p.price)}</td><td class="num">${peso(purchaseAmount(p))}</td><td>${esc(empName(p.empId))}</td><td>${esc(userName(p.by))}</td></tr>`))}</div>`;
    bindFilter();
  }

  /* ---------- admin: attendance and weekly salary ---------- */
  function vAdminAttendance() {
    const thisWeek = weekStart(todayStr());
    const wk = F.week || thisWeek, wEnd = addToDate(wk, 6);
    const weeks = Array.from({ length: 8 }, (_, i) => addToDate(thisWeek, -7 * i));
    if (!weeks.includes(wk)) weeks.push(wk);
    const wRows = db.employees.map(e => {
      const recs = db.attendance.filter(a => a.empId === e.id && a.date >= wk && a.date <= wEnd);
      const present = recs.filter(a => a.status === 'in').length, absent = recs.filter(a => a.status === 'absent').length;
      return { e, present, absent, pay: present * e.rate, any: recs.length > 0 };
    }).filter(r => r.e.active || r.any);
    const tPay = wRows.reduce((t, r) => t + r.pay, 0), tPres = wRows.reduce((t, r) => t + r.present, 0), tAbs = wRows.reduce((t, r) => t + r.absent, 0);
    const rows = db.attendance.filter(a => inRange(a.date) && (F.emp === 'all' || String(a.empId) === F.emp)).sort((a, b) => byDateDesc(a, b) || b.id - a.id);
    $('#view').innerHTML = `
      <div class="card"><form class="fields" style="align-items:end" onsubmit="return false"><label>Week (Monday to Sunday)<select id="fweek">${weeks.map(w => `<option value="${w}" ${w === wk ? 'selected' : ''}>${fmtD(w)} – ${fmtD(addToDate(w, 6))}, ${dateObj(addToDate(w, 6)).getFullYear()}${w === thisWeek ? ' (this week)' : ''}</option>`).join('')}</select></label><div class="actions"><button type="button" class="btn" id="expAtt">Export weekly attendance to Excel</button></div></form></div>
      <div class="tiles">${tile('Total weekly salary', peso(tPay), true)}${tile('Days present', tPres)}${tile('Days absent', tAbs)}</div>
      <div class="card"><h3 style="margin-bottom:4px">Weekly summary</h3><p class="muted small" style="margin:0 0 10px">Weekly salary = days present × daily rate. Only days marked Absent count as absent.</p>${table([['Employee'], ['Days present', 'num'], ['Absent', 'num'], ['Daily rate', 'num'], ['Weekly salary', 'num']], wRows.map(r => `<tr><td>${esc(r.e.name)}<div class="muted small">${esc(r.e.position)}</div></td><td class="num">${r.present}</td><td class="num">${r.absent}</td><td class="num">${peso(r.e.rate)}</td><td class="num">${peso(r.pay)}</td></tr>`), wRows.length ? `<tr><td>Total</td><td class="num">${tPres}</td><td class="num">${tAbs}</td><td></td><td class="num">${peso(tPay)}</td></tr>` : '')}</div>
      ${filterBar(true)}
      <div class="card"><h3 style="margin-bottom:10px">Entries</h3>${table([['Date'], ['Employee'], ['Status'], ['In'], ['Out'], ['Hours', 'num']], rows.map(a => { const ab = a.status === 'absent'; return `<tr><td>${a.date}</td><td>${esc(empName(a.empId))}</td><td>${ab ? '<span class="chip warn">Absent</span>' : '<span class="chip">IN</span>'}</td><td>${ab ? '—' : a.in}</td><td>${ab ? '—' : (a.out || '<span class="chip">On duty</span>')}</td><td class="num">${fmtH(hoursOf(a))}</td></tr>`; }))}</div>`;
    $('#fweek').onchange = () => { F.week = $('#fweek').value; render(); };
    $('#expAtt').onclick = () => {
      if (!window.LBExcel.ready()) { noLib(); return; }
      try {
        window.LBExcel.downloadReports(buildWeeklyAttendance(db, { weekStart: wk }), 'milky-weekly-attendance-' + wk + '.xlsx');
        toast('Weekly attendance downloaded.');
      } catch (err) { toast('Could not create the Excel file: ' + err.message, true); }
    };
    bindFilter();
  }

  /* ---------- admin: employees ---------- */
  function empRow(e) {
    const status = e.active ? '<span class="chip">Active</span>' : '<span class="chip off">Inactive</span>';
    if (e.id === editEmpId) return `<tr style="background:var(--accent-soft)"><td><input id="ename2" value="${esc(e.name)}" aria-label="Full name" style="min-width:140px"></td><td><input id="epos2" value="${esc(e.position)}" aria-label="Position" style="min-width:110px"></td><td class="num"><input id="erate2" type="number" min="0" step="0.01" value="${e.rate}" aria-label="Daily rate" style="width:110px"></td><td>${status}</td><td class="num"><div class="actions" style="justify-content:flex-end;flex-wrap:nowrap"><button class="btn sm" type="button" id="saveEmp">Save</button><button class="btn ghost sm" type="button" id="cancelEmp">Cancel</button></div></td></tr>`;
    return `<tr><td>${esc(e.name)}</td><td>${esc(e.position)}</td><td class="num">${peso(e.rate)}</td><td>${status}</td><td class="num"><div class="actions" style="justify-content:flex-end;flex-wrap:nowrap"><button class="btn ghost sm" type="button" data-editemp="${e.id}">Edit</button><button class="btn ghost sm" data-toggle="${e.id}" type="button">${e.active ? 'Deactivate' : 'Activate'}</button></div></td></tr>`;
  }
  function vAdminEmployees() {
    $('#view').innerHTML = `
      <div class="card"><h2>Register an employee</h2><p class="muted small">A registered employee is added to the employee list and appears on the attendance screen. No login is created.</p>
        <form id="fEmp"><div class="fields">
          <label>Full name<input id="ename" required></label>
          <label>Position<input id="epos" required></label>
          <label>Daily rate (₱)<input id="erate" type="number" min="0" step="0.01" required></label></div>
          <div class="actions"><button class="btn" type="submit">Add to employee list</button></div></form></div>
      <div class="card"><h3 style="margin-bottom:10px">Employee list (${db.employees.length})</h3>${table([['Name'], ['Position'], ['Daily rate', 'num'], ['Status'], ['']], db.employees.map(empRow))}</div>
      <div class="card"><h3 style="margin-bottom:10px">Recent admin activity</h3>${table([['When'], ['Who'], ['What']], db.audit.slice(0, 8).map(a => `<tr><td>${a.at ? new Date(a.at).toLocaleString() : ''}</td><td>${esc(a.by)}</td><td>${esc(a.text)}</td></tr>`))}</div>`;
    $('#fEmp').onsubmit = e => {
      e.preventDefault();
      const name = $('#ename').value.trim();
      db.employees.push({ id: nextId(db.employees), name, position: $('#epos').value.trim(), rate: +$('#erate').value, active: true });
      log('Registered ' + name); save(); toast(name + ' added to the employee list.'); render();
    };
    $('#view').querySelectorAll('[data-toggle]').forEach(b => b.onclick = () => {
      const e = empById(Number(b.dataset.toggle)); e.active = !e.active; log((e.active ? 'Activated ' : 'Deactivated ') + e.name); save(); render();
    });
    $('#view').querySelectorAll('[data-editemp]').forEach(b => b.onclick = () => { editEmpId = Number(b.dataset.editemp); render(); });
    if (editEmpId) {
      $('#cancelEmp').onclick = () => { editEmpId = null; render(); };
      $('#saveEmp').onclick = () => {
        const emp = empById(editEmpId), name = $('#ename2').value.trim(), pos = $('#epos2').value.trim(), rate = +$('#erate2').value;
        if (!name || !pos) { toast('Name and position cannot be empty.', true); return; }
        if (!(rate >= 0)) { toast('Enter a daily rate of 0 or more.', true); return; }
        log('Edited ' + emp.name + ' (was ' + emp.position + ', ' + peso(emp.rate) + '; now ' + name + ', ' + pos + ', ' + peso(rate) + ')');
        emp.name = name; emp.position = pos; emp.rate = rate; editEmpId = null; save(); toast('Employee updated.'); render();
      };
    }
  }

  /* ---------- admin: Excel data ---------- */
  const noLib = () => { toast('The Excel library did not load. Connect to the internet and reload, or see the README for offline use.', true); };
  function vAdminExcel() {
    const counts = d => `${d.users.length} users, ${d.employees.length} employees, ${d.attendance.length} attendance records, ${d.sales.length} sales, ${d.purchases.length} material purchases`;
    const thisWeek = weekStart(todayStr()), wk = F.week || thisWeek;
    const weeks = Array.from({ length: 8 }, (_, i) => addToDate(thisWeek, -7 * i));
    if (!weeks.includes(wk)) weeks.push(wk);
    $('#view').innerHTML = `
      <div class="card"><h2>Reports to Excel</h2><p class="muted small">One workbook with four sheets: <strong>Daily Summary</strong> (sales, materials deduction and net income for each day, computed with Excel formulas from the two daily sheets), <strong>Weekly Salary</strong>, <strong>Daily Sales</strong> and <strong>Daily Materials</strong>.</p>
        <form id="fRep"><div class="fields">
          <label>Week for the salary report (Monday to Sunday)<select id="rweek">${weeks.map(w => `<option value="${w}" ${w === wk ? 'selected' : ''}>${fmtD(w)} \u2013 ${fmtD(addToDate(w, 6))}, ${dateObj(addToDate(w, 6)).getFullYear()}${w === thisWeek ? ' (this week)' : ''}</option>`).join('')}</select></label>
          <label>Daily reports from<input type="date" id="rfrom" value="${F.from}" required></label>
          <label>Daily reports to<input type="date" id="rto" value="${F.to}" required></label></div>
          <div class="actions"><button class="btn" type="submit">Export reports to Excel</button></div></form></div>
      <div class="card"><h2>Export to Excel</h2><p class="muted small">Downloads one .xlsx file with a sheet for each table: ${SHEET_ORDER.join(', ')}. Currently ${counts(db)}.</p>
        <div class="actions"><button class="btn" type="button" id="doExport">Export to Excel (.xlsx)</button></div></div>
      <div class="card"><h2>Import from Excel</h2><p class="muted small">Choose an .xlsx file made by Export (or the sample file in the data folder). Nothing changes until you press Replace.</p>
        <label>Excel file<input type="file" id="xfile" accept=".xlsx,.xls"></label>
        <div id="importOut" style="margin-top:12px"></div></div>
      <div class="card"><h3 style="margin-bottom:6px">Start over with sample data</h3><p class="muted small">Replaces everything saved in this browser with the sample database.</p>
        <div class="actions"><button class="btn danger sm" id="reset" type="button">Reset to sample data</button></div></div>`;
    renderImportOut();
    $('#fRep').onsubmit = e => {
      e.preventDefault();
      const from = $('#rfrom').value, to = $('#rto').value;
      if (from > to) { toast('The From date is after the To date.', true); return; }
      if (!window.LBExcel.ready()) { noLib(); return; }
      try {
        F.week = $('#rweek').value; F.from = from; F.to = to;
        window.LBExcel.downloadReports(buildReports(db, { weekStart: F.week, from, to }), 'milky-reports-' + from + '_to_' + to + '.xlsx');
        toast('Report workbook downloaded.');
      } catch (err) { toast('Could not create the Excel file: ' + err.message, true); }
    };
    $('#doExport').onclick = () => {
      if (!window.LBExcel.ready()) { noLib(); return; }
      try {
        window.LBExcel.download(dbToSheets(db), SHEET_ORDER, SHEET_COLUMNS, 'milky-logbook-' + todayStr() + '.xlsx');
        toast('Excel file downloaded.');
      } catch (e) { toast('Could not create the Excel file: ' + e.message, true); }
    };
    $('#xfile').onchange = async e => {
      const file = e.target.files[0]; importResult = null; importError = null;
      if (!file) { renderImportOut(); return; }
      if (!window.LBExcel.ready()) { noLib(); return; }
      try {
        const res = await sheetsToDb(await window.LBExcel.readFile(file), hashPassword);
        if (res.errors.length) importError = res.errors; else importResult = res;
      } catch (err) { importError = ['This file could not be read as an Excel workbook (' + err.message + ').']; }
      renderImportOut();
    };
    $('#reset').onclick = async () => {
      if (!resetArmed) { resetArmed = true; $('#reset').textContent = 'Click again to erase everything'; setTimeout(() => { resetArmed = false; const r = $('#reset'); if (r) r.textContent = 'Reset to sample data'; }, 4000); return; }
      resetArmed = false; db = await makeSample(); save(); session = null; tab = null; render(); toast('Sample data restored. Log in again.');
    };
    function renderImportOut() {
      const out = $('#importOut');
      if (importError) out.innerHTML = `<p class="err">This file was not imported. Fix these rows and try again:</p><ul class="small">${importError.map(m => `<li>${esc(m)}</li>`).join('')}</ul>`;
      else if (importResult) {
        const w = importResult.warnings;
        out.innerHTML = `<p><strong>Ready to import:</strong> ${counts(importResult.db)}.</p>${w.length ? `<ul class="small muted">${w.map(m => `<li>${esc(m)}</li>`).join('')}</ul>` : ''}<div class="actions"><button class="btn" type="button" id="applyImport">Replace current data</button><span class="muted small">You will be logged out so you can sign in with the imported accounts.</span></div>`;
        $('#applyImport').onclick = () => { db = importResult.db; importResult = null; save(); session = null; tab = null; render(); toast('Excel data imported. Log in again.'); };
      } else out.innerHTML = '';
    }
  }

  const VIEWS = {
    user: { attendance: vUserAttendance, sales: vUserSales, materials: vUserMaterials },
    admin: { sales: vAdminSales, deduction: vAdminDeduction, attendance: vAdminAttendance, employees: vAdminEmployees, excel: vAdminExcel }
  };

  (async function start() {
    db = loadDb();
    if (!db || !Array.isArray(db.users)) { db = await makeSample(); save(); }
    render();
  })();
})();
