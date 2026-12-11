/* excel.js: writes and reads the .xlsx workbook with the SheetJS library (loaded from a CDN in index.html). */
(function (root) {
  'use strict';

  const ready = () => typeof root.XLSX !== 'undefined';

  const READ_ME = [
    ['Milky Marketing Logbook: Excel database'],
    [''],
    ['Each sheet is one table. Keep the sheet names and the first row (column names) as they are.'],
    ['Import this file from the admin screen: Excel data, Import from Excel. It replaces the data in the app.'],
    [''],
    ['Users: the only accounts that can sign in. To set or change a password, type it in new_password (it is turned into a hash on import).'],
    ['Employees: the staff list used for attendance, remittances and purchases.'],
    ['Attendance: status is in or absent. time_in and time_out look like 08:00 and 17:00. One row per employee per day.'],
    ['Sales: sale_date looks like 2026-11-25. total is recalculated as quantity x unit_price on import.'],
    ['SaleRemitters: one row for each employee who remitted a sale (sale_id matches the id in Sales).'],
    ['MaterialPurchases: amount is recalculated as quantity x unit_price. It is deducted from sales.'],
    ['AuditLog: history of admin changes (optional).']
  ];

  /* Builds the workbook and starts the download. sheets = LB.dbToSheets(db). */
  function download(sheets, order, columns, fileName) {
    const X = root.XLSX, wb = X.utils.book_new();
    const info = X.utils.aoa_to_sheet(READ_ME);
    info['!cols'] = [{ wch: 110 }];
    X.utils.book_append_sheet(wb, info, 'ReadMe');
    order.forEach(name => {
      const cols = columns[name];
      const aoa = [cols].concat((sheets[name] || []).map(row => cols.map(c => (row[c] == null ? '' : row[c]))));
      const ws = X.utils.aoa_to_sheet(aoa);
      ws['!cols'] = cols.map(c => ({ wch: Math.max(12, c.length + 4) }));
      X.utils.book_append_sheet(wb, ws, name);
    });
    X.writeFile(wb, fileName);
  }

  /* Report workbook: sheets = LB.buildReports(...). Cells may be plain values or { t, v, f, z } objects (f = Excel formula). */
  function downloadReports(sheets, fileName) {
    const X = root.XLSX, wb = X.utils.book_new();
    sheets.forEach(sh => {
      const ws = X.utils.aoa_to_sheet(sh.aoa);
      ws['!cols'] = sh.cols.map(w => ({ wch: w }));
      X.utils.book_append_sheet(wb, ws, sh.name);
    });
    X.writeFile(wb, fileName);
  }

  /* Reads a File chosen by the user. Returns { SheetName: [ {column: value} ] }. Values come back as the text Excel shows. */
  async function readFile(file) {
    const X = root.XLSX;
    const wb = X.read(await file.arrayBuffer(), { type: 'array' });
    const out = {};
    wb.SheetNames.forEach(name => {
      out[name] = X.utils.sheet_to_json(wb.Sheets[name], { defval: '', raw: false, dateNF: 'yyyy-mm-dd' });
    });
    return out;
  }

  root.LBExcel = { ready, download, downloadReports, readFile };
})(typeof window !== 'undefined' ? window : globalThis);
