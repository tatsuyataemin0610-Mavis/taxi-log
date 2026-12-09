const { google } = require('googleapis');
const SPREADSHEET_ID = '1mdHyJ7VUbfzC4TFSoMZUNfDuXYJmp9FdnDriCJJpopY';
const MAX_ROWS = 1000;   // 每月分頁最多讀寫的列數（原本只有 65，快速記錄會不夠）

function getAuth() {
  const credentials = JSON.parse(process.env.GOOGLE_SERVICE_ACCOUNT);
  return new google.auth.GoogleAuth({ credentials, scopes: ['https://www.googleapis.com/auth/spreadsheets'] });
}

async function getOrCreateSheet(sheets, yearMonth) {
  const spreadsheet = await sheets.spreadsheets.get({ spreadsheetId: SPREADSHEET_ID });
  const existing = spreadsheet.data.sheets.find(s => s.properties.title === yearMonth);
  if (existing) {
    // 舊分頁只有 70 列，不夠就自動加長
    const rc = (existing.properties.gridProperties || {}).rowCount || 0;
    if (rc < MAX_ROWS) {
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId: SPREADSHEET_ID,
        requestBody: { requests: [{ appendDimension: { sheetId: existing.properties.sheetId, dimension: 'ROWS', length: MAX_ROWS - rc } }] }
      });
    }
    return;
  }
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: { requests: [{ addSheet: { properties: { title: yearMonth, gridProperties: { rowCount: MAX_ROWS, columnCount: 9 } } } }] }
  });
  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: `${yearMonth}!A1:I1`,
    valueInputOption: 'RAW',
    requestBody: { values: [['日期','固定開銷','加油/ETC/其他','公里數','上線小時','實收','當日支出','淨利','備註']] }
  });
}

const num = v => Number(String(v == null ? 0 : v).replace(/,/g, '')) || 0;


// ===== Uber 每日明細分頁（一天一列，依日期覆蓋） =====
const UBER_TAB = 'Uber每日';
const UBER_HEAD = ['日期','完成趟數','實收(行程費用)','載客公里','載客分鐘','首趟時間','末趟時間','取消趟數','取消費','更新時間'];

async function ensureUberTab(sheets) {
  const sp = await sheets.spreadsheets.get({ spreadsheetId: SPREADSHEET_ID });
  if (sp.data.sheets.find(x => x.properties.title === UBER_TAB)) return;
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: { requests: [{ addSheet: { properties: { title: UBER_TAB, gridProperties: { rowCount: 1000, columnCount: 10, frozenRowCount: 1 } } } }] }
  });
  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID, range: `${UBER_TAB}!A1:J1`,
    valueInputOption: 'RAW', requestBody: { values: [UBER_HEAD] }
  });
}

// days: [{date:'YYYY-MM-DD', trips, income, km, min, first, last, cancels, cancelFee}]
async function upsertUberDays(sheets, days) {
  await ensureUberTab(sheets);
  const cur = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${UBER_TAB}!A2:A1000` });
  const dates = (cur.data.values || []).map(r => r[0]);
  const stamp = new Date().toISOString().slice(0, 16).replace('T', ' ') + ' UTC';
  const data = []; let next = dates.length + 2; let updated = 0, added = 0;
  for (const d of days) {
    const row = [d.date, num(d.trips), num(d.income), num(d.km), num(d.min), d.first || '', d.last || '', num(d.cancels), num(d.cancelFee), stamp];
    const i = dates.indexOf(d.date);
    if (i >= 0) { data.push({ range: `${UBER_TAB}!A${i+2}:J${i+2}`, values: [row] }); updated++; }
    else { data.push({ range: `${UBER_TAB}!A${next}:J${next}`, values: [row] }); dates.push(d.date); next++; added++; }
  }
  if (data.length) await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: SPREADSHEET_ID, requestBody: { valueInputOption: 'RAW', data }
  });
  return { added, updated };
}

// ===== 通用：建立分頁 =====
async function ensureTab(sheets, title, headers, cols) {
  const sp = await sheets.spreadsheets.get({ spreadsheetId: SPREADSHEET_ID });
  if (sp.data.sheets.find(x => x.properties.title === title)) return;
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: { requests: [{ addSheet: { properties: { title, gridProperties: { rowCount: 1000, columnCount: cols, frozenRowCount: 1 } } } }] }
  });
  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID, range: `${title}!A1:${String.fromCharCode(64 + cols)}1`,
    valueInputOption: 'RAW', requestBody: { values: [headers] }
  });
}

// ===== 設定分頁（固定開銷、目標；兩支手機共用） =====
const SET_TAB = '設定';
async function readSettings(sheets) {
  await ensureTab(sheets, SET_TAB, ['項目', '數值', '更新時間'], 3);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${SET_TAB}!A2:B100` });
  const out = {};
  (r.data.values || []).forEach(x => { if (x[0]) out[x[0]] = num(x[1]); });
  return out;
}
async function writeSettings(sheets, obj) {
  await ensureTab(sheets, SET_TAB, ['項目', '數值', '更新時間'], 3);
  const cur = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${SET_TAB}!A2:A100` });
  const keys = (cur.data.values || []).map(x => x[0]);
  const stamp = new Date().toISOString().slice(0, 16).replace('T', ' ') + ' UTC';
  const data = []; let next = keys.length + 2;
  for (const k of Object.keys(obj)) {
    const i = keys.indexOf(k);
    if (i >= 0) data.push({ range: `${SET_TAB}!A${i+2}:C${i+2}`, values: [[k, num(obj[k]), stamp]] });
    else { data.push({ range: `${SET_TAB}!A${next}:C${next}`, values: [[k, num(obj[k]), stamp]] }); keys.push(k); next++; }
  }
  if (data.length) await sheets.spreadsheets.values.batchUpdate({ spreadsheetId: SPREADSHEET_ID, requestBody: { valueInputOption: 'RAW', data } });
}

// ===== 里程分頁：出發里程(start)、回家里程(end，選填) =====
const ODO_TAB = '里程';
async function readOdo(sheets) {
  await ensureTab(sheets, ODO_TAB, ['日期', '類型', '里程', '記錄時間'], 4);
  const r = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${ODO_TAB}!A2:C1000` });
  return (r.data.values || []).filter(x => x[0]).map(x => ({ date: x[0], type: x[1], value: num(x[2]) }));
}
// 某天行駛公里：有回家里程 → 回家−出發；否則 → 下一次出發−這次出發
function kmFor(list, date) {
  const st = {}, en = {};
  list.forEach(x => { (x.type === 'end' ? en : st)[x.date] = x.value; });
  if (st[date] == null) return null;
  if (en[date] != null) return en[date] - st[date];
  const later = Object.keys(st).filter(d => d > date).sort();
  return later.length ? st[later[0]] - st[date] : null;
}
async function upsertKmRow(sheets, date, km) {
  const d = new Date(date);
  const yearMonth = `${d.getFullYear()}年${String(d.getMonth()+1).padStart(2,'0')}月`;
  const dayLabel = `${d.getMonth()+1}月${d.getDate()}日`;
  await getOrCreateSheet(sheets, yearMonth);
  const cur = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${yearMonth}!A2:I${MAX_ROWS}` });
  const rows = cur.data.values || [];
  const idx = rows.findIndex(r => r[0] === dayLabel && r[8] === '里程');
  const row = idx >= 0 ? idx + 2 : nextRowOf(rows);
  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID, range: `${yearMonth}!A${row}:I${row}`,
    valueInputOption: 'RAW', requestBody: { values: [[dayLabel, 0, 0, km, 0, 0, 0, 0, '里程']] }
  });
}
async function recordOdo(sheets, date, type, value) {
  const list = await readOdo(sheets);
  const stamp = new Date().toISOString().slice(0, 16).replace('T', ' ') + ' UTC';
  const next = list.filter(x => !(x.date === date && x.type === type)).concat([{ date, type, value }]);
  // 先算受影響的日期，有不合理的公里就整筆拒絕，不寫入
  const starts = [...new Set(next.filter(x => x.type !== 'end').map(x => x.date))].sort();
  const affected = new Set([date]);
  const prev = starts.filter(d => d < date).pop(); if (prev) affected.add(prev);
  const updates = [];
  for (const d of affected) {
    const km = kmFor(next, d);
    if (km == null) continue;
    if (km <= 0) return { error: `里程比 ${d === date ? '出發' : d} 的紀錄小，請確認數字` };
    updates.push({ date: d, km: Math.round(km * 10) / 10 });
  }
  // 寫入里程紀錄（同一天同類型覆蓋）
  const rowsRaw = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${ODO_TAB}!A2:B1000` });
  const keys = (rowsRaw.data.values || []).map(x => x[0] + '|' + x[1]);
  const i = keys.indexOf(date + '|' + type);
  const row = i >= 0 ? i + 2 : keys.length + 2;
  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID, range: `${ODO_TAB}!A${row}:D${row}`,
    valueInputOption: 'RAW', requestBody: { values: [[date, type, value, stamp]] }
  });
  for (const u of updates) await upsertKmRow(sheets, u.date, u.km);
  return { success: true, updates };
}

// 下一個空列：最後一筆有資料的列 + 1（刪除後留下的空白列會被重複利用）
function nextRowOf(rows) {
  let n = rows.length;
  while (n > 0 && !(rows[n - 1] || []).some(c => c !== '' && c != null)) n--;
  return n + 2;
}
module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.status(200).end();

  try {
    const auth = getAuth();
    const sheets = google.sheets({ version: 'v4', auth });

    if (req.method === 'POST' && req.body && req.body.action === 'settings') {
      await writeSettings(sheets, req.body.settings || {});
      return res.status(200).json({ success: true });
    }
    if (req.method === 'POST' && req.body && req.body.action === 'odo') {
      const { date, type, value } = req.body;
      if (!date || isNaN(new Date(date).getTime()) || !(num(value) > 0) || !['start', 'end'].includes(type))
        return res.status(400).json({ error: 'date/type/value invalid' });
      const r = await recordOdo(sheets, date, type, num(value));
      return res.status(r.error ? 400 : 200).json(r);
    }

    if (req.method === 'POST' && req.body && (req.body.action === 'editRow' || req.body.action === 'deleteRow')) {
      const { action, yearMonth, row, expectDate, values } = req.body;
      const rn = parseInt(row, 10);
      if (!/^\d{4}年\d{2}月$/.test(String(yearMonth || '')) || !(rn >= 2 && rn <= MAX_ROWS))
        return res.status(400).json({ error: 'row invalid' });
      const cur = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${yearMonth}!A2:I${MAX_ROWS}` });
      const rows = cur.data.values || [];
      const r0 = rows[rn - 2];
      // 防呆：列號對應的日期必須和畫面上看到的一致，否則表示表格已被別人改過，拒絕
      if (!r0 || r0[0] !== expectDate) return res.status(409).json({ error: '這筆資料已被更動，請重新整理再試' });
      if (action === 'deleteRow') {
        rows.splice(rn - 2, 1);
        const pad = rows.map(x => { const y = x.slice(0, 9); while (y.length < 9) y.push(''); return y; });
        pad.push(['', '', '', '', '', '', '', '', '']);
        await sheets.spreadsheets.values.update({
          spreadsheetId: SPREADSHEET_ID, range: `${yearMonth}!A2:I${pad.length + 1}`,
          valueInputOption: 'RAW', requestBody: { values: pad }
        });
        return res.status(200).json({ success: true });
      }
      const v = values || {};
      const nr = r0.slice(0, 9); while (nr.length < 9) nr.push('');
      if (v.income != null) nr[5] = num(v.income);
      if (v.fuel != null) { nr[2] = num(v.fuel); nr[6] = num(v.fuel); }
      if (v.km != null) nr[3] = num(v.km);
      if (v.hours != null) nr[4] = num(v.hours);
      if (v.fixed != null) nr[1] = num(v.fixed);
      nr[7] = num(nr[5]) - num(nr[1]) - num(nr[2]);
      await sheets.spreadsheets.values.update({
        spreadsheetId: SPREADSHEET_ID, range: `${yearMonth}!A${rn}:I${rn}`,
        valueInputOption: 'RAW', requestBody: { values: [nr] }
      });
      return res.status(200).json({ success: true });
    }

    if (req.method === 'POST' && req.body && req.body.action === 'uberDaily') {
      const r = await upsertUberDays(sheets, Array.isArray(req.body.days) ? req.body.days : []);
      return res.status(200).json({ success: true, ...r });
    }

    if (req.method === 'POST') {
      const { date, fixed, fuel, km, hours, income, source, note, uber } = req.body || {};
      const d = new Date(date);
      if (isNaN(d.getTime())) return res.status(400).json({ error: 'date invalid' });
      const yearMonth = `${d.getFullYear()}年${String(d.getMonth()+1).padStart(2,'0')}月`;
      const dayLabel = `${d.getMonth()+1}月${d.getDate()}日`;
      const f = num(fixed), fu = num(fuel), inc = num(income);

      await getOrCreateSheet(sheets, yearMonth);

      // 找下一個空行
      const existing = await sheets.spreadsheets.values.get({
        spreadsheetId: SPREADSHEET_ID,
        range: `${yearMonth}!A2:I${MAX_ROWS}`,
      });
      const rows = existing.data.values || [];

      // Uber 實收：同一天只保留一列，重複寫入會「覆蓋」而不是加總
      if (source === 'uber') {
        const idx = rows.findIndex(r => r[0] === dayLabel && String(r[8] || '').startsWith('Uber'));
        const keepFixed = f > 0 ? f : (idx >= 0 ? num(rows[idx][1]) : 0);
        const vals = [dayLabel, keepFixed, 0, 0, 0, inc, 0, inc - keepFixed, note || 'Uber'];
        const row = idx >= 0 ? idx + 2 : nextRowOf(rows);
        await sheets.spreadsheets.values.update({
          spreadsheetId: SPREADSHEET_ID,
          range: `${yearMonth}!A${row}:I${row}`,
          valueInputOption: 'RAW',
          requestBody: { values: [vals] }
        });
        let tab = null;
        if (uber && typeof uber === 'object') tab = await upsertUberDays(sheets, [{ date, income: inc, ...uber }]);
        return res.status(200).json({ success: true, profit: inc - keepFixed, updated: idx >= 0, tab });
      }

      const profit = inc - f - fu;
      const nextRow = nextRowOf(rows);
      await sheets.spreadsheets.values.update({
        spreadsheetId: SPREADSHEET_ID,
        range: `${yearMonth}!A${nextRow}:I${nextRow}`,
        valueInputOption: 'RAW',
        requestBody: { values: [[dayLabel, f, fu, num(km), num(hours), inc, fu, profit, note || '']] }
      });
      return res.status(200).json({ success: true, profit });
    }

    if (req.method === 'GET' && req.query && req.query.settings) {
      return res.status(200).json({ settings: await readSettings(sheets) });
    }
    if (req.method === 'GET' && req.query && req.query.uberDaily) {
      try {
        const r = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `${UBER_TAB}!A2:J1000` });
        return res.status(200).json({ rows: r.data.values || [] });
      } catch { return res.status(200).json({ rows: [] }); }
    }
    if (req.method === 'GET' && req.query && req.query.odo) {
      return res.status(200).json({ rows: await readOdo(sheets) });
    }

    if (req.method === 'GET') {
      const { yearMonth } = req.query;
      if (!yearMonth) return res.status(400).json({ error: 'yearMonth required' });
      try {
        const result = await sheets.spreadsheets.values.get({
          spreadsheetId: SPREADSHEET_ID,
          range: `${yearMonth}!A1:I${MAX_ROWS}`,
        });
        return res.status(200).json({ rows: result.data.values || [] });
      } catch { return res.status(200).json({ rows: [] }); }
    }

    res.status(405).json({ error: 'Method not allowed' });
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
};
