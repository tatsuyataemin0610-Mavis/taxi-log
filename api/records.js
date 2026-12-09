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

module.exports = async (req, res) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET, POST, OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.status(200).end();

  try {
    const auth = getAuth();
    const sheets = google.sheets({ version: 'v4', auth });

    if (req.method === 'POST') {
      const { date, fixed, fuel, km, hours, income, source, note } = req.body || {};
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
        const row = idx >= 0 ? idx + 2 : rows.length + 2;
        await sheets.spreadsheets.values.update({
          spreadsheetId: SPREADSHEET_ID,
          range: `${yearMonth}!A${row}:I${row}`,
          valueInputOption: 'RAW',
          requestBody: { values: [vals] }
        });
        return res.status(200).json({ success: true, profit: inc - keepFixed, updated: idx >= 0 });
      }

      const profit = inc - f - fu;
      const nextRow = rows.length + 2;
      await sheets.spreadsheets.values.update({
        spreadsheetId: SPREADSHEET_ID,
        range: `${yearMonth}!A${nextRow}:I${nextRow}`,
        valueInputOption: 'RAW',
        requestBody: { values: [[dayLabel, f, fu, num(km), num(hours), inc, fu, profit, note || '']] }
      });
      return res.status(200).json({ success: true, profit });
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
