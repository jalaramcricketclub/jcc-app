const { google } = require('googleapis');

const SHEET_ID = process.env.SHEET_ID;
const ADMIN_PASSWORD = 'JCC@2026';

async function getSheets() {
  const auth = new google.auth.GoogleAuth({
    credentials: JSON.parse(process.env.GOOGLE_CREDENTIALS),
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  const client = await auth.getClient();
  return google.sheets({ version: 'v4', auth: client });
}

async function readSheet(sheets, range) {
  const res = await sheets.spreadsheets.values.get({ spreadsheetId: SHEET_ID, range });
  return res.data.values || [];
}

async function appendRow(sheets, range, values) {
  await sheets.spreadsheets.values.append({
    spreadsheetId: SHEET_ID, range,
    valueInputOption: 'RAW',
    requestBody: { values: [values] }
  });
}

async function updateRow(sheets, range, values) {
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range,
    valueInputOption: 'RAW',
    requestBody: { values: [values] }
  });
}

async function updateCell(sheets, range, value) {
  await sheets.spreadsheets.values.update({
    spreadsheetId: SHEET_ID, range,
    valueInputOption: 'RAW',
    requestBody: { values: [[value]] }
  });
}

function rowsToObjects(rows) {
  if (!rows || rows.length < 2) return [];
  const headers = rows[0];
  return rows.slice(1).filter(r => r[0]).map(r => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = r[i] || '');
    return obj;
  });
}

function getWednesdayCutoff(isoDate) {
  const d = new Date(isoDate);
  const w = new Date(d);
  w.setDate(d.getDate() - 4);
  w.setHours(23, 59, 59, 0);
  return w;
}

function today() { return new Date().toISOString().split('T')[0]; }
function nowStr() { return new Date().toISOString().replace('T',' ').substring(0,19); }

async function setupSheets(sheets) {
  const defs = [
    { name:'Players',      headers:['PlayerID','Name','Phone','OpeningBalance','TotalDeposits','TotalDeductions','ClosingBalance','Active'] },
    { name:'Matches',      headers:['MatchID','Date','ISODate','Day','Location','MapLink','MatchType','Opponent','OpponentContact','BallType','Overs','ReportingTime','MatchStartTime','FeeMember','FeeGuest','Quota','RefreshmentsProvided','Status','WhatsAppMessage'] },
    { name:'Attendance',   headers:['AttendanceID','MatchID','PlayerID','PlayerName','Status','MarkedOn','CancelledOn','FeeDeducted','DeductionAmount','Notes'] },
    { name:'PlayerLedger', headers:['TxnID','PlayerID','PlayerName','Date','MatchID','Description','Credit','Debit','Balance'] },
    { name:'ClubLedger',   headers:['TxnID','Date','MatchID','Description','GroundRent','Balls','Refreshments','Water','Kit','Miscellaneous','TotalExpense','TotalCollected','NetBalance','RunningBalance'] },
  ];
  const meta = await sheets.spreadsheets.get({ spreadsheetId: SHEET_ID });
  const existing = meta.data.sheets.map(s => s.properties.title);
  for (const def of defs) {
    if (!existing.includes(def.name)) {
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId: SHEET_ID,
        requestBody: { requests: [{ addSheet: { properties: { title: def.name } } }] }
      });
    }
    const rows = await readSheet(sheets, `${def.name}!A1:A1`);
    if (!rows || !rows[0] || !rows[0][0]) {
      await updateRow(sheets, `${def.name}!A1`, def.headers);
    }
  }
  return { success: true };
}

async function getPlayers(sheets) {
  return rowsToObjects(await readSheet(sheets, 'Players!A:H'));
}

async function addPlayer(sheets, data) {
  const id = 'P' + Date.now();
  const opening = parseFloat(data.openingBalance) || 0;
  await appendRow(sheets, 'Players!A:H', [id, data.name, data.phone, opening, 0, 0, opening, 'true']);
  if (opening > 0) await addLedgerEntry(sheets, id, data.name, '', 'Opening Balance', opening, 0);
  return { success: true, playerId: id };
}

async function addDeposit(sheets, playerId, amount, note) {
  amount = parseFloat(amount);
  const players = await getPlayers(sheets);
  const player = players.find(p => p.PlayerID === playerId);
  if (!player) return { error: 'Player not found' };
  await addLedgerEntry(sheets, playerId, player.Name, '', note || 'Deposit', amount, 0);
  await updatePlayerBalance(sheets, playerId);
  return { success: true };
}

async function getMatches(sheets) {
  return rowsToObjects(await readSheet(sheets, 'Matches!A:S'));
}

async function addMatch(sheets, data) {
  const id = 'M' + Date.now();
  await appendRow(sheets, 'Matches!A:S', [
    id, data.date, data.isoDate||'', data.day||'',
    data.location, data.mapLink||'',
    data.matchType, data.opponent||'', data.opponentContact||'',
    data.ballType||'Tennis Ball', data.overs||20,
    data.reportingTime||'6:45 AM', data.matchStartTime||'7:00 AM',
    parseFloat(data.feeMember)||0, parseFloat(data.feeGuest)||0,
    data.quota||12, data.refreshments||'false', 'Open', ''
  ]);
  return { success: true, matchId: id };
}

async function getMatchAttendance(sheets, matchId) {
  const all = rowsToObjects(await readSheet(sheets, 'Attendance!A:J'));
  return all.filter(r => r.MatchID === matchId);
}

async function markAttendance(sheets, playerId, matchId, status) {
  const players = await getPlayers(sheets);
  const player = players.find(p => p.PlayerID === playerId);
  if (!player) return { error: 'Player not found' };
  const rows = await readSheet(sheets, 'Attendance!A:J');
  let existingIdx = -1;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === matchId && rows[i][2] === playerId) { existingIdx = i+1; break; }
  }
  const now = new Date();
  const ns = nowStr();
  if (status === 'Available') {
    if (existingIdx > 0) {
      await updateRow(sheets, `Attendance!A${existingIdx}:J${existingIdx}`,
        [rows[existingIdx-1][0], matchId, playerId, player.Name, 'Available', ns, '', 'false', 0, '']);
    } else {
      await appendRow(sheets, 'Attendance!A:J',
        ['A'+Date.now(), matchId, playerId, player.Name, 'Available', ns, '', 'false', 0, '']);
    }
    return { success: true, message: player.Name + ' marked as Available ✅' };
  }
  if (status === 'Not Available') {
    if (existingIdx < 0) return { error: 'You were not marked available for this match.' };
    const matches = await getMatches(sheets);
    const match = matches.find(m => m.MatchID === matchId);
    if (!match) return { error: 'Match not found' };
    const cutoff = getWednesdayCutoff(match.ISODate || match.Date);
    const isAfterCutoff = now > cutoff;
    let feeDeducted = false, deductionAmount = 0;
    if (isAfterCutoff) {
      const att = await getMatchAttendance(sheets, matchId);
      const availCount = att.filter(a => a.Status==='Available' && a.PlayerID!==playerId).length;
      if (availCount < (parseInt(match.Quota)||12)) {
        feeDeducted = true;
        deductionAmount = parseFloat(match.FeeMember)||0;
      }
    }
    await updateRow(sheets, `Attendance!A${existingIdx}:J${existingIdx}`,
      [rows[existingIdx-1][0], matchId, playerId, player.Name,
       'Not Available', rows[existingIdx-1][5], ns,