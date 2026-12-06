/**
 * No~Bogey倶楽部 公式PWAアプリ用 Google Apps Script API（ショット＋パット・個人分析・確定保存対応版）
 * 更新時は「デプロイ > デプロイを管理 > 鉛筆アイコン > バージョン: 新バージョン > デプロイ」でURLを維持したまま更新できます。
 */

const SHEET_ROUNDS = '成績表';
const SHEET_LIVE = 'ライブ入力';
const SHEET_CONFIG = '設定';
const SHEET_PERSONAL = '個人ラウンド';
const SHEET_ROOMS = 'プライベートルーム';

const MEMBERS = [
  { id: 1, name: '阿部和幸', display: '阿部 和幸' },
  { id: 2, name: '小林弘幸', display: '小林 弘幸' },
  { id: 3, name: '立花秀', display: '立花 秀' },
  { id: 4, name: '阿部広美', display: '阿部 広美' },
  { id: 5, name: '小林津奈子', display: '小林 津奈子' },
  { id: 6, name: '立花楠', display: '立花 楠' }
];

const INITIAL_ROUNDS = [
  ['2026-02', '2月', '2026-02-15', '郡山ゴルフ倶楽部', 100, 90, 97, 99, 103, 97, '[]', '{}'],
  ['2026-03', '3月', '2026-03-08', '矢板カントリークラブ', 106, 88, 91, 118, 119, 107, '[]', '{}'],
  ['2026-04', '4月', '2026-04-19', '馬頭ゴルフクラブ', 104, 88, 95, 113, 112, 96, '[]', '{}'],
  ['2026-05', '5月', '2026-05-17', 'ローレルバレーカントリークラブ', 106, 91, 92, 98, 106, 97, '[]', '{}'],
  ['2026-06', '6月', '2026-06-21', '東都郡山カントリークラブ', 107, 87, 93, 123, 92, 96, '[]', '{}'],
  ['2026-07', '7月', '2026-07-19', 'ヘレナ国際カントリークラブ', 93, 90, 80, 98, 105, 102, '[]', '{}'],
  ['2026-08', '8月', '2026-08-16', '郡山熱海カントリークラブ', 99, 81, 94, 97, 100, 97, '[]', '{}'],
  ['2026-09', '9月', '2026-09-20', 'ローレルバレーカントリークラブ', 100, 93, 94, 97, 108, 90, '[]', '{}'],
  ['2026-10', '10月', '2026-10-18', 'サラブレッドカントリークラブ', 109, 90, 92, 108, 104, 101, '[]', '{}'],
  ['2026-11', '11月', '2026-11-15', '棚倉田舎倶楽部', 113, 89, 101, 104, 100, 97, '[{"name":"森田芳明","hd":7,"score":90}]', '{}']
];

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  ensureSheets_();
  return jsonOut_(getAppData());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureSheets_();
    const body = JSON.parse(e.postData.contents || '{}');
    const action = body.action;

    if (action === 'saveLiveHoleScore') {
      saveLiveHoleScore_(body.memberId, body.hole, body.entry);
    } else if (action === 'clearLiveScores') {
      clearLiveScores_();
    } else if (action === 'saveNewRound') {
      saveNewRound_(body.roundObj, body.clearLive);
    } else if (action === 'updateNextRoundConfig') {
      updateNextRoundConfig_(body.cfg);
    } else if (action === 'savePersonalRound') {
      savePersonalRound_(body.entry);
    } else if (action === 'deletePersonalRound') {
      deletePersonalRound_(body.entryId);
    } else if (action === 'saveRoom') {
      saveRoom_(body.code, body.payload);
      return jsonOut_({ ok: true, roomSaved: true });
    } else if (action === 'getRoom') {
      return jsonOut_(getRoom_(body.code));
    } else if (action === 'deleteRoom') {
      deleteRoom_(body.code);
      return jsonOut_({ ok: true, roomDeleted: true });
    }
    return jsonOut_(getAppData());
  } catch (err) {
    return jsonOut_({ error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let shRounds = ss.getSheetByName(SHEET_ROUNDS);
  if (!shRounds) {
    shRounds = ss.insertSheet(SHEET_ROUNDS);
    shRounds.appendRow(['id', '月', '開催日', 'ゴルフ場', '阿部和幸', '小林弘幸', '立花秀', '阿部広美', '小林津奈子', '立花楠', 'ゲストJSON', '詳細JSON']);
    INITIAL_ROUNDS.forEach((r) => shRounds.appendRow(r));
  }

  let shLive = ss.getSheetByName(SHEET_LIVE);
  if (!shLive) {
    shLive = ss.insertSheet(SHEET_LIVE);
    const header = ['メンバーID', '氏名'];
    for (let h = 1; h <= 18; h++) header.push(h + 'H');
    shLive.appendRow(header);
    MEMBERS.forEach((m) => {
      const row = [m.id, m.display];
      for (let h = 1; h <= 18; h++) row.push('');
      shLive.appendRow(row);
    });
  }

  let shConfig = ss.getSheetByName(SHEET_CONFIG);
  if (!shConfig) {
    shConfig = ss.insertSheet(SHEET_CONFIG);
    shConfig.appendRow(['キー', '値']);
    shConfig.appendRow(['date', '2026-12-13']);
    shConfig.appendRow(['time', '09:03']);
    shConfig.appendRow(['groups', '6名・2組']);
    shConfig.appendRow(['course', 'メイフラワーゴルフクラブ']);
    shConfig.appendRow(['email', 'yoyaku@mayflower-gc.com']);
  }

  let shPersonal = ss.getSheetByName(SHEET_PERSONAL);
  if (!shPersonal) {
    shPersonal = ss.insertSheet(SHEET_PERSONAL);
    shPersonal.appendRow(['id', 'メンバーID', '氏名', '開催日', 'ゴルフ場', '区分', 'グロス', 'パット', 'メモ', 'パーオン数']);
  }
}

function parseLiveCell_(raw) {
  if (raw === '' || raw === null || raw === undefined) return null;
  const str = String(raw).trim();
  if (!str) return null;
  if (str.indexOf(',') !== -1) {
    const parts = str.split(',');
    const shots = parseInt(parts[0], 10);
    const putts = parseInt(parts[1], 10);
    const par = parseInt(parts[2], 10) || 4;
    if (!isNaN(shots) && !isNaN(putts) && (shots + putts) > 0) {
      return { shots: shots, putts: putts, par: par, gross: shots + putts };
    }
  }
  const num = parseInt(str, 10);
  if (!isNaN(num) && num > 0) {
    return { shots: Math.max(1, num - 2), putts: Math.min(2, num - 1), par: 4, gross: num };
  }
  return null;
}

function getAppData() {
  ensureSheets_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const shRounds = ss.getSheetByName(SHEET_ROUNDS);
  const roundRows = shRounds.getDataRange().getValues();
  const rounds = [];
  for (let i = 1; i < roundRows.length; i++) {
    const r = roundRows[i];
    if (!r[0]) continue;
    let dateStr = r[2] instanceof Date ? Utilities.formatDate(r[2], 'Asia/Tokyo', 'yyyy-MM-dd') : String(r[2]);
    const scores = {};
    for (let idx = 0; idx < 6; idx++) {
      const val = parseInt(r[4 + idx], 10);
      if (!isNaN(val) && val > 0) scores[idx + 1] = val;
    }
    let guests = [];
    try { guests = r[10] ? JSON.parse(r[10]) : []; } catch (e) { guests = []; }
    let details = {};
    try { details = r[11] ? JSON.parse(r[11]) : {}; } catch (e) { details = {}; }
    rounds.push({
      id: String(r[0]),
      month: String(r[1]),
      date: dateStr,
      course: String(r[3]),
      scores: scores,
      guests: guests,
      details: details
    });
  }

  const shLive = ss.getSheetByName(SHEET_LIVE);
  const liveRows = shLive.getDataRange().getValues();
  const liveScores = {};
  for (let i = 1; i < liveRows.length; i++) {
    const row = liveRows[i];
    const mId = parseInt(row[0], 10);
    if (!mId) continue;
    liveScores[mId] = {};
    for (let h = 1; h <= 18; h++) {
      const parsed = parseLiveCell_(row[1 + h]);
      if (parsed) liveScores[mId][h] = parsed;
    }
  }

  const shConfig = ss.getSheetByName(SHEET_CONFIG);
  const cfgRows = shConfig.getDataRange().getValues();
  const nextRound = {
    date: '2026-12-13',
    time: '09:03',
    groups: '6名・2組',
    course: 'メイフラワーゴルフクラブ',
    email: 'yoyaku@mayflower-gc.com'
  };
  for (let i = 1; i < cfgRows.length; i++) {
    const k = String(cfgRows[i][0]);
    let v = cfgRows[i][1];
    if (v instanceof Date) {
      if (k === 'date') v = Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
      else if (k === 'time') v = Utilities.formatDate(v, 'Asia/Tokyo', 'HH:mm');
    } else {
      v = String(v);
    }
    if (k in nextRound && v) nextRound[k] = v;
  }

  const shPersonal = ss.getSheetByName(SHEET_PERSONAL);
  const pRows = shPersonal.getDataRange().getValues();
  const personalRounds = [];
  for (let i = 1; i < pRows.length; i++) {
    const r = pRows[i];
    if (!r[0]) continue;
    let dateStr = r[3] instanceof Date ? Utilities.formatDate(r[3], 'Asia/Tokyo', 'yyyy-MM-dd') : String(r[3]);
    const gross = parseInt(r[6], 10);
    const putts = parseInt(r[7], 10);
    const gir = parseInt(r[9], 10);
    personalRounds.push({
      id: String(r[0]),
      memberId: parseInt(r[1], 10),
      date: dateStr,
      course: String(r[4] || ''),
      category: String(r[5] || 'プライベート'),
      gross: isNaN(gross) ? 0 : gross,
      putts: isNaN(putts) ? null : putts,
      memo: String(r[8] || ''),
      gir: isNaN(gir) ? null : gir
    });
  }

  return {
    rounds: rounds,
    liveScores: liveScores,
    nextRound: nextRound,
    personalRounds: personalRounds,
    updatedAt: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'HH:mm:ss')
  };
}

function saveLiveHoleScore_(memberId, hole, entry) {
  const shLive = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LIVE);
  const data = shLive.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (parseInt(data[i][0], 10) === parseInt(memberId, 10)) {
      const col = 2 + parseInt(hole, 10);
      if (!entry || entry.shots === undefined || entry.putts === undefined) {
        shLive.getRange(i + 1, col).setValue('');
      } else {
        const shots = parseInt(entry.shots, 10);
        const putts = parseInt(entry.putts, 10);
        const par = parseInt(entry.par, 10) || 4;
        shLive.getRange(i + 1, col).setValue(shots + ',' + putts + ',' + par);
      }
      break;
    }
  }
}

function clearLiveScores_() {
  const shLive = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LIVE);
  shLive.getRange(2, 3, 6, 18).clearContent();
}

function saveNewRound_(roundObj, clearLive) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shRounds = ss.getSheetByName(SHEET_ROUNDS);
  const s = roundObj.scores || {};
  shRounds.appendRow([
    roundObj.id || (roundObj.date + '-' + Date.now()),
    roundObj.month || '',
    roundObj.date || '',
    roundObj.course || '',
    s[1] || '', s[2] || '', s[3] || '', s[4] || '', s[5] || '', s[6] || '',
    JSON.stringify(roundObj.guests || []),
    JSON.stringify(roundObj.details || {})
  ]);
  if (clearLive) clearLiveScores_();
}

function updateNextRoundConfig_(cfg) {
  const shConfig = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  const rows = shConfig.getDataRange().getValues();
  const keys = ['date', 'time', 'groups', 'course', 'email'];
  keys.forEach((k) => {
    let found = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === k) {
        shConfig.getRange(i + 1, 2).setValue(cfg[k] || '');
        found = true;
        break;
      }
    }
    if (!found) shConfig.appendRow([k, cfg[k] || '']);
  });
}

function savePersonalRound_(entry) {
  if (!entry || !entry.memberId || !entry.gross) return;
  const shPersonal = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PERSONAL);
  const member = MEMBERS.find((m) => m.id === parseInt(entry.memberId, 10));
  shPersonal.appendRow([
    entry.id || ('p-' + Date.now()),
    parseInt(entry.memberId, 10),
    member ? member.display : '',
    entry.date || '',
    entry.course || '',
    entry.category || 'プライベート',
    parseInt(entry.gross, 10),
    entry.putts !== null && entry.putts !== undefined && entry.putts !== '' ? parseInt(entry.putts, 10) : '',
    entry.memo || '',
    entry.gir !== null && entry.gir !== undefined && entry.gir !== '' ? parseInt(entry.gir, 10) : ''
  ]);
}

function deletePersonalRound_(entryId) {
  if (!entryId) return;
  const shPersonal = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PERSONAL);
  const rows = shPersonal.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]) === String(entryId)) {
      shPersonal.deleteRow(i + 1);
      break;
    }
  }
}

// ===== プライベートルーム（その日の参加者同士の同期用） =====

function getRoomSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_ROOMS);
  if (!sh) {
    sh = ss.insertSheet(SHEET_ROOMS);
    sh.appendRow(['コード', '更新日時', 'データJSON']);
  }
  return sh;
}

function findRoomRow_(sh, code) {
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const codes = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < codes.length; i++) {
    if (String(codes[i][0]) === String(code)) return i + 2;
  }
  return -1;
}

function saveRoom_(code, payload) {
  if (!code) return;
  const sh = getRoomSheet_();
  const row = findRoomRow_(sh, code);
  const now = new Date().toISOString();
  const json = JSON.stringify(payload || {});
  if (row > 0) {
    sh.getRange(row, 2, 1, 2).setValues([[now, json]]);
  } else {
    sh.appendRow([String(code), now, json]);
  }
}

function getRoom_(code) {
  const sh = getRoomSheet_();
  const row = findRoomRow_(sh, code);
  if (row < 0) return { ok: false, notFound: true };
  const vals = sh.getRange(row, 1, 1, 3).getValues()[0];
  let payload = null;
  try { payload = JSON.parse(vals[2] || 'null'); } catch (e) { payload = null; }
  return { ok: true, updatedAt: vals[1], payload: payload };
}

function deleteRoom_(code) {
  const sh = getRoomSheet_();
  const row = findRoomRow_(sh, code);
  if (row > 0) sh.deleteRow(row);
}
