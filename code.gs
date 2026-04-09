/**
 * BACKEND (Google Apps Script)
 * - Serve giaovien.html
 * - Read/write sheet Data
 * - Build dashboard payload for frontend
 */

const DATA_SHEET_NAME = 'Data';
const SUMMARY_SHEET_NAME = 'Danh gia so luoc';
const DATA_HEADERS = [
  'STT',
  'Ho va ten',
  'Ma hoc sinh',
  'Lan tuong tac',
  'Ma cau hoi',
  'Noi dung prompt',
  'Muc dich prompt',
  'Loai cau hoi',
  'Vai tro AI',
  'Thoi diem hoi',
  'Phan tich hanh vi',
  'Muc do'
];

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Teacher AI Analytics Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Optional fetch endpoint for web app callers.
 * Expects JSON body:
 * {
 *   "rows": [ [header...], [row...], ... ]
 * }
 */
function doPost(e) {
  try {
    const body = (e && e.postData && e.postData.contents)
      ? JSON.parse(e.postData.contents)
      : {};

    if (body && Array.isArray(body.rows) && body.rows.length) {
      importDataFromUpload(body.rows);
    }

    const payload = buildDashboardPayload_();
    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, ...payload }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: 'Server error: ' + err }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * For google.script.run usage.
 */
function getDashboardData() {
  return JSON.stringify(buildDashboardPayload_());
}

/**
 * Write uploaded rows into Data sheet.
 * rows format: first row should be headers.
 */
function importDataFromUpload(rows) {
  if (!rows || !rows.length || !Array.isArray(rows[0])) {
    throw new Error('Du lieu upload khong hop le.');
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateDataSheet_(ss);

  sheet.clearContents();

  const maxCols = rows.reduce((m, r) => Math.max(m, (r || []).length), 0);
  const normalized = rows.map(function (r) {
    const row = (r || []).slice();
    while (row.length < maxCols) row.push('');
    return row;
  });

  sheet.getRange(1, 1, normalized.length, maxCols).setValues(normalized);

  return 'SUCCESS';
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Tools')
    .addItem('Open Dashboard', 'openSidebar')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('AI Monitor');
  SpreadsheetApp.getUi().showSidebar(html);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function buildDashboardPayload_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dataSheet = getOrCreateDataSheet_(ss);

  const lastRow = dataSheet.getLastRow();
  const lastCol = Math.max(12, dataSheet.getLastColumn());

  if (lastRow < 2) {
    return {
      rawData: [],
      summaryData: [],
      meta: {
        totalPrompts: 0,
        students: 0,
        source: 'sheet:' + DATA_SHEET_NAME
      }
    };
  }

  const values = dataSheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(function (h) { return normalize_(h); });

  const idx = {
    name: findCol_(headers, ['ho va ten', 'ten']),
    id: findCol_(headers, ['ma hoc sinh', 'student id']),
    interaction: findCol_(headers, ['lan tuong tac', 'interaction']),
    qid: findCol_(headers, ['ma cau hoi', 'question id']),
    prompt: findCol_(headers, ['noi dung prompt', 'noi dung prompt chi tiet']),
    purpose: findCol_(headers, ['muc dich prompt']),
    qtype: findCol_(headers, ['loai cau hoi']),
    role: findCol_(headers, ['vai tro ai', 'vai tro cua ai']),
    time: findCol_(headers, ['thoi diem hoi', 'thoi gian']),
    behavior: findCol_(headers, ['phan tich hanh vi']),
    level: findCol_(headers, ['muc do', 'level'])
  };

  if (idx.name < 0 || idx.id < 0 || idx.interaction < 0 || idx.purpose < 0 || idx.level < 0) {
    throw new Error('Sheet Data thieu cot bat buoc.');
  }

  const rawData = values.slice(1)
    .filter(function (r) { return String(r[idx.id] || '').trim() && String(r[idx.name] || '').trim(); })
    .map(function (r) {
      return {
        name: String(r[idx.name] || '').trim(),
        id: String(r[idx.id] || '').trim(),
        interaction: toInt_(r[idx.interaction]),
        qid: idx.qid >= 0 ? String(r[idx.qid] || '').trim() : '',
        prompt: idx.prompt >= 0 ? String(r[idx.prompt] || '').trim() : '',
        purpose: idx.purpose >= 0 ? String(r[idx.purpose] || '').trim() : '',
        qtype: idx.qtype >= 0 ? String(r[idx.qtype] || '').trim() : '',
        role: idx.role >= 0 ? String(r[idx.role] || '').trim() : '',
        time: idx.time >= 0 ? String(r[idx.time] || '').trim() : '',
        behavior: idx.behavior >= 0 ? String(r[idx.behavior] || '').trim() : '',
        level: toInt_(r[idx.level])
      };
    })
    .sort(function (a, b) {
      if (a.id === b.id) return a.interaction - b.interaction;
      return a.id > b.id ? 1 : -1;
    });

  const summaryData = readSummarySheet_(ss, rawData);

  return {
    rawData: rawData,
    summaryData: summaryData,
    meta: {
      totalPrompts: rawData.length,
      students: Object.keys(groupBy_(rawData, 'id')).length,
      source: 'sheet:' + DATA_SHEET_NAME
    }
  };
}

function readSummarySheet_(ss, rawData) {
  const sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return buildSummaryFromRaw_(rawData);
  }

  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (h) { return normalize_(h); });

  const idx = {
    name: findCol_(headers, ['ho va ten', 'ten']),
    id: findCol_(headers, ['ma hoc sinh', 'student id']),
    avg: findCol_(headers, ['thoi gian tb moi lan tuong tac (phut)', 'avg time']),
    prompts: findCol_(headers, ['tong so prompt truoc khi nop bai', 'prompts']),
    score: findCol_(headers, ['diem tren he thong', 'score'])
  };

  if (idx.id < 0 || idx.name < 0) {
    return buildSummaryFromRaw_(rawData);
  }

  const out = values.slice(1)
    .filter(function (r) { return String(r[idx.id] || '').trim(); })
    .map(function (r) {
      return {
        id: String(r[idx.id] || '').trim(),
        name: String(r[idx.name] || '').trim(),
        avgMinutes: idx.avg >= 0 ? toFloat_(r[idx.avg]) : 0,
        prompts: idx.prompts >= 0 ? toInt_(r[idx.prompts]) : 0,
        score: idx.score >= 0 ? toFloat_(r[idx.score]) : 0
      };
    })
    .sort(function (a, b) { return a.id > b.id ? 1 : -1; });

  return out.length ? out : buildSummaryFromRaw_(rawData);
}

function buildSummaryFromRaw_(rawData) {
  const grouped = groupBy_(rawData, 'id');
  return Object.keys(grouped)
    .sort()
    .map(function (id) {
      const rows = grouped[id];
      return {
        id: id,
        name: rows[0].name,
        avgMinutes: 0,
        prompts: rows.length,
        score: 0
      };
    });
}

function getOrCreateDataSheet_(ss) {
  let sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DATA_SHEET_NAME);
    sheet.getRange(1, 1, 1, DATA_HEADERS.length).setValues([DATA_HEADERS]);
  }
  return sheet;
}

function findCol_(headers, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const a = normalize_(aliases[i]);
    const idx = headers.indexOf(a);
    if (idx >= 0) return idx;
  }
  return -1;
}

function normalize_(value) {
  const s = String(value || '').toLowerCase().trim();
  const map = {
    a: /[aàáạảãâầấậẩẫăằắặẳẵ]/g,
    e: /[eèéẹẻẽêềếệểễ]/g,
    i: /[iìíịỉĩ]/g,
    o: /[oòóọỏõôồốộổỗơờớợởỡ]/g,
    u: /[uùúụủũưừứựửữ]/g,
    y: /[yỳýỵỷỹ]/g,
    d: /[đ]/g
  };
  return s
    .replace(map.a, 'a')
    .replace(map.e, 'e')
    .replace(map.i, 'i')
    .replace(map.o, 'o')
    .replace(map.u, 'u')
    .replace(map.y, 'y')
    .replace(map.d, 'd')
    .replace(/\s+/g, ' ');
}

function toFloat_(value) {
  if (value === null || value === '') return 0;
  const n = Number(String(value).replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function toInt_(value) {
  return Math.round(toFloat_(value));
}

function groupBy_(arr, key) {
  return arr.reduce(function (acc, item) {
    const k = item[key];
    if (!acc[k]) acc[k] = [];
    acc[k].push(item);
    return acc;
  }, {});
}
