/**
 * 플랜비 비서실 — 시트 조회/입력 · 지메일 발송 실실행 API
 * Google Apps Script 웹 앱 (실행 계정: wjddlr9306@gmail.com)
 *
 * 앱(https://wjddlr9306.github.io/planb-office/)이 아래 URL로 요청합니다.
 *   POST https://script.google.com/macros/s/.../exec
 *   body(JSON, text/plain): { action, token, ... }
 *
 * 지원 action
 *   ping            연결 확인
 *   listRecentGmail 받은편지함 최근 N건(기본 5)
 *   sendGmail       to, subject, body 로 실제 발송
 *   mailStatus      오늘 발송 통수·남은 한도 (앱의 한도 표시용, 발송 안 함)
 *   getSheetLatest  sheetId, tabName(선택) → 헤더 + 마지막 5행
 *   appendSheetRow  sheetId, tabName(선택), values[] → 맨 아래 행 추가
 *   listTabs        sheetId → 탭 이름 목록
 *
 * 원칙: 금액·예산·단가는 서버가 만들어 넣지 않습니다. 앱이 보낸 값만 기록합니다.
 */

var CFG = {
  TOKEN: '98m9RIQ2jcyGjqMdoiYY8n25', // 앱에 저장된 실행 토큰
  PIN: '1025',                        // 보조 검증(비서실 접속 비밀번호)
  DAILY_MAIL_CAP: 40,                 // 하루 최대 발송 통수
  SENDER_NAME: '플랜비 비서실',
  TZ: 'Asia/Seoul'
};

function doGet(e) { return handle_(e); }
function doPost(e) { return handle_(e); }

function handle_(e) {
  var out;
  try {
    var p = params_(e);
    verify_(p);
    out = run_(p);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function params_(e) {
  var p = {};
  if (e && e.parameter) {
    for (var k in e.parameter) p[k] = e.parameter[k];
  }
  var raw = e && e.postData && e.postData.contents;
  if (raw) {
    try {
      var j = JSON.parse(raw);
      for (var k2 in j) p[k2] = j[k2];
    } catch (ignore) {
      // form-urlencoded 는 e.parameter 로 이미 들어옵니다.
    }
  }
  return p;
}

function verify_(p) {
  var token = String(p.token || '');
  var pin = String(p.pin || '');
  if (token !== CFG.TOKEN && pin !== CFG.PIN) {
    throw new Error('unauthorized: 토큰이 올바르지 않습니다');
  }
}

function run_(p) {
  switch (String(p.action || '')) {
    case 'ping': return ping_();
    case 'listRecentGmail': return listRecentGmail_(p);
    case 'sendGmail': return sendGmail_(p);
    case 'mailStatus': return mailStatus_();
    case 'getSheetLatest': return getSheetLatest_(p);
    case 'appendSheetRow': return appendSheetRow_(p);
    case 'listTabs': return listTabs_(p);
    default: throw new Error('unknown action: ' + p.action);
  }
}

/* ---------------- ping ---------------- */
function ping_() {
  var u = Session.getEffectiveUser().getEmail();
  return {
    ok: true,
    action: 'ping',
    data: {
      account: u,
      time: Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm:ss'),
      gmail: true,
      sheets: true
    }
  };
}

/* ---------------- 지메일 ---------------- */
function listRecentGmail_(p) {
  var n = parseInt(p.limit, 10) || 5;
  if (n < 1) n = 1;
  if (n > 20) n = 20;
  var threads = GmailApp.getInboxThreads(0, n);
  var items = [];
  for (var i = 0; i < threads.length; i++) {
    var msgs = threads[i].getMessages();
    var m = msgs[msgs.length - 1];
    items.push({
      from: m.getFrom(),
      subject: m.getSubject(),
      date: Utilities.formatDate(m.getDate(), CFG.TZ, 'MM-dd HH:mm'),
      snippet: String(m.getPlainBody() || '').replace(/\s+/g, ' ').slice(0, 120)
    });
  }
  return { ok: true, action: 'listRecentGmail', data: { count: items.length, items: items } };
}

function sendGmail_(p) {
  var to = String(p.to || '').trim();
  var subject = String(p.subject || '').trim() || '(제목 없음)';
  var body = String(p.body || '');
  if (!to || to.indexOf('@') < 0) throw new Error('받는사람 주소가 필요합니다');
  if (!body.trim()) throw new Error('메일 본문이 비어 있습니다');
  guardMailCap_();
  GmailApp.sendEmail(to, subject, body, { name: CFG.SENDER_NAME });
  return {
    ok: true,
    action: 'sendGmail',
    data: {
      to: to,
      subject: subject,
      sentAt: Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm:ss'),
      todayCount: mailCount_()
    }
  };
}

function mailStatus_() {
  var n = mailCount_();
  return {
    ok: true,
    action: 'mailStatus',
    data: {
      date: Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd'),
      todayCount: n,
      cap: CFG.DAILY_MAIL_CAP,
      remaining: Math.max(0, CFG.DAILY_MAIL_CAP - n)
    }
  };
}

function mailKey_() {
  return 'mail_' + Utilities.formatDate(new Date(), CFG.TZ, 'yyyyMMdd');
}
function mailCount_() {
  return Number(PropertiesService.getScriptProperties().getProperty(mailKey_()) || 0);
}
function guardMailCap_() {
  var props = PropertiesService.getScriptProperties();
  var n = mailCount_();
  if (n >= CFG.DAILY_MAIL_CAP) {
    throw new Error('오늘 발송 한도(' + CFG.DAILY_MAIL_CAP + '통)를 넘었습니다');
  }
  props.setProperty(mailKey_(), String(n + 1));
}

/* ---------------- 구글 시트 ---------------- */
function openSheet_(p) {
  var id = String(p.sheetId || '').trim();
  if (!id) throw new Error('sheetId 가 필요합니다');
  return SpreadsheetApp.openById(id);
}

function pickTab_(ss, tabName) {
  var name = String(tabName || '').trim();
  if (!name) return ss.getSheets()[0];
  var sh = ss.getSheetByName(name);
  if (!sh) throw new Error('탭 "' + name + '" 을(를) 찾지 못했습니다');
  return sh;
}

function listTabs_(p) {
  var ss = openSheet_(p);
  var names = ss.getSheets().map(function (s) { return s.getName(); });
  return { ok: true, action: 'listTabs', data: { spreadsheet: ss.getName(), tabs: names } };
}

function getSheetLatest_(p) {
  var ss = openSheet_(p);
  var sh = pickTab_(ss, p.tabName);
  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (!lastRow || !lastCol) {
    return { ok: true, action: 'getSheetLatest', data: { spreadsheet: ss.getName(), tab: sh.getName(), header: [], rows: [], lastRow: 0 } };
  }
  var header = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0];
  var from = Math.max(2, lastRow - 59);
  var picked = [];
  if (lastRow >= 2) {
    var vals = sh.getRange(from, 1, lastRow - from + 1, lastCol).getDisplayValues();
    for (var i = vals.length - 1; i >= 0 && picked.length < 5; i--) {
      var row = vals[i];
      var rest = row.slice(1).join('').replace(/\s/g, '');
      var has = row.length > 1 ? !!rest : !!String(row[0] || '').trim();
      if (has) picked.unshift({ row: from + i, cells: row });
    }
  }
  return {
    ok: true,
    action: 'getSheetLatest',
    data: { spreadsheet: ss.getName(), tab: sh.getName(), header: header, rows: picked, lastRow: lastRow }
  };
}

function appendSheetRow_(p) {
  var ss = openSheet_(p);
  var sh = pickTab_(ss, p.tabName);
  var values = p.values;
  if (typeof values === 'string') {
    try { values = JSON.parse(values); } catch (ignore) { values = values.split(','); }
  }
  if (!values || !values.length) throw new Error('values 배열이 필요합니다');
  if (values.length > 30) throw new Error('한 행에는 30칸까지만 넣을 수 있습니다');
  var clean = [];
  for (var i = 0; i < values.length; i++) clean.push(values[i] == null ? '' : values[i]);
  // appendRow 는 "12/02" 같은 값을 날짜로 바꿔버립니다. setValues 로 글자 그대로 넣습니다.
  var startRow = sh.getLastRow() + 1;
  sh.getRange(startRow, 1, 1, clean.length).setValues([clean]);
  return {
    ok: true,
    action: 'appendSheetRow',
    data: { spreadsheet: ss.getName(), tab: sh.getName(), row: startRow, values: clean }
  };
}
