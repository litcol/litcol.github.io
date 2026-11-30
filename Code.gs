/**
 * 📸 사진 모으기
 * 친구들이 링크로 올린 사진·영상을 "내" 구글 포토 앨범에 원본 그대로 바로 넣는 도구.
 *
 * - 이 스크립트는 구글 시트에 연결(확장 프로그램 → Apps Script)해서 써야 합니다.
 * - 시트의 '행사' 탭이 관리판입니다. 행사 추가·입장 코드·업로드 켜기/끄기를 거기서 합니다.
 * - 설정 순서는 함께 드린 설정 가이드 문서를 따라 주세요.
 */

// ===== 설정값 =====
const SHEET_EVENTS = '행사';
const SHEET_LOG = '업로드 기록';
const SHEET_SETTINGS = '설정';

const CHUNK_SIZE = 16 * 1024 * 1024;                 // 큰 파일을 나눠 보내는 조각 크기 (256KB의 배수)
const MAX_PHOTO_BYTES = 200 * 1024 * 1024;           // 구글 포토 사진 최대 200MB
const MAX_VIDEO_BYTES = 20 * 1024 * 1024 * 1024;     // 구글 포토 영상 최대 20GB
const SESSION_TTL = 6 * 60 * 60;                     // 큰 파일 업로드 세션 유지 시간 (6시간, 최대값)
const EVENTS_CACHE_SEC = 30;                         // 시트 변경이 반영되기까지 최대 시간
const MAX_WRONG_CODE = 30;                           // 10분 안에 코드가 이만큼 틀리면 잠시 잠금
const PHOTOS = 'https://photoslibrary.googleapis.com/v1';

const MIME_BY_EXT = {
  jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', webp: 'image/webp',
  heic: 'image/heic', heif: 'image/heif', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff',
  dng: 'image/x-adobe-dng',
  mp4: 'video/mp4', m4v: 'video/x-m4v', mov: 'video/quicktime', '3gp': 'video/3gpp',
  avi: 'video/x-msvideo', mkv: 'video/x-matroska', wmv: 'video/x-ms-wmv', mpg: 'video/mpeg',
  mpeg: 'video/mpeg', mts: 'video/mp2t', m2ts: 'video/mp2t'
};

// ===== 시트 메뉴 =====
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📸 사진 모으기')
    .addItem('1. 처음 설정하기', 'setup')
    .addItem('2. 구글 포토 연결 테스트 (앨범 미리 만들기)', 'createAlbumsNow')
    .addToUi();
}

/** 관리용 탭(행사 / 업로드 기록 / 설정)을 만듭니다. 여러 번 눌러도 기존 내용은 지우지 않아요. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let settings = ss.getSheetByName(SHEET_SETTINGS);
  if (!settings) {
    settings = ss.insertSheet(SHEET_SETTINGS);
    settings.getRange('A1:B1').setValues([['웹 앱 주소', '']]);
    settings.getRange('A2').setValue('↑ B1 칸에 배포 후 받은 /exec 로 끝나는 주소를 붙여넣으세요.');
    settings.getRange('A1').setFontWeight('bold');
    settings.setColumnWidth(1, 120);
    settings.setColumnWidth(2, 520);
  }

  let ev = ss.getSheetByName(SHEET_EVENTS);
  if (!ev) ev = ss.insertSheet(SHEET_EVENTS, 0);
  if (ev.getLastRow() === 0) {
    ev.getRange('A2:A200').setNumberFormat('@');
    ev.getRange('C2:C200').setNumberFormat('@'); // 0으로 시작하는 코드도 그대로 유지
    ev.getRange(1, 1, 1, 6)
      .setValues([['키 (영문·숫자)', '행사명 = 앨범 이름', '입장 코드', '업로드 허용', '앨범 ID (자동)', '업로드 링크 (자동)']])
      .setFontWeight('bold')
      .setBackground('#e8f0fe');
    ev.getRange(2, 1, 1, 4).setValues([['fukuoka', '후쿠오카 여행', '1234', true]]);
    ev.setFrozenRows(1);
    ev.setColumnWidths(1, 4, 140);
    ev.setColumnWidth(5, 200);
    ev.setColumnWidth(6, 420);
    ev.getRange('F2').setFormula(
      `=ARRAYFORMULA(IF((A2:A="")+('${SHEET_SETTINGS}'!B1=""),"",'${SHEET_SETTINGS}'!B1&"?e="&A2:A))`
    );
  }
  ev.getRange('D2:D200').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

  let log = ss.getSheetByName(SHEET_LOG);
  if (!log) {
    log = ss.insertSheet(SHEET_LOG);
    log.getRange(1, 1, 1, 6).setValues([['시간', '행사', '올린 사람', '파일명', '크기(MB)', '결과']])
      .setFontWeight('bold').setBackground('#e8f0fe');
    log.setFrozenRows(1);
  }

  CacheService.getScriptCache().remove('events');
  ss.setActiveSheet(ev);
  SpreadsheetApp.getUi().alert(
    '설정 완료',
    "'행사' 탭이 관리판이에요.\n예시로 넣은 '후쿠오카 여행' 줄의 입장 코드를 꼭 바꿔 주세요.\n\n다음 단계: 메뉴 → 2. 구글 포토 연결 테스트",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/** 업로드가 켜진 행사의 앨범을 미리 만들어 구글 포토 연결을 확인합니다. */
function createAlbumsNow() {
  const ui = SpreadsheetApp.getUi();
  try {
    const events = readEvents_().filter(e => e.open);
    if (!events.length) {
      ui.alert("업로드 허용에 체크된 행사가 없어요. '행사' 탭을 확인해 주세요.");
      return;
    }
    const lines = events.map(e => `✅ ${e.title || e.key}`);
    events.forEach(e => ensureAlbum_(e));
    ui.alert('구글 포토 연결 성공', '아래 앨범이 구글 포토에 준비됐어요.\n\n' + lines.join('\n'), ui.ButtonSet.OK);
  } catch (err) {
    ui.alert('연결 실패', String(err.message || err), ui.ButtonSet.OK);
  }
}

// ===== 웹 페이지 =====
function doGet(e) {
  const key = String((e && e.parameter && e.parameter.e) || '').trim().toLowerCase();
  let boot = { key: key, title: '', open: false, found: false };
  try {
    const ev = key ? findEvent_(key) : null;
    if (ev) boot = { key: key, title: ev.title || ev.key, open: ev.open, found: true };
  } catch (err) {
    console.error(err);
    boot.error = '설정을 불러오지 못했어요. 잠시 뒤에 다시 열어 주세요.';
  }
  const t = HtmlService.createTemplateFromFile('Index');
  t.bootJson = JSON.stringify(boot).replace(/</g, '\\u003c');
  return t.evaluate()
    .setTitle((boot.title || '사진') + ' · 사진 올리기')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ===== 웹 페이지가 부르는 함수들 =====

/** 업로드 전에 이름·입장 코드를 확인합니다. */
function checkAccess(key, code, name) {
  const ev = verifyAccess_(key, code);
  cleanName_(name);
  return { ok: true, title: ev.title };
}

/** 16MB 이하 파일: 한 번에 올리고 앨범에 추가까지 합니다. */
function uploadSmall(key, code, name, fileName, mimeType, b64) {
  const ev = verifyAccess_(key, code);
  const who = cleanName_(name);
  const mime = normalizeMime_(fileName, mimeType);
  const bytes = Utilities.base64Decode(b64);
  checkSize_(mime, bytes.length);

  const res = UrlFetchApp.fetch(PHOTOS + '/uploads', {
    method: 'post',
    contentType: 'application/octet-stream',
    payload: bytes,
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Goog-Upload-Content-Type': mime,
      'X-Goog-Upload-Protocol': 'raw'
    },
    muteHttpExceptions: true
  });
  assertOk_(res);
  createMediaItem_(ev, who, fileName, res.getContentText(), bytes.length);
  return { ok: true };
}

/** 큰 파일: 업로드 세션을 시작합니다. */
function startUpload(key, code, name, fileName, mimeType, size) {
  const ev = verifyAccess_(key, code);
  const who = cleanName_(name);
  const mime = normalizeMime_(fileName, mimeType);
  size = Number(size);
  checkSize_(mime, size);

  const res = UrlFetchApp.fetch(PHOTOS + '/uploads', {
    method: 'post',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Goog-Upload-Command': 'start',
      'X-Goog-Upload-Content-Type': mime,
      'X-Goog-Upload-Protocol': 'resumable',
      'X-Goog-Upload-Raw-Size': String(size)
    },
    muteHttpExceptions: true
  });
  assertOk_(res);
  const url = header_(res, 'X-Goog-Upload-URL');
  if (!url) throw new Error('구글 포토가 업로드 주소를 주지 않았어요. 다시 시도해 주세요.');
  const granularity = Number(header_(res, 'X-Goog-Upload-Chunk-Granularity')) || 262144;
  const chunkSize = Math.max(granularity, Math.floor(CHUNK_SIZE / granularity) * granularity);

  const id = Utilities.getUuid();
  putSession_(id, { url: url, key: ev.key, who: who, fileName: String(fileName), size: size });
  return { id: id, chunkSize: chunkSize };
}

/** 큰 파일: 조각 하나를 구글 포토로 보냅니다. */
function uploadChunk(id, offset, b64, isLast) {
  const s = getSession_(id);
  if (s.token) return { nextOffset: s.size, finalized: true }; // 이미 끝난 업로드
  const bytes = Utilities.base64Decode(b64);
  const res = UrlFetchApp.fetch(s.url, {
    method: 'post',
    contentType: 'application/octet-stream',
    payload: bytes,
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Goog-Upload-Command': isLast ? 'upload, finalize' : 'upload',
      'X-Goog-Upload-Offset': String(offset)
    },
    muteHttpExceptions: true
  });
  assertOk_(res);
  if (isLast) {
    s.token = res.getContentText();
    putSession_(id, s);
    return { nextOffset: s.size, finalized: true };
  }
  return { nextOffset: Number(offset) + bytes.length };
}

/** 큰 파일: 연결이 끊겼을 때 구글 포토가 실제로 몇 바이트를 받았는지 확인합니다. */
function queryUpload(id) {
  const s = getSession_(id);
  if (s.token) return { status: 'final', received: s.size, hasToken: true };
  const res = UrlFetchApp.fetch(s.url, {
    method: 'post',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Goog-Upload-Command': 'query'
    },
    muteHttpExceptions: true
  });
  assertOk_(res);
  return {
    status: String(header_(res, 'X-Goog-Upload-Status') || ''),
    received: Number(header_(res, 'X-Goog-Upload-Size-Received') || 0),
    hasToken: false
  };
}

/** 큰 파일: 다 올라간 파일을 앨범에 추가합니다. */
function finishUpload(id) {
  const s = getSession_(id);
  if (s.done) return { ok: true }; // 응답만 늦게 온 재시도
  if (!s.token) throw new Error('업로드가 아직 끝나지 않았어요.');
  const ev = findEvent_(s.key);
  if (!ev) throw new Error('없는 행사예요. 링크를 다시 확인해 주세요.');
  if (!ev.albumId) ev.albumId = ensureAlbum_(ev);
  createMediaItem_(ev, s.who, s.fileName, s.token, s.size);
  s.done = true;
  putSession_(id, s);
  return { ok: true };
}

// ===== 내부 함수 =====

function readEvents_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_EVENTS);
  if (!sh) throw new Error("관리 시트가 아직 없어요. 메뉴 → '처음 설정하기'를 먼저 눌러 주세요.");
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 5).getValues()
    .map((r, i) => ({
      row: i + 2,
      key: String(r[0]).trim().toLowerCase(),
      title: String(r[1]).trim(),
      code: String(r[2]).trim(),
      open: r[3] === true,
      albumId: String(r[4]).trim()
    }))
    .filter(e => e.key);
}

function getEvents_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('events');
  if (hit) return JSON.parse(hit);
  const events = readEvents_();
  cache.put('events', JSON.stringify(events), EVENTS_CACHE_SEC);
  return events;
}

function findEvent_(key) {
  key = String(key || '').trim().toLowerCase();
  return getEvents_().find(e => e.key === key) || null;
}

function verifyAccess_(key, code) {
  const ev = findEvent_(key);
  if (!ev) throw new Error('없는 행사예요. 링크를 다시 확인해 주세요.');
  if (!ev.open) throw new Error('지금은 이 행사의 업로드가 닫혀 있어요.');
  if (!ev.code) throw new Error('이 행사에 입장 코드가 설정되지 않았어요. 관리자에게 알려 주세요.');

  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + ev.key;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_WRONG_CODE) throw new Error('입장 코드가 너무 많이 틀렸어요. 10분 뒤에 다시 해 주세요.');
  if (String(code || '').trim() !== ev.code) {
    cache.put(failKey, String(fails + 1), 600);
    throw new Error('입장 코드가 맞지 않아요.');
  }
  if (!ev.albumId) ev.albumId = ensureAlbum_(ev);
  return ev;
}

/** 행사 앨범이 없으면 만들고 시트에 앨범 ID를 적습니다. 동시에 여러 명이 올려도 앨범은 하나만 생겨요. */
function ensureAlbum_(ev) {
  if (ev.albumId) return ev.albumId;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const fresh = readEvents_().find(e => e.key === ev.key);
    if (!fresh) throw new Error('없는 행사예요.');
    if (fresh.albumId) return fresh.albumId;
    const album = photosJson_('/albums', { album: { title: fresh.title || fresh.key } });
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_EVENTS)
      .getRange(fresh.row, 5).setValue(album.id);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('events');
    return album.id;
  } finally {
    lock.releaseLock();
  }
}

function createMediaItem_(ev, who, fileName, uploadToken, size) {
  let result;
  try {
    result = photosJson_('/mediaItems:batchCreate', {
      albumId: ev.albumId,
      newMediaItems: [{
        description: '올린 사람: ' + who,
        simpleMediaItem: { uploadToken: uploadToken, fileName: String(fileName) }
      }]
    });
  } catch (err) {
    log_(ev, who, fileName, size, '실패: ' + err.message);
    throw err;
  }
  const r = (result.newMediaItemResults || [])[0];
  if (!r || !r.mediaItem) {
    const msg = (r && r.status && r.status.message) || '알 수 없는 오류';
    log_(ev, who, fileName, size, '실패: ' + msg);
    throw new Error('구글 포토에 추가하지 못했어요: ' + msg);
  }
  log_(ev, who, fileName, size, '완료');
}

function photosJson_(path, body) {
  const res = UrlFetchApp.fetch(PHOTOS + path, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  assertOk_(res);
  const text = res.getContentText();
  return text ? JSON.parse(text) : {};
}

function assertOk_(res) {
  const code = res.getResponseCode();
  if (code >= 200 && code < 300) return;
  const text = String(res.getContentText() || '');
  console.error('Photos API 오류', code, text.slice(0, 2000));
  if (code === 429) throw new Error('구글 포토 하루 한도에 걸렸어요. 내일 다시 시도해 주세요.');
  if (code === 401) throw new Error('관리자 계정 승인이 만료됐어요. 관리자에게 알려 주세요.');
  if (code === 403) throw new Error('구글 포토 권한 오류예요. Photos Library API가 켜져 있는지 관리자가 확인해 주세요.');
  if (/album/i.test(text)) {
    throw new Error("앨범을 찾을 수 없어요. 앨범을 지웠다면 관리자가 '행사' 탭의 앨범 ID 칸을 비워 주세요.");
  }
  throw new Error('구글 포토 오류 (' + code + '). 잠시 뒤 다시 시도해 주세요.');
}

function header_(res, name) {
  const headers = res.getAllHeaders();
  const want = name.toLowerCase();
  for (const k in headers) {
    if (k.toLowerCase() === want) {
      const v = headers[k];
      return Array.isArray(v) ? v[0] : v;
    }
  }
  return null;
}

function putSession_(id, s) {
  CacheService.getScriptCache().put('sess_' + id, JSON.stringify(s), SESSION_TTL);
}

function getSession_(id) {
  const raw = CacheService.getScriptCache().get('sess_' + String(id));
  if (!raw) throw new Error('업로드 세션이 만료됐어요. 이 파일을 처음부터 다시 올려 주세요.');
  return JSON.parse(raw);
}

function cleanName_(name) {
  const n = String(name || '').replace(/[\u0000-\u001f\u007f]/g, '').trim().slice(0, 30);
  if (!n) throw new Error('이름을 입력해 주세요.');
  return n;
}

function normalizeMime_(fileName, mimeType) {
  const m = String(mimeType || '').toLowerCase();
  if (/^(image|video)\//.test(m)) return m;
  const ext = String(fileName || '').split('.').pop().toLowerCase();
  if (MIME_BY_EXT[ext]) return MIME_BY_EXT[ext];
  throw new Error('사진이나 영상 파일만 올릴 수 있어요.');
}

function checkSize_(mime, size) {
  if (!(size > 0)) throw new Error('빈 파일이에요.');
  if (mime.indexOf('image/') === 0 && size > MAX_PHOTO_BYTES) throw new Error('사진은 200MB까지 올릴 수 있어요.');
  if (mime.indexOf('video/') === 0 && size > MAX_VIDEO_BYTES) throw new Error('영상은 20GB까지 올릴 수 있어요.');
}

/** 시트에 '='로 시작하는 글자가 수식으로 들어가지 않게 막습니다. */
function safeCell_(v) {
  const s = String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function log_(ev, who, fileName, size, result) {
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
    if (!sh) return;
    sh.appendRow([
      new Date(),
      safeCell_(ev.title || ev.key),
      safeCell_(who),
      safeCell_(fileName),
      Math.round(Number(size) / 1048576 * 10) / 10,
      safeCell_(String(result).slice(0, 300))
    ]);
  } catch (err) {
    console.warn('기록 실패', err);
  }
}
