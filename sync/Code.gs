/**
 * 2028 임용 폰 플래너 ↔ Google Drive ↔ Gemini 양방향 동기화 API
 * 계정: ehqltkfkd@gmail.com
 * 저장 파일: 04. 통합 학습기록 / planner_sync_state.json  (폴더 ID 115iKq0aEgl03lGQCH9DTLEixffKE9C9W)
 *
 * doGet?token=...            : 최신 상태 JSON 반환 (apiVersion 으로 배포 버전 확인 가능)
 * doPost (text/plain 본문)   : { token, device, payload } 를 기존 기록과 안전하게 병합 저장
 *   - 병합은 덧셈·최댓값·완료보존 방식만 사용하며, 어떤 경우에도 폰 기록을 지우지 않는다.
 *   - 2026-12-06b: rolledOverTo·carriedFrom·origId·closedReason(중복·완료 정리 표시)을 버리지 않고 보존한다.
 */
var API_SECRET = '679eb543b6a807e1dd748e22cfee2dd0acee0e05cb844ff2';
var API_VERSION = '2026-12-06b';
var FOLDER_ID = '115iKq0aEgl03lGQCH9DTLEixffKE9C9W';
var FILE_NAME = 'planner_sync_state.json';
var SCHEMA_VERSION = 1;
var OWNER_EMAIL = 'ehqltkfkd@gmail.com';
var LOG_LIMIT = 30;

/* ── HTTP ───────────────────────────────────────────────────────────── */

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (!isTokenOk_(p.token)) return out_({ ok: false, error: 'unauthorized' });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return out_({ ok: false, error: 'busy' });
  try {
    var state = readState_();
    if (p.ping === '1') {
      return out_({
        ok: true, pong: nowIso_(), apiVersion: API_VERSION,
        updatedAt: state.updatedAt || null,
        days: Object.keys(state.days || {}).length,
        cards: (state.cards || []).length
      });
    }
    return out_({ ok: true, apiVersion: API_VERSION, state: state });
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return out_({ ok: false, error: 'busy' });
  try {
    var body = {};
    try {
      body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    } catch (err) {
      return out_({ ok: false, error: 'bad_json' });
    }
    var token = body.token || (e && e.parameter && e.parameter.token);
    if (!isTokenOk_(token)) return out_({ ok: false, error: 'unauthorized' });
    var payload = body.payload || body.state || null;
    if (!payload || typeof payload !== 'object') return out_({ ok: false, error: 'no_payload' });
    payload.device = body.device || payload.device || 'phone-planner';
    var state = readState_();
    var merged = mergeState_(state, payload);
    writeState_(merged);
    return out_({
      ok: true, updatedAt: merged.updatedAt,
      days: Object.keys(merged.days || {}).length,
      cards: (merged.cards || []).length,
      summary: merged.summary
    });
  } finally {
    lock.releaseLock();
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function isTokenOk_(t) {
  return !!t && String(t) === API_SECRET;
}

/* ── 저장소 ─────────────────────────────────────────────────────────── */

function emptyState_() {
  return {
    schemaVersion: SCHEMA_VERSION, owner: OWNER_EMAIL, updatedAt: null,
    examDate: null, scheduleVersion: null, deviceUpdatedAt: null,
    days: {}, cards: [], devices: {}, syncLog: []
  };
}

function findFile_() {
  var it = DriveApp.getFolderById(FOLDER_ID).getFilesByName(FILE_NAME);
  while (it.hasNext()) {
    var f = it.next();
    if (!f.isTrashed()) return f;
  }
  return null;
}

function readState_() {
  var f = findFile_();
  if (!f) return emptyState_();
  try {
    var s = JSON.parse(f.getBlob().getDataAsString('UTF-8'));
    if (!s || typeof s !== 'object') return emptyState_();
    if (!s.days || typeof s.days !== 'object') s.days = {};
    if (!Array.isArray(s.cards)) s.cards = [];
    return s;
  } catch (err) {
    return emptyState_();
  }
}

function writeState_(state) {
  state.schemaVersion = SCHEMA_VERSION;
  state.owner = OWNER_EMAIL;
  state.summary = summarize_(state);
  var txt = JSON.stringify(state, null, 2);
  var f = findFile_();
  if (f) {
    f.setContent(txt);
  } else {
    DriveApp.getFolderById(FOLDER_ID)
      .createFile(Utilities.newBlob(txt, 'application/json', FILE_NAME));
  }
}

/* ── 병합 (기존 기록 보호) ───────────────────────────────────────────── */

function mergeState_(server, inc) {
  var out = server && typeof server === 'object' ? server : emptyState_();
  if (!out.days || typeof out.days !== 'object') out.days = {};
  if (!Array.isArray(out.cards)) out.cards = [];
  var incDays = (inc.days && typeof inc.days === 'object') ? inc.days : {};
  var incCards = Array.isArray(inc.cards) ? inc.cards : [];
  var dayKeys = Object.keys(incDays);
  var deviceAt = inc.deviceUpdatedAt || nowIso_();
  var device = String(inc.device || 'phone-planner');

  // 빈 요청·오류 요청은 아무것도 바꾸지 않는다.
  if (dayKeys.length === 0 && incCards.length === 0) {
    return out;
  }

  dayKeys.forEach(function (d) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return;
    var s = incDays[d];
    if (!s || typeof s !== 'object') return;
    var sec = (s.seconds && typeof s.seconds === 'object') ? s.seconds : {};
    var srcAt = s.updatedAt || deviceAt;
    var base = out.days[d];

    if (!base) {
      out.days[d] = {
        mode: s.mode || 'A',
        seconds: { edu: num_(sec.edu), medt: num_(sec.medt), math: num_(sec.math) },
        totalSeconds: num_(sec.edu) + num_(sec.medt) + num_(sec.math),
        order: s.order || '',
        topics: (s.topics && typeof s.topics === 'object') ? s.topics : {},
        checklist: normCheck_(s.checklist),
        // 2026-12-04c: 10분 타임테이블·컨디션·한 줄 회고
        timeBlocks: normBlocks_(s.timeBlocks),
        mood: String(s.mood || ''),
        memo: String(s.memo || ''),
        updatedAt: srcAt
      };
      finishDay_(out.days[d]);
      return;
    }

    // 학습 시간: 더 큰 누적값만 반영(감소·덮어쓰기 없음)
    if (!base.seconds || typeof base.seconds !== 'object') base.seconds = { edu: 0, medt: 0, math: 0 };
    base.seconds.edu = Math.max(num_(base.seconds.edu), num_(sec.edu));
    base.seconds.medt = Math.max(num_(base.seconds.medt), num_(sec.medt));
    base.seconds.math = Math.max(num_(base.seconds.math), num_(sec.math));

    // 일정·주제: 더 최신 폰 기록이 있으면 그 값을 쓴다.
    var srcNewer = ts_(srcAt) > ts_(base.updatedAt);
    if (srcNewer) {
      if (s.mode) base.mode = s.mode;
      if (s.order) base.order = s.order;
      if (s.topics && typeof s.topics === 'object' && Object.keys(s.topics).length) base.topics = s.topics;
    }
    // 체크리스트: 항목 합집합 + 완료 상태 보존(OR)
    base.checklist = mergeChecklist_(base.checklist, s.checklist);
    // 10분 타임테이블: 기존에 칠한 칸을 지우지 않는 합집합 병합(색이 있는 칸만 반영)
    if (s.timeBlocks && typeof s.timeBlocks === 'object') {
      if (!base.timeBlocks || typeof base.timeBlocks !== 'object') base.timeBlocks = {};
      var incBlocks = normBlocks_(s.timeBlocks);
      Object.keys(incBlocks).forEach(function (k) { base.timeBlocks[k] = incBlocks[k]; });
    }
    // 컨디션·한 줄 회고: 더 최신 날짜 기록이 있으면 그 값을 쓴다.
    if (srcNewer) {
      if (typeof s.mood === 'string') base.mood = s.mood;
      if (typeof s.memo === 'string') base.memo = s.memo;
    }
    base.updatedAt = srcNewer ? srcAt : (base.updatedAt || srcAt);
    finishDay_(base);
  });

  if (incCards.length) {
    out.cards = mergeCards_(out.cards, incCards, deviceAt);
  }

  if (inc.examDate) out.examDate = inc.examDate;
  if (inc.scheduleVersion) out.scheduleVersion = inc.scheduleVersion;
  if (ts_(deviceAt) > ts_(out.deviceUpdatedAt)) out.deviceUpdatedAt = deviceAt;
  out.updatedAt = nowIso_();

  if (!out.devices || typeof out.devices !== 'object') out.devices = {};
  out.devices[device] = {
    lastSeen: nowIso_(),
    days: dayKeys.length,
    cards: incCards.length
  };
  if (!Array.isArray(out.syncLog)) out.syncLog = [];
  out.syncLog.unshift({ at: nowIso_(), device: device, days: dayKeys.length, cards: incCards.length });
  out.syncLog = out.syncLog.slice(0, LOG_LIMIT);

  return out;
}

function finishDay_(day) {
  var s = day.seconds || {};
  day.totalSeconds = num_(s.edu) + num_(s.medt) + num_(s.math);
  var list = Array.isArray(day.checklist) ? day.checklist : [];
  // 2026-12-06a: 다른 날짜로 이월한 항목(rolledOverTo)은 그날 진도에서 빼고 센다(중복 카운트 방지).
  // 2026-12-06b: 중복·완료·매일 카드 루틴으로 정리한 항목(closedReason)도 같은 방식으로 뺀다.
  var live = list.filter(function (c) { return c && !c.rolledOverTo && !c.closedReason; });
  day.checklistTotal = live.length;
  day.checklistDone = live.filter(function (c) { return c && c.done; }).length;
  day.checklistCarriedIn = live.filter(function (c) { return c && c.carriedFrom; }).length;
  day.checklistRolledOut = list.filter(function (c) { return c && c.rolledOverTo; }).length;
  day.checklistClosed = list.filter(function (c) { return c && !c.rolledOverTo && !!c.closedReason; }).length;
}

// 10분 타임테이블 색칠: "HH_M" 키에 math/medt/edu 색만 허용한다.
function normBlocks_(blocks) {
  var out = {};
  if (!blocks || typeof blocks !== 'object') return out;
  Object.keys(blocks).forEach(function (k) {
    if (!/^([01]\d|2[0-3])_[0-5]$/.test(k)) return;
    var v = String(blocks[k] || '');
    if (v === 'math' || v === 'medt' || v === 'edu') out[k] = v;
  });
  return out;
}

function normCheck_(list) {
  if (!Array.isArray(list)) return [];
  var out = [];
  list.forEach(function (it) {
    if (!it) return;
    if (typeof it === 'string') {
      var t0 = String(it).replace(/\s+/g, ' ').trim();
      if (t0) out.push({ text: t0, done: false });
      return;
    }
    var t = String(it.text || '').replace(/\s+/g, ' ').trim();
    if (!t) return;
    var o = { text: t, done: !!it.done };
    appendChkMeta_(o, it);
    out.push(o);
  });
  return out;
}

// 2026-12-06a: 체크리스트 항목의 과목·일정·자동 이월 표시를 버리지 않고 보존한다(덧셈만).
function appendChkMeta_(dst, src) {
  if (!dst || !src) return dst;
  if (!dst.sub && src.sub) dst.sub = String(src.sub);
  if (src.sched) dst.sched = true;
  if (src.moved) dst.moved = true;
  if (!dst.carriedFrom && src.carriedFrom) dst.carriedFrom = String(src.carriedFrom);
  if (!dst.origId && src.origId) dst.origId = String(src.origId);
  if (!dst.rolledOverTo && src.rolledOverTo) dst.rolledOverTo = String(src.rolledOverTo);
  if (!dst.closedReason && src.closedReason) dst.closedReason = String(src.closedReason);  // 2026-12-06b: 정리 표시 보존
  return dst;
}

function mergeChecklist_(dstList, srcList) {
  var dst = normCheck_(dstList);
  var src = normCheck_(srcList);
  if (!dst.length) return src;
  if (!src.length) return dst;
  var byText = {};
  dst.forEach(function (it) { byText[it.text] = it; });
  var out = [];
  var seen = {};
  src.forEach(function (it) {
    var o = { text: it.text, done: !!(byText[it.text] && byText[it.text].done) || !!it.done };
    appendChkMeta_(o, it);                                 // 1) 폰의 최신 이월 상태 우선
    if (byText[it.text]) appendChkMeta_(o, byText[it.text]); // 2) 폰이 아직 모르는 이월 표시도 보존
    out.push(o);
    seen[it.text] = true;
  });
  dst.forEach(function (it) {
    if (seen[it.text]) return;
    if (it.done) out.push(it); // 사라진 항목이라도 완료·이월 표시는 보존
  });
  return out;
}

function cleanCard_(c) {
  return {
    id: String(c.id),
    sub: c.sub || '', unit: c.unit || '', level: c.level || '',
    q: c.q || '', a: c.a || '',
    sourceDate: c.sourceDate || '', scheduledDate: c.scheduledDate || '',
    nextReview: c.nextReview || '', streak: num_(c.streak), lapses: num_(c.lapses),
    totalReviews: num_(c.totalReviews), fullRecalls: num_(c.fullRecalls),
    updatedAt: c.updatedAt || ''
  };
}

function mergeCards_(dstCards, srcCards, deviceAt) {
  var map = {}, order = [];
  (dstCards || []).forEach(function (c) {
    if (!c || !c.id) return;
    if (!map[c.id]) { map[c.id] = c; order.push(c.id); }
  });
  (srcCards || []).forEach(function (c) {
    if (!c || !c.id) return;
    var id = String(c.id);
    var cur = map[id];
    if (!cur) {
      var fresh = cleanCard_(c);
      if (!fresh.updatedAt) fresh.updatedAt = deviceAt;
      map[id] = fresh; order.push(id);
      return;
    }
    ['totalReviews', 'fullRecalls'].forEach(function (k) {
      cur[k] = Math.max(num_(cur[k]), num_(c[k]));
    });
    var curRev = num_(cur.totalReviews), srcRev = num_(c.totalReviews);
    var takeSrc = srcRev > curRev || (srcRev === curRev && ts_(c.updatedAt) > ts_(cur.updatedAt));
    if (takeSrc) {
      if (c.nextReview) cur.nextReview = c.nextReview;
      cur.streak = num_(c.streak);
      cur.lapses = num_(c.lapses);
      cur.updatedAt = c.updatedAt || deviceAt;
    } else {
      cur.streak = Math.max(num_(cur.streak), num_(c.streak));
      cur.lapses = Math.max(num_(cur.lapses), num_(c.lapses));
    }
    ['sub', 'unit', 'level', 'q', 'a', 'sourceDate', 'scheduledDate'].forEach(function (k) {
      if (c[k] && !cur[k]) cur[k] = c[k];
    });
  });
  return order.map(function (id) { return map[id]; });
}

function summarize_(state) {
  var te = 0, tm = 0, ta = 0;
  var days = state.days || {};
  Object.keys(days).forEach(function (d) {
    var s = days[d].seconds || {};
    te += num_(s.edu); tm += num_(s.medt); ta += num_(s.math);
  });
  var cards = state.cards || [];
  return {
    totalSeconds: te + tm + ta,
    totalMinutes: Math.round((te + tm + ta) / 60),
    bySubject: { edu: te, medt: tm, math: ta },
    dayCount: Object.keys(days).length,
    cardCount: cards.length,
    cardsReviewed: cards.filter(function (c) { return num_(c.totalReviews) > 0; }).length
  };
}

/* ── 유틸 ───────────────────────────────────────────────────────────── */

function num_(v) {
  var n = Number(v);
  return isFinite(n) && n > 0 ? n : 0;
}

function ts_(v) {
  if (!v) return 0;
  var t = new Date(v).getTime();
  return isFinite(t) ? t : 0;
}

function nowIso_() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', "yyyy-MM-dd'T'HH:mm:ssXXX");
}
