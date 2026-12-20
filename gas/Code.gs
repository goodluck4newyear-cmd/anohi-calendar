/**
 * あの日カレンダー：Googleカレンダー中継用 Apps Script
 *
 * 使い方は README.md の「Googleカレンダーとつなぐ」を参照。
 * このスクリプトは「自分として実行」で公開し、アプリからの依頼を受けて
 * あなたのGoogleカレンダーを読み書きします。
 * 公開URLを知っている人だけが使えるので、URLは人に教えないでください。
 */

function doPost(e) {
  let result;
  try {
    const req = JSON.parse(e.postData.contents);
    result = handle_(req);
  } catch (err) {
    const msg = String(err && err.message || err);
    // 送り直しても通らないもの（予定が消えている等）は permanent をつけて返す
    result = { error: msg, permanent: /not found|unknown action/.test(msg) };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

// ブラウザでURLを開いたときの動作確認用
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'anohi-calendar' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function handle_(req) {
  switch (req.action) {
    case 'calendars': return listCalendars_();
    case 'events': return listEvents_(req);
    case 'create': return once_(req.opId, () => createEvent_(req));
    case 'update': return once_(req.opId, () => updateEvent_(req));
    case 'delete': return once_(req.opId, () => deleteEvent_(req));
    default: throw new Error('unknown action');
  }
}

// 通信が途中で切れて同じ依頼が再送されても、二重に登録しない
function once_(opId, fn) {
  if (!opId) return fn();
  const cache = CacheService.getScriptCache();
  const key = 'op:' + opId;
  const done = cache.get(key);
  if (done) return JSON.parse(done);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const again = cache.get(key);
    if (again) return JSON.parse(again);
    const res = fn();
    cache.put(key, JSON.stringify(res), 21600); // 6時間おぼえておく
    return res;
  } finally {
    lock.releaseLock();
  }
}

function listCalendars_() {
  const primaryId = CalendarApp.getDefaultCalendar().getId();
  const calendars = CalendarApp.getAllCalendars().map(c => ({
    id: c.getId(),
    name: c.getName(),
    color: c.getColor(),
    hidden: c.isHidden(),
    writable: c.isOwnedByMe(),
    primary: c.getId() === primaryId,
  }));
  return { calendars };
}

function listEvents_(req) {
  const from = new Date(req.from), to = new Date(req.to);
  const tz = Session.getScriptTimeZone();
  const events = [];
  (req.calendarIds || []).forEach(id => {
    const cal = CalendarApp.getCalendarById(id);
    if (!cal) return;
    cal.getEvents(from, to).forEach(ev => {
      const allDay = ev.isAllDayEvent();
      const item = {
        calendarId: id,
        id: ev.getId(),
        title: ev.getTitle(),
        description: ev.getDescription(),
        location: ev.getLocation(),
        allDay,
      };
      if (allDay) {
        item.startDate = Utilities.formatDate(ev.getAllDayStartDate(), tz, 'yyyy-MM-dd');
        item.endDate = Utilities.formatDate(ev.getAllDayEndDate(), tz, 'yyyy-MM-dd');
      } else {
        item.start = ev.getStartTime().getTime();
        item.end = ev.getEndTime().getTime();
      }
      events.push(item);
    });
  });
  return { events };
}

function writableCalendar_(id) {
  const cal = CalendarApp.getCalendarById(id);
  if (!cal) throw new Error('calendar not found');
  return cal;
}

function ymdToDate_(s) {
  return Utilities.parseDate(s, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function createEvent_(req) {
  const cal = writableCalendar_(req.calendarId);
  const opts = { description: req.description || '' };
  let ev;
  if (req.allDay) {
    ev = cal.createAllDayEvent(req.title, ymdToDate_(req.date), ymdToDate_(req.endDate), opts);
  } else {
    ev = cal.createEvent(req.title, new Date(req.start), new Date(req.end), opts);
  }
  return { ok: true, id: ev.getId() };
}

// 繰り返し予定でも、その日の1回分だけを見つける
function findEvent_(req) {
  const cal = writableCalendar_(req.calendarId);
  const tz = Session.getScriptTimeZone();
  const t = Number(req.origStart);
  // 終日予定は日付（origDate）で、時間のある予定は開始時刻で照合する
  const list = cal.getEvents(new Date(t - 36 * 3600 * 1000), new Date(t + 36 * 3600 * 1000));
  const ev = list.find(x => x.getId() === req.id && (x.isAllDayEvent()
    ? Utilities.formatDate(x.getAllDayStartDate(), tz, 'yyyy-MM-dd') === req.origDate
    : x.getStartTime().getTime() === t));
  if (!ev) throw new Error('event not found');
  return ev;
}

function updateEvent_(req) {
  const ev = findEvent_(req);
  ev.setTitle(req.title);
  ev.setDescription(req.description || '');
  if (req.allDay) ev.setAllDayDates(ymdToDate_(req.date), ymdToDate_(req.endDate));
  else ev.setTime(new Date(req.start), new Date(req.end));
  return { ok: true };
}

function deleteEvent_(req) {
  try {
    findEvent_(req).deleteEvent();
  } catch (err) {
    if (String(err.message) === 'event not found') return { ok: true, already: true }; // もう消えている
    throw err;
  }
  return { ok: true };
}
