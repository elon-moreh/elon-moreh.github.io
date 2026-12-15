/**
 * אלון מורה – לוח הישוב
 * שרת הנתונים: גיליון גוגל + תיקייה בדרייב
 *
 * הוראות קצרות:
 * 1. בשורה ADMIN_CODE למטה, מחליפים את 0000 בקוד אישי למנהל (מספרים בלבד, לפחות 6 ספרות).
 * 2. שומרים (Ctrl+S), בוחרים בפונקציה setup בתפריט העליון ולוחצים "הפעלה" (Run). מאשרים את ההרשאות.
 * 3. פריסה (Deploy) ← פריסה חדשה ← אפליקציית אינטרנט:
 *    "הפעלה בתור": אני.  "למי יש גישה": כל אחד.
 * 4. מעתיקים את כתובת אפליקציית האינטרנט ושולחים אותה.
 */

const ADMIN_NAME = 'מנהל האתר';
const ADMIN_CODE = '0000';   // ← להחליף בקוד אישי לפני שמפעילים את setup
const ALPHON_CODE = '156';

/* ---------------- מפתחות הנתונים ---------------- */
const PUBLIC_KEYS = ['settings', 'shuls', 'rtTable', 'lessons', 'gemachim', 'yad', 'emergency', 'mikvaot', 'minyanim', 'talmud', 'businesses'];
const PRIVATE_KEYS = ['people', 'users', 'secret'];

/* ---------------- הקמה ראשונית ---------------- */
function setup() {
  if (!ADMIN_CODE || ADMIN_CODE === '0000') throw new Error('יש להחליף את ADMIN_CODE בקוד אישי לפני ההפעלה');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('data');
  if (!sh) { sh = ss.insertSheet('data'); sh.getRange(1, 1, 1, 3).setValues([['מפתח', 'נתונים (JSON)', 'עודכן']]); sh.setFrozenRows(1); }
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FOLDER_ID')) {
    const f = DriveApp.createFolder('אלון מורה – שיעורים');
    props.setProperty('FOLDER_ID', f.getId());
  }
  const seed = seedData_();
  for (const k of Object.keys(seed)) if (read_(k) === null) write_(k, seed[k]);
  recSheet_();
  bump_();
  Logger.log('ההקמה הושלמה. תיקיית השיעורים: ' + DriveApp.getFolderById(props.getProperty('FOLDER_ID')).getUrl());
}

/* ---------------- קריאה וכתיבה בגיליון ---------------- */
function sheet_() { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName('data'); }
function rowOf_(k) {
  const sh = sheet_(), last = sh.getLastRow();
  if (last < 2) return -1;
  const keys = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) if (keys[i][0] === k) return i + 2;
  return -1;
}
/* קריאה וכתיבה – נתונים גדולים מתחלקים לכמה שורות (מפתח#1, מפתח#2...) */
function rawRead_(k) { const r = rowOf_(k); return r < 0 ? null : String(sheet_().getRange(r, 2).getValue()); }
function rawWrite_(k, txt) {
  const sh = sheet_(); let r = rowOf_(k);
  if (r < 0) { r = sh.getLastRow() + 1; sh.getRange(r, 1).setValue(k); }
  sh.getRange(r, 2).setNumberFormat('@');
  sh.getRange(r, 2, 1, 2).setValues([[txt, new Date()]]);
}
function read_(k) {
  const v = rawRead_(k); if (v === null || v === '') return null;
  let o; try { o = JSON.parse(v); } catch (e) { return null; }
  if (o && o.__chunks) { let s = ''; for (let i = 1; i <= o.__chunks; i++) s += rawRead_(k + '#' + i) || ''; try { return JSON.parse(s); } catch (e) { return null; } }
  return o;
}
function write_(k, val) {
  const json = JSON.stringify(val), CH = 40000, parts = [];
  for (let i = 0; i < json.length; i += CH) parts.push(json.slice(i, i + CH));
  if (parts.length <= 1) rawWrite_(k, json);
  else { parts.forEach((p, i) => rawWrite_(k + '#' + (i + 1), p)); rawWrite_(k, JSON.stringify({__chunks: parts.length})); }
  for (let i = Math.max(parts.length, 1) + (parts.length <= 1 ? 0 : 1); i < 50; i++) { const r = rowOf_(k + '#' + i); if (r < 0) break; sheet_().getRange(r, 2).setValue(''); }
}
/* שיעורים מוקלטים – שורה לכל שיעור בגיליון recs, כדי שלא תהיה מגבלת גודל */
function recSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('recs');
  if (!sh) { sh = ss.insertSheet('recs'); sh.getRange(1, 1, 1, 2).setValues([['מזהה', 'נתונים (JSON)']]); sh.setFrozenRows(1); }
  return sh;
}
function readRecs_() {
  const sh = recSheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 2, last - 1, 1).getValues().map(r => { try { return JSON.parse(r[0]); } catch (e) { return null; } }).filter(Boolean);
}
function recRow_(id) {
  const sh = recSheet_(), last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return -1;
}
function saveRec_(item) {
  const sh = recSheet_(); let r = recRow_(item.id);
  if (r < 0) r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, 2).setValues([[item.id, JSON.stringify(item)]]);
}
function delRec_(id) { const r = recRow_(id); if (r > 0) recSheet_().deleteRow(r); }

function bump_() { PropertiesService.getScriptProperties().setProperty('VER', String(Date.now())); }
function ver_() { return PropertiesService.getScriptProperties().getProperty('VER') || '0'; }

/* ---------------- תשובות ---------------- */
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* GET: כל הנתונים הציבוריים (לכולם, בלי קוד) */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.v && p.v === ver_()) return out_({ok: true, same: true, ver: ver_()});
  const data = {};
  for (const k of PUBLIC_KEYS) data[k] = read_(k);
  data.recs = readRecs_();
  return out_({ok: true, ver: ver_(), data: data});
}

/* POST: פעולות שדורשות קוד */
function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out_({ok: false, err: 'בקשה לא תקינה'}); }
  // הגבלת ניסיונות: אחרי 30 קודים שגויים ב-10 דקות, נחסם לעשר דקות (נגד ניחוש קודים)
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('code-fails') || 0);
  if (fails >= 30) return out_({ok: false, err: 'יותר מדי ניסיונות עם קוד שגוי. נסו שוב בעוד כמה דקות'});
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    return out_(handle_(req));
  } catch (err) {
    const msg = String(err.message || err);
    if (msg === 'קוד לא מוכר' || msg === 'הקוד שגוי') cache.put('code-fails', String(fails + 1), 600);
    return out_({ok: false, err: msg});
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function userByCode_(code) {
  if (!code) return null;
  return (read_('users') || []).find(u => String(u.code) === String(code)) || null;
}
function need_(u, ...types) {
  if (!u) throw new Error('קוד לא מוכר');
  if (u.type !== 'admin' && types.indexOf(u.type) < 0) throw new Error('אין הרשאה לפעולה זו');
}
/* בדיקת תקינות לפני שמירה, כדי שנתון פגום אחד לא ישבור את האתר לכולם */
const ID_RE = /^[A-Za-z0-9_.-]{1,100}$/;
function checkIds_(v, depth) {
  depth = depth || 0;
  if (depth > 12) throw new Error('נתונים מקוננים מדי');
  if (Array.isArray(v)) { v.forEach(x => checkIds_(x, depth + 1)); return; }
  if (v && typeof v === 'object') {
    if ('id' in v && !(typeof v.id === 'string' && ID_RE.test(v.id))) throw new Error('מזהה לא תקין');
    Object.keys(v).forEach(k => checkIds_(v[k], depth + 1));
  }
}
function checkItem_(item) {
  if (!item || typeof item !== 'object' || Array.isArray(item)) throw new Error('נתונים לא תקינים');
  checkIds_(item);
  if (!item.id) throw new Error('חסר מזהה');
}
// קובץ שמותר לגעת בו: רק בתוך תיקיית השיעורים של האתר
function ownFile_(id) {
  if (typeof id !== 'string' || !/^[A-Za-z0-9_-]{10,100}$/.test(id)) throw new Error('קובץ לא תקין');
  const folder = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
  const f = DriveApp.getFileById(id), ps = f.getParents();
  while (ps.hasNext()) if (ps.next().getId() === folder) return f;
  throw new Error('הקובץ לא נמצא בתיקיית השיעורים');
}
function upsert_(key, item) {
  checkItem_(item);
  const list = read_(key) || [];
  const i = list.findIndex(x => x.id === item.id);
  if (i >= 0) list[i] = item; else list.push(item);
  write_(key, list);
}
function remove_(key, id) { write_(key, (read_(key) || []).filter(x => x.id !== id)); }

function handle_(r) {
  const u = userByCode_(r.code);
  switch (r.action) {
    case 'login':
      if (!u) throw new Error('קוד לא מוכר');
      return {ok: true, user: {id: u.id, name: u.name, type: u.type, shul: u.shul || '', kon: u.kon || ''}};

    case 'alphon': {
      const sec = read_('secret') || {};
      if (String(r.code) !== String(sec.alCode) && !u) throw new Error('הקוד שגוי');
      return {ok: true, people: read_('people') || []};
    }

    /* גבאי – רק בית הכנסת שלו */
    case 'saveShul': {
      if (!u) throw new Error('קוד לא מוכר');
      checkItem_(r.shul);
      if (u.type !== 'admin' && !(u.type === 'gabbai' && (u.shul === '*' || u.shul === r.shul.id))) throw new Error('אין הרשאה לבית כנסת זה');
      upsert_('shuls', r.shul); break;
    }
    case 'saveRtTable': {
      if (!u) throw new Error('קוד לא מוכר');
      const sh = (read_('shuls') || []).find(s => s.table);
      if (u.type !== 'admin' && !(u.type === 'gabbai' && sh && (u.shul === '*' || u.shul === sh.id))) throw new Error('אין הרשאה');
      if (!Array.isArray(r.table) || r.table.some(row => !Array.isArray(row) || row.some(c => typeof c !== 'string'))) throw new Error('טבלה לא תקינה');
      write_('rtTable', r.table); break;
    }

    /* שיעורים */
    case 'saveLesson': need_(u, 'lessons'); upsert_('lessons', r.item); break;
    case 'delLesson': need_(u, 'lessons'); remove_('lessons', r.id); break;
    case 'saveRec': {
      need_(u, 'lessons'); checkItem_(r.item);
      // קבצי ההקלטה חייבים להיות בתיקיית השיעורים
      const old = readRecs_().find(x => x.id === r.item.id) || {};
      ['vid', 'aud', 'src'].forEach(f => { if (r.item[f] && r.item[f] !== old[f]) ownFile_(r.item[f]); });
      saveRec_(r.item); break;
    }
    case 'delRec': {
      need_(u, 'lessons');
      const rec = readRecs_().find(x => x.id === r.id);
      if (rec) ['vid', 'aud', 'src'].forEach(f => { if (rec[f]) try { ownFile_(rec[f]).setTrashed(true); } catch (x) {} });
      delRec_(r.id); break;
    }

    /* יד שרה – כונן משתבץ רק בעצמו */
    case 'shift': {
      need_(u, 'konen');
      const yad = read_('yad'); yad.shifts = yad.shifts || {};
      if (!/^\d{4}-\d{2}-\d{2}$/.test(String(r.day)) || !/^\d{1,2}$/.test(String(r.slot))) throw new Error('משמרת לא תקינה');
      if (r.take) {
        // מנקים משמרות שעברו לפני יותר מחודשיים, כדי שהתא לא יתמלא
        const old = Utilities.formatDate(new Date(Date.now() - 60 * 86400000), 'Asia/Jerusalem', 'yyyy-MM-dd');
        Object.keys(yad.shifts).forEach(x => { if (x.split('|')[0] < old) delete yad.shifts[x]; });
      }
      const k = r.day + '|' + r.slot, cur = yad.shifts[k];
      if (r.take) {
        if (cur && u.type !== 'admin') throw new Error('המשמרת כבר תפוסה');
        const kid = (u.type === 'admin' || !u.kon) ? r.kon : u.kon;
        if (!kid || !(yad.kon || []).some(x => x.id === kid)) throw new Error('יש לבחור כונן מהרשימה');
        yad.shifts[k] = kid;
      } else {
        if (u.type !== 'admin' && u.kon && cur !== u.kon) throw new Error('אפשר לבטל רק שיבוץ שלך');
        delete yad.shifts[k];
      }
      write_('yad', yad); break;
    }

    /* מנהל – כל השאר */
    case 'saveKey': {
      need_(u);
      if (PUBLIC_KEYS.concat(PRIVATE_KEYS).indexOf(r.key) < 0) throw new Error('מפתח לא מוכר');
      if (r.key === 'users' && !(r.value || []).some(x => x.type === 'admin')) throw new Error('חייב להישאר לפחות מנהל אחד');
      if (r.value === null || typeof r.value !== 'object') throw new Error('נתונים לא תקינים');
      checkIds_(r.value);
      // שיבוצי יד שרה נשמרים רק דרך פעולת המשמרת, כדי שעריכת פרטי הסניף לא תמחק שיבוץ שנעשה בינתיים
      if (r.key === 'yad') {
        const curYad = read_('yad') || {}, kids = (r.value.kon || []).map(k => k.id), sh = {};
        Object.keys(curYad.shifts || {}).forEach(k => { if (kids.indexOf(curYad.shifts[k]) >= 0) sh[k] = curYad.shifts[k]; });
        r.value.shifts = sh;
      }
      // הגנה מפני מחיקת האלפון בטעות (למשל כשהוא לא נטען): לא שומרים רשימה ריקה במקום רשימה מלאה
      if (r.key === 'people' && Array.isArray(r.value) && r.value.length === 0 && (read_('people') || []).length > 3) throw new Error('לא נשמר: האלפון היה מתרוקן. טענו אותו מחדש ונסו שוב');
      write_(r.key, r.value); break;
    }
    case 'getPrivate': need_(u); return {ok: true, users: read_('users'), secret: read_('secret')};

    /* העלאת קבצים לדרייב – הדפדפן מעלה ישירות לכתובת שמתקבלת כאן */
    case 'uploadInit': {
      need_(u, 'lessons', 'tlAdmin');
      const folder = PropertiesService.getScriptProperties().getProperty('FOLDER_ID');
      const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', {
        method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
        payload: JSON.stringify({name: r.name, parents: [folder], mimeType: r.mime}),
        headers: {Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': r.mime, 'X-Upload-Content-Length': String(r.size), Origin: r.origin || ''}
      });
      const loc = res.getHeaders()['Location'] || res.getHeaders()['location'];
      if (!loc) throw new Error('הדרייב סירב לפתוח העלאה: ' + res.getContentText().slice(0, 200));
      return {ok: true, url: loc};
    }
    case 'uploadDone': {
      need_(u, 'lessons');
      const f = ownFile_(r.fileId);
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return {ok: true, id: f.getId(), size: f.getSize()};
    }
    /* פתיחת קישור מקוצר (למשל מגוגל מפות) לקבלת הכתובת המלאה */
    case 'resolveLink': {
      if (!u) throw new Error('קוד לא מוכר');
      let url = String(r.url || '');
      if (!/^https:\/\/(maps\.app\.goo\.gl|goo\.gl|maps\.google\.|www\.google\.|waze\.com)/.test(url)) throw new Error('קישור לא נתמך');
      for (let i = 0; i < 4; i++) {
        const res = UrlFetchApp.fetch(url, {followRedirects: false, muteHttpExceptions: true});
        const loc = res.getHeaders()['Location'] || res.getHeaders()['location'];
        if (!loc) break; url = loc;
      }
      return {ok: true, url: url};
    }
    /* מניינים והתראות – פתוח לכולם */
    case 'mnCreate': return mnCreate_(r);
    case 'mnJoin': return mnJoin_(r);
    case 'mnLeave': return mnLeave_(r);
    case 'mnCancel': return mnCancel_(r, u);
    case 'mnWatch': return mnWatch_(r);
    case 'pushSub': return pushSub_(r);
    case 'tlSaveGroup': return tlSaveGroup_(r, u);
    case 'tlDelGroup': return tlDelGroup_(r, u);
    case 'tlSaveAnn': return tlSaveAnn_(r, u);
    case 'tlDelAnn': return tlDelAnn_(r, u);
    case 'tlSub': return tlSub_(r);
    case 'tlSaveInfo': return tlSaveInfo_(r, u);
    default: throw new Error('פעולה לא מוכרת');
  }
  bump_();
  return {ok: true, ver: ver_()};
}

/* ---------------- נתוני פתיחה ---------------- */
function seedData_() {
  const uid = () => Utilities.getUuid().slice(0, 8);
  const P = (n, t) => ({id: uid(), n, t});
  const R = (n, z, o) => ({id: uid(), n, z, o});
  const T = (n, tb) => ({id: uid(), n, tb});
  const V = () => ({id: uid(), n: 'שחרית ותיקין', z: 'netz', o: -20});
  const RT_ROWS = [
 ['בראשית',['Bereshit'],'18:05','18:45','17:00'],['נח',['Noach'],'17:55','18:35','17:00'],['לך לך',['Lech-Lecha'],'17:45','18:25','16:45'],
 ['וירא',['Vayera'],'16:40','17:20','15:45'],['חיי שרה',['Chayei Sara'],'16:35','17:15','15:45'],['תולדות',['Toldot'],'16:30','17:10','15:45'],
 ['ויצא',['Vayetzei'],'16:25','17:05','15:45'],['וישלח',['Vayishlach'],'16:20','17:00','15:45'],['וישב',['Vayeshev'],'16:20','17:00','15:45'],
 ['מקץ (חנוכה)',['Miketz'],'16:15','17:00','15:45'],['ויגש',['Vayigash'],'16:20','17:00','15:45'],['צום עשרה בטבת',["#Asara B'Tevet"],'16:10','17:00',''],
 ['ויחי',['Vayechi'],'16:25','17:05','15:45'],['שמות',['Shemot'],'16:30','17:10','15:45'],['וארא',['Vaera'],'16:35','17:15','15:45'],
 ['בא',['Bo'],'16:40','17:20','15:45'],['בשלח',['Beshalach'],'16:45','17:25','16:00'],['יתרו',['Yitro'],'16:50','17:30','16:00'],
 ['משפטים',['Mishpatim'],'17:00','17:40','16:00'],['תרומה',['Terumah'],'17:05','17:45','16:15'],['תצוה',['Tetzaveh'],'17:10','17:50','16:15'],
 ['כי תשא',['Ki Tisa'],'17:15','17:55','16:15'],['ויקהל-שקלים',['Vayakhel'],'17:20','18:00','16:30'],['פקודי',['Pekudei'],'17:25','18:05','16:30'],
 ['ויקרא-זכור',['Vayikra'],'17:30','18:10','16:30'],['תענית אסתר',["#Ta'anit Esther"],'17:25','18:12',''],['צו-פרה',['Tzav'],'17:35','18:15','16:45'],
 ['שמיני',['Shmini'],'18:40','19:20','17:45'],['תזריע',['Tazria'],'18:45','19:25','17:45'],['מצורע-הגדול',['Metzora'],'18:50','19:30','17:10'],
 ['חוה״מ פסח',['Pesach','Pesach Shabbat Chol ha-Moed'],'18:55','19:35','18:00'],['אחרי מות',['Achrei Mot'],'19:00','19:40','18:00'],['קדושים',['Kedoshim'],'19:05','19:45','18:00'],
 ['אמור',['Emor'],'19:10','19:50','18:15'],['בהר',['Behar'],'19:15','19:55','18:15'],['בחוקתי',['Bechukotai'],'19:20','20:00','18:15'],
 ['במדבר',['Bamidbar'],'19:25','20:00','18:30'],['נשא',['Nasso'],'19:25','20:05','18:30'],['בהעלותך',["Beha'alotcha"],'19:30','20:10','18:30'],
 ['שלח',["Sh'lach"],'19:30','20:10','18:30'],['קורח',['Korach'],'19:30','20:10','18:30'],['חוקת',['Chukat'],'19:30','20:10','18:30'],
 ['בלק',['Balak'],'19:30','20:10','18:30'],['פנחס',['Pinchas'],'19:30','20:10','18:30'],['צום יז בתמוז',['#Tzom Tammuz'],'19:15','20:04',''],
 ['מטות מסעי',['Matot'],'19:25','20:05','18:15'],['דברים',['Devarim'],'19:20','20:00','18:15'],['ואתחנן',['Vaetchanan'],'19:15','19:55','18:15'],
 ['צום ט׳ באב',["#Tish'a B'Av"],'19:00','19:48',''],['עקב',['Eikev'],'19:05','19:45','18:00'],['ראה',["Re'eh"],'19:00','19:40','18:00'],
 ['שופטים',['Shoftim'],'18:50','19:30','17:45'],['כי תצא',['Ki Teitzei'],'18:40','19:20','17:30'],['כי תבוא',['Ki Tavo'],'18:30','19:10','17:30'],
 ['נצבים וילך',['Nitzavim'],'18:25','19:05','17:15'],['ראש השנה',['Rosh Hashana'],'18:15','18:55','17:15'],['האזינו-שובה',["Ha'azinu",'Vayeilech','Yom Kippur'],'18:05','18:45','16:30'],
 ['סוכות',['Sukkot','Sukkot Shabbat Chol ha-Moed'],'17:55','18:35','17:00'],['שמחת תורה',['Shmini Atzeret'],'17:50','18:30','16:45']];
  return {
    settings: {candle: 30, ann: [], cats: [
      {n: 'פרשת שבוע', subs: []},
      {n: 'תנ״ך', lbl: 'ספר', subs: ['בראשית','שמות','ויקרא','במדבר','דברים','יהושע','שופטים','שמואל א','שמואל ב','מלכים א','מלכים ב','ישעיהו','ירמיהו','יחזקאל','הושע','יואל','עמוס','עובדיה','יונה','מיכה','נחום','חבקוק','צפניה','חגי','זכריה','מלאכי','תהלים','משלי','איוב','שיר השירים','רות','איכה','קהלת','אסתר','דניאל','עזרא','נחמיה','דברי הימים א','דברי הימים ב']},
      {n: 'גמרא', lbl: 'מסכת', subs: ['ברכות','שבת','עירובין','פסחים','שקלים','יומא','סוכה','ביצה','ראש השנה','תענית','מגילה','מועד קטן','חגיגה','יבמות','כתובות','נדרים','נזיר','סוטה','גיטין','קידושין','בבא קמא','בבא מציעא','בבא בתרא','סנהדרין','מכות','שבועות','עבודה זרה','הוריות','זבחים','מנחות','חולין','בכורות','ערכין','תמורה','כריתות','מעילה','תמיד']},
      {n: 'הלכה', subs: []}, {n: 'אמונה', subs: []}, {n: 'שונות', subs: []}]},
    shuls: [
      {id:'rt', name:'רחמי תרצה', place:'', notes:{}, table:true, sched:{
        chol:[{id:uid(), n:'שחרית', t:'06:00', rc:'05:50'}, P('שחרית','07:00'), P('שחרית','08:00'), P('שחרית','08:15'), T('מנחה','m'), R('ערבית','shkia',0), T('ערבית','a'), {id:uid(), n:'ערבית', t:'20:00', noBS:1}],
        erev:[{id:uid(), n:'שחרית', t:'06:00', rc:'05:50'}, P('שחרית','07:00'), P('שחרית','08:00'), P('שחרית','08:15'), {id:uid(), n:'מנחה גדולה', t:'12:20', season:'w'}, {id:uid(), n:'מנחה גדולה', t:'13:20', season:'s'}, R('מנחה','candle',10)],
        shabbat:[T('מנחה','s'), {id:uid(), n:'ערבית מוצאי שבת', z:'tzeit', o:0, season:'s'}, {id:uid(), n:'ערבית מוצאי שבת', z:'tzeit', o:10, season:'w'}]},
        special:{
          cholhamoed:{rep:'שחרית', add:[P('שחרית','07:00'), P('שחרית','07:30'), P('שחרית','08:15'), P('שחרית','08:45')]},
          purim:{rep:'שחרית', add:[P('שחרית','07:00'), P('שחרית','08:00'), P('מנחה גדולה','12:30')]},
          atzmaut:{rep:'שחרית', add:[P('שחרית','07:00'), P('שחרית','08:00')]},
          atzmautEve:{add:[P('ערבית יום העצמאות','19:30')]},
          av9:{rep:'שחרית', add:[P('שחרית','07:00'), P('שחרית','08:00')]},
          av9Eve:{add:[P('ערבית ליל תשעה באב','20:00')]}}},
      {id:'heichal', name:'היכל עמי', place:'', notes:{}, sched:{chol:[V(), R('מנחה','shkia',-25), R('ערבית','tzeit',0)], erev:[V()], shabbat:[]}},
      {id:'ody', name:'עוד יוסף חי', place:'', notes:{}, sched:{chol:[V(), P('מנחה','13:15'), P('ערבית','20:30')], erev:[V()], shabbat:[]}},
      {id:'mishkan', name:'משכן אריאל', place:'', notes:{}, sched:{chol:[P('שחרית','06:30'), P('ערבית','21:00'), P('ערבית','22:00')], erev:[P('שחרית','06:30')], shabbat:[]}},
      {id:'yg', name:'ישיבה גבוהה', place:'', notes:{}, sched:{chol:[P('שחרית','07:00'), P('מנחה','13:15'), P('ערבית','20:10')], erev:[P('שחרית','07:00')], shabbat:[]}},
      {id:'yt', name:'ישיבה תיכונית', place:'', notes:{}, sched:{chol:[P('מנחה','14:40')], erev:[], shabbat:[]}},
      {id:'nevo', name:'נווה עפרה', place:'', notes:{}, sched:{chol:[P('ערבית','22:45')], erev:[], shabbat:[]}}
    ],
    rtTable: RT_ROWS.map(r => [r[0], r[2], r[3], r[4]]),
    lessons: [], gemachim: [], emergency: [], mikvaot: [
      {id: 'men', name: 'מקווה גברים', desc: '', hours: '', place: '', pay: '', contacts: []},
      {id: 'women', name: 'מקווה נשים', desc: '', hours: '', place: '', pay: '', contacts: []}],
    yad: {slots: [{n: 'בוקר', from: '08:30'}, {n: 'אחר הצהריים וערב', from: '14:00'}, {n: 'חירום', from: '22:00', em: 1}], info: {place: '', hours: '', items: ''}, kon: [], shifts: {}},
    people: [],
    users: [{id: uid(), code: ADMIN_CODE, name: ADMIN_NAME, type: 'admin'}],
    secret: {alCode: ALPHON_CODE}
  };
}

/* ---------------- ארגון מניין – פתוח לכולם, בלי קוד ---------------- */
const MN_T = {shacharit: 'שחרית', mincha: 'מנחה', arvit: 'ערבית'};
function clean_(s, n) { return String(s == null ? '' : s).replace(/[<>\u0000-\u001f]/g, '').trim().slice(0, n); }
function hash_(s) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'am|' + String(s))); }
function mnAt_(m) { return Utilities.parseDate(m.date + ' ' + m.time, 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm').getTime(); }
function mnTot_(m) { return (m.ppl || []).reduce((a, p) => a + (+p.c || 1), 0); }
function mnLoad_() {
  const now = Date.now();
  const list = (read_('minyanim') || []).filter(m => { try { return mnAt_(m) > now - 3 * 3600e3; } catch (e) { return false; } });
  return list;
}
function mnSec_() { return read_('mnsec') || {}; }
function mnSecOk_(sec, h) { return !!h && !!sec && String(sec).length >= 16 && hash_(sec) === h; }
function mnPerson_(r) {
  const n = clean_(r.n, 30), c = Math.round(+r.c || 1);
  if (n.length < 2) throw new Error('נא לכתוב שם');
  if (c < 1 || c > 9) throw new Error('מספר המגיעים – בין 1 ל-9');
  if (!r.sec || String(r.sec).length < 16) throw new Error('בקשה לא תקינה');
  return {n: n, c: c};
}
function mnSave_(list, sec) {
  const ids = {}; list.forEach(m => ids[m.id] = 1);
  Object.keys(sec).forEach(k => { if (!ids[k.split('|')[0]]) delete sec[k]; });
  write_('minyanim', list); write_('mnsec', sec);
  const p = read_('push') || {tokens: {}, watch: {}};
  Object.keys(p.watch || {}).forEach(k => { if (!ids[k]) delete p.watch[k]; });
  write_('push', p);
}
function mnLabel_(m) { return MN_T[m.t] + ' ' + m.time + ' · ' + m.place; }
function mnCreate_(r) {
  const it = r.item || {};
  if (!MN_T[it.t]) throw new Error('יש לבחור תפילה');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(it.date || '') || !/^\d{2}:\d{2}$/.test(it.time || '')) throw new Error('תאריך או שעה לא תקינים');
  const place = clean_(it.place, 60); if (place.length < 2) throw new Error('נא לכתוב מקום');
  const at = mnAt_(it), now = Date.now();
  if (at < now - 15 * 60e3 || at > now + 3 * 864e5) throw new Error('אפשר לארגן מניין להיום או למחר');
  const who = mnPerson_(r);
  const cache = CacheService.getScriptCache(), dk = 'mnc|' + hash_(r.sec).slice(0, 20), hk = 'mnh|' + Math.floor(now / 3600e3);
  if (cache.get(dk)) throw new Error('אפשר לארגן מניין חדש פעם בחצי שעה');
  if (+(cache.get(hk) || 0) >= 4) throw new Error('כבר נפתחו כמה מניינים בשעה האחרונה. אפשר להצטרף לאחד מהם');
  const sec0 = mnSec_(), myH = hash_(r.sec);
  if (mnLoad_().some(x => sec0[x.id] === myH)) throw new Error('כבר ארגנת מניין שעדיין פעיל');
  cache.put(dk, '1', 1800); cache.put(hk, String(+(cache.get(hk) || 0) + 1), 3700);
  const list = mnLoad_(); if (list.filter(x => mnAt_(x) > now - 30 * 60e3).length >= 6) throw new Error('יש כרגע הרבה מניינים פתוחים. אפשר להצטרף לאחד מהם');
  if (list.some(m => m.t === it.t && m.date === it.date && m.time === it.time && m.place === place)) throw new Error('מניין כזה כבר קיים – אפשר להצטרף אליו');
  const id = Utilities.getUuid().slice(0, 8), pid = Utilities.getUuid().slice(0, 8);
  const m = {id: id, t: it.t, date: it.date, time: it.time, place: place, note: clean_(it.note, 80), ppl: [{id: pid, n: who.n, c: who.c}], created: now};
  list.push(m);
  const sec = mnSec_(); sec[id] = hash_(r.sec); sec[id + '|' + pid] = hash_(r.sec);
  mnSave_(list, sec);
  if (r.tok) pushWatch_(id, r.tok, false);
  bump_();
  pushAll_({title: 'מתארגן מניין – ' + MN_T[m.t] + ' ' + m.time, body: m.place + (m.date !== Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd') ? ' (מחר)' : '') + ' · רשומים ' + who.c + '/10. מגיעים? הירשמו באפליקציה', tag: 'mn-' + id, url: './#minyan'}, r.tok);
  return {ok: true, id: id, pid: pid, ver: ver_()};
}
function mnJoin_(r) {
  const list = mnLoad_(), m = list.find(x => x.id === r.id); if (!m) throw new Error('המניין כבר לא פעיל');
  const who = mnPerson_(r), sec = mnSec_(), before = mnTot_(m);
  let p = r.pid && m.ppl.find(x => x.id === r.pid);
  if (p) { if (!mnSecOk_(r.sec, sec[m.id + '|' + p.id])) throw new Error('אפשר לעדכן רק את ההרשמה שלך'); p.n = who.n; p.c = who.c; }
  else {
    if (m.ppl.length >= 30) throw new Error('המניין מלא');
    p = {id: Utilities.getUuid().slice(0, 8), n: who.n, c: who.c}; m.ppl.push(p); sec[m.id + '|' + p.id] = hash_(r.sec);
  }
  mnSave_(list, sec);
  if (r.tok) pushWatch_(m.id, r.tok, false);
  bump_();
  const after = mnTot_(m);
  if (before < 10 && after >= 10) pushWatchers_(m.id, {title: 'יש מניין! ✓', body: mnLabel_(m), tag: 'mn-' + m.id, url: './#minyan'});
  return {ok: true, pid: p.id, full: after >= 10, ver: ver_()};
}
function mnLeave_(r) {
  const list = mnLoad_(), m = list.find(x => x.id === r.id); if (!m) return {ok: true, ver: ver_()};
  const sec = mnSec_();
  if (!mnSecOk_(r.sec, sec[m.id + '|' + r.pid])) throw new Error('אפשר לבטל רק את ההרשמה שלך');
  m.ppl = m.ppl.filter(x => x.id !== r.pid); delete sec[m.id + '|' + r.pid];
  const out = m.ppl.length ? list : list.filter(x => x.id !== m.id);
  mnSave_(out, sec); bump_();
  return {ok: true, ver: ver_()};
}
function mnCancel_(r, u) {
  const list = mnLoad_(), m = list.find(x => x.id === r.id); if (!m) return {ok: true, ver: ver_()};
  const sec = mnSec_();
  if (!(u && u.type === 'admin') && !mnSecOk_(r.sec, sec[m.id])) throw new Error('רק מי שארגן יכול לבטל');
  pushWatchers_(m.id, {title: 'המניין בוטל', body: mnLabel_(m), tag: 'mn-' + m.id, url: './#minyan'});
  mnSave_(list.filter(x => x.id !== m.id), sec); bump_();
  return {ok: true, ver: ver_()};
}

/* ---------------- התראות (Firebase Cloud Messaging) ---------------- */
function okTok_(t) { return typeof t === 'string' && t.length > 20 && t.length < 400 && /^[\w:.-]+$/.test(t); }
function pushSub_(r) {
  if (!okTok_(r.tok)) throw new Error('בקשה לא תקינה');
  const p = read_('push') || {tokens: {}, watch: {}};
  p.tokens = p.tokens || {};
  if (!p.tokens[r.tok] && Object.keys(p.tokens).length >= 3000) throw new Error('יותר מדי מנויים');
  p.tokens[r.tok] = {all: !!r.all, t: Date.now()};
  write_('push', p);
  return {ok: true};
}
function pushWatch_(id, tok, off) {
  if (!okTok_(tok)) return;
  const p = read_('push') || {tokens: {}, watch: {}}; p.watch = p.watch || {}; p.tokens = p.tokens || {};
  const w = p.watch[id] || [];
  p.watch[id] = off ? w.filter(x => x !== tok) : (w.indexOf(tok) < 0 ? w.concat([tok]).slice(-60) : w);
  if (!p.tokens[tok]) p.tokens[tok] = {all: false, t: Date.now()};
  write_('push', p);
}
function mnWatch_(r) {
  if (!(mnLoad_().some(m => m.id === r.id))) throw new Error('המניין כבר לא פעיל');
  pushWatch_(r.id, r.tok, !!r.off); return {ok: true};
}
function pushAll_(msg, except) {
  const p = read_('push') || {}; const t = Object.keys(p.tokens || {}).filter(k => p.tokens[k].all && k !== except);
  sendPush_(t, msg);
}
function pushWatchers_(id, msg) { const p = read_('push') || {}; sendPush_((p.watch || {})[id] || [], msg); }
function sendPush_(tokens, msg) {
  const pid = PropertiesService.getScriptProperties().getProperty('FCM_PROJECT') || 'elon-moreh';
  if (!pid || !tokens.length) return;
  const auth = 'Bearer ' + ScriptApp.getOAuthToken();
  const reqs = tokens.map(tok => ({
    url: 'https://fcm.googleapis.com/v1/projects/' + pid + '/messages:send', method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: {Authorization: auth, 'x-goog-user-project': pid},
    payload: JSON.stringify({message: {token: tok, data: {title: msg.title, body: msg.body, tag: msg.tag || '', url: msg.url || ''},
      webpush: {headers: {Urgency: 'high', TTL: '3600'}}}})
  }));
  const bad = [];
  for (let i = 0; i < reqs.length; i += 50) {
    const res = UrlFetchApp.fetchAll(reqs.slice(i, i + 50));
    res.forEach((x, j) => { const c = x.getResponseCode(); if (c === 404 || (c === 400 && /UNREGISTERED/.test(x.getContentText()))) bad.push(tokens[i + j]); else if (c >= 300) console.log('push ' + c + ' ' + x.getContentText().slice(0, 300)); });
  }
  if (bad.length) {
    const p = read_('push') || {tokens: {}, watch: {}};
    bad.forEach(t => { delete (p.tokens || {})[t]; Object.keys(p.watch || {}).forEach(k => p.watch[k] = p.watch[k].filter(x => x !== t)); });
    write_('push', p);
  }
}

/* ---------------- תלמוד תורה ---------------- */
const TL_F = {age: 'גיל', subj: 'נושא', teacher: 'מלמד/ת', place: 'מקום', days: 'ימים', time: 'שעה', price: 'מחיר', notes: 'פרטים'};
function tlLoad_() { const t = read_('talmud') || {}; t.groups = t.groups || []; t.ann = t.ann || []; return t; }
function tlGroupName_(g) { return (g.g === 'girls' ? 'בנות' : 'בנים') + ' · ' + (g.age || '') + (g.subj ? ' · ' + g.subj : ''); }
function tlClean_(g) {
  const o = {id: clean_(g.id, 20) || Utilities.getUuid().slice(0, 8), g: g.g === 'girls' ? 'girls' : 'boys'};
  Object.keys(TL_F).forEach(k => o[k] = clean_(g[k], k === 'notes' ? 400 : 80));
  o.msg = clean_(g.msg, 300);
  o.ses = (Array.isArray(g.ses) ? g.ses : []).slice(0, 12).map(s => ({d: clean_(s.d, 20), t: clean_(s.t, 10), w: clean_(s.w, 40), n: clean_(s.n, 40)}));
  o.ord = +g.ord || 0;
  return o;
}
function tlSaveGroup_(r, u) {
  need_(u, 'talmud', 'tlAdmin');
  const t = tlLoad_(), g = tlClean_(r.item || {}), i = t.groups.findIndex(x => x.id === g.id), old = i >= 0 ? t.groups[i] : null;
  if (!g.age && !g.subj) throw new Error('נא למלא גיל או נושא');
  if (old) t.groups[i] = g; else t.groups.push(g);
  write_('talmud', t); bump_();
  if (old) {
    const ch = [];
    if (g.msg && g.msg !== old.msg) ch.push(g.msg);
    ['time', 'days', 'place', 'teacher', 'subj'].forEach(k => { if ((g[k] || '') !== (old[k] || '')) ch.push(TL_F[k] + ': ' + (g[k] || '—')); });
    if (JSON.stringify(g.ses) !== JSON.stringify(old.ses)) ch.push('עודכנו מועדי המפגשים');
    if (ch.length) pushTopic_('g:' + g.id, {title: 'תלמוד תורה – ' + tlGroupName_(g), body: ch.join(' · ').slice(0, 220), tag: 'tl-' + g.id, url: './#talmud'});
  }
  return {ok: true, id: g.id, ver: ver_()};
}
function tlDelGroup_(r, u) { need_(u, 'talmud', 'tlAdmin'); const t = tlLoad_(); t.groups = t.groups.filter(x => x.id !== r.id); write_('talmud', t); bump_(); return {ok: true, ver: ver_()}; }
function tlSaveAnn_(r, u) {
  need_(u, 'tlAdmin');
  const t = tlLoad_(), a = r.item || {}, id = clean_(a.id, 20) || Utilities.getUuid().slice(0, 8);
  const it = {id: id, title: clean_(a.title, 80), text: clean_(a.text, 600), img: clean_(a.img, 60), link: /^https:\/\//.test(a.link || '') ? String(a.link).slice(0, 300) : '', date: Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd'), until: /^\d{4}-\d{2}-\d{2}$/.test(a.until || '') ? a.until : ''};
  if (!it.title && !it.text && !it.img) throw new Error('ההודעה ריקה');
  const i = t.ann.findIndex(x => x.id === id), isNew = i < 0;
  if (isNew) t.ann.unshift(it); else t.ann[i] = it;
  t.ann = t.ann.slice(0, 20);
  write_('talmud', t); bump_();
  if (isNew || r.notify) pushTopic_('ann', {title: 'תלמוד תורה – ' + (it.title || 'הודעה חדשה'), body: (it.text || 'פלייר חדש באפליקציה').slice(0, 200), tag: 'tla-' + id, url: './#talmud'});
  return {ok: true, ver: ver_()};
}
function tlDelAnn_(r, u) { need_(u, 'tlAdmin'); const t = tlLoad_(); t.ann = t.ann.filter(x => x.id !== r.id); write_('talmud', t); bump_(); return {ok: true, ver: ver_()}; }
function tlSub_(r) {
  if (!okTok_(r.tok)) throw new Error('בקשה לא תקינה');
  const p = read_('push') || {tokens: {}, watch: {}}; p.tokens = p.tokens || {};
  const cur = p.tokens[r.tok] || {all: false, t: Date.now()};
  if (!p.tokens[r.tok] && Object.keys(p.tokens).length >= 3000) throw new Error('יותר מדי מנויים');
  cur.tl = (Array.isArray(r.groups) ? r.groups : []).map(x => clean_(x, 20)).filter(Boolean).slice(0, 40);
  cur.ta = !!r.ann; cur.t = Date.now();
  p.tokens[r.tok] = cur; write_('push', p);
  return {ok: true};
}
function pushTopic_(topic, msg) {
  const p = read_('push') || {}, tk = p.tokens || {};
  const list = Object.keys(tk).filter(k => topic === 'ann' ? tk[k].ta : (tk[k].tl || []).indexOf(topic.slice(2)) >= 0);
  sendPush_(list, msg);
}

function tlSaveInfo_(r, u) {
  need_(u, 'tlAdmin');
  const t = tlLoad_(), c = r.contact || {};
  t.title = clean_(r.title, 80) || t.title;
  t.contact = {n: clean_(c.n, 40), p: clean_(c.p, 20), lbl: clean_(c.lbl, 60)};
  write_('talmud', t); bump_();
  return {ok: true, ver: ver_()};
}
