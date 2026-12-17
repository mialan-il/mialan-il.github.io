/**
 * שרת קטן לאתר חסידות מיאלען – רץ בחינם על Google Apps Script.
 * תפקידים: שמירת תוכן האתר, ספירת כניסות, קבלת קוויטלים, ולוח מנהל עם צ'אט.
 *
 * הגדרות: נשמרות ב"מאפייני הסקריפט" (הגדרות הפרויקט ← מאפייני סקריפט):
 *   ADMIN_PASSWORD  – סיסמת כניסת המנהל
 *   GROQ_API_KEY    – מפתח של Groq לצ'אט
 *   GABBAI_EMAIL    – לאן לשלוח קוויטלים (אם ריק – למייל של בעל החשבון)
 *   GROQ_MODEL      – לא חובה. ברירת מחדל: openai/gpt-oss-120b
 */

const SHEET_NAME = 'אתר מיאלען – נתונים';
const P = PropertiesService.getScriptProperties();

/* ---------- הפעלה ראשונה: מריצים פעם אחת מתוך העורך ---------- */
function setup() {
  let id = P.getProperty('SHEET_ID');
  let ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create(SHEET_NAME);
  P.setProperty('SHEET_ID', ss.getId());
  const tabs = {
    'תוכן': ['תוכן האתר (לא לערוך ידנית)'],
    'כניסות': ['זמן', 'מבקר', 'פעולה', 'פרט', 'שפה', 'מכשיר', 'הגיע מ', 'אזור זמן'],
    'קוויטלים': ['זמן', 'מבקר', 'טלפון', 'שפה', 'קוויטל'],
    'היסטוריה': ['זמן', 'מקור', 'תוכן קודם']
  };
  Object.keys(tabs).forEach(n => {
    let sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) sh.appendRow(tabs[n]);
  });
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);
  // מבקש הרשאה לשליחת מייל ולגישה לגיליון
  MailApp.getRemainingDailyQuota();
  return 'מוכן. כתובת הגיליון: ' + ss.getUrl();
}

/* ---------- עזר ---------- */
function ss_() { return SpreadsheetApp.openById(P.getProperty('SHEET_ID')); }
function sh_(n) { return ss_().getSheetByName(n); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function getContent_() {
  const v = sh_('תוכן').getRange('A2').getValue();
  return v ? JSON.parse(v) : null;
}
function setContent_(c, source) {
  const sh = sh_('תוכן'), old = sh.getRange('A2').getValue();
  if (old) sh_('היסטוריה').appendRow([new Date(), source, old]);
  sh.getRange('A2').setValue(JSON.stringify(c));
}
function checkPw_(pw) {
  const cache = CacheService.getScriptCache(), fails = +(cache.get('fails') || 0);
  if (fails >= 20) throw new Error('יותר מדי ניסיונות. נסה שוב בעוד 10 דקות.');
  const real = P.getProperty('ADMIN_PASSWORD');
  if (!real) throw new Error('לא הוגדרה סיסמה. הגדר ADMIN_PASSWORD במאפייני הסקריפט.');
  if (String(pw) !== real) { cache.put('fails', String(fails + 1), 600); throw new Error('הסיסמה לא נכונה.'); }
}
function clip_(s, n) { return String(s == null ? '' : s).slice(0, n); }

/* בדיקה שהתוכן במבנה הנכון לפני שמירה */
function validate_(c) {
  if (!c || typeof c !== 'object') throw new Error('תוכן לא תקין');
  ['updates', 'galleries', 'books', 'phones'].forEach(k => { if (!Array.isArray(c[k])) throw new Error('חסר החלק: ' + k); });
  if (!c.notice || typeof c.notice !== 'object') c.notice = { he: '', en: '' };
  const s = JSON.stringify(c);
  if (s.length > 45000) throw new Error('התוכן ארוך מדי');
  if (/<\s*script|javascript:/i.test(s)) throw new Error('התוכן מכיל קוד אסור');
  return c;
}

/* ---------- בקשות GET ---------- */
function doGet(e) {
  try {
    const a = e.parameter.a;
    if (a === 'content') return out_({ ok: true, content: getContent_() });
    return out_({ ok: false, error: 'פעולה לא מוכרת' });
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

/* ---------- בקשות POST ---------- */
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (_) { return out_({ ok: false, error: 'בקשה לא תקינה' }); }
  try {
    switch (b.a) {
      case 'hit': return hit_(b);
      case 'kvitel': return kvitel_(b);
      case 'login': checkPw_(b.pw); return out_({ ok: true, content: getContent_() });
      case 'stats': checkPw_(b.pw); return out_({ ok: true, stats: stats_(+b.days || 7), content: getContent_() });
      case 'save': checkPw_(b.pw); setContent_(validate_(b.content), 'עריכה ידנית'); return out_({ ok: true });
      case 'chat': checkPw_(b.pw); return out_(chat_(b));
      case 'undo': checkPw_(b.pw); return out_(undo_());
      default: return out_({ ok: false, error: 'פעולה לא מוכרת' });
    }
  } catch (err) { return out_({ ok: false, error: String(err.message || err) }); }
}

function hit_(b) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return out_({ ok: false });
  try {
    sh_('כניסות').appendRow([new Date(), clip_(b.vid, 12), clip_(b.ev, 20), clip_(b.detail, 80),
      clip_(b.lang, 4), clip_(b.dev, 10), clip_(b.ref, 60), clip_(b.tz, 40)]);
  } finally { lock.releaseLock(); }
  return out_({ ok: true });
}

function kvitel_(b) {
  const cache = CacheService.getScriptCache(), k = 'kv_' + clip_(b.vid, 12), n = +(cache.get(k) || 0);
  if (n >= 5) return out_({ ok: false, error: 'נשלחו יותר מדי קוויטלים בשעה האחרונה' });
  cache.put(k, String(n + 1), 3600);
  const text = clip_(b.text, 3000), phone = clip_(b.phone, 30);
  if (!text.trim()) return out_({ ok: false, error: 'קוויטל ריק' });
  sh_('קוויטלים').appendRow([new Date(), clip_(b.vid, 12), phone, clip_(b.lang, 4), text]);
  const to = P.getProperty('GABBAI_EMAIL') || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: to, subject: 'קוויטל חדש מהאתר – חסידות מיאלען',
    body: text + (phone ? '\n\nטלפון לחזרה: ' + phone : '') + '\n\n—\nנשלח מטופס הקוויטל באתר.' });
  return out_({ ok: true });
}

/* ---------- סטטיסטיקה ---------- */
const TZ_COUNTRY = { 'Asia/Jerusalem': 'ישראל', 'Asia/Tel_Aviv': 'ישראל', 'America/New_York': 'ארה"ב', 'America/Chicago': 'ארה"ב',
  'America/Denver': 'ארה"ב', 'America/Los_Angeles': 'ארה"ב', 'America/Toronto': 'קנדה', 'America/Montreal': 'קנדה',
  'Europe/London': 'אנגליה', 'Europe/Brussels': 'בלגיה', 'Europe/Paris': 'צרפת', 'Europe/Zurich': 'שוויץ', 'Europe/Vienna': 'אוסטריה',
  'Europe/Amsterdam': 'הולנד', 'Europe/Berlin': 'גרמניה', 'Europe/Warsaw': 'פולין', 'Europe/Kiev': 'אוקראינה', 'Europe/Kyiv': 'אוקראינה',
  'Europe/Moscow': 'רוסיה', 'America/Argentina/Buenos_Aires': 'ארגנטינה', 'America/Sao_Paulo': 'ברזיל', 'America/Mexico_City': 'מקסיקו',
  'Australia/Sydney': 'אוסטרליה', 'Australia/Melbourne': 'אוסטרליה', 'Africa/Johannesburg': 'דרום אפריקה' };
const REF_NAME = h => /google\./.test(h) ? 'גוגל' : /bing\./.test(h) ? 'בינג' : /jdn\.co\.il/.test(h) ? 'JDN' :
  /whatsapp|wa\.me/.test(h) ? 'וואטסאפ' : /github\.io/.test(h) ? 'מתוך האתר' : h;

function stats_(days) {
  days = Math.min(Math.max(days, 1), 90);
  const tz = Session.getScriptTimeZone(), fmt = d => Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  const now = new Date(), since = new Date(now.getTime() - days * 864e5), today = fmt(now);
  const sh = sh_('כניסות'), last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, 8).getValues().filter(r => r[0] instanceof Date && r[0] >= since) : [];
  const perDay = {}, cnt = {}, vis = {}, add = (k, v) => { cnt[k] = cnt[k] || {}; cnt[k][v] = (cnt[k][v] || 0) + 1; };
  for (let i = 0; i < days; i++) { const d = fmt(new Date(now.getTime() - i * 864e5)); perDay[d] = { day: d, visits: 0, v: {} }; }
  let online = {};
  rows.forEach(([t, vid, ev, detail, lang, dev, ref, tzn]) => {
    const d = fmt(t), p = perDay[d];
    let V = vis[vid] = vis[vid] || { vid: vid, first: t, last: t, visits: 0, clicks: 0, dev: dev, country: TZ_COUNTRY[tzn] || tzn || '—', lang: lang, seen: [] };
    if (t < V.first) V.first = t; if (t > V.last) V.last = t;
    if (now - t < 5 * 60e3) online[vid] = 1;
    if (ev === 'visit') {
      V.visits++; if (p) { p.visits++; p.v[vid] = 1; }
      add('devices', dev || '—'); add('langs', lang === 'en' ? 'אנגלית' : 'עברית');
      add('countries', TZ_COUNTRY[tzn] || tzn || 'לא ידוע'); add('refs', ref ? REF_NAME(ref) : 'כניסה ישירה');
    } else {
      V.clicks++; add('clicks', (ev === 'gallery' ? 'גלריה: ' : ev === 'update' ? 'עדכון: ' : '') + detail);
      if (V.seen.length < 30) V.seen.push(Utilities.formatDate(t, tz, 'dd/MM HH:mm') + ' – ' + detail);
    }
  });
  const top = o => Object.keys(o || {}).map(k => [k, o[k]]).sort((a, b) => b[1] - a[1]).slice(0, 15);
  const pd = Object.keys(perDay).sort().map(k => ({ day: k.slice(5).split('-').reverse().join('/'), visits: perDay[k].visits, visitors: Object.keys(perDay[k].v).length }));
  const T = perDay[today] || { visits: 0, v: {} };
  const visitors = Object.keys(vis).map(k => vis[k]).sort((a, b) => b.last - a.last).slice(0, 100)
    .map(v => ({ vid: v.vid, first: v.first.toISOString(), last: v.last.toISOString(), visits: v.visits, clicks: v.clicks, dev: v.dev, country: v.country, lang: v.lang, seen: v.seen }));
  const ks = sh_('קוויטלים'), kl = ks.getLastRow();
  const kvitels = kl > 1 ? ks.getRange(Math.max(2, kl - 49), 1, Math.min(50, kl - 1), 5).getValues().reverse()
    .map(r => ({ t: r[0] instanceof Date ? r[0].toISOString() : '', phone: r[2], text: r[4] })) : [];
  return {
    online: Object.keys(online).length,
    today: { visits: T.visits, visitors: Object.keys(T.v).length },
    range: { visits: pd.reduce((s, x) => s + x.visits, 0), visitors: Object.keys(vis).filter(k => vis[k].visits).length },
    perDay: pd, devices: top(cnt.devices), langs: top(cnt.langs), countries: top(cnt.countries), refs: top(cnt.refs),
    clicks: top(cnt.clicks), visitors: visitors, kvitels: kvitels, sheet: ss_().getUrl()
  };
}

/* ---------- צ'אט עם Groq ---------- */
const SYS = 'אתה עוזר שמנהל את התוכן של אתר "חסידות מיאלען" (חצר הקודש של כ״ק מרן האדמו״ר ממיאלען שליט״א, בני ברק וקרית גת). ' +
  'תקבל את תוכן האתר כ-JSON ובקשה מהמנהל. החזר אך ורק אובייקט JSON אחד: {"reply":"הסבר קצר בעברית מה שינית או תשובה לשאלה","content":התוכן המלא המעודכן או null}. ' +
  'כללים: 1) שמור בדיוק על המבנה: notice{he,en}, updates[{url,he{date,title,text},en{date,title,text}}], galleries[{he,en,items[{url,he,en,year_he?,year_en?}]}], books[{he,en,desc_he,desc_en}], phones[{he,en,num}]. ' +
  '2) כל טקסט חדש כתוב גם בעברית וגם באנגלית. באנגלית השתמש במונחים כמו Rebbe shlit"a, Beis Medrash, tish. ' +
  '3) אל תמציא עובדות, תאריכים, מספרים או קישורים. אם חסר פרט – שאל ב-reply והחזר content null. ' +
  '4) שנה רק את מה שהתבקש, והשאר כל השאר בדיוק כמו שהוא. ' +
  '5) כתוב בלשון מכובדת כמקובל בחצרות חסידים. ' +
  '6) אם הבקשה היא שינוי עיצוב, מבנה האתר או דבר שאינו בתוכן הזה – הסבר ב-reply שזה דורש שינוי בקוד, והחזר content null. ' +
  '7) קישור לגלריה ב-JDN אפשר לשמור כקישור מלא.';

function chat_(b) {
  const key = P.getProperty('GROQ_API_KEY');
  if (!key) return { ok: false, error: 'לא הוגדר מפתח GROQ_API_KEY במאפייני הסקריפט.' };
  const content = getContent_();
  const msgs = [{ role: 'system', content: SYS }];
  (Array.isArray(b.history) ? b.history.slice(-6) : []).forEach(m => {
    if ((m.role === 'user' || m.role === 'assistant') && m.text) msgs.push({ role: m.role, content: clip_(m.text, 1500) });
  });
  msgs.push({ role: 'user', content: 'תוכן האתר הנוכחי:\n' + JSON.stringify(content) + '\n\nהבקשה:\n' + clip_(b.msg, 2000) });
  const models = [P.getProperty('GROQ_MODEL') || 'openai/gpt-oss-120b', 'openai/gpt-oss-20b'];
  let lastErr = '';
  for (const model of models) {
    const r = UrlFetchApp.fetch('https://api.groq.com/openai/v1/chat/completions', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + key },
      payload: JSON.stringify({ model: model, messages: msgs, temperature: 0.2, max_completion_tokens: 12000,
        reasoning_effort: 'low', response_format: { type: 'json_object' } })
    });
    if (r.getResponseCode() !== 200) { lastErr = r.getContentText().slice(0, 300); continue; }
    let txt = JSON.parse(r.getContentText()).choices[0].message.content || '';
    const m = txt.match(/\{[\s\S]*\}/);
    let j; try { j = JSON.parse(m ? m[0] : txt); } catch (_) { lastErr = 'תשובה לא תקינה מהמודל'; continue; }
    let proposed = null;
    if (j.content) { try { proposed = validate_(j.content); } catch (err) { return { ok: true, reply: (j.reply || '') + '\n(השינוי לא תקין ולכן לא הוצע: ' + err.message + ')', content: null }; } }
    return { ok: true, reply: String(j.reply || ''), content: proposed };
  }
  return { ok: false, error: 'הצ\'אט לא זמין כרגע: ' + lastErr };
}

function undo_() {
  const h = sh_('היסטוריה'), last = h.getLastRow();
  if (last < 2) return { ok: false, error: 'אין גרסה קודמת' };
  const prev = h.getRange(last, 3).getValue();
  sh_('תוכן').getRange('A2').setValue(prev);
  h.deleteRow(last);
  return { ok: true, content: JSON.parse(prev) };
}
