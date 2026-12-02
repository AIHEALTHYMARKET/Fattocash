// ===== 減脂打卡後端 (Google Apps Script) =====
const CLIENT_ID = '705164207063-o8h8e7vr4b5dhfkgbga4ok80hla9qf8g.apps.googleusercontent.com';
const ADMIN = 'diabolowyane@gmail.com';
const ROOT = '減脂打卡照片'; // Drive 根資料夾名稱
const H = {
  Config: ['key', 'value'],
  Students: ['email', 'name', 'startBF', 'endBF', 'folderId', 'watch'],
  Checkins: ['date', 'email', 'mealId', 'exId']
};
const tz = () => Session.getScriptTimeZone();
const today = () => Utilities.formatDate(new Date(), tz(), 'yyyy-MM-dd');
const nowStr = () => Utilities.formatDate(new Date(), tz(), "yyyy-MM-dd'T'HH:mm");
const need = c => { if (!c) throw new Error('只有管理員可以執行'); };

function sh(n) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(n);
  if (!s) { s = ss.insertSheet(n); s.getRange('A:F').setNumberFormat('@'); s.appendRow(H[n]); }
  if (n == 'Students' && s.getRange(1, 6).getValue() != 'watch') s.getRange(1, 6).setValue('watch'); // 舊版升級
  return s;
}
function rows(n) {
  const v = sh(n).getDataRange().getValues(), h = v.shift();
  const z = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return v.map((r, i) => {
    const o = { _r: i + 2 };
    // Sheets 會把 2026-12-02 自動轉成日期，這裡統一轉回文字
    h.forEach((k, j) => o[k] = r[j] instanceof Date ? Utilities.formatDate(r[j], z, "yyyy-MM-dd'T'HH:mm") : String(r[j]));
    if (n == 'Config' && o.key != 'endOpen') o.value = o.value.slice(0, 10);
    if (n == 'Checkins') o.date = o.date.slice(0, 10);
    return o;
  });
}
function cfg() { const o = {}; rows('Config').forEach(r => o[r.key] = r.value); return o; }
function setKV(k, v) {
  const r = rows('Config').find(x => x.key == k);
  const s = sh('Config'), row = r ? r._r : s.getLastRow() + 1;
  if (!r) s.getRange(row, 1).setNumberFormat('@').setValue(k);
  s.getRange(row, 2).setNumberFormat('@').setValue(v);
}
function who(t) {
  const c = CacheService.getScriptCache(), key = 't' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, t));
  const e = c.get(key); if (e) return e;
  const r = JSON.parse(UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + t, { muteHttpExceptions: true }).getContentText());
  if (r.aud !== CLIENT_ID || !r.email) throw new Error('登入驗證失敗，請重新登入');
  const em = r.email.toLowerCase(); c.put(key, em, 1500); return em;
}
// 登入一次後換發「長效登入碼」(365天)，學員按登出才會失效
function auth(q) {
  if (q.session) {
    const P = PropertiesService.getScriptProperties(), v = P.getProperty('S_' + q.session);
    if (!v) throw new Error('登入驗證失敗，請重新登入');
    const a = v.split('|');
    if (Date.now() > +a[1]) { P.deleteProperty('S_' + q.session); throw new Error('登入驗證失敗，請重新登入'); }
    return a[0];
  }
  return who(q.token);
}
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return out({ ok: 'running' }); }
function doPost(e) {
  const L = LockService.getScriptLock(); L.waitLock(25000);
  try { const q = JSON.parse(e.postData.contents); return out(run(q, auth(q))); }
  catch (err) { return out({ error: String(err.message || err) }); }
  finally { L.releaseLock(); }
}

function folder(st) {
  if (st.folderId) try { return DriveApp.getFolderById(st.folderId); } catch (e) {}
  const it = DriveApp.getFoldersByName(ROOT), root = it.hasNext() ? it.next() : DriveApp.createFolder(ROOT);
  const f = root.createFolder(st.name);
  sh('Students').getRange(st._r, 5).setValue(f.getId()); return f;
}
function save(em, date, kind, b64) {
  const st = rows('Students').find(s => s.email == em);
  if (!st) throw new Error('請先儲存名字');
  const nm = date + '_' + st.name + '_' + (kind == 'meal' ? '代餐' : '運動') + '.jpg';
  const file = folder(st).createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', nm));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const col = kind == 'meal' ? 3 : 4, s = sh('Checkins'), r = rows('Checkins').find(x => x.date == date && x.email == em);
  if (r) {
    const old = r[kind == 'meal' ? 'mealId' : 'exId'];
    if (old) try { DriveApp.getFileById(old).setTrashed(true); } catch (e) {}
    s.getRange(r._r, col).setValue(file.getId());
  } else { const a = [date, em, '', '']; a[col - 1] = file.getId(); s.appendRow(a); }
}

function run(q, me) {
  const T = today(), N = nowStr(), C = cfg(), A = me == ADMIN;
  const inRange = C.start && C.end && T >= C.start && T <= C.end;
  switch (q.action) {
    case 'login': {
      if (q.session) throw new Error('請用 Google 登入');
      const s = Utilities.getUuid() + Utilities.getUuid();
      PropertiesService.getScriptProperties().setProperty('S_' + s, me + '|' + (Date.now() + 365 * 864e5));
      return { session: s };
    }
    case 'logout':
      if (q.session) PropertiesService.getScriptProperties().deleteProperty('S_' + q.session);
      return { ok: 1 };
    case 'init': {
      const st = rows('Students'), ck = rows('Checkins');
      const mine = st.find(s => s.email == me), wl = mine && mine.watch ? mine.watch.split(',').filter(Boolean) : [];
      return { cfg: C, isAdmin: A, me: mine || { email: me },
        students: A ? st : undefined,
        watched: A ? [] : st.filter(s => wl.indexOf(s.email) >= 0).map(s => ({ email: s.email, name: s.name, startBF: s.startBF, endBF: s.endBF })),
        checkins: A ? ck : ck.filter(c => c.email == me || wl.indexOf(c.email) >= 0) };
    }
    case 'setwatch': {
      need(A);
      const r = rows('Students').find(s => s.email == String(q.email).toLowerCase());
      if (!r) throw new Error('找不到該學員');
      sh('Students').getRange(r._r, 6).setNumberFormat('@').setValue((q.watch || []).join(','));
      return { ok: 1 };
    }
    case 'setcfg':
      need(A); ['start', 'end', 'endOpen'].forEach(k => setKV(k, q[k] || '')); return { ok: 1 };
    case 'profile': {
      const em = String(A && q.email ? q.email : me).toLowerCase(), r = rows('Students').find(s => s.email == em);
      let name = q.name, sb = q.startBF, eb = q.endBF;
      if (!A) {
        const cs = !r || !C.start || T <= C.start, ce = C.endOpen && N >= C.endOpen && T <= C.end;
        if (!cs) { name = r.name; sb = r.startBF; }
        if (!ce) eb = r ? r.endBF : '';
      }
      name = String(name || '').trim().replace(/[\/\\]/g, '');
      if (!name) throw new Error('請填寫打卡群內名字');
      if (r) {
        sh('Students').getRange(r._r, 2, 1, 3).setValues([[name, sb || '', eb || '']]);
        if (r.folderId && r.name != name) try { DriveApp.getFolderById(r.folderId).setName(name); } catch (e) {}
      } else sh('Students').appendRow([em, name, sb || '', eb || '', '', '']);
      return { ok: 1 };
    }
    case 'photo': {
      if (!A && !inRange) throw new Error('目前不在打卡日期內');
      save(String(A && q.email ? q.email : me).toLowerCase(), A && q.date ? q.date : T, q.kind, q.b64);
      return { ok: 1 };
    }
    case 'del': {
      need(A);
      const r = rows('Checkins').find(x => x.date == q.date && x.email == q.email);
      if (r) {
        const k = q.kind == 'meal' ? 'mealId' : 'exId';
        if (r[k]) try { DriveApp.getFileById(r[k]).setTrashed(true); } catch (e) {}
        sh('Checkins').getRange(r._r, q.kind == 'meal' ? 3 : 4).setValue('');
      }
      return { ok: 1 };
    }
    case 'delstu': {
      need(A);
      const em = String(q.email).toLowerCase(), st = rows('Students').find(s => s.email == em);
      if (!st) throw new Error('找不到該學員');
      rows('Checkins').filter(c => c.email == em).map(c => c._r).sort((a, b) => b - a)
        .forEach(r => sh('Checkins').deleteRow(r));
      if (q.trashPhotos && st.folderId) try { DriveApp.getFolderById(st.folderId).setTrashed(true); } catch (e) {}
      sh('Students').deleteRow(st._r);
      return { ok: 1 };
    }
    case 'thumbs': {
      need(A);
      return { t: q.ids.map(id => {
        try { const b = DriveApp.getFileById(id).getThumbnail();
          return { id, u: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) };
        } catch (e) { return { id, u: '' }; }
      }) };
    }
  }
  throw new Error('未知操作');
}
