/**
 * Máy chủ đồng bộ tiến độ cho web HSK 7–9 (Google Sheets + Apps Script).
 * Mỗi tài khoản là một dòng trong trang tính "users". Mật khẩu chỉ lưu dạng băm (SHA-256 + muối).
 * Triển khai: Deploy → New deployment → Web app → Execute as: Me · Who has access: Anyone.
 */
const SHEET = 'users';
const HEAD = ['email', 'salt', 'hash', 'tokens', 'updated', 'mt', 'chunks', 'reset', 'data…'];
const CHUNK = 45000; // giới hạn ~50.000 ký tự mỗi ô

function doGet() { return out({ ok: true, app: 'hsk79-sync' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const q = JSON.parse(e.postData.contents || '{}');
    const email = String(q.email || '').trim().toLowerCase();
    const sh = sheet();
    switch (q.action) {
      case 'signup': {
        if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return err('BAD_EMAIL');
        if (String(q.pass || '').length < 6) return err('WEAK');
        if (findRow(sh, email)) return err('EXISTS');
        const salt = Utilities.getUuid();
        sh.appendRow([email, salt, hash(salt, q.pass), '[]', 0, '{}', 0, '']);
        return login(sh, findRow(sh, email));
      }
      case 'login': {
        const r = findRow(sh, email);
        if (!r || hash(cell(sh, r, 2), q.pass) !== cell(sh, r, 3)) return err('BAD_LOGIN');
        return login(sh, r);
      }
      case 'get': {
        const r = auth(sh, email, q.token); if (!r) return err('NOAUTH');
        const n = +cell(sh, r, 7) || 0;
        const data = n ? sh.getRange(r, 9, 1, n).getValues()[0].join('') : '{}';
        return out({ ok: true, data: data, mt: cell(sh, r, 6) || '{}', updated: +cell(sh, r, 5) || 0 });
      }
      case 'put': {
        const r = auth(sh, email, q.token); if (!r) return err('NOAUTH');
        const s = String(q.data || '{}'), parts = [];
        for (let i = 0; i < s.length; i += CHUNK) parts.push(s.slice(i, i + CHUNK));
        const old = +cell(sh, r, 7) || 0;
        if (old > parts.length) sh.getRange(r, 9 + parts.length, 1, old - parts.length).clearContent();
        const need = 8 + parts.length - sh.getMaxColumns();
        if (need > 0) sh.insertColumnsAfter(sh.getMaxColumns(), need);
        if (parts.length) sh.getRange(r, 9, 1, parts.length).setNumberFormat('@').setValues([parts]);
        sh.getRange(r, 5, 1, 3).setValues([[+q.updated || Date.now(), String(q.mt || '{}'), parts.length]]);
        return out({ ok: true });
      }
      case 'logout': {
        const r = auth(sh, email, q.token);
        if (r) setTokens(sh, r, tokens(sh, r).filter(t => t !== q.token));
        return out({ ok: true });
      }
      case 'resetReq': {
        const r = findRow(sh, email);
        if (r) {
          const code = String(Math.floor(100000 + Math.random() * 900000));
          sh.getRange(r, 8).setValue(code + '|' + (Date.now() + 30 * 60000));
          MailApp.sendEmail(email, 'Mã đặt lại mật khẩu HSK 7–9', 'Mã của bạn: ' + code + '\nMã có hiệu lực trong 30 phút.');
        }
        return out({ ok: true });
      }
      case 'reset': {
        const r = findRow(sh, email); if (!r) return err('BAD_CODE');
        const [code, exp] = String(cell(sh, r, 8)).split('|');
        if (!code || code !== String(q.code || '').trim() || Date.now() > +exp) return err('BAD_CODE');
        if (String(q.pass || '').length < 6) return err('WEAK');
        const salt = Utilities.getUuid();
        sh.getRange(r, 2, 1, 3).setValues([[salt, hash(salt, q.pass), '[]']]);
        sh.getRange(r, 8).setValue('');
        return login(sh, r);
      }
    }
    return err('BAD_ACTION');
  } catch (e) {
    return err('SERVER', String(e));
  } finally {
    lock.releaseLock();
  }
}

function sheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}
function findRow(sh, email) {
  if (!email) return 0;
  const n = sh.getLastRow(); if (n < 2) return 0;
  const col = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < col.length; i++) if (String(col[i][0]).toLowerCase() === email) return i + 2;
  return 0;
}
const cell = (sh, r, c) => sh.getRange(r, c).getValue();
const tokens = (sh, r) => { try { return JSON.parse(cell(sh, r, 4) || '[]'); } catch (e) { return []; } };
const setTokens = (sh, r, t) => sh.getRange(r, 4).setValue(JSON.stringify(t.slice(-10)));
function auth(sh, email, token) { const r = findRow(sh, email); return r && token && tokens(sh, r).indexOf(token) >= 0 ? r : 0; }
function login(sh, r) {
  const t = Utilities.getUuid() + Utilities.getUuid();
  setTokens(sh, r, tokens(sh, r).concat([t]));
  return out({ ok: true, email: cell(sh, r, 1), token: t });
}
function hash(salt, pass) {
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + String(pass || ''), Utilities.Charset.UTF_8);
  return b.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const err = (code, msg) => out({ ok: false, code: code, msg: msg || '' });
