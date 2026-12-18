/**
 * İTÜ Randıman — Departman Şifreli İş Takip Sistemi Backend
 * Şifreler bu tablonun "Şifreler" sekmesinden okunur; YK istediği an oradan değiştirebilir.
 */

const TASKS_SHEET = 'İşler';
const AUTH_SHEET = 'Şifreler';
const MEMBERS_SHEET = 'Üyeler';

// OneSignal push bildirimleri
// GÜVENLİK: REST API anahtarı GitHub'a KONMAZ. Apps Script editöründeki kopyada bu satıra gerçek anahtar yazılır.
const ONESIGNAL_APP_ID = 'dade39bb-a318-465b-936b-cbe48333d7ff';
const ONESIGNAL_REST_KEY = 'BURAYA_ONESIGNAL_REST_API_KEY';
const SITE_URL = 'https://iturandiman.github.io/IS-TAKIP/';

function doGet() {
  return jsonResponse({ ok: true, message: 'İTÜ Randıman İş Takip API aktif.' });
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const auth = verifyAuth(ss, b.dept, b.password);
    if (!auth.ok) {
      return jsonResponse({ ok: false, error: 'Departman veya şifre hatalı!' });
    }

    const action = b.action || 'list';
    if (action === 'login' || action === 'list') {
      return jsonResponse({
        ok: true,
        auth: { dept: auth.dept, role: auth.role },
        items: getTasksFor(ss, auth)
      });
    }

    if (action === 'register') {
      const ad = cleanName(b.ad);
      if (ad.length < 2) return jsonResponse({ ok: false, error: 'İsim geçersiz.' });
      registerMember(ss, auth.dept, ad);
      return jsonResponse({ ok: true, uyeler: getMembers(ss, auth) });
    }

    if (action === 'members') {
      return jsonResponse({ ok: true, uyeler: getMembers(ss, auth) });
    }

    if (action === 'create') {
      if (auth.role !== 'YK' && auth.role !== 'Lider') {
        return jsonResponse({ ok: false, error: 'Sadece YK ve ekip kaptanları iş atayabilir.' });
      }
      const targetDept = auth.role === 'YK' ? (b.targetDept || 'YK').trim() : auth.dept;
      const sheet = ss.getSheetByName(TASKS_SHEET);
      const lastRow = sheet.getLastRow();
      const id = 'G-' + (100 + lastRow);
      const today = Utilities.formatDate(new Date(), 'Europe/Istanbul', 'dd.MM.yyyy');
      sheet.appendRow([
        id,
        targetDept,
        (b.baslik || '').trim(),
        (b.aciklama || '').trim(),
        (b.atanan || '').trim(),
        (b.atayan || (auth.dept + ' ' + auth.role)).trim(),
        (b.sonTarih || '').trim(),
        (b.oncelik || 'Orta').trim(),
        'Yapılacak',
        '',
        today
      ]);
      sendPush(
        targetDept,
        (b.atanan || '').trim(),
        '📌 Yeni iş: ' + (b.baslik || '').trim(),
        [
          (b.atanan ? '👤 ' + String(b.atanan).trim() : ''),
          (b.sonTarih ? '📅 Son: ' + String(b.sonTarih).trim() : ''),
          (b.oncelik && b.oncelik !== 'Orta' ? '⚡ ' + String(b.oncelik).trim() : '')
        ].filter(String).join(' · ') || (targetDept + ' departmanına yeni görev atandı.'),
        id
      );
      return jsonResponse({
        ok: true,
        message: 'İş atandı!',
        items: getTasksFor(ss, auth)
      });
    }

    if (action === 'update') {
      const sheet = ss.getSheetByName(TASKS_SHEET);
      const data = sheet.getDataRange().getValues();
      const targetId = String(b.id || '').trim();
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === targetId) {
          const rowDept = String(data[i][1]).trim();
          if (auth.role !== 'YK' && rowDept !== auth.dept) {
            return jsonResponse({ ok: false, error: 'Bu departmanın işini güncelleme yetkin yok.' });
          }
          const today = Utilities.formatDate(new Date(), 'Europe/Istanbul', 'dd.MM.yyyy');
          if (b.durum) sheet.getRange(i + 1, 9).setValue(String(b.durum).trim());
          if (typeof b.not === 'string') sheet.getRange(i + 1, 10).setValue(b.not.trim());
          sheet.getRange(i + 1, 11).setValue(today);
          return jsonResponse({
            ok: true,
            message: 'Güncellendi!',
            items: getTasksFor(ss, auth)
          });
        }
      }
      return jsonResponse({ ok: false, error: 'Görev bulunamadı.' });
    }

    return jsonResponse({ ok: false, error: 'Geçersiz işlem.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function verifyAuth(ss, dept, password) {
  const sheet = ss.getSheetByName(AUTH_SHEET);
  if (!sheet) return { ok: false };
  const rows = sheet.getDataRange().getValues();
  const d = String(dept || '').trim();
  const p = String(password || '').trim();
  for (let i = 1; i < rows.length; i++) {
    const rDept = String(rows[i][0] || '').trim();
    const rRole = String(rows[i][1] || '').trim();
    const rPass = String(rows[i][2] || '').trim();
    if (rDept === d && rPass === p && p !== '') {
      return { ok: true, dept: rDept, role: rRole };
    }
  }
  return { ok: false };
}

function getTasksFor(ss, auth) {
  const sheet = ss.getSheetByName(TASKS_SHEET);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const items = [];
  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    if (!r[0] && !r[2]) continue;
    const dept = String(r[1] || '').trim();
    if (auth.role !== 'YK' && dept !== auth.dept) continue;
    items.push({
      id: String(r[0] || ''),
      dept: dept,
      baslik: String(r[2] || ''),
      aciklama: String(r[3] || ''),
      atanan: String(r[4] || ''),
      atayan: String(r[5] || ''),
      sonTarih: String(r[6] || ''),
      oncelik: String(r[7] || 'Orta'),
      durum: String(r[8] || 'Yapılacak'),
      not: String(r[9] || ''),
      guncelleme: String(r[10] || '')
    });
  }
  return items;
}

/**
 * Adına atanan kişi hangi departmanda olursa olsun (YK dahil) bildirimi alır.
 * "Deniz Yılmaz" → o tam ad, her departmanda.
 * "Deniz" → iş departmanındaki Deniz'ler + tam adı "deniz" olarak kayıtlı herkes.
 * "Deniz, Ali" → ikisi. Boş / "Herkes" → işin departmanındaki herkes.
 */
function buildFilters(dept, atanan) {
  const deptF = { field: 'tag', key: 'dept', relation: '=', value: dept };
  const names = String(atanan || '').split(/[,;\/&+]| ve /i).map(normName).filter(n => n && n !== 'herkes');
  if (!names.length) return [deptF];
  const groups = [];
  names.forEach(n => {
    groups.push([{ field: 'tag', key: 'ad', relation: '=', value: n }]);
    if (n.indexOf(' ') === -1) groups.push([deptF, { field: 'tag', key: 'ilk', relation: '=', value: n }]);
  });
  const f = [];
  groups.forEach((g, i) => { if (i > 0) f.push({ operator: 'OR' }); g.forEach(x => f.push(x)); });
  return f;
}

function cleanName(s) { return String(s || '').replace(/\s+/g, ' ').trim().slice(0, 40); }
function normName(s) {
  return cleanName(s).replace(/I/g, 'ı').replace(/İ/g, 'i').toLowerCase();
}

function membersSheet(ss) {
  let sh = ss.getSheetByName(MEMBERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(MEMBERS_SHEET);
    sh.appendRow(['Departman', 'Ad', 'Kayıt']);
  }
  return sh;
}

function registerMember(ss, dept, ad) {
  const sh = membersSheet(ss);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === dept && normName(rows[i][1]) === normName(ad)) return;
  }
  sh.appendRow([dept, ad, Utilities.formatDate(new Date(), 'Europe/Istanbul', 'dd.MM.yyyy')]);
}

function getMembers(ss, auth) {
  const sh = ss.getSheetByName(MEMBERS_SHEET);
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[1]) // tüm üyeler: başka departmandan / YK'dan kişiye de iş atanabilsin
    .map(r => ({ dept: String(r[0]).trim(), ad: cleanName(r[1]) }));
}

/** Departman etiketi (tag: dept) eşleşen tüm abonelere push gönderir. Hata olursa iş atamayı bozmaz. */
function sendPush(dept, atanan, title, message, taskId) {
  if (!ONESIGNAL_REST_KEY || ONESIGNAL_REST_KEY.indexOf('BURAYA_') === 0) return;
  try {
    const res = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
      method: 'post',
      contentType: 'application/json',
      headers: { Authorization: 'Key ' + ONESIGNAL_REST_KEY },
      muteHttpExceptions: true,
      payload: JSON.stringify({
        app_id: ONESIGNAL_APP_ID,
        target_channel: 'push',
        filters: buildFilters(dept, atanan),
        headings: { en: title, tr: title },
        contents: { en: message, tr: message },
        url: SITE_URL + '?gorev=' + encodeURIComponent(taskId),
        chrome_web_icon: SITE_URL + 'icon-192.png'
      })
    });
    console.log('OneSignal', res.getResponseCode(), res.getContentText());
  } catch (err) {
    console.error('OneSignal hata: ' + err);
  }
}

/** Editörden bir kez çalıştır: izin ister ve seçtiğin departmana test bildirimi yollar. */
function testBildirim() {
  sendPush('YK', '', '🔔 Test bildirimi', 'Randıman İş Takip bildirimleri çalışıyor!', 'TEST');
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
