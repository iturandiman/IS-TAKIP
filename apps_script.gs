/**
 * İTÜ Randıman — Departman Şifreli İş Takip Sistemi Backend
 * Şifreler bu tablonun "Şifreler" sekmesinden okunur; YK istediği an oradan değiştirebilir.
 */

const TASKS_SHEET = 'İşler';
const AUTH_SHEET = 'Şifreler';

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

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
