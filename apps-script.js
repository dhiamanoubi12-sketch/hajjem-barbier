/**********************************************
 * HAJJEM — Backend Google Apps Script
 * Colle ce fichier dans : Extension > Apps Script
 * (dans la feuille Google), puis Déployer >
 * Nouveau déploiement > Application Web :
 *   - Exécuter en tant que : Moi
 *   - Qui a accès : Toute personne
 * Copie l'URL (…/exec) dans index.html → CONFIG.APP_URL
 **********************************************/

var BAN_CANCEL_MAX = 5;   // >5 annulations -> bloqué
var BAN_RESERVE_MAX = 5;  // >5 réservations actives -> bloqué
var BAN_MINUTES = 30;     // durée du blocage (minutes)
var HEADER_ROW = 1;

function doPost(e) {
  var body = JSON.parse(e.postData.contents);
  var result = { ok: false };

  try {
    if (body.action === 'getData') {
      result = getData();
    } else if (body.action === 'book') {
      result = book(body);
    } else if (body.action === 'cancel') {
      result = cancel(body);
    } else {
      result.message = 'Action inconnue.';
    }
  } catch (err) {
    result.message = 'Erreur serveur : ' + err.message;
  }

  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

function rows_() {
  var sheet = getSheet_();
  var values = sheet.getDataRange().getValues();
  var out = [];
  for (var i = HEADER_ROW; i < values.length; i++) {
    var v = values[i];
    out.push({
      row: i + 1,
      barber: String(v[0] || '').trim(),
      time: fmtTime_(v[1]),
      service: String(v[2] || '').trim(),
      name: String(v[3] || '').trim(),
      phone: String(v[4] || '').trim(),
      condition: String(v[5] || '').trim()
    });
  }
  return out;
}

function parseCreated_(condition) {
  var m = String(condition).match(/@(\d+)$/);
  return m ? parseInt(m[1], 10) : 0;
}

function isCancelled_(condition) {
  return String(condition).indexOf('Annulé') === 0;
}

function banStatus_(phone, rows) {
  var mine = rows.filter(function (r) { return r.phone === phone; });
  var cancels = mine.filter(function (r) { return isCancelled_(r.condition); });
  var actives = mine.filter(function (r) { return !isCancelled_(r.condition); });

  function block(list, max, label) {
    if (list.length > max) {
      var last = Math.max.apply(null, list.map(function (r) { return parseCreated_(r.condition); }));
      var until = last + BAN_MINUTES * 60 * 1000;
      if (Date.now() < until) {
        return { blocked: true, label: label, until: until, count: list.length };
      }
    }
    return null;
  }

  var b = block(cancels, BAN_CANCEL_MAX, 'annulations');
  if (!b) b = block(actives, BAN_RESERVE_MAX, 'réservations actives');

  return {
    cancels: cancels.length,
    actives: actives.length,
    blocked: b,
    blockedReason: b ? b.label : null,
    blockedUntil: b ? b.until : null,
    blockedCount: b ? b.count : null
  };
}

function getData() {
  var rows = rows_();
  return {
    ok: true,
    now: Date.now(),
    rows: rows.map(function (r) {
      return { row: r.row, barber: r.barber, time: r.time, service: r.service, name: r.name, phone: r.phone, condition: r.condition };
    })
  };
}

function book(body) {
  var barber = String(body.barber || '').trim();
  var time = String(body.time || '').trim();
  var service = String(body.service || '').trim();
  var name = String(body.name || '').trim();
  var phone = String(body.phone || '').replace(/\s+/g, '');
  var note = String(body.condition || '').trim();

  if (!name) return { ok: false, message: 'Indique ton nom.' };
  if (!/^[0-9]{8,10}$/.test(phone)) {
    return { ok: false, message: 'Numéro de téléphone invalide (8 chiffres, ex : 20 123 456).' };
  }
  if (!barber || !time || !service) {
    return { ok: false, message: 'Choisis un barbier, un service et un créneau.' };
  }

  var parts = time.split(' ');
  if (parts.length !== 2 || !/^\d{2}\/\d{2}\/\d{4}$/.test(parts[0]) || !/^\d{2}:\d{2}$/.test(parts[1])) {
    return { ok: false, message: 'Créneau invalide.' };
  }

  var appointment = parseDateTime_(parts[0], parts[1]);
  if (!appointment || appointment.getTime() < Date.now()) {
    return { ok: false, message: 'Ce créneau est déjà passé. Choisis un créneau à venir.' };
  }

  var rows = rows_();

  var taken = rows.some(function (r) {
    return r.barber === barber && r.time === time && !isCancelled_(r.condition);
  });
  if (taken) return { ok: false, message: 'Ce créneau vient d\u0027être pris. Choisis-en un autre.' };

  var ban = banStatus_(phone, rows);
  if (ban.blocked) {
    var mins = Math.max(1, Math.ceil((ban.blockedUntil - Date.now()) / 60000));
    return {
      ok: false,
      code: 'banned',
      reason: ban.blockedReason,
      retryAfterMin: mins,
      message: 'Réservation bloquée : trop de ' + ban.blockedReason +
        ' (' + ban.blockedCount + '). Réessaie dans ' + mins + ' min.'
    };
  }

  var condition = 'Confirmé' + (note ? ' — ' + note : '') + '@' + Date.now();
  getSheet_().appendRow([barber, "'" + time, service, name, phone, condition]);

  return { ok: true, message: 'Réservation enregistrée !', condition: condition };
}

function cancel(body) {
  var rowIndex = parseInt(body.row, 10);
  var phone = String(body.phone || '').replace(/\s+/g, '');
  if (!rowIndex) return { ok: false, message: 'Réservation introuvable.' };

  var sheet = getSheet_();
  var current = sheet.getRange(rowIndex, 1, 1, 6).getValues()[0];
  var rowPhone = String(current[4] || '').replace(/\s+/g, '');

  if (rowPhone !== phone) {
    return { ok: false, message: 'Ce numéro ne correspond pas à la réservation.' };
  }
  if (isCancelled_(String(current[5]))) {
    return { ok: false, message: 'Réservation déjà annulée.' };
  }

  var rows = rows_();
  var ban = banStatus_(phone, rows);
  var warning = null;
  if (!ban.blocked && ban.cancels + 1 > BAN_CANCEL_MAX) {
    warning = 'Attention : plus de ' + BAN_CANCEL_MAX + ' annulations -> réservation bloquée 30 min.';
  }

  sheet.getRange(rowIndex, 6).setValue('Annulé@' + Date.now());

  return { ok: true, message: 'Réservation annulée.', warning: warning };
}

function parseDateTime_(d, t) {
  var dp = d.split('/');
  var tp = t.split(':');
  var date = new Date(+dp[2], +dp[1] - 1, +dp[0], +tp[0], +tp[1]);
  return isNaN(date.getTime()) ? null : date;
}

function fmtTime_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) {
    var p = function (n) { return String(n).padStart(2, '0'); };
    return p(v.getDate()) + '/' + p(v.getMonth() + 1) + '/' + v.getFullYear() + ' ' + p(v.getHours()) + ':' + p(v.getMinutes());
  }
  return String(v || '').replace(/^'/, '').trim();
}
