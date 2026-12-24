const GITHUB_REPO_ = 'GromitElGato/garmin-sync-prive';

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Acties')
    .addItem('Update Schoenen', 'updateShoesDistance')
    .addItem('Initialiseer Schoenen', 'initialiseerSchoenenTracking')
    .addItem('Installeer wijzigingstrigger', 'installeerOnChangeTrigger')
    .addToUi();

  // Schoenentotalen over alle jaartabbladen in één keer herberekenen.
  updateShoesDistance();
}


function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const column = e.range.getColumn();

  if (row < 2) return;

  // Kolom C = afstand, kolom E = schoen
  if (column === 3 || column === 5) {
    updateShoesDistance(sheet);
  }
}


/*
 * Wordt aangeroepen door de installeerbare onChange-trigger.
 * Zo worden schoenentotalen ook herberekend als een rij wordt verwijderd.
 */
function onChange(e) {
  if (!e) return;

  const t = e.changeType;

  if (t === 'REMOVE_ROW' || t === 'INSERT_ROW' || t === 'EDIT' || t === 'OTHER') {
    updateShoesDistance();
  }
}


/*
 * Installeer deze functie één keer.
 * Bestaande onChange-triggers worden eerst verwijderd.
 */
function installeerOnChangeTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'onChange') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger('onChange').forSpreadsheet(ss).onChange().create();

  Logger.log('onChange-trigger succesvol geïnstalleerd.');
}


function processRow(sheet, row) {
  const values = sheet.getRange(row, 1, 1, 6).getValues()[0];
  const activityName = values[1];

  if (!activityName || !activityName.toString().toLowerCase().includes('wandeling')) {
    sheet.deleteRow(row);
    return;
  }

  const distance = Number(values[2]) || 0;
  const link = values[5];

  if (link && typeof link === 'string' && link.startsWith('http')) {
    const richLink = SpreadsheetApp.newRichTextValue()
      .setText('Garmin')
      .setLinkUrl(link)
      .build();
    sheet.getRange(row, 6).setRichTextValue(richLink);
  }

  sheet.getRange(row, 3).setValue(Math.round(distance));
  sheet.getRange(row, 3).setNumberFormat('0');

  updateShoesDistance(sheet);
}


/*
 * Geeft alle jaartabbladen terug (2026, 2027, ...).
 */
function yearSheets_(ss) {
  ss = ss || SpreadsheetApp.getActiveSpreadsheet();

  return ss.getSheets().filter(function(sh) {
    return /^\d{4}$/.test(sh.getName());
  });
}


/*
 * Bereken de kilometerstand per schoen.
 *
 * Totaal per schoen = basisstand (eenmalig opgeslagen bij de initialisatie)
 *   + wandelingen in het startjaar vanaf de opgeslagen startregel
 *   + alle wandelingen in latere jaartabbladen (2027, 2028, ...).
 * Jaartabbladen van vóór het startjaar worden niet meegeteld, zodat
 * historische kilometerstanden onaangeroerd blijven.
 * BLANCO wordt nooit als schoen meegerekend.
 *
 * Met een tabblad als argument (bijv. vanuit onEdit) wordt alleen herberekend
 * als dat een jaartabblad is. Zonder argument wordt altijd herberekend.
 */
function updateShoesDistance(sheet) {
  if (sheet && !/^\d{4}$/.test(sheet.getName())) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shoesSheet = ss.getSheetByName('Schoenen');
  if (!shoesSheet) return;

  const properties = PropertiesService.getScriptProperties();
  const baseData = properties.getProperty('SCHOENEN_BASISSTAND');

  // Schoenen zijn nog niet geïnitialiseerd.
  if (!baseData) return;

  const baseKm = JSON.parse(baseData);

  // Bestaande installaties hebben alleen SCHOENEN_START_RIJ_2026: startjaar is dan 2026.
  const startYear = Number(properties.getProperty('SCHOENEN_START_JAAR')) || 2026;
  const startRow =
    Number(properties.getProperty('SCHOENEN_START_RIJ')) ||
    Number(properties.getProperty('SCHOENEN_START_RIJ_2026')) ||
    2;

  const shoeLastRow = shoesSheet.getLastRow();
  if (shoeLastRow < 2) return;

  const shoes = shoesSheet.getRange(2, 1, shoeLastRow - 1, 2).getValues();

  // Nieuwe kilometers berekenen over alle relevante jaartabbladen
  const addedKm = {};

  yearSheets_(ss).forEach(function(yearSheet) {
    const year = Number(yearSheet.getName());
    if (year < startYear) return;

    const firstRow = (year === startYear) ? startRow : 2;
    const lastRow = yearSheet.getLastRow();
    if (lastRow < firstRow) return;

    const activities = yearSheet.getRange(firstRow, 3, lastRow - firstRow + 1, 3).getValues();

    activities.forEach(function(row) {
      const distanceMeters = Number(row[0]) || 0;
      const shoeName = String(row[2] || '').trim();

      // Geen schoen of BLANCO: activiteit telt niet mee.
      if (!shoeName || shoeName === 'BLANCO' || distanceMeters <= 0) return;

      if (!addedKm[shoeName]) addedKm[shoeName] = 0;
      addedKm[shoeName] += distanceMeters / 1000;
    });
  });

  // Basisstand + nieuwe kilometers
  const result = shoes.map(function(row) {
    const shoeName = String(row[0] || '').trim();

    if (!shoeName) return [''];

    // BLANCO blijft altijd 0.
    if (shoeName === 'BLANCO') return [0];

    const startKm = Number(baseKm[shoeName]) || 0;
    const newKm = Number(addedKm[shoeName]) || 0;

    return [Math.round((startKm + newKm) * 100) / 100];
  });

  shoesSheet.getRange(2, 2, result.length, 1).setValues(result);
}


/*
 * Geeft de schoenenlijst terug aan de webapp (Schoenen!A2:A).
 * Nieuwe schoenen verschijnen automatisch in de webapp.
 */
function getShoesList() {
  const shoesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Schoenen');
  if (!shoesSheet) return [];

  const lastRow = shoesSheet.getLastRow();
  if (lastRow < 2) return [];

  const values = shoesSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const shoes = [];

  values.forEach(function(row) {
    const shoe = String(row[0] || '').trim();
    if (shoe) shoes.push(shoe);
  });

  return shoes;
}


/*
 * Versleten schoenen (lang indrukken in de app). De lijst staat in Script Properties,
 * zodat ze op al je toestellen hetzelfde is. Versleten schoenen blijven gewoon in het
 * tabblad Schoenen staan en tellen hun kilometers verder mee.
 */
function getDeadShoes_() {
  try {
    const list = JSON.parse(PropertiesService.getScriptProperties().getProperty('SCHOENEN_VERSLETEN') || '[]');
    return Array.isArray(list) ? list : [];
  } catch (e) {
    return [];
  }
}


function setShoeDead_(name, dead) {
  name = String(name || '').trim();
  if (!name || name === 'BLANCO') return;

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const list = getDeadShoes_().filter(function(n) { return n !== name; });
    if (dead) list.push(name);
    PropertiesService.getScriptProperties().setProperty('SCHOENEN_VERSLETEN', JSON.stringify(list));
  } finally {
    lock.releaseLock();
  }
}


/*
 * Geeft per schoen de totale kilometers terug aan de webapp
 * (Schoenen!A = naam, Schoenen!B = kilometers). BLANCO wordt overgeslagen.
 */
function getShoesTotals() {
  const shoesSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Schoenen');
  if (!shoesSheet) return [];

  const lastRow = shoesSheet.getLastRow();
  if (lastRow < 2) return [];

  const out = [];

  shoesSheet.getRange(2, 1, lastRow - 1, 2).getValues().forEach(function(row) {
    const name = String(row[0] || '').trim();
    if (!name || name === 'BLANCO') return;
    out.push({ n: name, km: Number(row[1]) || 0 });
  });

  return out;
}


/*
 * Datum (yyyy-MM-dd) van de laatste wandeling: de nieuwste datum in kolom A
 * van het meest recente jaartabblad (2026, 2027, ...).
 */
function getLastWalkDate() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();

  const yearSheets = ss.getSheets()
    .filter(function(sh) { return /^\d{4}$/.test(sh.getName()); })
    .sort(function(a, b) { return Number(b.getName()) - Number(a.getName()); });

  for (let i = 0; i < yearSheets.length; i++) {
    const sh = yearSheets[i];
    const lastRow = sh.getLastRow();
    if (lastRow < 2) continue;

    let newest = null;
    sh.getRange(2, 1, lastRow - 1, 1).getValues().forEach(function(row) {
      const v = row[0];
      if (v instanceof Date && !isNaN(v.getTime()) && (!newest || v > newest)) newest = v;
    });

    if (newest) return Utilities.formatDate(newest, tz, 'yyyy-MM-dd');
  }

  return '';
}


/*
 * Leest een datumcel. Oudere jaartabbladen (2020-2025) hebben soms datums als tekst
 * ("14/03/2022", "14-03-2022 18:30", "2022-03-14") of als serienummer in plaats van
 * een echte datum. Geeft een Date terug, of null als het niet te lezen is.
 */
function parseDateCell_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;

  if (typeof v === 'number') {
    if (v < 20000 || v > 80000) return null;
    const d = new Date(Math.round((v - 25569) * 86400) * 1000);
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes());
  }

  const s = String(v || '').trim();
  if (!s) return null;

  // "January 13, 2024 at 03:29PM" (Engels) of "Januari 1, 2020 at 03:17PM" (Nederlands)
  let m = s.match(/^([A-Za-z]+)\s+(\d{1,2}),?\s+(\d{4})(?:\s+(?:at|om)\s+(\d{1,2}):(\d{2})\s*([AaPp][Mm])?)?/);
  if (m) {
    const months = { jan: 0, feb: 1, mar: 2, apr: 3, may: 4, mei: 4, jun: 5, jul: 6, aug: 7, sep: 8, oct: 9, okt: 9, nov: 10, dec: 11 };
    const mon = months[m[1].substring(0, 3).toLowerCase()];
    if (mon !== undefined) {
      let h = Number(m[4]) || 0;
      const ap = (m[6] || '').toLowerCase();
      if (ap === 'pm' && h < 12) h += 12;
      if (ap === 'am' && h === 12) h = 0;
      return new Date(Number(m[3]), mon, Number(m[2]), h, Number(m[5]) || 0);
    }
  }

  m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})(?:[ T,]+(\d{1,2})[:.](\d{2}))?/);
  if (m) {
    const y = Number(m[3]) < 100 ? 2000 + Number(m[3]) : Number(m[3]);
    return new Date(y, Number(m[2]) - 1, Number(m[1]), Number(m[4]) || 0, Number(m[5]) || 0);
  }

  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T]+(\d{1,2}):(\d{2}))?/);
  if (m) {
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4]) || 0, Number(m[5]) || 0);
  }

  return null;
}


/*
 * Leest een afstandscel en geeft meters terug. In 2026 staat de afstand in meter.
 * In oudere tabbladen kan het in kilometer staan (bijv. 5,2 of "5,2 km"): een
 * waarde onder de 100 wordt daar als kilometer gelezen.
 */
function parseDistanceCell_(v, year) {
  let n;

  if (typeof v === 'number') {
    n = v;
  } else {
    const t = String(v || '').replace(/[^0-9,.\-]/g, '').replace(',', '.');
    n = parseFloat(t);
  }

  if (!isFinite(n) || n <= 0) return 0;
  if (year < 2026 && n < 100) return Math.round(n * 1000);
  return Math.round(n);
}


/*
 * Alle wandelingen uit de jaartabbladen (2020, ..., 2026, 2027, ...), nieuwste eerst.
 * A = datum + tijd, B = activiteitsnaam, C = afstand in meter, F = link (Garmin of Strava).
 */
function getWalks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const out = [];
  // Nulpunt van sheet-duurcellen (30 dec 1899) in de tijdzone van de sheet
  let epochMs = 0;
  try { epochMs = Utilities.parseDate('1899-12-30 00:00:00', tz, 'yyyy-MM-dd HH:mm:ss').getTime(); } catch (e) { epochMs = Date.UTC(1899, 11, 30); }

  ss.getSheets().forEach(function(sh) {
    const tabName = sh.getName().trim();
    if (!/^\d{4}$/.test(tabName)) return;
    const year = Number(tabName);

    const lastRow = sh.getLastRow();
    if (lastRow < 2) return;

    const n = lastRow - 1;
    const vals = sh.getRange(2, 1, n, 4).getValues();
    const durDisp = sh.getRange(2, 4, n, 1).getDisplayValues();
    const lastCol = sh.getLastColumn();

    // Kolom "Plaats": zoek op de naam in de kopregel (staat per jaartab op een andere plek)
    let placeCol = -1;
    if (lastCol >= 1) {
      const head = sh.getRange(1, 1, 1, lastCol).getValues()[0];
      for (let c = 0; c < head.length; c++) {
        if (String(head[c]).trim().toLowerCase() === 'plaats') { placeCol = c; break; }
      }
    }
    const places = placeCol >= 0 ? sh.getRange(2, placeCol + 1, n, 1).getValues() : null;
    const rich = lastCol >= 4 ? sh.getRange(2, 4, n, lastCol - 3).getRichTextValues() : null;
    const forms = lastCol >= 4 ? sh.getRange(2, 4, n, lastCol - 3).getFormulas() : null;

    for (let i = 0; i < n; i++) {
      const date = parseDateCell_(vals[i][0]);
      if (!date) continue;

      out.push({
        t: date.getTime(),
        d: Utilities.formatDate(date, tz, "yyyy-MM-dd'T'HH:mm"),
        m: parseDistanceCell_(vals[i][2], year),
        n: String(vals[i][1] || '').trim(),
        u: rich ? linkFromRow_(rich[i], forms[i]) : '',
        p: places ? String(places[i][0] || '').trim() : '',
        s: durationSeconds_(vals[i][3], durDisp[i][0], epochMs)
      });
    }
  });

  out.sort(function(a, b) { return b.t - a.t; });

  return out.map(function(w) { return { d: w.d, m: w.m, n: w.n, u: w.u, p: w.p, s: w.s }; });
}


/*
 * Duur van een wandeling (kolom "Tijd") in seconden, of null.
 * Ondersteunt duurcellen ([h]:mm:ss), tijdcellen (h:mm), getallen (dagfractie)
 * en tekst zoals "1 hour, 25 minutes, 57 seconds" of "1:25:57".
 */
function durationSeconds_(v, disp, epochMs) {
  const d = String(disp || '').trim();
  if (v instanceof Date) {
    let m = d.match(/^(\d+):(\d{2}):(\d{2})$/);
    if (m) return Number(m[1]) * 3600 + Number(m[2]) * 60 + Number(m[3]);
    m = d.match(/^(\d+):(\d{2})$/);
    if (m) {
      const hh = Number(m[1]), mm = Number(m[2]);
      const totalH = (v.getTime() - epochMs) / 3600000;
      const days = Math.max(0, Math.round((totalH - hh - mm / 60) / 24));
      return (days * 24 + hh) * 3600 + mm * 60;
    }
    const sec = Math.round((v.getTime() - epochMs) / 1000);
    return sec > 0 ? sec : null;
  }
  if (typeof v === 'number') return v > 0 ? Math.round(v * 86400) : null;

  const t = String(v || '').trim();
  if (!t) return null;
  const hm = t.match(/^(\d+):(\d{2})(?::(\d{2}))?$/);
  if (hm) return Number(hm[1]) * 3600 + Number(hm[2]) * 60 + Number(hm[3] || 0);
  const h = t.match(/(\d+)\s*(?:hours?|uur|uren|h)\b/i);
  const mi = t.match(/(\d+)\s*(?:minutes?|minuten|minuut|min)\b/i);
  const se = t.match(/(\d+)\s*(?:seconds?|seconden|seconde|sec|s)\b/i);
  if (!h && !mi && !se) return null;
  return (h ? Number(h[1]) * 3600 : 0) + (mi ? Number(mi[1]) * 60 : 0) + (se ? Number(se[1]) : 0);
}


/*
 * Diagnose: toont per tabblad hoeveel rijen er zijn en hoeveel daarvan als wandeling
 * worden herkend. Voor rijen die wegvallen worden voorbeelden getoond.
 * Uitvoeren in Apps Script en het Uitvoeringslogboek bekijken.
 */
function diagnoseWalks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ss.getSheets().forEach(function(sh) {
    const name = sh.getName();
    const looksLikeYear = /\d{4}/.test(name);
    const isYearTab = /^\d{4}$/.test(name.trim());
    const lastRow = sh.getLastRow();

    if (!looksLikeYear) return;

    if (!isYearTab) {
      Logger.log('Tabblad "' + name + '" wordt GENEGEERD (naam is niet exact een jaartal).');
      return;
    }

    if (lastRow < 2) {
      Logger.log('Tabblad ' + name + ': leeg.');
      return;
    }

    const vals = sh.getRange(2, 1, lastRow - 1, 3).getValues();
    let ok = 0;
    const bad = [];

    vals.forEach(function(r, i) {
      if (parseDateCell_(r[0])) ok++;
      else if (r[0] !== '' && bad.length < 3) bad.push('rij ' + (i + 2) + ': ' + JSON.stringify(r[0]));
    });

    Logger.log('Tabblad ' + name + ': ' + vals.length + ' rijen, ' + ok + ' herkend.' +
      (bad.length ? ' Niet-herkende datums: ' + bad.join(' | ') : ''));
    Logger.log('  Voorbeeld rij 2: ' + JSON.stringify(vals[0]));
  });
}


/*
 * Zoekt de activiteitslink in een rij (kolom D en verder). Kolom F heeft voorrang.
 * Herkent een link op de cel, een =HYPERLINK("url";"tekst")-formule en een URL als gewone tekst.
 */
function linkFromRow_(richCells, formulaCells) {
  // Volgorde: F (index 2 vanaf kolom D), daarna de rest.
  const order = [2];
  for (let c = 0; c < richCells.length; c++) if (c !== 2) order.push(c);

  for (let k = 0; k < order.length; k++) {
    const c = order[k];
    if (c >= richCells.length) continue;

    const f = String(formulaCells[c] || '');
    const fm = f.match(/HYPERLINK\(\s*"([^"]+)"/i);
    if (fm) return fm[1];

    const url = linkFromRichText_(richCells[c]);
    if (url) return url;
  }

  return '';
}


/*
 * Diagnose voor ontbrekende links: toont per jaartabblad de eerste rijen, kolom D t/m H,
 * met waarde, formule en eventuele link.
 */
function diagnoseLinks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  yearSheets_(ss).forEach(function(sh) {
    const lastRow = sh.getLastRow();
    const lastCol = Math.min(sh.getLastColumn(), 10);
    if (lastRow < 2 || lastCol < 1) return;

    const rows = Math.min(2, lastRow - 1);
    const vals = sh.getRange(2, 1, rows, lastCol).getValues();
    const forms = sh.getRange(2, 1, rows, lastCol).getFormulas();
    const rich = sh.getRange(2, 1, rows, lastCol).getRichTextValues();

    Logger.log('Tabblad ' + sh.getName() + ' (kolommen: ' + sh.getLastColumn() + ')');
    for (let r = 0; r < rows; r++) {
      for (let c = 3; c < lastCol; c++) {
        Logger.log('  rij ' + (r + 2) + ' kol ' + String.fromCharCode(65 + c) +
          ': waarde=' + JSON.stringify(vals[r][c]) +
          ' formule=' + JSON.stringify(forms[r][c]) +
          ' link=' + JSON.stringify(linkFromRichText_(rich[r][c])));
      }
    }
  });
}


function linkFromRichText_(rt) {
  if (!rt) return '';

  let url = rt.getLinkUrl();

  if (!url) {
    rt.getRuns().forEach(function(run) {
      if (!url && run.getLinkUrl()) url = run.getLinkUrl();
    });
  }

  if (!url) {
    const text = String(rt.getText() || '').trim();
    if (/^https?:\/\//i.test(text)) url = text;
  }

  return url || '';
}


/*
 * Start Garmin-sync met de gekozen schoen.
 * De keuze wordt tijdelijk opgeslagen in Script Properties.
 * BLANCO wordt intern als lege keuze opgeslagen.
 */
function startGarminSync(selectedShoe) {
  const shoe = String(selectedShoe || '').trim();
  const properties = PropertiesService.getScriptProperties();

  if (shoe && shoe !== 'BLANCO') {
    properties.setProperty('GARMIN_SELECTED_SHOE', shoe);
  } else {
    properties.setProperty('GARMIN_SELECTED_SHOE', '');
  }

  const token = properties.getProperty('GITHUB_TOKEN');
  const repoUrl = 'https://api.github.com/repos/' + GITHUB_REPO_;
  const headers = { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json' };

  // Standaard bestandsnaam van de workflow. Bestaat die niet, dan wordt de enige
  // workflow van de repo gebruikt (of een fout met de gevonden namen).
  let workflow = 'test-garmin.yml';

  const check = UrlFetchApp.fetch(repoUrl + '/actions/workflows/' + workflow, {
    headers: headers, muteHttpExceptions: true
  });

  if (check.getResponseCode() === 404) {
    const list = UrlFetchApp.fetch(repoUrl + '/actions/workflows', {
      headers: headers, muteHttpExceptions: true
    });

    if (list.getResponseCode() !== 200) {
      throw new Error('GitHub fout: ' + list.getResponseCode() + ' - ' + list.getContentText());
    }

    const flows = (JSON.parse(list.getContentText()).workflows || [])
      .filter(function(w) { return w.state === 'active'; });

    if (flows.length === 1) {
      workflow = String(flows[0].id);
    } else {
      throw new Error('Workflow test-garmin.yml niet gevonden. Beschikbaar: ' +
        flows.map(function(w) { return w.path; }).join(', '));
    }
  }

  const response = UrlFetchApp.fetch(repoUrl + '/actions/workflows/' + workflow + '/dispatches', {
    method: 'post',
    headers: headers,
    contentType: 'application/json',
    payload: JSON.stringify({ ref: 'main' }),
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 204) {
    throw new Error(
      'GitHub fout: ' + response.getResponseCode() + ' - ' + response.getContentText()
    );
  }

  return 'Garmin Sync gestart.';
}


/*
 * Diagnose voor "GitHub fout: 404". Uitvoeren in Apps Script en het Uitvoeringslogboek bekijken.
 * Controleert of het token de repo en de workflow kan zien.
 */
function diagnoseGitHub() {
  const token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  const repo = GITHUB_REPO_;

  Logger.log('Token aanwezig: ' + (token ? 'ja (begint met ' + token.substring(0, 11) + '...)' : 'NEE'));

  [
    ['https://api.github.com/user', 'Token geldig?'],
    ['https://api.github.com/repos/' + repo, 'Repo zichtbaar?'],
    ['https://api.github.com/repos/' + repo + '/actions/workflows', 'Workflows in de repo']
  ].forEach(function(item) {
    const r = UrlFetchApp.fetch(item[0], {
      headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json' },
      muteHttpExceptions: true
    });
    Logger.log(item[1] + ' -> HTTP ' + r.getResponseCode());
    Logger.log(r.getContentText().substring(0, 600));
  });
}


/*
 * API voor de app (GitHub Pages).
 *
 * Elke aanvraag moet de juiste app-sleutel meesturen.
 * De sleutel maak je één keer aan met maakAppSleutel().
 */
function doGet(e) {
  const p = (e && e.parameter) || {};

  if (!p.action) {
    return ContentService.createTextOutput('Garmin Sync API');
  }

  return handleApi_(p);
}


/*
 * Verwerkt een aanvraag van de app (action + key), via GET of POST.
 */
function handleApi_(p) {
  try {
    const expected = PropertiesService.getScriptProperties().getProperty('APP_SLEUTEL');

    if (!expected) {
      return createJsonResponse({
        success: false,
        error: 'Er is nog geen app-sleutel. Voer maakAppSleutel() uit in Apps Script.'
      });
    }

    if (!p.key || p.key !== expected) {
      return createJsonResponse({ success: false, code: 'BAD_KEY', error: 'Ongeldige sleutel.' });
    }

    if (p.action === 'shoes') {
      return createJsonResponse({ success: true, shoes: getShoesList(), dead: getDeadShoes_() });
    }

    if (p.action === 'dead') {
      setShoeDead_(p.shoe, p.value === true || p.value === 'true');
      return createJsonResponse({ success: true, dead: getDeadShoes_() });
    }

    if (p.action === 'totals') {
      return createJsonResponse({ success: true, shoes: getShoesTotals(), last: getLastWalkDate() });
    }

    if (p.action === 'walks') {
      return createJsonResponse({ success: true, walks: getWalks() });
    }

    if (p.action === 'sync') {
      const message = startGarminSync(p.shoe);
      return createJsonResponse({ success: true, message: message });
    }

    return createJsonResponse({ success: false, error: 'Onbekende actie.' });

  } catch (error) {
    return createJsonResponse({ success: false, error: String(error.message || error) });
  }
}


/*
 * Voer deze functie ÉÉN keer uit (Uitvoeren-knop in de editor).
 * De sleutel verschijnt in het Uitvoeringslogboek onderaan.
 */
function maakAppSleutel() {
  const key = Utilities.getUuid().replace(/-/g, '').substring(0, 20);
  PropertiesService.getScriptProperties().setProperty('APP_SLEUTEL', key);
  Logger.log('Jouw app-sleutel: ' + key);
}


/* Toont de bestaande sleutel opnieuw in het Uitvoeringslogboek. */
function toonAppSleutel() {
  Logger.log('Jouw app-sleutel: ' + PropertiesService.getScriptProperties().getProperty('APP_SLEUTEL'));
}


function doPost(e) {
  let lock = null;

  try {
    const data = JSON.parse(e.postData.contents);

    // Aanvragen van de app (action + key) gaan naar de app-API.
    // Aanvragen van de Garmin-workflow (token + activiteit) volgen hieronder.
    if (data && data.action) {
      return handleApi_(data);
    }

    const properties = PropertiesService.getScriptProperties();
    const expectedToken = properties.getProperty('GARMIN_SYNC_TOKEN');

    if (!data.token || data.token !== expectedToken) {
      return createJsonResponse({ success: false, error: 'Ongeldige synchronisatietoken.' });
    }

    const activityId = String(data.activity_id || '');
    const activityName = String(data.activity_name || 'Wandelen');
    const startTime = data.start_time;
    const distance = Number(data.distance) || 0;
    const duration = Number(data.duration) || 0;
    const link = String(data.link || '');

    if (!activityId || !startTime || !link) {
      return createJsonResponse({
        success: false,
        error: 'Verplichte Garmin-gegevens ontbreken.'
      });
    }

    const date = new Date(startTime);

    if (isNaN(date.getTime())) {
      return createJsonResponse({ success: false, error: 'Ongeldige startdatum.' });
    }

    const cutoffDate = new Date(2026, 8, 15, 0, 0, 0);

    if (date < cutoffDate) {
      return createJsonResponse({
        success: true,
        added: false,
        message: 'Garmin-activiteit vóór 15/09/2026 wordt niet geïmporteerd.',
        activity_id: activityId
      });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // ---------------- SLOT ----------------
    // Slechts één aanvraag tegelijk mag de historiek controleren en de rij toevoegen.
    // Zo kan dezelfde wandeling niet dubbel in de sheet komen als er twee aanvragen
    // tegelijk binnenkomen (bijvoorbeeld bij dubbel starten).

    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    // ---------------- GARMIN HISTORIEK ----------------

    let historySheet = ss.getSheetByName('GarminHistoriek');

    if (!historySheet) {
      historySheet = ss.insertSheet('GarminHistoriek');
      historySheet.getRange('A1').setValue('Garmin Activity ID');
    }

    const historyLastRow = historySheet.getLastRow();

    if (historyLastRow >= 2) {
      const historyIds = historySheet.getRange(2, 1, historyLastRow - 1, 1).getValues();
      const alreadyExists = historyIds.some(function(row) {
        return String(row[0]) === activityId;
      });

      if (alreadyExists) {
        return createJsonResponse({
          success: true,
          added: false,
          message: 'Garmin-activiteit staat in historiek en wordt niet opnieuw toegevoegd.',
          activity_id: activityId
        });
      }
    }

    // ---------------- WERKBLAD ----------------
    // Standaard het jaartabblad van de wandeling (2026, 2027, ...).
    // Een jaartabblad dat nog niet bestaat wordt aangemaakt op basis van het vorige jaar.
    // Een expliciet meegestuurde naam die geen jaartal is (bijv. een testblad) wordt gebruikt zoals opgegeven.

    let sheetName = String(data.sheet || '').trim();

    if (!sheetName || /^\d{4}$/.test(sheetName)) {
      sheetName = Utilities.formatDate(date, ss.getSpreadsheetTimeZone(), 'yyyy');
    }

    let sheet = ss.getSheetByName(sheetName);

    if (!sheet && /^\d{4}$/.test(sheetName)) {
      maakNieuwJaarTab(sheetName);
      sheet = ss.getSheetByName(sheetName);
    }

    if (!sheet) {
      return createJsonResponse({
        success: false,
        error: 'Werkblad "' + sheetName + '" bestaat niet.'
      });
    }

    // ---------------- GESELECTEERDE SCHOEN ----------------

    let selectedShoe = String(properties.getProperty('GARMIN_SELECTED_SHOE') || '').trim();

    // BLANCO mag nooit als echte schoen in de activiteit terechtkomen.
    if (selectedShoe === 'BLANCO') selectedShoe = '';

    // ---------------- DUUR ----------------

    const totalSeconds = Math.round(duration);
    const hours = Math.floor(totalSeconds / 3600);
    const minutes = Math.floor((totalSeconds % 3600) / 60);
    const seconds = totalSeconds % 60;

    const durationText =
      hours + ':' + String(minutes).padStart(2, '0') + ':' + String(seconds).padStart(2, '0');

    // ---------------- NIEUWE RIJ ----------------
    // A = datum, B = activiteit, C = afstand, D = duur, E = schoen, F = Garmin-link

    const newRow = sheet.getLastRow() + 1;

    sheet.getRange(newRow, 1, 1, 5).setValues([[
      date,
      activityName,
      Math.round(distance),
      durationText,
      selectedShoe
    ]]);

    // Opmaak van vorige rij (A t/m D) overnemen
    if (newRow > 2) {
      for (let col = 1; col <= 4; col++) {
        sheet.getRange(newRow - 1, col)
          .copyTo(sheet.getRange(newRow, col), { formatOnly: true });
      }
    }

    // ---------------- GARMIN-LINK IN KOLOM F ----------------

    const richLink = SpreadsheetApp.newRichTextValue()
      .setText('Garmin')
      .setLinkUrl(link)
      .build();

    sheet.getRange(newRow, 6).setRichTextValue(richLink);

    // Opmaak van F3 overnemen
    sheet.getRange(3, 6).copyTo(sheet.getRange(newRow, 6), { formatOnly: true });

    // Garmin-link opnieuw instellen
    sheet.getRange(newRow, 6).setRichTextValue(richLink);

    // ---------------- SCHOEN-DROPDOWN ----------------

    const shoeValidation = sheet.getRange('E2').getDataValidation();

    if (shoeValidation) {
      sheet.getRange(newRow, 5).setDataValidation(shoeValidation);
    }

    // ---------------- SCHOENEN BIJWERKEN ----------------

    updateShoesDistance(sheet);

    // ---------------- ACTIVITEIT REGISTREREN ----------------

    historySheet.appendRow([activityId]);

    // Alles wegschrijven en het slot vrijgeven vóór het (tragere) WhatsApp-bericht,
    // zodat een volgende aanvraag de nieuwe historiek meteen ziet.
    SpreadsheetApp.flush();
    lock.releaseLock();
    lock = null;

    // ---------------- WHATSAPP ----------------

    const km = (Math.round(distance) / 1000).toFixed(2);

    Logger.log('Garmin-activiteit toegevoegd. WhatsApp wordt nu verzonden...');

    stuurWhatsAppNaGarmin(km);

    return createJsonResponse({
      success: true,
      added: true,
      row: newRow,
      sheet: sheetName,
      activity_id: activityId
    });

  } catch (error) {
    return createJsonResponse({ success: false, error: error.toString() });

  } finally {
    // Slot ook vrijgeven als er iets misgaat of we eerder terugkeren.
    if (lock) {
      try { lock.releaseLock(); } catch (err) {}
    }
  }
}


function stuurWhatsAppNaGarmin(km) {
  const message = '🦔 ' + km + ' km gewandeld 🦔';

  Logger.log('WhatsApp bericht: ' + message);

  try {
    const resultaat = sendWhatsAppToGroup(message);
    Logger.log('WhatsApp verzonden: ' + JSON.stringify(resultaat));
    return resultaat;
  } catch (error) {
    Logger.log('WhatsApp verzenden mislukt: ' + error.toString());
    return null;
  }
}


/*
 * Green API-gegevens staan NIET in de code, maar in Script Properties
 * (Apps Script > Projectinstellingen > Scripteigenschappen):
 *   GREEN_API_INSTANCE_ID  = instance-ID
 *   GREEN_API_TOKEN        = apiTokenInstance
 *   WHATSAPP_CHAT_ID       = groeps-ID (eindigt op @g.us)
 */
function sendWhatsAppToGroup(message) {
  const properties = PropertiesService.getScriptProperties();
  const instanceId = String(properties.getProperty('GREEN_API_INSTANCE_ID') || '').trim();
  const token = String(properties.getProperty('GREEN_API_TOKEN') || '').trim();
  const chatId = String(properties.getProperty('WHATSAPP_CHAT_ID') || '').trim();

  if (!instanceId || !token || !chatId) {
    throw new Error(
      'Green API-gegevens ontbreken in Script Properties ' +
      '(GREEN_API_INSTANCE_ID, GREEN_API_TOKEN, WHATSAPP_CHAT_ID).'
    );
  }

  const url =
    'https://api.green-api.com/waInstance' + instanceId + '/sendMessage/' + token;

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chatId: chatId, message: message }),
    muteHttpExceptions: true
  });

  const statusCode = response.getResponseCode();
  const responseText = response.getContentText();

  Logger.log('Green API HTTP-status: ' + statusCode);
  Logger.log('Green API antwoord: ' + responseText);

  if (statusCode !== 200) {
    throw new Error('Green API fout ' + statusCode + ': ' + responseText);
  }

  return JSON.parse(responseText);
}


function createJsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}


function maakNieuwJaarTab(jaar) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const naam = String(jaar);

  if (ss.getSheetByName(naam)) return;

  const vorigeSheet = ss.getSheetByName(String(Number(jaar) - 1));

  if (vorigeSheet) {
    const nieuweSheet = vorigeSheet.copyTo(ss);
    nieuweSheet.setName(naam);

    const lastRow = nieuweSheet.getLastRow();

    if (lastRow > 1) {
      nieuweSheet
        .getRange(2, 1, lastRow - 1, nieuweSheet.getLastColumn())
        .clearContent();
    }

    updateShoesDistance(nieuweSheet);
    return;
  }

  ss.insertSheet(naam);
}


function autoUpdateAllSheets() {
  // Berekent de schoenentotalen over alle jaartabbladen.
  updateShoesDistance();
}


function verwijderDubbeleGarminActiviteiten() {
  const historySheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('GarminHistoriek');
  if (!historySheet) return;

  const lastRow = historySheet.getLastRow();
  if (lastRow < 2) return;

  const values = historySheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const unique = [];
  const seen = {};

  values.forEach(function(row) {
    const id = String(row[0]);

    if (id && !seen[id]) {
      seen[id] = true;
      unique.push([id]);
    }
  });

  historySheet.getRange(2, 1, lastRow - 1, 1).clearContent();

  if (unique.length > 0) {
    historySheet.getRange(2, 1, unique.length, 1).setValues(unique);
  }
}


function verwijderOudeGarminActiviteiten() {
  const historySheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('GarminHistoriek');
  if (!historySheet) return;

  const lastRow = historySheet.getLastRow();
  if (lastRow < 2) return;

  const values = historySheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const rowsToKeep = [];

  values.forEach(function(row) {
    if (row[0]) rowsToKeep.push(row);
  });

  historySheet.getRange(2, 1, lastRow - 1, 1).clearContent();

  if (rowsToKeep.length > 0) {
    historySheet.getRange(2, 1, rowsToKeep.length, 1).setValues(rowsToKeep);
  }
}


function initialiseerGarminHistoriek() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('GarminHistoriek');

  if (!sheet) {
    sheet = ss.insertSheet('GarminHistoriek');
  }

  sheet.getRange('A1').setValue('Garmin Activity ID');
}


/*
 * Eenmalig uitvoeren (of opnieuw bij een nieuwe start).
 * Slaat de huidige kilometerstanden op als basisstand en onthoudt vanaf welk jaartabblad
 * en welke rij nieuwe activiteiten meetellen: het meest recente jaartabblad, vanaf de
 * eerste lege rij.
 */
function initialiseerSchoenenTracking() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const shoesSheet = ss.getSheetByName('Schoenen');

  const sheets = yearSheets_(ss).sort(function(a, b) {
    return Number(b.getName()) - Number(a.getName());
  });

  if (!sheets.length || !shoesSheet) {
    throw new Error('Een jaartabblad (bijv. 2026) of het tabblad Schoenen ontbreekt.');
  }

  const sheet = sheets[0];
  const properties = PropertiesService.getScriptProperties();
  const shoeLastRow = shoesSheet.getLastRow();

  if (shoeLastRow < 2) {
    throw new Error('Er staan geen schoenen in het tabblad Schoenen.');
  }

  const shoes = shoesSheet.getRange(2, 1, shoeLastRow - 1, 2).getValues();
  const baseKm = {};

  shoes.forEach(function(row) {
    const shoeName = String(row[0] || '').trim();
    if (shoeName) {
      baseKm[shoeName] = Number(row[1]) || 0;
    }
  });

  // Huidige kilometerstanden worden eenmalig als basisstand opgeslagen.
  properties.setProperty('SCHOENEN_BASISSTAND', JSON.stringify(baseKm));

  // Alles wat nu al in het meest recente jaartabblad staat, beschouwen we als bestaande data.
  properties.setProperty('SCHOENEN_START_JAAR', sheet.getName());
  properties.setProperty('SCHOENEN_START_RIJ', String(sheet.getLastRow() + 1));

  Logger.log('Schoenen-tracking geïnitialiseerd.');
  Logger.log('Basisstanden: ' + JSON.stringify(baseKm));
  Logger.log('Nieuwe activiteiten vanaf tabblad ' + sheet.getName() + ', rij ' + (sheet.getLastRow() + 1));
}


function testWhatsApp() {
  sendWhatsAppToGroup('🦔 TESTBERICHT vanuit Google Apps Script 🦔');
}
