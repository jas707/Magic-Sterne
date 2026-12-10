/**
 * Menü „Neuen Stern anlegen …“: fragt die Angaben in einfachen Abfragefenstern nacheinander ab
 * und legt den Stern im Blatt „Artikel“ an – samt Kurzname, Filtern, Mindestbeständen,
 * Zubehör-Vorschlag und Anfangsbestand (als Inventur je Ort gebucht).
 * Bewusst kein HTML-Formular: google.script.run scheitert mit PERMISSION_DENIED, wenn im
 * Browser mehrere Google-Konten angemeldet sind.
 */
function menuNeuerStern() {
  var ui = SpreadsheetApp.getUi(), T = 'Neuen Stern anlegen';
  var orte = getOrte_().filter(function (o) { return o.aktiv; });
  var kats = KATEGORIEN_.map(function (k) { return k.name; })
    .sort(function (x, y) { return x === 'Magic-Sterne' ? -1 : y === 'Magic-Sterne' ? 1 : 0; });
  var vorhanden = {};
  getArtikelZeilen_().rows.forEach(function (r) { vorhanden[nrKey_(r[0])] = String(r[1]); });

  /** Fragt, bis pruef() einen Wert liefert; { fehler } = nochmal fragen mit Hinweis; null = abgebrochen. */
  function frage(text, pruef) {
    var hinweis = '';
    for (;;) {
      var r = ui.prompt(T, (hinweis ? '⚠ ' + hinweis + '\n\n' : '') + text, ui.ButtonSet.OK_CANCEL);
      if (r.getSelectedButton() !== ui.Button.OK) return null;
      var v = pruef(r.getResponseText().trim());
      if (v && v.fehler) { hinweis = v.fehler; continue; }
      return v;
    }
  }
  var zahl = function (t) { return Number(String(t).replace(/[€\s]/g, '').replace(/cm$/i, '').replace(',', '.')); };

  for (;;) {
    var d = {};
    d.nr = frage('Nr. des Sterns (z. B. 16B):', function (t) {
      var n = normNr_(t);
      if (!n) return { fehler: 'Bitte eine Nr. eingeben.' };
      if (vorhanden[nrKey_(n)] !== undefined) return { fehler: 'Nr. ' + n + ' gibt es schon: „' + vorhanden[nrKey_(n)] + '“.' };
      return n;
    });
    if (d.nr === null) return;
    d.name = frage('Name ohne Größe (z. B. Menora Bordeaux):', function (t) {
      return t ? t.replace(/\s+/g, ' ') : { fehler: 'Bitte einen Namen eingeben.' };
    });
    if (d.name === null) return;
    d.cm = frage('Größe in cm (nur die Zahl, z. B. 60):', function (t) {
      var n = zahl(t);
      return n > 0 ? String(Math.round(n)) : { fehler: '„' + t + '“ ist keine Größe.' };
    });
    if (d.cm === null) return;
    d.preis = frage('Preis in € (z. B. 18 oder 19,90):', function (t) {
      var n = zahl(t);
      return n > 0 ? String(n) : { fehler: '„' + t + '“ ist kein gültiger Preis.' };
    });
    if (d.preis === null) return;
    d.kat = frage('Kategorie – Zahl eingeben (leer = 1):\n\n' + kats.map(function (k, i) { return (i + 1) + ' = ' + k; }).join('\n'), function (t) {
      return kats[t ? Number(t) - 1 : 0] || { fehler: 'Bitte ' + kats.map(function (k, j) { return j + 1; }).join(' oder ') + ' eingeben.' };
    });
    if (d.kat === null) return;
    for (var i = 0; i < orte.length; i++) {
      var m = frage('Anfangsbestand in ' + orte[i].name + ' (Stück, leer = 0):', function (t) {
        var n = t ? Number(t) : 0;
        return n >= 0 && Math.round(n) === n ? String(n) : { fehler: '„' + t + '“ ist keine Stückzahl.' };
      });
      if (m === null) return;
      d['best_' + orte[i].name] = m;
    }

    var best = orte.map(function (o) { return o.name + ' ' + d['best_' + o.name]; }).join(', ');
    if (ui.alert(T, 'Bitte prüfen:\n\nNr. ' + d.nr + '\n' + d.name + ' ' + d.cm + ' cm\n' + fmtEur_(Number(d.preis)) + '\n' + d.kat +
      '\nAnfangsbestand: ' + best + '\n\nSo anlegen?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
    var msg;
    try { msg = neuerStern_(d); } catch (e) { ui.alert(T, 'Nicht angelegt: ' + e.message, ui.ButtonSet.OK); return; }
    vorhanden[nrKey_(d.nr)] = d.name;
    if (ui.alert(T, msg + '\n\nNoch einen Stern anlegen?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  }
}

/** Legt den Stern an. d = Texte aus den Abfragen. Gibt eine Meldung zurück oder wirft einen Fehler. */
function neuerStern_(d) {
  var nr = normNr_(d.nr), name = String(d.name || '').replace(/\s+/g, ' ').trim();
  var cm = Math.round(Number(d.cm) || 0), preis = Number(String(d.preis || '').replace(/[€\s]/g, '').replace(',', '.'));
  if (!nr) throw new Error('Bitte eine Nr. angeben.');
  if (!name) throw new Error('Bitte einen Namen angeben.');
  if (!cm) throw new Error('Bitte die Größe in cm angeben.');
  if (!(preis > 0)) throw new Error('Preis „' + d.preis + '“ ist keine gültige Zahl.');
  var kat = KATEGORIEN_.filter(function (k) { return k.name === d.kat; })[0];
  if (!kat) throw new Error('Unbekannte Kategorie „' + d.kat + '“.');

  var lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    ensureArtColumns_();
    var sh = ss_().getSheetByName(SH.ART);
    var all = sh.getDataRange().getValues(), head = all[0].map(function (h) { return String(h).trim(); }), H = {};
    head.forEach(function (h, i) { H[h] = i; });
    var dup = all.slice(1).filter(function (r) { return nrKey_(r[H['Nr']]) === nrKey_(nr); })[0];
    if (dup) throw new Error('Nr. ' + nr + ' gibt es schon: „' + dup[H['Name']] + '“' + (truthy_(dup[H['Aktiv']]) ? '' : ' (inaktiv)') + '. Nichts angelegt.');

    var voll = name + ' ' + cm + ' cm';
    var zub = all.slice(1).filter(function (r) { return artTyp_(r[H['Art']]) === 'Zubehör' && truthy_(r[H['Aktiv']]); })
      .map(function (r) { return { nr: nr_(r[H['Nr']]), name: String(r[H['Name']]) }; });
    var row = head.map(function () { return ''; });
    var set = function (h, v) { if (H[h] !== undefined) row[H[h]] = v; };
    set('Nr', nr); set('Name', voll); set('Kurzname', kurzname_(voll, false)); set('Art', 'Stern'); set('Preis', preis);
    set('Aktiv', 'ja'); set('Filter: Kategorie', kat.name); set('Filter: Größe', cm + ' cm');
    set('Filter: Farbe', farben_(name) || 'Sonstige');
    set('Zubehör', zubehoerFuer_(voll, kat.name, zub).join(', '));
    getOrte_().forEach(function (o) { set('Min: ' + o.name, /^lager$/i.test(o.typ) ? 5 : 3); });

    // hinter den letzten Stern derselben Kategorie (sonst hinter den letzten Stern überhaupt)
    var gleich = 0, irgend = 0;
    all.forEach(function (r, i) {
      if (!i || !nr_(r[H['Nr']]) || artTyp_(r[H['Art']]) !== 'Stern') return;
      irgend = i + 1;
      if (String(r[H['Filter: Kategorie']]) === kat.name) gleich = i + 1;
    });
    var nach = gleich || irgend;
    var z = nach ? nach + 1 : sh.getLastRow() + 1;
    if (nach) sh.insertRowAfter(nach);
    sh.getRange(z, 1, 1, head.length).setNumberFormat('@');
    sh.getRange(z, H['Preis'] + 1).setNumberFormat('#,##0.00 €');
    sh.getRange(z, 1, 1, head.length).setValues([row]);
  } finally {
    lock.releaseLock();
  }

  var msg = ['Angelegt: ' + nr + ' ' + row[H['Kurzname']] + ' ' + cm + ' cm, ' + fmtEur_(preis) + ', ' + kat.name + '.'];
  var stamp = Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyyMMdd-HHmmss');
  getOrte_().filter(function (o) { return o.aktiv; }).forEach(function (o) {
    var m = Math.round(Number(d['best_' + o.name]) || 0);
    if (m <= 0) return;
    var res = book_([{ id: 'NEU-' + nr + '-' + o.name + '-' + stamp, art: 'Inventur', ort: o.name, geraet: 'Sheet',
      notiz: 'Anfangsbestand neuer Artikel', lines: [{ nr: nr, menge: m }] }], 'inhaber');
    msg.push(res[0].ok ? 'Bestand ' + o.name + ': ' + m + ' Stück gebucht.' : 'Bestand ' + o.name + ' NICHT gebucht: ' + res[0].fehler);
  });
  rebuildBestand_();
  msg.push('Auf den Geräten die App neu laden.');
  return msg.join('\n');
}
