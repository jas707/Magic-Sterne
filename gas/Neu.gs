/**
 * Menü „Neuen Stern anlegen …“: kleines Formular im Sheet, damit neue Sterne ohne Handarbeit
 * im Blatt „Artikel“ angelegt werden – samt Kurzname, Filtern, Mindestbeständen,
 * Zubehör-Vorschlag und Anfangsbestand (als Inventur je Ort gebucht).
 */
function menuNeuerStern() {
  var orte = getOrte_().filter(function (o) { return o.aktiv; });
  var kats = KATEGORIEN_.map(function (k) { return k.name; });
  var esc = function (s) { return String(s).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  var html =
    '<style>body{font:14px Arial,sans-serif;margin:0 4px}label{display:block;margin:8px 0 2px;color:#444}' +
    'input,select{width:100%;padding:6px;box-sizing:border-box;font-size:14px}.row{display:flex;gap:8px}.row>div{flex:1}' +
    'button{margin-top:14px;padding:8px 16px;font-size:14px}#msg{margin-top:10px;white-space:pre-wrap}.err{color:#b00}</style>' +
    '<form id="f" onsubmit="return go()">' +
    '<div class="row"><div><label>Nr. *</label><input name="nr" required placeholder="z. B. 16B"></div>' +
    '<div><label>Größe (cm) *</label><input name="cm" type="number" min="1" required placeholder="60"></div>' +
    '<div><label>Preis (€) *</label><input name="preis" required placeholder="18,00"></div></div>' +
    '<label>Name *</label><input name="name" required placeholder="z. B. Menora Bordeaux">' +
    '<label>Kategorie</label><select name="kat">' + kats.map(function (k) { return '<option>' + esc(k) + '</option>'; }).join('') + '</select>' +
    '<label>Anfangsbestand</label><div class="row">' +
    orte.map(function (o) { return '<div><label style="margin-top:0">' + esc(o.name) + '</label><input name="best_' + esc(o.name) + '" type="number" min="0" value="0"></div>'; }).join('') +
    '</div><button type="submit" id="b">Anlegen</button> <button type="button" onclick="google.script.host.close()">Schließen</button></form>' +
    '<div id="msg"></div>' +
    '<script>function go(){var f=document.getElementById("f"),d={},b=document.getElementById("b"),m=document.getElementById("msg");' +
    'for(var i=0;i<f.elements.length;i++){var e=f.elements[i];if(e.name)d[e.name]=e.value;}' +
    'b.disabled=true;m.className="";m.textContent="Lege an …";' +
    'google.script.run.withSuccessHandler(function(t){b.disabled=false;m.textContent=t+"\\n\\nNächsten Stern eingeben oder schließen.";' +
    'f.nr.value="";f.name.value="";f.nr.focus();})' +
    '.withFailureHandler(function(e){b.disabled=false;m.className="err";m.textContent=e.message;}).dlgNeuerStern(d);return false;}</script>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(420), 'Neuen Stern anlegen');
}

/** Vom Formular aufgerufen (darum ohne Unterstrich). Gibt eine Meldung zurück oder wirft einen Fehler. */
function dlgNeuerStern(d) {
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
