// MODE « MODÈLE » : l'appli remplit TES fichiers Excel d'origine, aux mêmes cellules,
// sans toucher à la mise en forme, aux formules ni aux autres feuilles.
(function (root) {
  const L = root.Logic, X = root.Excel;
  const ExcelJS = root.ExcelJS || (typeof require !== 'undefined' ? require('exceljs') : null);
  const { utcDate, timeVal, num, sortEntries, cellText, designation } = X._h;
  const norm = t => String(cellText(t) ?? '').trim().toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g, '');
  const clone = o => JSON.parse(JSON.stringify(o || {}));

  async function open(buffer) { const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buffer); return wb; }

  // ---------- WORKFLOW : remplit la feuille du mois dans ton fichier de l'année ----------
  async function fillWorkflow(buffer, entries, month, s, invNumbers) {
    const wb = await open(buffer);
    const name = L.monthSheetName(month);
    let ws = wb.worksheets.find(w => norm(w.name) === norm(name));
    const model = ws || wb.worksheets[wb.worksheets.length - 1];
    const styleRow = model.getRow(2), headRow = model.getRow(1);
    const rowStyles = []; for (let c = 1; c <= 34; c++) rowStyles[c] = clone(styleRow.getCell(c).style);
    const f0 = styleRow.getCell(32).value;
    const totalTpl = f0 && f0.formula ? f0.formula.replace(/(\$?[A-Z]{1,3})2(?!\d)/g, '$1{r}')
      : `(Z{r}*${s.rVisitHO})+(AA{r}*${s.rVisitHNO})+(AB{r}*${s.rHourHO})+(AC{r}*${s.rHourHNO})+(AD{r}*${s.rInstDay})+(AE{r}*${s.rInstHalf})`;

    if (!ws) { // nouvelle feuille, copiée sur le dernier mois (en-tête, largeurs, styles)
      ws = wb.addWorksheet(name);
      for (let c = 1; c <= 34; c++) {
        const h = headRow.getCell(c), n = ws.getCell(1, c);
        n.value = h.value; n.style = clone(h.style);
        const w = model.getColumn(c).width; if (w) ws.getColumn(c).width = w;
      }
      ws.getRow(1).height = headRow.height;
      if (model.views && model.views.length) ws.views = clone(model.views);
    }

    // ligne « TOTAL » en bas de feuille : on la garde et on met sa somme à jour
    let foot = 0;
    for (let r = 2; r <= ws.rowCount && !foot; r++) for (let c = 25; c <= 34; c++) if (norm(ws.getCell(r, c).value).startsWith('TOTAL')) { foot = r; break; }
    const list = sortEntries(entries.filter(e => e.date.startsWith(month)));
    if (foot && list.length > foot - 2) {
      const add = list.length - (foot - 2);
      ws.spliceRows(foot, 0, ...Array.from({ length: add }, () => []));
      foot += add;
    }
    const lastData = foot ? foot - 1 : Math.max(ws.rowCount, list.length + 1);
    for (let r = 2; r <= lastData; r++) for (let c = 1; c <= 34; c++) ws.getCell(r, c).value = null;
    if (foot) ws.getRow(foot).eachCell(c => {
      const v = c.value;
      if (v && v.formula) c.value = { formula: v.formula.replace(/^SUM\((\$?[A-Z]{1,3})\$?\d+:(\$?[A-Z]{1,3})\$?\d+\)$/i, (m, a, b) => `SUM(${a}2:${b}${lastData})`) };
    });

    const invRaw = (invNumbers && invNumbers[month]) || L.invoiceNumber(month, s);
    const inv = Number(invRaw) || invRaw;
    list.forEach((e, i) => {
      const r = i + 2;
      const vals = [
        e.twa, e.ttCrm || null, e.status || null, e.contact || null, e.contrat || null, null, e.customer || null, e.requester || null,
        e.departement || null, utcDate(e.date), e.typeService || null, e.objet || null, e.site || null, e.engineer || null,
        e.pays || null, e.req48 || null, null, e.hohno || null, e.ticket ? (isNaN(+e.ticket) ? e.ticket : +e.ticket) : null,
        timeVal(e.hDepart), timeVal(e.hOn), timeVal(e.hOff), timeVal(e.hRetour), e.closed || null,
        e.tFact && e.tFactManual && L.toMin(e.tFact) != null ? L.toMin(e.tFact) / 1440 : { formula: `V${r}-U${r}` },
        num(e.vHO) || null, num(e.vHNO) || null, num(e.hHO) || null, num(e.hHNO) || null, num(e.instDay) || null, num(e.instHalf) || null,
        e.forfait !== undefined && e.forfait !== '' && e.forfait != null ? Number(e.forfait) : { formula: totalTpl.replace(/\{r\}/g, r), result: L.amount(e, s) }, inv,
      ];
      vals.forEach((v, c) => {
        const cell = ws.getCell(r, c + 1);
        cell.value = v;
        if (!cell.style || !cell.style.numFmt) cell.style = clone(rowStyles[c + 1]);
      });
    });
    if (foot) for (let r = list.length + 2; r <= lastData; r++) {
      ws.getCell(r, 25).value = { formula: `V${r}-U${r}` };
      ws.getCell(r, 32).value = { formula: totalTpl.replace(/\{r\}/g, r) };
    }
    wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
    return wb;
  }

  // ---------- FACTURE : B1, B12, C12, H12 et lignes 15 → ligne avant « SOUS TOTAL HT » ----------
  // Références bancaires (modèle intégré à l'appli : le RIB n'y est pas, il vient de tes réglages)
  function fillBank(ws, s) {
    const iban = String(s.iban || '').replace(/\s+/g, '').toUpperCase();
    const setIf = (a, v) => { if (v !== '' && v != null && (ws.getCell(a).value == null || ws.getCell(a).value === '')) ws.getCell(a).value = v; };
    const asNum = v => /^[1-9]\d*$/.test(String(v)) ? Number(v) : (v || null);
    if (iban) {
      setIf('C75', iban.slice(0, 4)); setIf('D75', asNum(iban.slice(4, 8)));
      setIf('E75', iban.slice(8, 24).replace(/(.{4})(?=.)/g, '$1 ')); setIf('F75', asNum(iban.slice(24)));
    }
    setIf('I75', s.bic || null);
    setIf('B77', asNum(s.ribBanque)); setIf('C77', s.ribGuichet ? Number(s.ribGuichet) || s.ribGuichet : null);
    setIf('D77', s.ribCompte || null); setIf('F77', s.ribCle || null);
  }
  // En-têtes société / client (modèle intégré : ces infos viennent de tes réglages, pas du code public)
  function fillParties(ws, s) {
    const setIf = (a, v) => { if (v && (ws.getCell(a).value == null || ws.getCell(a).value === '')) ws.getCell(a).value = v; };
    setIf('B2', s.coName); setIf('B3', s.coAddr1); setIf('B4', s.coAddr2);
    setIf('B5', s.coSiret && 'Siret: ' + s.coSiret); setIf('B6', s.coTva && 'Numéro Tva: ' + s.coTva);
    setIf('B7', s.coTel && (/^\d+$/.test(s.coTel) ? Number(s.coTel) : s.coTel)); setIf('B8', s.coMail && { text: s.coMail, hyperlink: 'mailto:' + s.coMail });
    setIf('H2', s.clName); setIf('H3', s.clAddr1); setIf('H4', s.clAddr2); setIf('H5', s.clAddr3); setIf('H7', s.clMail && { text: s.clMail, hyperlink: 'mailto:' + s.clMail });
  }
  async function fillInvoice(buffer, entries, month, s, invNum, withSettings, sites) {
    const wb = await open(buffer);
    const ws = wb.worksheets[0];
    if (withSettings) { fillParties(ws, s); fillBank(ws, s); }
    const n = invNum || L.invoiceNumber(month, s);
    ws.getCell('B1').value = `FACTURE ${n}`;
    const d = L.lastDay(month);
    ws.getCell('B12').value = d;
    ws.getCell('C12').value = Number(n) || n;
    const days = parseInt(String(cellText(ws.getCell('F12').value) || s.echeance || 30), 10) || 30;
    ws.getCell('H12').value = new Date(d.getTime() + days * 86400000);
    let last = 66;
    for (let r = 15; r <= 300; r++) if (norm(ws.getCell('H' + r).value).startsWith('SOUS TOTAL')) { last = r - 1; break; }
    const list = sortEntries(entries.filter(e => e.date.startsWith(month) && L.amount(e, s) > 0));
    const capacity = last - 14;
    if (list.length > capacity) throw new Error(`${list.length} lignes à facturer, mais ton modèle de facture n'en a que ${capacity}. Ajoute des lignes dans ton modèle (avant « SOUS TOTAL HT ») puis réimporte-le.`);
    for (let i = 0; i < capacity; i++) {
      const r = 15 + i, e = list[i];
      ws.getCell('B' + r).value = e ? designation(e) : null;
      ws.getCell('E' + r).value = e ? (L.cityFromAddress(((sites || {})[(e.site || '').trim().toUpperCase()] || {}).ville || e.ville || '').city || null) : null;
      ws.getCell('F' + r).value = e ? (e.departement || null) : null;
      ws.getCell('H' + r).value = e ? L.amount(e, s) : null;
      const j = ws.getCell('J' + r), jf = j.value && j.value.formula;
      if (jf) j.value = { formula: jf, result: e ? L.amount(e, s) : 0 };
    }
    // résultats pré-calculés des totaux (affichage correct même si le tableur ne recalcule pas)
    const ht = list.reduce((a, e) => a + L.amount(e, s), 0), tva = ht * 0.2;
    const res = { 'SOUS TOTAL HT': ht, 'TVA': tva, 'TOTAL TTC': ht + tva, 'A PAYER': ht + tva };
    for (let r = last + 1; r <= last + 10; r++) {
      const k = norm(ws.getCell('H' + r).value), j = ws.getCell('J' + r);
      if (k in res && j.value && j.value.formula) j.value = { formula: j.value.formula, result: res[k] };
    }
    const f2 = wb.worksheets[1];
    if (f2) { const a4 = f2.getCell('A4'), d4 = f2.getCell('D4');
      if (a4.value && a4.value.formula) a4.value = { formula: a4.value.formula, result: ht };
      if (d4.value && d4.value.formula) d4.value = { formula: d4.value.formula, result: tva }; }
    wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
    return wb;
  }

  // ---------- NOTE DE FRAIS : ton classeur de l'année (un onglet par mois) ----------
  function findMonthSheet(wb, month) {
    const label = norm(L.monthLabel(month)), mois = L.MOIS[+month.slice(5) - 1], year = month.slice(0, 4);
    const sheets = wb.worksheets.filter(w => !/SITE|REGUL/.test(norm(w.name)));
    const byDate = sheets.find(w => { for (let r = 1; r <= 8; r++) for (let c = 1; c <= 4; c++) if (norm(w.getCell(r, c).value) === label) return true; return false; });
    return byDate
      || sheets.find(w => norm(w.name).replace(/\s+/g, ' ') === `${mois} ${year}`)
      || sheets.find(w => norm(w.name).startsWith(mois))
      || null;
  }
  // Onglets des mois : « MARS  2025 » → « MARS 2026 » (année lue dans la case Date de l'onglet),
  // et les formules des autres onglets (ex. REGULARISATION) suivent le nouveau nom.
  function renameMonthSheets(wb, defYear) {
    const MOIS_N = L.MOIS.map(m => norm(m));
    const ren = [];
    for (const w of wb.worksheets) {
      const nm = norm(w.name); if (/SITE|REGUL/.test(nm)) continue;
      const mi = MOIS_N.findIndex(m => nm.startsWith(m)); if (mi < 0) continue;
      let year = defYear;
      for (let r = 1; r <= 8; r++) for (let c = 1; c <= 4; c++) { const mm = /\b(20\d\d)\b/.exec(norm(w.getCell(r, c).value)); if (mm && norm(w.getCell(r, c).value).startsWith(MOIS_N[mi].slice(0, 3))) year = mm[1]; }
      const nn = `${L.MOIS[mi]} ${year}`;
      if (w.name !== nn && !wb.worksheets.some(o => o !== w && o.name === nn)) ren.push([w, w.name, nn]);
    }
    if (!ren.length) return;
    ren.forEach(([w, , nn]) => { w.name = nn; });
    const esc = x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    wb.worksheets.forEach(w => w.eachRow(row => row.eachCell(c => {
      const v = c.value; if (!v || !v.formula) return;
      let f = v.formula;
      ren.forEach(([, old, nn]) => { f = f.replace(new RegExp(`'${esc(old.replace(/'/g, "''"))}'!`, 'g'), `'${nn}'!`); });
      if (f !== v.formula) c.value = { formula: f };
    })));
  }
  async function fillExpenses(buffer, entries, month, s, sites) {
    const wb = await open(buffer);
    renameMonthSheets(wb, month.slice(0, 4));
    const ws = findMonthSheet(wb, month) || wb.worksheets[0];
    let hr = 0;
    for (let r = 1; r <= 60 && !hr; r++) ws.getRow(r).eachCell(c => { if (/^N°?$/.test(norm(c.value))) hr = r; });
    if (!hr) throw new Error('Je ne trouve pas la colonne « N° » dans ta note de frais.');
    const col = {};
    for (const r of [hr, hr + 1]) ws.getRow(r).eachCell((c, ci) => {
      const t = norm(c.value);
      if (/^N°?$/.test(t)) col.n = ci; else if (t.startsWith('DATE')) col.date = ci; else if (t.startsWith('LIBELLE')) col.lib = ci;
      else if (t === 'LIEU') col.lieu = ci; else if (t.startsWith('KILOMETRE')) col.km = ci; else if (t.startsWith('PEAGE')) col.peage = ci;
      else if (t.startsWith('AVION')) col.train = ci; else if (t.startsWith('TAXI')) col.taxi = ci; else if (t.startsWith('PARKING')) col.parking = ci;
      else if (t.startsWith('RESTAURANT')) col.resto = ci; else if (t.startsWith('DIVERS')) col.divers = ci;
    });
    const first = hr + 2;
    let foot = 0;
    for (let r = first; r <= first + 400 && !foot; r++) ws.getRow(r).eachCell(c => { if (norm(c.value).startsWith('TOTAUX')) foot = r; });
    const last = foot ? foot - 1 : first + 60;
    const list = sortEntries(entries.filter(e => e.date.startsWith(month) && !L.isBestEffortDup(e)));
    const capacity = last - first + 1;
    if (list.length > capacity) throw new Error(`${list.length} déplacements, mais l'onglet « ${ws.name} » n'a que ${capacity} lignes. Ajoute des lignes avant « Totaux » dans ton fichier puis réimporte-le.`);
    // « Date : Novembre 2026 »
    for (let r = 1; r < hr; r++) ws.getRow(r).eachCell((c, ci) => {
      if (norm(c.value).replace(/\s*:$/, '') === 'DATE') {
        let v = ws.getCell(r, ci + 1); for (let k = 2; k < 6 && v.value == null && !v.isMerged; k++) v = ws.getCell(r, ci + k);
        (v.isMerged ? v.master : v).value = L.monthLabel(month);
      }
    });
    const libDefault = col.lib ? (cellText(ws.getCell(first, col.lib).value) || 'FRAIS DE DEPLACEMENT') : null;
    for (let i = 0; i < capacity; i++) {
      const r = first + i, e = list[i];
      const site = e ? (sites[(e.site || '').trim().toUpperCase()] || {}) : {};
      const km = !e ? null : (e.km !== '' && e.km != null ? Number(e.km) : (site.km ?? null));
      const set = (k, v) => { if (col[k]) ws.getCell(r, col[k]).value = v; };
      set('n', e ? e.twa : null); set('date', e ? utcDate(e.date) : null);
      if (col.lib && e && !cellText(ws.getCell(r, col.lib).value)) ws.getCell(r, col.lib).value = libDefault;
      set('lieu', e ? (L.cityFromAddress(site.ville || e.ville || e.site).city || null) : null); set('km', km);
      set('peage', e ? num(e.peage) : null); set('train', e ? num(e.train) : null); set('taxi', e ? num(e.taxi) : null);
      set('parking', e ? num(e.parking) : null); set('resto', e ? num(e.resto) : null); set('divers', e ? num(e.divers) : null);
    }
    // ligne « Totaux » : les sommes couvrent toutes les lignes du mois
    if (foot) ws.getRow(foot).eachCell(c => {
      const v = c.value;
      if (v && v.formula) c.value = { formula: v.formula.replace(/^SUM\((\$?[A-Z]{1,3})\$?\d+:(\$?[A-Z]{1,3})\$?\d+\)$/i, (m, a, b) => `SUM(${a}${first}:${b}${last})`) };
    });
    // on met l'onglet du mois au premier plan à l'ouverture
    wb.views = [{ ...(wb.views && wb.views[0] || {}), activeTab: wb.worksheets.indexOf(ws), firstSheet: 0 }];
    wb.worksheets.forEach(w => { if (w.views && w.views[0]) w.views[0].tabSelected = w === ws; });
    wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
    return wb;
  }

  // Onglet « SITES DATABASE » : nom, adresse, distance aller (on stocke l'aller-retour)
  async function readSitesDatabase(buffer) {
    const wb = await open(buffer);
    const ws = wb.worksheets.find(w => norm(w.name).includes('SITE'));
    if (!ws) return {};
    let hr = 0, cName = 0, cAddr = 0, cDist = 0;
    for (let r = 1; r <= 20 && !hr; r++) ws.getRow(r).eachCell((c, ci) => {
      const t = norm(c.value);
      if (t.startsWith('NOM DU SITE')) { hr = r; cName = ci; } else if (t.startsWith('ADRESSE DU SITE')) cAddr = ci; else if (t.startsWith('DISTANCE')) cDist = ci;
    });
    if (!hr) return {};
    const out = {};
    for (let r = hr + 1; r <= ws.rowCount; r++) {
      const name = String(cellText(ws.getCell(r, cName).value) || '').trim(); if (!name) continue;
      const addr = String(cellText(ws.getCell(r, cAddr).value) || '');
      const d = parseFloat(String(cellText(ws.getCell(r, cDist).value) || '').replace(',', '.'));
      const m = /\b\d{5}\s+([^,]+)$/.exec(addr.trim());
      const ville = L.cityFromAddress(addr).city || (m ? m[1].trim() : addr);
      const parts = name.split('/').map(p => p.trim()).filter(Boolean);
      const brand = parts[0].includes(' ') ? parts[0].split(' ').slice(0, -1).join(' ') : '';
      parts.forEach((p, i) => {
        const full = (i > 0 && !p.includes(' ') && brand ? `${brand} ${p}` : p).toUpperCase().replace(/\s+/g, ' ');
        if (!isNaN(d)) out[full] = { ville, km: Math.round(d * 2), adresse: addr };
      });
    }
    return out;
  }

  root.Templates = { fillWorkflow, fillInvoice, fillExpenses, readSitesDatabase };
  if (typeof module !== 'undefined') module.exports = root.Templates;
})(typeof window !== 'undefined' ? window : globalThis);
