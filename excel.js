// Génération et lecture des fichiers Excel (ExcelJS).
(function (root) {
  const L = root.Logic;
  const ExcelJS = root.ExcelJS || (typeof require !== 'undefined' ? require('exceljs') : null);

  const WF_HEADERS = ['TWA', 'TT CRM', 'Status', 'Contact Telsam', 'Contrat/Offre', null, 'Customer', 'Requester', 'Departement',
    'Date Intervention', 'Type de Service', 'Object / ref Mail', 'Sites', 'Engineer', 'Pays', 'Request <48Hrs', null, 'HO/HNO',
    'N° Ticket Ref Client', 'Heure depart Base', 'Time On Site', 'Time Off site', 'Heure de retour Base', 'Task Closed Y/N',
    'Temps a facturer en Heures', 'Business Hours visit  (__VHO€)', 'Out of Business Hours visit (__VHNO€)', 'Business Hours cost (__HHO€)',
    'Out of Business Hours cost (__HHNO€)', 'INSTALLATION DAY \nBusiness hours (__ID€)', 'INSTALLATION HALFDAY \nOut of Business hours (__IH€)',
    'TOTAL', 'Numero De facture'];
  const EUR = '#,##0.00\\ "€"';
  const thin = { style: 'thin', color: { argb: 'FF999999' } };
  const box = { top: thin, left: thin, bottom: thin, right: thin };
  const med = { style: 'medium' };
  const grey = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF969696' } };
  const light = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };

  function utcDate(str) { const [y, m, d] = str.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); }
  function timeVal(hhmm) { const m = L.toMin(hhmm); return m == null ? null : m / 1440; }
  function num(x) { return x === '' || x == null ? null : Number(x); }
  function sortEntries(a) { return a.slice().sort((x, y) => (x.date + (x.hOn || '')).localeCompare(y.date + (y.hOn || ''))); }

  // ---------- WORKFLOW (un onglet par mois) ----------
  async function buildWorkflow(entries, year, s, invNumbers) {
    const wb = new ExcelJS.Workbook();
    const months = [...new Set(entries.filter(e => e.date.startsWith(year)).map(e => e.date.slice(0, 7)))].sort();
    const headers = WF_HEADERS.map(h => h && h.replace('__VHO', s.rVisitHO).replace('__VHNO', s.rVisitHNO).replace('__HHO', s.rHourHO)
      .replace('__HHNO', s.rHourHNO).replace('__ID', s.rInstDay).replace('__IH', s.rInstHalf));
    for (const month of months) {
      const ws = wb.addWorksheet(L.monthSheetName(month));
      ws.addRow(headers);
      const hr = ws.getRow(1);
      hr.font = { bold: true }; hr.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' }; hr.height = 45;
      hr.eachCell(c => { c.fill = light; c.border = box; });
      const invRaw = (invNumbers && invNumbers[month]) || L.invoiceNumber(month, s); const inv = Number(invRaw) || invRaw;
      sortEntries(entries.filter(e => e.date.startsWith(month))).forEach((e, i) => {
        const r = i + 2;
        const row = ws.addRow([
          e.twa, e.ttCrm || null, e.status || null, e.contact || null, e.contrat || null, null, e.customer || null, e.requester || null,
          e.departement || null, utcDate(e.date), e.typeService || null, e.objet || null, e.site || null, e.engineer || null,
          e.pays || null, e.req48 || null, null, e.hohno || null, e.ticket ? (isNaN(+e.ticket) ? e.ticket : +e.ticket) : null,
          timeVal(e.hDepart), timeVal(e.hOn), timeVal(e.hOff), timeVal(e.hRetour), e.closed || null,
          e.tFact && L.toMin(e.tFact) != null && e.tFactManual ? L.toMin(e.tFact) / 1440 : { formula: `V${r}-U${r}` },
          num(e.vHO) || null, num(e.vHNO) || null, num(e.hHO) || null, num(e.hHNO) || null, num(e.instDay) || null, num(e.instHalf) || null,
          e.forfait !== undefined && e.forfait !== '' && e.forfait != null ? Number(e.forfait) : { formula: `(Z${r}*${s.rVisitHO})+(AA${r}*${s.rVisitHNO})+(AB${r}*${s.rHourHO})+(AC${r}*${s.rHourHNO})+(AD${r}*${s.rInstDay})+(AE${r}*${s.rInstHalf})`, result: L.amount(e, s) },
          inv,
        ]);
        row.getCell(10).numFmt = 'dd/mm/yyyy';
        for (const c of [20, 21, 22, 23, 25]) row.getCell(c).numFmt = 'hh:mm';
        row.getCell(32).numFmt = EUR;
        row.eachCell({ includeEmpty: true }, c => { if (c.col <= 33) c.border = box; });
      });
      const widths = [12, 8, 8, 9, 9, 3, 10, 10, 13, 12, 13, 60, 22, 18, 9, 9, 3, 9, 12, 10, 10, 10, 10, 8, 10, 12, 12, 12, 12, 14, 14, 11, 12];
      widths.forEach((w, i) => ws.getColumn(i + 1).width = w);
      ws.views = [{ state: 'frozen', ySplit: 1 }];
      ws.autoFilter = { from: 'A1', to: 'AG1' };
    }
    if (!months.length) wb.addWorksheet('VIDE');
    return wb;
  }

  // ---------- FACTURE ----------
  // Désignation de la facture : « TWA011698 le 01 Novembre 2026 »
  function designation(e) {
    const [y, m, d] = e.date.split('-');
    return `${e.twa} le ${d} ${L.MOIS_FR[+m - 1]} ${y}`;
  }
  async function buildInvoice(entries, month, s, invNum, sites) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Facture', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 } } });
    [3, 26, 12, 12, 24, 13, 9, 12, 8, 13].forEach((w, i) => ws.getColumn(i + 1).width = w);
    const set = (addr, v, style) => { const c = ws.getCell(addr); c.value = v; if (style) Object.assign(c, style); return c; };
    const num = invNum || L.invoiceNumber(month, s);
    ws.mergeCells('B1:E1'); set('B1', `FACTURE ${num}`, { font: { size: 20, bold: true }, alignment: { horizontal: 'center' } });
    const co = [s.coName, s.coAddr1, s.coAddr2, s.coSiret && 'Siret: ' + s.coSiret, s.coTva && 'Numéro Tva: ' + s.coTva, '', s.coTel, s.coMail];
    co.forEach((v, i) => set('B' + (i + 2), v || null, { font: { size: i === 0 ? 14 : 11, bold: i === 0 } }));
    const cl = [s.clName, s.clAddr1, s.clAddr2, s.clAddr3, '', s.clMail];
    cl.forEach((v, i) => set('H' + (i + 2), v || null, { font: { size: i === 0 ? 14 : 11, bold: i === 0 } }));

    const head = { font: { bold: true, size: 12, color: { argb: 'FFFFFFFF' } }, fill: grey, alignment: { horizontal: 'center' }, border: box };
    [['B11', 'Date'], ['C11', 'Facture N°'], ['E11', 'Ref. Commande'], ['F11', 'Échéance'], ['H11', 'Soit le'], ['I11', 'Mode de règlement']].forEach(([a, v]) => set(a, v, head));
    ws.mergeCells('C11:D11'); ws.mergeCells('I11:J11'); ws.mergeCells('C12:D12'); ws.mergeCells('I12:J12');
    const d = L.lastDay(month); const due = new Date(d.getTime() + (Number(s.echeance) || 30) * 86400000);
    const val = { font: { bold: true }, alignment: { horizontal: 'center' }, border: box };
    set('B12', d, { ...val, numFmt: 'd mmmm yyyy' }); set('C12', num, val); set('E12', null, val);
    set('F12', `${s.echeance || 30} jours`, val); set('H12', due, { ...val, numFmt: 'dd/mm/yyyy' }); set('I12', s.reglement || 'VIREMENT', val);

    const cols = [['B', 'Désignation'], ['E', 'Lieu'], ['F', 'Client'], ['G', 'Quantité'], ['H', 'PU HT'], ['I', 'TVA'], ['J', 'TOTAL HT']];
    ws.mergeCells('B14:D14');
    cols.forEach(([c, v]) => set(c + '14', v, { font: { bold: true, size: 13, color: { argb: 'FFFFFFFF' } }, fill: grey, alignment: { horizontal: 'center' }, border: box }));
    const list = sortEntries(entries.filter(e => e.date.startsWith(month) && L.amount(e, s) > 0));
    let r = 15;
    for (const e of list) {
      ws.mergeCells(`B${r}:D${r}`);
      set('B' + r, designation(e));
      set('E' + r, L.cityFromAddress(((sites || {})[(e.site || '').trim().toUpperCase()] || {}).ville || e.ville || '').city || null); set('F' + r, e.departement || null);
      set('G' + r, 1, { alignment: { horizontal: 'center' } });
      set('H' + r, L.amount(e, s), { numFmt: EUR });
      set('I' + r, (s.tva || 20) + '%', { alignment: { horizontal: 'center' } });
      set('J' + r, { formula: `G${r}*H${r}`, result: L.amount(e, s) }, { numFmt: EUR });
      for (const c of 'BCDEFGHIJ') ws.getCell(c + r).border = box;
      r++;
    }
    if (!list.length) r++;
    const first = 15, last = r - 1, tot = r + 1;
    const lab = { font: { bold: true }, alignment: { horizontal: 'right' }, border: box };
    const sub = list.reduce((a, e) => a + L.amount(e, s), 0), rate = (Number(s.tva) || 20) / 100;
    set('H' + tot, 'SOUS TOTAL HT', lab); set('J' + tot, { formula: `SUM(J${first}:J${last})`, result: sub }, { numFmt: EUR, border: box });
    set('H' + (tot + 1), `TVA ${s.tva || 20}%`, lab); set('J' + (tot + 1), { formula: `J${tot}*${rate}`, result: sub * rate }, { numFmt: EUR, border: box });
    set('H' + (tot + 2), 'TOTAL TTC', lab); set('J' + (tot + 2), { formula: `J${tot}+J${tot + 1}`, result: sub * (1 + rate) }, { numFmt: EUR, border: box });
    set('H' + (tot + 3), 'ACOMPTE', lab); set('J' + (tot + 3), 0, { numFmt: EUR, border: box });
    set('H' + (tot + 4), 'A PAYER', { ...lab, fill: grey, font: { bold: true, color: { argb: 'FFFFFFFF' } } });
    set('J' + (tot + 4), { formula: `J${tot + 2}-J${tot + 3}`, result: sub * (1 + rate) }, { numFmt: EUR, border: box, font: { bold: true } });
    for (let i = 0; i < 5; i++) ws.mergeCells(`H${tot + i}:I${tot + i}`);

    let b = tot + 6;
    set('B' + b, 'Nos références bancaires :', { font: { bold: true } });
    set('B' + (b + 1), 'Domiciliation : ' + (s.domiciliation || ''));
    set('B' + (b + 2), 'IBAN : ' + (s.iban || '')); set('H' + (b + 2), 'BIC : ' + (s.bic || ''));
    ['Banque', 'Guichet', 'Compte', null, 'Clé RIB'].forEach((v, i) => v && set('BCDEF'[i] + (b + 3), v, { font: { bold: true } }));
    set('B' + (b + 4), s.ribBanque || null); set('C' + (b + 4), s.ribGuichet || null); set('D' + (b + 4), s.ribCompte || null); set('F' + (b + 4), s.ribCle || null);
    b += 6;
    ['Taux des pénalités de retard : 4%', 'Aucun escompte pour règlement anticipé',
      "En cas de retard de paiement, application d’une indemnité forfaitaire pour frais de recouvrement de 40€ selon l'article D. 441-5 du code du commerce"]
      .forEach((t, i) => { ws.mergeCells(`B${b + i}:J${b + i}`); set('B' + (b + i), t, { font: { size: 9, italic: true }, alignment: { wrapText: true } }); });
    ws.getRow(b + 2).height = 26;
    return wb;
  }

  // ---------- NOTE DE FRAIS ----------
  async function buildExpenses(entries, month, s, sites) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Note de frais', { pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
    const widths = [12, 12, 24, 20, 10, 9, 10, 10, 9, 10, 10, 10, 9, 10, 11, 9, 11, 12];
    widths.forEach((w, i) => ws.getColumn(i + 1).width = w);
    const set = (addr, v, style) => { const c = ws.getCell(addr); c.value = v; if (style) Object.assign(c, style); return c; };
    const info = [['Societé :', s.coName], ['Bureau :', s.coBureau], ['Nom :', s.nom], ['Prénom :', s.prenom], ['Voiture (Cv) :', s.cv ? Number(s.cv) : null], ['Date :', L.monthLabel(month)]];
    info.forEach(([k, v], i) => { set('A' + (i + 1), k, { font: { bold: true } }); ws.mergeCells(`B${i + 1}:D${i + 1}`); set('B' + (i + 1), v ?? null); });
    ws.mergeCells('G2:R3');
    set('G2', 'RELEVE DE NOTE DE FRAIS & DEPENSES', { font: { bold: true, size: 16 }, alignment: { horizontal: 'center', vertical: 'middle' } });

    const h1 = 8, h2 = 9;
    const hs = { font: { bold: true, size: 9 }, fill: light, alignment: { horizontal: 'center', vertical: 'middle', wrapText: true }, border: box };
    const top = [['A', 'N°'], ['B', 'Date de la Dépense'], ['C', 'Libellé'], ['D', 'Lieu'], ['N', 'Total Dépenses'], ['O', 'Euro HT'], ['P', 'Taux de TVA'], ['Q', 'Montant TVA'], ['R', 'Montant TTC']];
    top.forEach(([c, v]) => { ws.mergeCells(`${c}${h1}:${c}${h2}`); set(c + h1, v, hs); });
    ws.mergeCells(`E${h1}:J${h1}`); set('E' + h1, 'Frais de Déplacement', hs);
    ws.mergeCells(`K${h1}:M${h1}`); set('K' + h1, 'Autres', hs);
    ['Kilomètres', 'Péages', 'Avion/Train', 'Taxi/Transports', 'Parking', 'Restaurant', 'Fournitures', 'Equipements', 'Divers']
      .forEach((v, i) => set(String.fromCharCode(69 + i) + h2, v, hs));
    ws.getRow(h2).height = 28;

    const list = sortEntries(entries.filter(e => e.date.startsWith(month) && !L.isBestEffortDup(e)));
    let r = h2 + 1; const first = r;
    for (const e of list) {
      const site = sites[(e.site || '').trim().toUpperCase()] || {};
      const km = e.km !== '' && e.km != null ? Number(e.km) : (e.kmOverride !== '' && e.kmOverride != null ? Number(e.kmOverride) : (site.km ?? null));
      const vals = [e.twa, utcDate(e.date), 'FRAIS DE DEPLACEMENT', L.cityFromAddress(site.ville || e.ville || e.site).city || null, km,
        num(e.peage), num(e.train), num(e.taxi), num(e.parking), num(e.resto), null, null, num(e.divers)];
      vals.forEach((v, i) => set(String.fromCharCode(65 + i) + r, v));
      ws.getCell('B' + r).numFmt = 'dd/mm/yyyy';
      set('N' + r, { formula: `SUM(F${r}:M${r})` }, { numFmt: EUR });
      set('O' + r, { formula: `N${r}/(1+P${r})` }, { numFmt: EUR });
      set('P' + r, 0.2, { numFmt: '0%' });
      set('Q' + r, { formula: `R${r}-O${r}` }, { numFmt: EUR });
      set('R' + r, { formula: `N${r}` }, { numFmt: EUR });
      for (let c = 6; c <= 13; c++) ws.getCell(r, c).numFmt = EUR;
      for (let c = 1; c <= 18; c++) ws.getCell(r, c).border = box;
      r++;
    }
    const last = Math.max(first, r - 1), tr = r;
    set('D' + tr, 'Totaux :', { font: { bold: true }, alignment: { horizontal: 'right' } });
    for (let c = 5; c <= 18; c++) {
      if (c === 16) continue;
      const L2 = String.fromCharCode(64 + c);
      set(L2 + tr, { formula: `SUM(${L2}${first}:${L2}${last})` }, { font: { bold: true }, border: box, numFmt: c === 5 ? '0' : EUR });
    }
    const rate = Number(s.kmRate) || 0;
    set('N' + (tr + 3), 'FRAIS KILOMETRIQUES', { font: { bold: true } });
    set('P' + (tr + 3), `x (${rate.toFixed(3).replace('.', ',')})`);
    set('R' + (tr + 3), { formula: `E${tr}*${rate}` }, { numFmt: EUR, font: { bold: true }, border: box });
    set('N' + (tr + 5), 'TOTAL A REMBOURSER', { font: { bold: true, size: 12 } });
    set('R' + (tr + 5), { formula: `R${tr + 3}+R${tr}` }, { numFmt: EUR, font: { bold: true, size: 12 }, border: box, fill: light });
    ws.views = [{ state: 'frozen', ySplit: h2 }];
    return wb;
  }

  // ---------- IMPORT D'UN WORKFLOW EXISTANT ----------
  function cellText(v) {
    if (v == null) return '';
    if (typeof v === 'object') {
      if (v instanceof Date) return v;
      if ('result' in v) return cellText(v.result);
      if (v.richText) return v.richText.map(t => t.text).join('');
      if ('text' in v) return v.text;
    }
    return v;
  }
  function toHHMM(v) {
    v = cellText(v);
    if (v instanceof Date) return String(v.getUTCHours()).padStart(2, '0') + ':' + String(v.getUTCMinutes()).padStart(2, '0');
    if (typeof v === 'number') { const m = Math.round((v % 1) * 1440); return String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0'); }
    if (typeof v === 'string' && /^\d{1,2}[:h]\d{2}/.test(v)) return v.replace('h', ':').slice(0, 5).padStart(5, '0');
    return '';
  }
  function toISODate(v) {
    v = cellText(v);
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
    const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(String(v));
    return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : '';
  }
  async function importWorkflow(buffer) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer);
    const out = [];
    wb.eachSheet(ws => {
      ws.eachRow((row, i) => {
        if (i === 1) return;
        const g = c => cellText(row.getCell(c).value);
        const twa = String(g(1) || '').trim();
        const date = toISODate(g(10));
        if (!twa || !date) return;
        const n = c => { const v = g(c); return v === '' || v == null ? '' : Number(v) || ''; };
        out.push({
          id: 'imp-' + twa + '-' + date + '-' + i, twa, ttCrm: String(g(2) || ''), status: String(g(3) || ''), contact: String(g(4) || ''),
          contrat: String(g(5) || ''), customer: String(g(7) || ''), requester: String(g(8) || ''), departement: String(g(9) || '').trim(),
          date, typeService: String(g(11) || ''), objet: String(g(12) || ''), site: String(g(13) || '').trim(), engineer: String(g(14) || ''),
          pays: String(g(15) || ''), req48: String(g(16) || ''), hohno: String(g(18) || ''), ticket: String(g(19) || ''),
          hDepart: toHHMM(g(20)), hOn: toHHMM(g(21)), hOff: toHHMM(g(22)), hRetour: toHHMM(g(23)), closed: String(g(24) || ''),
          vHO: n(26), vHNO: n(27), hHO: n(28), hHNO: n(29), instDay: n(30), instHalf: n(31), invoice: g(33) || '', forfait: (() => { const v = row.getCell(32).value; return typeof v === 'number' ? v : ''; })(),
        });
      });
    });
    return out;
  }

  root.Excel = { buildWorkflow, buildInvoice, buildExpenses, importWorkflow, _h: { utcDate, timeVal, num, sortEntries, cellText, designation } };
  if (typeof module !== 'undefined') module.exports = root.Excel;
})(typeof window !== 'undefined' ? window : globalThis);
