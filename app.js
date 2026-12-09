// Interface de l'appli OLTM. Démarre après la connexion (événement 'oltm-login' envoyé par auth.js).
const APP_VERSION = '2026-12-09 c';
window.addEventListener('oltm-login', ev => {
  const L = window.Logic, X = window.Excel, Cloud = window.Cloud;
  const $ = s => document.querySelector(s), $$ = s => [...document.querySelectorAll(s)];
  const KEY = 'offlan-v1:' + ev.detail.id;

  const SEED_SITES = {
    'BSRQ MEDIA OFFICE': { ville: 'Issy-les-Moulineaux', km: 42 }, 'DC2SCALE PAR 3': { ville: 'Vélizy-Villacoublay', km: 52 },
    'DIGITAL REALTY 2': { ville: 'Aubervilliers', km: 26 }, 'DIGITAL REALTY 3': { ville: 'Saint-Denis', km: 22 },
    'DIGITAL REALTY 5': { ville: 'Saint-Denis', km: 22 }, 'DIGITAL REALTY 8': { ville: 'La Courneuve', km: 34 },
    'EQUINIX PA10': { ville: 'Saint-Denis', km: 22 }, 'EQUINIX PA2': { ville: 'Saint-Denis', km: 22 },
    'EQUINIX PA3': { ville: 'Saint-Denis', km: 22 }, 'EQUINIX PA6': { ville: 'Aubervilliers', km: 26 },
    'EQUINIX PA7': { ville: 'Courbevoie', km: 8 }, 'ETIX PARIS 3': { ville: 'Vélizy-Villacoublay', km: 52 },
    'GLOBAL SWITCH': { ville: 'Clichy-la-Garenne', km: 18 }, 'KDDI PARIS': { ville: 'Paris 11e', km: 60 },
    'ORANGE VAL DE RUEIL': { ville: 'Val-de-Rueil', km: 220 }, 'ORANGE VAL DE REUIL': { ville: 'Val-de-Rueil', km: 220 }, 'SNCF OFFICE SAINT DENIS': { ville: 'Saint-Denis', km: 22 },
    'TELEHOUSE 2': { ville: 'Paris 11e', km: 60 }, 'TELEHOUSE 3': { ville: 'Magny-les-hameaux', km: 80 },
  };
  const SEED_DEPS = ['ZAYO', 'META', 'ORANGE', 'VODAFONE', 'TNS', 'EXA', 'GOOGLE', 'TELSAM', 'CROSSLAKE', 'SIPARTECH', 'SPIE', 'TXO'];

  // ================= stockage =================
  let db = load();
  function normalize(d) {
    return { entries: [], sites: {}, invNumbers: {}, templates: {}, ...d, settings: { ...L.DEFAULT_SETTINGS, ...(d.settings || {}) } };
  }
  function load() {
    try { const d = JSON.parse(localStorage.getItem(KEY)); if (d) return normalize(d); } catch (e) { /* illisible */ }
    return normalize({ sites: { ...SEED_SITES } });
  }
  const Sync = window.Sync;
  let snap = Sync.index(Sync.ensure(db));
  function persist() { localStorage.setItem(KEY, JSON.stringify(db)); }
  function save() {
    Sync.stamp(db, snap); snap = Sync.index(db);
    db.dirty = true; persist();
    scheduleSync();
  }
  const S = () => db.settings;

  // ================= synchro (fusion élément par élément) =================
  const syncEl = $('#sync'), dot = $('#sync-dot');
  let lastOk = 0;
  function syncState(t, cls) {
    syncEl.textContent = t; syncEl.className = cls || '';
    dot.className = 'sync-dot ' + (cls || 'busy'); dot.title = t;
    $('#sync-label').textContent = cls === 'ok' ? 'Synchronisé' : cls === 'err' ? 'Non synchronisé' : 'Synchro…';
  }
  let syncTimer = null, syncing = false, again = false;
  function scheduleSync(delay) { if (Cloud.enabled) { clearTimeout(syncTimer); syncTimer = setTimeout(sync, delay ?? 800); } }
  async function sync() {
    if (!Cloud.enabled) return;
    if (syncing) { again = true; return; }
    if (!navigator.onLine) return syncState('Hors ligne · tes saisies seront envoyées au retour du réseau', 'err');
    syncing = true; syncState('Synchronisation…');
    try {
      const r = await Cloud.load();
      const remote = r && r.data ? r.data : null;
      const before = JSON.stringify(Sync.payload(db));
      const merged = remote ? Sync.merge(db, remote) : db;
      db = normalize({ ...merged }); db.dirty = false;
      snap = Sync.index(db); persist();
      if (!remote || !Sync.same(db, remote)) await Cloud.save(Sync.payload(db), Date.now());
      if (JSON.stringify(Sync.payload(db)) !== before) { refreshLists(); render(); }
      lastOk = Date.now();
      syncState('✓ Synchronisé à ' + new Date().toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' }), 'ok');
    } catch (e) {
      console.error(e);
      db.dirty = true; persist();
      syncState('Synchro impossible : ' + (e.message || e) + ' · nouvel essai dans 30 s', 'err');
      scheduleSync(30000);
    } finally {
      syncing = false;
      if (again) { again = false; scheduleSync(300); }
    }
  }
  window.addEventListener('online', () => scheduleSync(100));
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') scheduleSync(100); });
  window.addEventListener('focus', () => scheduleSync(100));
  setInterval(() => { if (document.visibilityState === 'visible') scheduleSync(0); }, 30000);
  $('#sync-btn').onclick = () => scheduleSync(0);

  // ================= utilitaires =================
  function toast(msg) {
    const t = $('#toast'); t.textContent = msg; t.classList.remove('hidden');
    clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.add('hidden'), 2600);
  }
  const eur = n => (Number(n) || 0).toLocaleString('fr-FR', { style: 'currency', currency: 'EUR' });
  const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10); };
  const siteKey = s => (s || '').trim().toUpperCase();
  const frDate = d => d.split('-').reverse().join('/');
  const hm = min => min == null ? '' : `${Math.floor(min / 60)}:${String(min % 60).padStart(2, '0')}`;
  function kmOf(e) {
    if (L.isBestEffortDup(e) || e.typeService === 'BEST EFFORT') return 0;
    if (e.km !== '' && e.km != null) return Number(e.km) || 0;
    if (e.kmOverride !== '' && e.kmOverride != null) return Number(e.kmOverride) || 0;
    return db.sites[siteKey(e.site)]?.km || 0;
  }
  function refreshLists() {
    const sites = new Set([...Object.keys(db.sites), ...db.entries.map(e => siteKey(e.site)).filter(Boolean)]);
    $('#dl-sites').innerHTML = [...sites].sort().map(s => `<option value="${esc(s)}">${esc(db.sites[s]?.ville || '')}</option>`).join('');
    $('#site-input').placeholder = `Rechercher parmi ${sites.size} sites…`;
    const deps = new Set([...SEED_DEPS, ...db.entries.map(e => (e.departement || '').toUpperCase()).filter(Boolean)]);
    $('#dl-dep').innerHTML = [...deps].sort().map(s => `<option value="${esc(s)}">`).join('');
    $$('[data-r]').forEach(el => el.textContent = S()[el.dataset.r]);
  }

  // ================= navigation =================
  let month = today().slice(0, 7);
  function shiftMonth(n) {
    const [y, m] = month.split('-').map(Number); const d = new Date(Date.UTC(y, m - 1 + n, 1));
    month = d.toISOString().slice(0, 7); render();
  }
  $('#m-prev').onclick = () => shiftMonth(-1);
  $('#m-next').onclick = () => shiftMonth(1);

  function showView(name) {
    $$('.view').forEach(v => v.classList.toggle('hidden', v.id !== 'view-' + name));
    $('.inv-bar').classList.toggle('hidden', name !== 'main');
    $('#user-menu').classList.add('hidden');
    if (name === 'sites') renderSites();
    if (name === 'reglages') { fillSettings(); tplStatus(); }
    window.scrollTo(0, 0);
  }
  $$('[data-back]').forEach(b => b.onclick = () => { showView('main'); render(); });
  $$('.tabs button').forEach(b => b.onclick = () => {
    $$('.tabs button').forEach(x => x.classList.toggle('active', x === b));
    $$('#view-main .tab').forEach(t => t.classList.toggle('active', t.id === 'tab-' + b.dataset.tab));
  });
  $('#user-btn').onclick = e => { e.stopPropagation(); $('#user-menu').classList.toggle('hidden'); };
  document.addEventListener('click', e => { if (!e.target.closest('.user')) $('#user-menu').classList.add('hidden'); });
  $$('[data-go]').forEach(b => b.onclick = () => showView(b.dataset.go));
  const email = ev.detail.email || '';
  function showUser() {
    $('#avatar').textContent = (S().prenom || email || '?')[0].toUpperCase();
    $('#user-name').textContent = S().prenom ? `${S().prenom} ${S().nom}` : email;
  }

  // ================= vue principale =================
  const monthEntries = m => db.entries.filter(e => e.date.startsWith(m)).sort((a, b) => (a.date + a.hOn).localeCompare(b.date + b.hOn));
  const invNum = m => db.invNumbers[m] || '';
  const invNumOrDefault = m => db.invNumbers[m] || String(L.invoiceNumber(m, S()));

  function render() {
    showUser(); if (db.templates) renderSetup();
    $('#m-label').textContent = L.monthLabel(month);
    const moisNom = L.monthLabel(month).split(' ')[0];
    const n = invNum(month);
    $('#inv-btn').textContent = n ? `${n}  ✎` : `+ Définir le n° de facture pour ${moisNom}`;
    $('#inv-btn').classList.remove('hidden'); $('#inv-number').classList.add('hidden');

    const list = monthEntries(month);
    const t0 = today(), dNow = +t0.slice(8), endOfMonth = L.lastDay(t0.slice(0, 7)).getUTCDate();
    const prevM = (() => { const [y, m] = t0.slice(0, 7).split('-').map(Number); return new Date(Date.UTC(y, m - 2, 1)).toISOString().slice(0, 7); })();
    const showEnd = (month === t0.slice(0, 7) && dNow >= endOfMonth - 2) || (month === prevM && dNow <= 10);
    $('#month-end').classList.toggle('hidden', !showEnd || !list.length);
    const ht = list.reduce((a, e) => a + L.amount(e, S()), 0);
    const km = list.reduce((a, e) => a + kmOf(e), 0);
    const peages = list.filter(e => Number(e.peage) > 0 && e.typeService !== 'BEST EFFORT').length;
    const tva = (Number(S().tva) || 20) / 100;
    $('#count').textContent = list.length;
    $('#st-n').textContent = list.length; $('#st-ht').textContent = eur(ht); $('#st-km').textContent = km + ' km';
    $('#d-fac').textContent = `${list.filter(e => L.amount(e, S()) > 0).length} lignes · ${eur(ht * (1 + tva))} TTC · n° ${invNumOrDefault(month)}`;
    $('#d-wf').textContent = `Fichier ${month.slice(0, 4)} · feuille ${L.monthLabel(month)} complétée`;
    $('#d-km').textContent = `${km} km · ${eur(km * S().kmRate)} · ${peages} péage${peages > 1 ? 's' : ''} renseigné${peages > 1 ? 's' : ''}`;
    const missing = [...new Set(list.filter(e => !kmOf(e)).map(e => e.site || e.twa))];
    $('#missing').textContent = missing.length ? `⚠︎ Sans kilométrage : ${missing.join(', ')}` : 'Les fichiers gardent le même format que tes modèles.';

    $('#month-list').innerHTML = list.map(e => {
      const h = e.hohno || ''; const cls = h === 'HO' ? 'ho' : 'hno';
      return `<div class="entry" data-edit="${e.id}"><div class="main"><b>${esc(e.twa)}</b><span class="badge ${cls}">${esc(h)}</span><br>
        ${frDate(e.date)} · ${esc(e.hOn)}→${esc(e.hOff)} · ${esc(e.departement)}<br><span class="tags">${esc(e.site)} · ${kmOf(e)} km</span></div>
        <div class="amt">${eur(L.amount(e, S()))}</div>
        <div class="btns"><button class="danger" data-del="${e.id}" aria-label="Supprimer">✕</button></div></div>`;
    }).join('') || `<p class="hint center">Aucune intervention en ${L.monthLabel(month)}. Appuie sur « + Nouvelle ».</p>`;
  }
  $('#inv-btn').onclick = () => {
    const i = $('#inv-number'); i.value = invNumOrDefault(month);
    $('#inv-btn').classList.add('hidden'); i.classList.remove('hidden'); i.focus(); i.select();
  };
  function saveInv() {
    const v = $('#inv-number').value.trim();
    if (v) db.invNumbers[month] = v; else delete db.invNumbers[month];
    save(); render();
  }
  $('#inv-number').addEventListener('change', saveInv);
  $('#inv-number').addEventListener('blur', () => render());
  $('#inv-number').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); saveInv(); } });

  $('#month-list').onclick = ev2 => {
    const del = ev2.target.closest('[data-del]')?.dataset.del;
    if (del) {
      const e = db.entries.find(x => x.id === del);
      if (e && confirm(`Supprimer ${e.twa} ?`)) { db.entries = db.entries.filter(x => x.id !== del); save(); render(); }
      return;
    }
    const ed = ev2.target.closest('[data-edit]')?.dataset.edit;
    if (ed) editEntry(ed);
  };

  // ================= exports =================
  const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const isTouch = () => /iPhone|iPad|iPod|Android/.test(navigator.userAgent) || (navigator.maxTouchPoints > 1 && /Mac/.test(navigator.userAgent));
  function download(blob, name) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }
  // iPhone : feuille de partage (Enregistrer dans Fichiers, Mail…). Mac : téléchargement.
  // Si iOS refuse le partage (fichier trop long à créer), on affiche un bouton « Enregistrer » à toucher.
  async function shareFiles(files, title) {
    if (!(isTouch() && navigator.canShare && navigator.canShare({ files }))) return false;
    try { await navigator.share({ files, title }); return true; }
    catch (e) {
      if (e.name === 'AbortError') return true;
      if (e.name === 'NotAllowedError') {
        const bar = $('#share-ready');
        $('#share-ready-txt').textContent = files.length > 1 ? `${files.length} fichiers prêts` : files[0].name;
        bar.classList.remove('hidden');
        $('#share-ready-btn').onclick = async () => {
          bar.classList.add('hidden');
          try { await navigator.share({ files, title }); } catch (err) { if (err.name !== 'AbortError') files.forEach(f => download(f, f.name)); }
        };
        return true;
      }
      return false;
    }
  }
  async function deliver(wb, name) {
    const file = new File([await wb.xlsx.writeBuffer()], name, { type: XLSX_TYPE });
    if (await shareFiles([file], name)) return;
    download(file, name);
  }
  const guard = fn => async () => { try { await fn(); } catch (e) { console.error(e); alert('Erreur pendant la création du fichier : ' + e.message); } };
  // ----- modèles Excel (stockés dans ton compte, en base64) -----
  db.templates = db.templates || {};
  const b64ToBuf = b => Uint8Array.from(atob(b), c => c.charCodeAt(0)).buffer;
  const bufToB64 = buf => { const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode(...u.subarray(i, i + 0x8000)); return btoa(s); };
  const tpl = k => db.templates[k] ? b64ToBuf(db.templates[k].b64) : null;
  function setTpl(k, buf, name) { db.templates[k] = { b64: bufToB64(buf), name, date: today() }; }

  // Chaque export renvoie { wb, name } ; on peut les livrer un par un ou tous ensemble.
  async function makeWorkflow() {
    const y = month.slice(0, 4), t = tpl('workflow');
    const name = `Workflow ${(S().engineer || 'OFF LAN').toUpperCase()} ${y}.xlsx`;
    if (t && (db.templates.workflow.year || y) === y) {
      const wb = await window.Templates.fillWorkflow(t, db.entries, month, S(), db.invNumbers);
      const buf = await wb.xlsx.writeBuffer();
      setTpl('workflow', buf, db.templates.workflow.name); db.templates.workflow.year = y; save();
      return { wb, name: db.templates.workflow.name || name };
    }
    return { wb: await X.buildWorkflow(db.entries, y, S(), db.invNumbers), name };
  }
  async function makeFacture() {
    const n = invNumOrDefault(month), own = tpl('facture');
    // ton modèle importé, sinon le modèle OFF LAN intégré à l'appli (RIB ajouté depuis tes réglages)
    const t = own || await (await fetch('vendor/facture-modele.xlsx')).arrayBuffer();
    if (!own && (!S().coName || !S().iban)) alert('Ta société, ton client ou ton RIB ne sont pas encore renseignés. Va dans ⚙︎ Réglages > « Importer une sauvegarde / réglages » et choisis le fichier oltm-reglages.json, puis régénère la facture.');
    await fixCities();
    const wb = await window.Templates.fillInvoice(t, db.entries, month, S(), Number(n) || n, !own, db.sites);
    return { wb, name: `OFF LAN - ${n} - ${L.monthLabel(month)}.xlsx` };
  }
  // ----- Villes : uniquement la ville (Paris avec arrondissement), jamais l'adresse complète -----
  async function geocode(q) {
    const urls = [`https://data.geopf.fr/geocodage/search?index=address&limit=1&q=${encodeURIComponent(q)}`,
      `https://api-adresse.data.gouv.fr/search/?limit=1&q=${encodeURIComponent(q)}`];
    for (const u of urls) {
      try {
        const r = await fetch(u); if (!r.ok) continue;
        const p = (await r.json()).features?.[0]?.properties;
        if (p && p.postcode) return /^75/.test(p.postcode) && /paris/i.test(p.city || '') ? L.parisArr(p.postcode) : p.city;
      } catch (e) { /* hors ligne : on garde la ville trouvée dans l'adresse */ }
    }
    return null;
  }
  // Ville propre pour un texte saisi (ville ou adresse)
  async function cleanCity(text) {
    const c = L.cityFromAddress(text);
    if (!c.needGeo && !/^paris$/i.test(c.city)) return c.city;
    return (await geocode(text)) || c.city;
  }
  // Avant la note de frais : corrige les villes des sites du mois (adresse complète ou « Paris » sans arrondissement)
  async function fixCities() {
    let addr = {};
    try { if (db.templates.frais) addr = await window.Templates.readSitesDatabase(b64ToBuf(db.templates.frais.b64)); } catch (e) { /* pas de base */ }
    let changed = false;
    for (const e of monthEntries(month)) {
      const k = siteKey(e.site), s = db.sites[k]; if (!s) continue;
      const c = L.cityFromAddress(s.ville);
      if (!c.needGeo && !/^paris$/i.test(c.city)) { if (c.city !== s.ville) { s.ville = c.city; changed = true; } continue; }
      const full = s.adresse || addr[k]?.adresse || (c.needGeo ? s.ville : '');
      if (!full) continue; // « Paris » sans adresse connue : on ne devine pas l'arrondissement
      const v = await cleanCity(full);
      if (v && v !== s.ville) { s.adresse = s.adresse || (c.needGeo ? s.ville : full); s.ville = v; changed = true; }
    }
    if (changed) { save(); refreshLists(); }
  }
  async function makeFrais() {
    await fixCities();
    const t = tpl('frais');
    if (t) { // ton classeur de l'année : on remplit l'onglet du mois et on garde le fichier à jour
      const wb = await window.Templates.fillExpenses(t, db.entries, month, S(), db.sites);
      setTpl('frais', await wb.xlsx.writeBuffer(), db.templates.frais.name); save();
      return { wb, name: db.templates.frais.name || `DEPENSES ET NOTE DE FRAIS ${month.slice(0, 4)}.xlsx` };
    }
    return { wb: await X.buildExpenses(db.entries, month, S(), db.sites), name: `DEPENSES ET NOTE DE FRAIS ${month.slice(5)}${month.slice(0, 4)}.xlsx` };
  }
  $('#exp-workflow').onclick = guard(async () => { const r = await makeWorkflow(); await deliver(r.wb, r.name); });
  $('#exp-facture').onclick = guard(async () => { const r = await makeFacture(); await deliver(r.wb, r.name); });
  $('#exp-frais').onclick = guard(async () => { const r = await makeFrais(); await deliver(r.wb, r.name); });
  $('#exp-all').onclick = guard(async () => {
    const btn = $('#exp-all'); btn.disabled = true; const label = btn.innerHTML; btn.textContent = 'Création des 3 fichiers…';
    try {
      const parts = [await makeFacture(), await makeWorkflow(), await makeFrais()];
      const files = await Promise.all(parts.map(async p => new File([await p.wb.xlsx.writeBuffer()], p.name, { type: XLSX_TYPE })));
      if (await shareFiles(files, `Fichiers ${L.monthLabel(month)}`)) return;
      for (const f of files) { download(f, f.name); await new Promise(r => setTimeout(r, 700)); }
      toast('3 fichiers téléchargés');
    } finally { btn.disabled = false; btn.innerHTML = label; }
  });
  function renderSetup() {
    const t = db.templates || {};
    $('#st-wf').classList.toggle('done', !!t.workflow); $('#st-fac').classList.toggle('done', !!t.facture); $('#st-frais').classList.toggle('done', !!t.frais);
    const need = !t.workflow || !t.facture;
    $('#setup').classList.toggle('hidden', !need && !!t.frais || db.setupDismissed && !need);
    $('#setup-msg').textContent = !t.frais && !need ? 'Il manque seulement la note de frais en Excel : en attendant, l\'appli utilise une mise en page copiée sur ton PDF.' : '';
  }
  function tplStatus() {
    if (typeof renderSetup === 'function') renderSetup();
    const lab = { workflow: 'Workflow', facture: 'Facture', frais: 'Note de frais' };
    $('#tpl-status').innerHTML = Object.keys(lab).map(k => db.templates[k]
      ? `✓ ${lab[k]} : ${esc(db.templates[k].name)} (${frDate(db.templates[k].date)})` : `○ ${lab[k]} : pas de modèle, mise en page standard`).join('<br>');
  }
  $$('[data-tpl]').forEach(inp => inp.onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    try {
      const buf = await f.arrayBuffer();
      const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf.slice(0)); // vérifie que le fichier est lisible
      setTpl(inp.dataset.tpl, buf, f.name);
      let msg = 'Modèle enregistré';
      if (inp.dataset.tpl === 'workflow') {
        db.templates.workflow.year = (f.name.match(/20\d\d/) || [month.slice(0, 4)])[0];
        const rows = await X.importWorkflow(buf.slice(0));
        const known = new Set(db.entries.map(x => x.twa + '|' + x.date));
        const fresh = rows.filter(r => !known.has(r.twa + '|' + r.date));
        db.entries.push(...fresh);
        for (const r of rows) if (r.invoice && !db.invNumbers[r.date.slice(0, 7)]) db.invNumbers[r.date.slice(0, 7)] = String(r.invoice);
        msg = `Workflow enregistré · ${fresh.length} interventions reprises`;
      }
      if (inp.dataset.tpl === 'frais') {
        const sdb = await window.Templates.readSitesDatabase(buf.slice(0));
        let added = 0;
        for (const [k, v] of Object.entries(sdb)) if (!db.sites[k]) { db.sites[k] = { ville: v.ville, km: v.km }; added++; }
        msg = `Note de frais enregistrée · ${added} sites ajoutés depuis ta SITES DATABASE`;
      }
      save(); refreshLists(); tplStatus(); render(); toast(msg);
    } catch (err) { alert('Fichier illisible : ' + err.message); }
    e.target.value = '';
  });

  // ================= formulaire =================
  const form = $('#form'), F = n => form.elements[n];
  const BILL = ['vHO', 'vHNO', 'hHO', 'hHNO', 'instDay', 'instHalf', 'forfait'];
  let force = 'auto', tFactManual = false, kmManual = false;

  function setForce(f) { force = f; $$('#force button').forEach(b => b.classList.toggle('active', b.dataset.f === f)); }
  $$('#force button').forEach(b => b.onclick = () => { setForce(b.dataset.f); recompute(); });

  function openForm(entry) {
    form.reset(); setForce('auto'); tFactManual = false; kmManual = false;
    const s = S();
    if (entry) {
      for (const [k, v] of Object.entries(entry)) if (F(k) && F(k).type !== 'checkbox' && F(k).tagName) F(k).value = v ?? '';
      F('closedChk').checked = (entry.closed || 'Y') === 'Y';
      setForce(entry.force || 'auto'); tFactManual = !!entry.tFactManual;
      if (entry.km === undefined) F('km').value = kmOf(entry) || '';
      kmManual = entry.km !== undefined && entry.km !== '' && Number(entry.km) !== db.sites[siteKey(entry.site)]?.km;
      if (!entry.tFact) { const b = L.computeBilling(entry, s); F('tFact').value = hm(b.duree); }
      $('#form-title').textContent = 'Modifier ' + entry.twa;
      showTotals(); siteInfo(false); applyBE();
    } else {
      F('id').value = '';
      F('date').value = month === today().slice(0, 7) ? today() : month + '-01';
      F('customer').value = s.dCustomer; F('contact').value = s.dContact; F('requester').value = s.dRequester;
      F('engineer').value = s.engineer; F('pays').value = s.dPays; F('req48').value = s.dReq48;
      F('closedChk').checked = true;
      $('#form-title').textContent = 'Nouvelle intervention';
      recompute(); siteInfo(true); applyBE();
    }
    showView('form');
  }
  $('#btn-new').onclick = () => openForm(null);
  $('#form-close').onclick = $('#form-cancel').onclick = () => { showView('main'); render(); };
  function editEntry(id) { const e = db.entries.find(x => x.id === id); if (e) openForm(e); }

  // ----- Best Effort : prix = essence + péages, pas d'heures -----
  const isBE = () => F('typeService').value === 'BEST EFFORT';
  const kmGrid = $('#peage-lbl').parentElement;
  function applyBE() {
    const be = isBE();
    $('#be-box').classList.toggle('hidden', !be);
    // grisés (désactivés) en Best Effort : heures, tarifs et kilomètres
    const off = ['hDepart', 'hOn', 'hOff', 'hRetour', 'tFact', 'km', 'parking', 'divers', 'forfait', ...BILL.filter(k => k !== 'forfait')];
    off.forEach(n => { const el = F(n); el.disabled = be; el.closest('label')?.classList.toggle('off', be); if (be && !['forfait', ...BILL].includes(n)) el.value = ''; });
    $('#tarif-grid').classList.toggle('off', be);
    $('#force-wrap').classList.toggle('hidden', be);
    F('hOn').required = F('hOff').required = !be;
    const lbl = $('#peage-lbl');
    if (be && lbl.parentElement !== $('#be-fields')) $('#be-fields').appendChild(lbl);
    if (!be && lbl.parentElement !== kmGrid) kmGrid.insertBefore(lbl, kmGrid.children[1] || null);
    if (be) { BILL.forEach(k => { if (k !== 'forfait') F(k).value = 0; }); setBEPrice(); }
  }
  function setBEPrice() {
    if (!isBE()) return;
    const v = (Number(F('essence').value) || 0) + (Number(F('peage').value) || 0);
    F('forfait').value = v ? Math.round(v * 100) / 100 : '';
    showTotals();
  }
  ['essence', 'peage'].forEach(n => F(n).addEventListener('input', setBEPrice));
  F('typeService').addEventListener('change', () => { applyBE(); if (!isBE()) { F('forfait').value = ''; recompute(); } });

  function recompute() {
    if (isBE()) return applyBE();
    const e = { date: F('date').value, hOn: F('hOn').value, hOff: F('hOff').value, typeService: F('typeService').value, force };
    const b = L.computeBilling(e, S());
    BILL.forEach(k => { if (k !== 'forfait') F(k).value = b[k] || 0; });
    if (!tFactManual) F('tFact').value = hm(b.duree);
    showTotals();
  }
  function showTotals() {
    const e = {}; BILL.forEach(k => e[k] = F(k).value);
    const ht = L.amount(e, S()), tva = (Number(S().tva) || 20) / 100;
    $('#t-ht').textContent = eur(ht); $('#t-tva').textContent = eur(ht * tva); $('#t-ttc').textContent = eur(ht * (1 + tva));
    $('#t-tva-l').textContent = `TVA ${S().tva}%`;
    F('hohno').value = F('hOn').value ? L.hohnoLabel({ vHO: +e.vHO, hHO: +e.hHO, hHNO: +e.hHNO, instDay: +e.instDay }) : '';
  }
  function siteInfo(fillKm) {
    const k = siteKey(F('site').value), s = db.sites[k];
    F('ville').value = s ? s.ville : '';
    if (s && (fillKm || !kmManual) && F('typeService').value !== 'BEST EFFORT') F('km').value = s.km;
    $('#km-hint').textContent = s ? `${s.km} km A/R depuis le domicile` : '';
    $('#new-site').classList.toggle('hidden', !k || !!s);
  }
  ['date', 'hOn', 'hOff', 'typeService'].forEach(n => F(n).addEventListener('change', recompute));
  ['hOn', 'hOff'].forEach(n => F(n).addEventListener('input', recompute));
  BILL.forEach(n => F(n).addEventListener('input', showTotals));
  F('tFact').addEventListener('input', () => { tFactManual = F('tFact').value.trim() !== ''; });
  F('km').addEventListener('input', () => { kmManual = true; });
  F('site').addEventListener('input', () => siteInfo(true));
  $('#add-site-link').onclick = () => {
    if (!F('site').value) { F('site').focus(); toast('Tape d’abord le nom du site'); return; }
    $('#new-site').classList.remove('hidden'); F('newVille').focus();
  };
  F('objet').addEventListener('change', () => {
    if (!F('ticket').value) F('ticket').value = L.parseTicket(F('objet').value);
    if (!F('departement').value) {
      const m = /request for ([A-Za-z]+)/i.exec(F('objet').value);
      if (m && [...$('#dl-dep').options].some(o => o.value === m[1].toUpperCase())) F('departement').value = m[1].toUpperCase();
    }
  });

  form.addEventListener('submit', ev2 => {
    ev2.preventDefault();
    const fd = Object.fromEntries(new FormData(form).entries());
    fd.site = siteKey(fd.site); fd.departement = (fd.departement || '').trim().toUpperCase();
    fd.twa = fd.twa.trim().toUpperCase(); fd.contact = (fd.contact || '').toUpperCase();
    fd.hohno = F('hohno').value; fd.force = force; fd.tFactManual = tFactManual;
    if (F('typeService').value === 'BEST EFFORT') { fd.forfait = F('forfait').value; ['vHO', 'vHNO', 'hHO', 'hHNO', 'instDay', 'instHalf'].forEach(k => fd[k] = 0); fd.km = '0'; fd.hohno = ''; }
    fd.closed = F('closedChk').checked ? 'Y' : 'N'; delete fd.closedChk;
    if (fd.site && !db.sites[fd.site]) {
      if (fd.newVille) {
        const raw = fd.newVille.trim(), c = L.cityFromAddress(raw), k = fd.site;
        db.sites[k] = { ville: c.city, km: Number(fd.newKm || fd.km) || 0, ...(c.needGeo ? { adresse: raw } : {}) };
        if (c.needGeo || /^paris$/i.test(c.city)) cleanCity(raw).then(v => { if (v && db.sites[k]) { db.sites[k].ville = v; save(); refreshLists(); } });
      }
      else if (!confirm('Ce site n’est pas dans ta base (ville et km inconnus). Enregistrer quand même ?')) return;
    }
    if (fd.site && db.sites[fd.site] && fd.km === '') fd.km = String(db.sites[fd.site].km);
    fd.ville = db.sites[fd.site]?.ville || fd.ville || '';
    delete fd.newVille; delete fd.newKm;
    const dup = db.entries.find(e => e.twa === fd.twa && e.id !== fd.id);
    if (dup && !confirm(`${fd.twa} existe déjà (${frDate(dup.date)}). Enregistrer quand même ?`)) return;
    if (fd.id) db.entries = db.entries.map(e => e.id === fd.id ? fd : e);
    else { fd.id = 'e' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5); db.entries.push(fd); }
    save(); refreshLists();
    toast(`${fd.twa} enregistré · ${eur(L.amount(fd, S()))} HT`);
    month = fd.date.slice(0, 7);
    showView('main'); render();
  });

  // ================= sites =================
  function renderSites() {
    const q = siteKey($('#s-filter').value);
    const keys = Object.keys(db.sites).filter(k => !q || k.includes(q) || siteKey(db.sites[k].ville).includes(q)).sort();
    $('#sites-list').innerHTML = `<table class="sites"><tr><th>Site</th><th>Ville</th><th>Km A/R</th><th></th></tr>`
      + keys.map(k => `<tr><td>${esc(k)}</td><td>${esc(db.sites[k].ville)}</td><td class="n">${db.sites[k].km}</td>
        <td><button class="danger" data-sdel="${esc(k)}">✕</button></td></tr>`).join('') + '</table>'
      + `<p class="hint">${Object.keys(db.sites).length} sites</p>`;
  }
  $('#s-filter').oninput = renderSites;
  $('#s-name').addEventListener('change', () => {
    const s = db.sites[siteKey($('#s-name').value)];
    if (s) { $('#s-ville').value = s.ville; $('#s-km').value = s.km; }
  });
  $('#s-save').onclick = () => {
    const k = siteKey($('#s-name').value); if (!k) return;
    const raw = $('#s-ville').value.trim(), c = L.cityFromAddress(raw);
    db.sites[k] = { ville: c.city, km: Number($('#s-km').value) || 0, ...(c.needGeo ? { adresse: raw } : {}) };
    if (c.needGeo || /^paris$/i.test(c.city)) cleanCity(raw).then(v => { if (v && db.sites[k]) { db.sites[k].ville = v; save(); refreshLists(); renderSites(); } });
    save(); refreshLists(); renderSites(); toast(k + ' enregistré');
    $('#s-name').value = $('#s-ville').value = $('#s-km').value = '';
  };
  $('#sites-list').onclick = e => {
    const k = e.target.dataset.sdel;
    if (k && confirm(`Supprimer le site ${k} ?`)) { delete db.sites[k]; save(); renderSites(); refreshLists(); }
  };

  // ================= réglages =================
  const sform = $('#settings');
  function fillSettings() { for (const el of sform.elements) if (el.name) el.value = S()[el.name] ?? ''; }
  sform.addEventListener('submit', e => {
    e.preventDefault();
    for (const el of sform.elements) if (el.name) db.settings[el.name] = el.type === 'number' ? (el.value === '' ? '' : Number(el.value)) : el.value;
    save(); refreshLists(); showUser(); toast('Réglages enregistrés');
  });
  $('#data-hint').textContent = Cloud.enabled
    ? 'Tes données sont synchronisées avec ton compte sur tous tes appareils.'
    : "Mode local : les données restent sur cet appareil. Pour passer de l'iPhone au Mac, exporte une sauvegarde puis importe-la.";
  $('#backup-export').onclick = () => {
    const blob = new Blob([JSON.stringify(Sync.payload(db), null, 1)], { type: 'application/json' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `oltm-sauvegarde-${today()}.json`; a.click();
  };
  $('#backup-import').onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    try {
      const d = JSON.parse(await f.text());
      if (d.entries) {
        // on AJOUTE la sauvegarde à ce qui est déjà sur l'appareil (rien n'est effacé)
        const before = db.entries.length;
        db = normalize(Sync.merge(db, d));
        $('#import-msg').textContent = `${db.entries.length - before} interventions ajoutées depuis la sauvegarde.`;
      } else {
        if (d.settings) db.settings = { ...db.settings, ...d.settings };
        if (d.sites) db.sites = { ...db.sites, ...d.sites };
      }
      save(); refreshLists(); fillSettings(); render();
      if (!d.entries) $('#import-msg').textContent = 'Import terminé.';
    } catch (err) { $('#import-msg').textContent = 'Fichier illisible : ' + err.message; }
    e.target.value = '';
  };
  $('#wf-import').onchange = async e => {
    const f = e.target.files[0]; if (!f) return;
    $('#import-msg').textContent = 'Lecture du fichier…';
    try {
      const buf = await f.arrayBuffer();
      const rows = await X.importWorkflow(buf.slice(0));
      setTpl('workflow', buf, f.name); db.templates.workflow.year = (f.name.match(/20\d\d/) || [month.slice(0, 4)])[0];
      const known = new Set(db.entries.map(x => x.twa + '|' + x.date));
      const fresh = rows.filter(r => !known.has(r.twa + '|' + r.date));
      db.entries.push(...fresh);
      for (const r of rows) if (r.invoice && !db.invNumbers[r.date.slice(0, 7)]) db.invNumbers[r.date.slice(0, 7)] = String(r.invoice);
      save(); refreshLists(); render();
      $('#import-msg').textContent = `${fresh.length} interventions importées (${rows.length - fresh.length} déjà présentes). Ce fichier sert aussi de modèle pour le workflow.`; tplStatus();
    } catch (err) { $('#import-msg').textContent = 'Erreur : ' + err.message; }
    e.target.value = '';
  };

  // ================= démarrage =================
  refreshLists(); render(); showView('main');
  if (Cloud.enabled) { syncState('Connexion…'); scheduleSync(0); } else { syncState('Mode local (sans synchro)', 'err'); $('#sync-label').textContent = 'Mode local'; }
  if (!S().coName && !(db.templates && db.templates.facture)) setTimeout(() => toast('Ajoute tes 3 fichiers d’origine dans l’encadré « Mise en route ».'), 900);
  // Mises à jour : on vérifie la présence d'une nouvelle version et on recharge automatiquement
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(reg => {
      const check = () => reg.update().catch(() => {});
      document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') check(); });
      setInterval(check, 5 * 60 * 1000);
    });
    let reloaded = false;
    navigator.serviceWorker.addEventListener('controllerchange', () => {
      if (reloaded || $('#view-form') && !$('#view-form').classList.contains('hidden')) return; // pas pendant une saisie
      reloaded = true; location.reload();
    });
  }
  $('#app-version').textContent = 'Version ' + APP_VERSION;
  // Bouton ↻ : envoie les données, vide le cache et recharge la dernière version
  $('#reload-btn').onclick = async () => {
    const b = $('#reload-btn'); b.disabled = true; b.textContent = '↻ …';
    try { if (Cloud.enabled && navigator.onLine) await sync(); } catch (e) { /* données déjà enregistrées sur l'appareil */ }
    try {
      if ('caches' in window) for (const k of await caches.keys()) await caches.delete(k);
      const reg = 'serviceWorker' in navigator && await navigator.serviceWorker.getRegistration();
      if (reg) await reg.update().catch(() => {});
    } catch (e) { /* on recharge quand même */ }
    location.reload();
  };
}, { once: true });
