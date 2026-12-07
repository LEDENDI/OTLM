// Synchro par fusion : chaque intervention, site, n° de facture, modèle et les réglages portent
// leur propre date de modification. Quand deux appareils ont travaillé chacun de leur côté,
// on garde la version la plus récente de CHAQUE élément, au lieu d'écraser tout le reste.
(function (root) {
  const strip = o => { if (!o || typeof o !== 'object') return o; const { u, ...rest } = o; return rest; };
  const J = o => JSON.stringify(o);

  // Empreinte de l'état, sans les dates (pour repérer ce qui a changé depuis la dernière sauvegarde)
  function index(db) {
    const ix = { e: {}, s: {}, i: {}, t: {}, set: J(db.settings || {}) };
    (db.entries || []).forEach(e => { ix.e[e.id] = J(strip(e)); });
    Object.entries(db.sites || {}).forEach(([k, v]) => { ix.s[k] = J(strip(v)); });
    Object.entries(db.invNumbers || {}).forEach(([k, v]) => { ix.i[k] = String(v); });
    Object.entries(db.templates || {}).forEach(([k, v]) => { ix.t[k] = v ? `${(v.b64 || '').length}:${(v.b64 || '').slice(-64)}:${v.name}` : ''; });
    return ix;
  }

  function ensure(db) {
    db.tomb = db.tomb || { e: {}, s: {}, i: {}, t: {} };
    ['e', 's', 'i', 't'].forEach(k => db.tomb[k] = db.tomb[k] || {});
    db.siteU = db.siteU || {}; db.invU = db.invU || {}; db.settingsU = db.settingsU || 0;
    return db;
  }

  // Date les éléments modifiés / supprimés depuis l'empreinte `prev`
  function stamp(db, prev, now) {
    ensure(db); now = now || Date.now();
    const cur = index(db);
    (db.entries || []).forEach(e => { if (prev.e[e.id] !== cur.e[e.id]) { e.u = now; delete db.tomb.e[e.id]; } });
    Object.keys(prev.e).forEach(id => { if (!(id in cur.e)) db.tomb.e[id] = now; });
    Object.keys(cur.s).forEach(k => { if (prev.s[k] !== cur.s[k]) { db.siteU[k] = now; delete db.tomb.s[k]; } });
    Object.keys(prev.s).forEach(k => { if (!(k in cur.s)) db.tomb.s[k] = now; });
    Object.keys(cur.i).forEach(k => { if (prev.i[k] !== cur.i[k]) { db.invU[k] = now; delete db.tomb.i[k]; } });
    Object.keys(prev.i).forEach(k => { if (!(k in cur.i)) db.tomb.i[k] = now; });
    Object.keys(cur.t).forEach(k => { if (prev.t[k] !== cur.t[k] && db.templates[k]) db.templates[k].u = now; });
    if (prev.set !== cur.set) db.settingsU = now;
    return db;
  }

  function maxMap(a, b) { const o = { ...a }; for (const [k, v] of Object.entries(b || {})) o[k] = Math.max(o[k] || 0, v || 0); return o; }

  // Fusionne deux états : le plus récent gagne, élément par élément
  function merge(A, B) {
    A = ensure({ ...A }); B = ensure({ ...(B || {}) });
    const tomb = { e: maxMap(A.tomb.e, B.tomb.e), s: maxMap(A.tomb.s, B.tomb.s), i: maxMap(A.tomb.i, B.tomb.i), t: maxMap(A.tomb.t, B.tomb.t) };
    const byId = {};
    for (const e of [...(A.entries || []), ...(B.entries || [])]) {
      const cur = byId[e.id];
      if (!cur || (e.u || 0) > (cur.u || 0)) byId[e.id] = e;
    }
    const entries = Object.values(byId).filter(e => !(tomb.e[e.id] && tomb.e[e.id] >= (e.u || 0)));

    const siteU = maxMap(A.siteU, B.siteU), sites = {};
    for (const k of new Set([...Object.keys(A.sites || {}), ...Object.keys(B.sites || {})])) {
      const a = (A.sites || {})[k], b = (B.sites || {})[k];
      const pick = !a ? b : !b ? a : ((B.siteU[k] || 0) > (A.siteU[k] || 0) ? b : a);
      if (!(tomb.s[k] && tomb.s[k] >= (siteU[k] || 0))) sites[k] = pick;
    }
    const invU = maxMap(A.invU, B.invU), invNumbers = {};
    for (const k of new Set([...Object.keys(A.invNumbers || {}), ...Object.keys(B.invNumbers || {})])) {
      const a = (A.invNumbers || {})[k], b = (B.invNumbers || {})[k];
      const pick = a == null ? b : b == null ? a : ((B.invU[k] || 0) > (A.invU[k] || 0) ? b : a);
      if (!(tomb.i[k] && tomb.i[k] >= (invU[k] || 0))) invNumbers[k] = pick;
    }
    const templates = {};
    for (const k of new Set([...Object.keys(A.templates || {}), ...Object.keys(B.templates || {})])) {
      const a = (A.templates || {})[k], b = (B.templates || {})[k];
      templates[k] = !a ? b : !b ? a : ((b.u || 0) > (a.u || 0) ? b : a);
    }
    const bNewer = (B.settingsU || 0) > (A.settingsU || 0);
    return {
      ...A, entries, sites, invNumbers, templates, tomb, siteU, invU,
      settings: bNewer ? B.settings : A.settings, settingsU: Math.max(A.settingsU || 0, B.settingsU || 0),
      setupDismissed: A.setupDismissed || B.setupDismissed,
    };
  }

  // Contenu à comparer / envoyer (sans les champs propres à l'appareil)
  function payload(db) { const { dirty, updatedAt, ...p } = db; return p; }
  function same(a, b) { return J(payload(a)) === J(payload(b || {})); }

  root.Sync = { index, stamp, merge, payload, same, ensure };
  if (typeof module !== 'undefined') module.exports = root.Sync;
})(typeof window !== 'undefined' ? window : globalThis);
