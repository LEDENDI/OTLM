// Règles de calcul (sans interface) — utilisables aussi dans les tests Node.
(function (root) {
  const DEFAULT_SETTINGS = {
    coName: '', coAddr1: '', coAddr2: '', coSiret: '', coTva: '', coTel: '', coMail: '', coBureau: '',
    clName: '', clAddr1: '', clAddr2: '', clAddr3: '', clMail: '', echeance: 30, reglement: 'VIREMENT',
    iban: '', bic: '', domiciliation: '', ribBanque: '', ribGuichet: '', ribCompte: '', ribCle: '',
    nom: '', prenom: '', engineer: '', cv: '', kmRate: 0.47,
    rVisitHO: 150, rVisitHNO: 260, rHourHO: 40, rHourHNO: 60, rInstDay: 320, rInstHalf: 500,
    inclMin: 120, tva: 20, hoStart: '09:00', hoEnd: '17:00', visitHoStart: '08:00',
    invRefMonth: '2026-12', invRefSeq: 73,
    // valeurs par défaut des champs du workflow
    dContact: 'MAN', dRequester: 'GSC', dPays: 'FRANCE', dReq48: 'Y', dClosed: 'Y', dCustomer: 'INDIGO',
  };

  const MOIS = ['JANVIER', 'FEVRIER', 'MARS', 'AVRIL', 'MAI', 'JUIN', 'JUILLET', 'AOUT', 'SEPTEMBRE', 'OCTOBRE', 'NOVEMBRE', 'DECEMBRE'];
  const MOIS_FR = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];

  function toMin(hhmm) {
    if (!hhmm) return null;
    const m = /^(\d{1,2}):(\d{2})/.exec(hhmm);
    return m ? (+m[1]) * 60 + (+m[2]) : null;
  }
  function fmtDur(min) { const h = Math.floor(min / 60), m = min % 60; return h + 'h' + String(m).padStart(2, '0'); }

  function easter(y) { // algorithme de Meeus
    const a = y % 19, b = Math.floor(y / 100), c = y % 100, d = Math.floor(b / 4), e = b % 4,
      f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30,
      i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451),
      month = Math.floor((h + l - 7 * m + 114) / 31), day = ((h + l - 7 * m + 114) % 31) + 1;
    return new Date(Date.UTC(y, month - 1, day));
  }
  const holidayCache = {};
  function holidays(y) {
    if (holidayCache[y]) return holidayCache[y];
    const s = new Set(['01-01', '05-01', '05-08', '07-14', '08-15', '11-01', '11-11', '12-25'].map(d => y + '-' + d));
    const e = easter(y);
    for (const off of [1, 39, 50]) { // lundi de Pâques, Ascension, lundi de Pentecôte
      const d = new Date(e.getTime() + off * 86400000);
      s.add(d.toISOString().slice(0, 10));
    }
    return (holidayCache[y] = s);
  }
  // date 'YYYY-MM-DD' + minutes depuis minuit (peut dépasser 1440) -> heure ouvrée ?
  function isHO(dateStr, minutes, start, end) {
    start = start == null ? 540 : start; end = end == null ? 1020 : end;
    const base = new Date(dateStr + 'T00:00:00Z');
    const t = new Date(base.getTime() + Math.floor(minutes / 1440) * 86400000);
    const m = ((minutes % 1440) + 1440) % 1440;
    const wd = t.getUTCDay();
    if (wd === 0 || wd === 6) return false;
    if (holidays(t.getUTCFullYear()).has(t.toISOString().slice(0, 10))) return false;
    return m >= start && m < end;
  }

  // Calcule visite HO/HNO et heures supplémentaires.
  // Règle : la visite est HO si l'arrivée sur site est en semaine entre 9h et 17h (hors fériés), sinon HNO.
  // Les `inclMin` premières minutes sur site sont comprises ; ensuite chaque demi-heure commencée = 0,5 h,
  // classée HO ou HNO selon l'heure à laquelle elle commence.
  function computeBilling(e, s) {
    s = s || DEFAULT_SETTINGS;
    const on = toMin(e.hOn); let off = toMin(e.hOff);
    const r = { vHO: 0, vHNO: 0, hHO: 0, hHNO: 0, instDay: 0, instHalf: 0, duree: null, hohno: '' };
    if (on == null || off == null || !e.date) return r;
    if (off < on) off += 1440;
    r.duree = off - on;
    const hs = toMin(s.hoStart) ?? 540, he = toMin(s.hoEnd) ?? 1020, vs = toMin(s.visitHoStart) ?? hs;
    const force = e.force === 'bh' ? true : e.force === 'obh' ? false : null;
    const visitHO = force ?? isHO(e.date, on, vs, he);
    if (e.typeService === 'INSTALL') {
      if (visitHO) r.instDay = 1; else r.instHalf = 1;
    } else {
      if (visitHO) r.vHO = 1; else r.vHNO = 1;
      const incl = Number(s.inclMin) || 0;
      const n = Math.max(0, Math.ceil((r.duree - incl) / 30));
      for (let i = 0; i < n; i++) {
        if (force ?? isHO(e.date, on + incl + i * 30, hs, he)) r.hHO += 0.5; else r.hHNO += 0.5;
      }
    }
    r.hohno = hohnoLabel(r, visitHO);
    return r;
  }
  function hohnoLabel(b, visitHO) {
    const ho = visitHO !== undefined ? visitHO : (b.vHO > 0 || b.instDay > 0);
    const anyHO = ho || b.hHO > 0, anyHNO = !ho || b.hHNO > 0;
    return anyHO && anyHNO ? 'HO/HNO' : anyHO ? 'HO' : 'HNO';
  }
  function amount(e, s) {
    s = s || DEFAULT_SETTINGS;
    const n = x => Number(x) || 0;
    if (e.forfait !== undefined && e.forfait !== '' && e.forfait != null) return n(e.forfait);
    return n(e.vHO) * s.rVisitHO + n(e.vHNO) * s.rVisitHNO + n(e.hHO) * s.rHourHO + n(e.hHNO) * s.rHourHNO
      + n(e.instDay) * s.rInstDay + n(e.instHalf) * s.rInstHalf;
  }
  function invoiceNumber(month, s) { // month 'YYYY-MM'
    s = s || DEFAULT_SETTINGS;
    const [y, m] = month.split('-').map(Number);
    const [ry, rm] = (s.invRefMonth || '2026-12').split('-').map(Number);
    const seq = Number(s.invRefSeq) + (y - ry) * 12 + (m - rm);
    return Number(`${y}${String(m).padStart(2, '0')}${seq}`);
  }
  // Lignes « Best Effort » (B-E TWA…) : même déplacement qu'une autre intervention, pas de km en plus.
  function isBestEffortDup(e) { return /^B-?E[\s-]/i.test(String(e.twa || '').trim()) || e.typeService === 'BEST EFFORT'; }
  // « Lieu » de la note de frais : uniquement la ville (Paris avec l'arrondissement : « Paris 9e »)
  function parisArr(cp) {
    const n = cp === '75116' ? 16 : parseInt(cp.slice(3), 10);
    return n >= 1 && n <= 20 ? `Paris ${n === 1 ? '1er' : n + 'e'}` : 'Paris';
  }
  const STREET = /^\s*\d+\s*(bis|ter)?[\s,]*(rue|avenue|av\.?|boulevard|bd|place|pl\.?|quai|all[ée]e|chemin|route|rte|impasse|cours|voie|square|passage|villa|rond[- ]point|parvis|esplanade|zi|za|zac)\b/i;
  function cityFromAddress(text) {
    const t = String(text || '').trim();
    if (!t) return { city: '', needGeo: false };
    const m = /\b(\d{5})\b\s*([^,\d][^,]*)?/.exec(t);
    if (m) {
      const cp = m[1];
      if (/^75(0[0-2]\d|116)$/.test(cp)) return { city: parisArr(cp), needGeo: false };
      const c = (m[2] || '').trim();
      if (c) return { city: c, needGeo: false };
    }
    if (/^paris\s*(\d{1,2})\s*(e|er|ème|eme)?$/i.test(t)) { const n = +t.match(/\d+/)[0]; return { city: `Paris ${n === 1 ? '1er' : n + 'e'}`, needGeo: false }; }
    if (STREET.test(t) || t.includes(',')) {
      const parts = t.split(',').map(s => s.trim()).filter(Boolean);
      const last = parts.length > 1 ? parts[parts.length - 1] : t.replace(STREET, '').trim();
      return { city: last, needGeo: true };
    }
    return { city: t, needGeo: false };
  }
  function parseTicket(objet) {
    const m = /\b0*(\d{5,8})\b/.exec(objet || '');
    return m ? m[1] : '';
  }
  function monthSheetName(month) { const [y, m] = month.split('-').map(Number); return `${MOIS[m - 1]} ${y}`; }
  function monthLabel(month) { const [y, m] = month.split('-').map(Number); return `${MOIS_FR[m - 1]} ${y}`; }
  function lastDay(month) { const [y, m] = month.split('-').map(Number); return new Date(Date.UTC(y, m, 0)); }

  root.Logic = { DEFAULT_SETTINGS, MOIS, MOIS_FR, toMin, fmtDur, holidays, isHO, computeBilling, hohnoLabel, amount,
    invoiceNumber, parseTicket, isBestEffortDup, cityFromAddress, parisArr, monthSheetName, monthLabel, lastDay };
  if (typeof module !== 'undefined') module.exports = root.Logic;
})(typeof window !== 'undefined' ? window : globalThis);
