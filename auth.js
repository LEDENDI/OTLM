// Connexion + synchro.
// - Si config.js contient l'URL et la clé Supabase : comptes en ligne, données synchronisées entre appareils.
// - Sinon : comptes locaux (mot de passe chiffré sur l'appareil), sans synchro.
(function () {
  const $ = s => document.querySelector(s);
  const cfg = window.OLTM_CONFIG || {};
  const online = !!(cfg.SUPABASE_URL && cfg.SUPABASE_ANON_KEY && window.supabase);
  const sb = online ? window.supabase.createClient(cfg.SUPABASE_URL, cfg.SUPABASE_ANON_KEY, {
    auth: { persistSession: true, autoRefreshToken: true, storageKey: 'oltm-auth' },
  }) : null;

  // ---------- comptes locaux ----------
  const USERS = 'oltm-users', SESSION = 'oltm-session';
  const users = () => JSON.parse(localStorage.getItem(USERS) || '{}');
  const enc = new TextEncoder();
  const b64 = buf => btoa(String.fromCharCode(...new Uint8Array(buf)));
  async function hash(password, saltB64) {
    const salt = saltB64 ? Uint8Array.from(atob(saltB64), c => c.charCodeAt(0)) : crypto.getRandomValues(new Uint8Array(16));
    const key = await crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveBits']);
    const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', salt, iterations: 150000, hash: 'SHA-256' }, key, 256);
    return { salt: b64(salt), hash: b64(bits) };
  }
  const local = {
    async signUp(email, pw) {
      const all = users();
      if (all[email]) throw new Error('Ce compte existe déjà sur cet appareil. Connecte-toi.');
      all[email] = await hash(pw); localStorage.setItem(USERS, JSON.stringify(all));
      localStorage.setItem(SESSION, email); return { email, id: email };
    },
    async signIn(email, pw) {
      const u = users()[email];
      if (!u) throw new Error('Aucun compte avec cet email sur cet appareil.');
      if ((await hash(pw, u.salt)).hash !== u.hash) throw new Error('Mot de passe incorrect.');
      localStorage.setItem(SESSION, email); return { email, id: email };
    },
    async current() { const s = localStorage.getItem(SESSION); return s && users()[s] ? { email: s, id: s } : null; },
    async signOut() { localStorage.removeItem(SESSION); },
    async reset() { throw new Error('En mode local, le mot de passe ne peut pas être réinitialisé.'); },
  };

  // ---------- comptes Supabase ----------
  const FR = {
    'Invalid login credentials': 'Email ou mot de passe incorrect.',
    'Email not confirmed': 'Confirme d’abord ton email (lien reçu par mail).',
    'User already registered': 'Un compte existe déjà avec cet email. Connecte-toi.',
  };
  const tr = e => new Error(FR[e.message] || e.message);
  const cloudAuth = {
    async signUp(email, pw) {
      const { data, error } = await sb.auth.signUp({ email, password: pw, options: { emailRedirectTo: location.href.split('#')[0] } });
      if (error) throw tr(error);
      if (!data.session) return { pending: true };
      return { email: data.user.email, id: data.user.id };
    },
    async signIn(email, pw) {
      const { data, error } = await sb.auth.signInWithPassword({ email, password: pw });
      if (error) throw tr(error);
      return { email: data.user.email, id: data.user.id };
    },
    async current() {
      const { data } = await sb.auth.getSession();
      const u = data.session?.user; return u ? { email: u.email, id: u.id } : null;
    },
    async signOut() { await sb.auth.signOut(); },
    async reset(email) {
      const { error } = await sb.auth.resetPasswordForEmail(email, { redirectTo: location.href.split('#')[0] });
      if (error) throw tr(error);
    },
  };
  const A = online ? cloudAuth : local;

  // ---------- synchro (utilisée par app.js) ----------
  let user = null;
  window.Cloud = {
    enabled: online,
    // renvoie { data, updatedAt } ou null
    async load() {
      if (!online || !user) return null;
      const { data, error } = await sb.from('oltm_data').select('data, updated_at').eq('user_id', user.id).maybeSingle();
      if (error) throw error;
      return data ? { data: data.data, updatedAt: Date.parse(data.updated_at) } : null;
    },
    async save(payload, updatedAt) {
      if (!online || !user) return;
      const { error } = await sb.from('oltm_data').upsert({ user_id: user.id, data: payload, updated_at: new Date(updatedAt).toISOString() });
      if (error) throw error;
    },
  };

  // ---------- écran ----------
  let mode = 'login';
  function setMode(m) {
    mode = m;
    document.querySelectorAll('.seg button').forEach(b => b.classList.toggle('active', b.dataset.mode === m));
    $('#pw2-wrap').classList.toggle('hidden', m !== 'signup');
    $('#login-btn').textContent = m === 'signup' ? '＋ Créer mon compte' : '⇥ Se connecter';
    $('#login-form').password.autocomplete = m === 'signup' ? 'new-password' : 'current-password';
    $('#forgot').classList.toggle('hidden', m !== 'login' || !online);
    msg('');
  }
  function msg(t, ok) { const el = $('#login-msg'); el.textContent = t; el.classList.toggle('ok', !!ok); }
  function enter(u) {
    user = u;
    $('#login').classList.add('hidden');
    $('#app').classList.remove('hidden');
    $('#who').textContent = u.email + (online ? '' : ' (local)');
    window.dispatchEvent(new CustomEvent('oltm-login', { detail: { email: u.email, id: u.id } }));
  }

  document.querySelectorAll('.seg button').forEach(b => b.onclick = () => setMode(b.dataset.mode));
  $('#pw-eye').onclick = () => { const p = $('#login-form').password; p.type = p.type === 'password' ? 'text' : 'password'; };
  $('#forgot').onclick = async () => {
    const email = $('#login-form').email.value.trim().toLowerCase();
    if (!email) return msg('Saisis ton email puis clique sur « Mot de passe oublié ».');
    try { await A.reset(email); msg('Email de réinitialisation envoyé.', true); } catch (e) { msg(e.message); }
  };

  $('#login-form').addEventListener('submit', async ev => {
    ev.preventDefault();
    const f = ev.target, email = f.email.value.trim().toLowerCase(), pw = f.password.value;
    const btn = $('#login-btn'); btn.disabled = true;
    try {
      if (mode === 'signup') {
        if (pw.length < 6) throw new Error('Mot de passe : 6 caractères minimum.');
        if (pw !== f.password2.value) throw new Error('Les deux mots de passe ne sont pas identiques.');
        const r = await A.signUp(email, pw);
        if (r.pending) { setMode('login'); msg('Compte créé. Clique sur le lien reçu par email, puis connecte-toi.', true); return; }
        enter(r);
      } else {
        enter(await A.signIn(email, pw));
      }
      f.password.value = ''; f.password2.value = '';
    } catch (e) { msg(e.message); } finally { btn.disabled = false; }
  });

  $('#logout').onclick = async () => { await A.signOut(); location.reload(); };

  // Après un clic sur le lien "nouveau mot de passe" reçu par email.
  if (online) sb.auth.onAuthStateChange(async (event) => {
    if (event === 'PASSWORD_RECOVERY') {
      const pw = prompt('Nouveau mot de passe (6 caractères minimum) :');
      if (pw && pw.length >= 6) {
        const { error } = await sb.auth.updateUser({ password: pw });
        alert(error ? 'Erreur : ' + error.message : 'Mot de passe modifié.');
      }
    }
  });

  window.addEventListener('DOMContentLoaded', async () => {
    let u = null;
    try { u = await A.current(); } catch (e) { /* hors ligne : on affiche l'écran de connexion */ }
    if (u) enter(u);
    else { $('#login').classList.remove('hidden'); setMode(online || Object.keys(users()).length ? 'login' : 'signup'); }
  });
})();
