/* =========================================================================
   Pilotage CLERYMMO — dashboard emails + tâches
   Auth : OAuth 2.0 Authorization Code + PKCE (aucune dépendance externe)
   Données : Microsoft Graph (Outlook)
   Sync : fichier JSON dans le dossier applicatif OneDrive
   ========================================================================= */
'use strict';

const CFG = window.CFG;
const GRAPH = 'https://graph.microsoft.com/v1.0';
const AUTH = `https://login.microsoftonline.com/${CFG.TENANT_ID}/oauth2/v2.0`;
const SCOPES = 'openid profile offline_access User.Read Mail.Read Files.ReadWrite.AppFolder';
const REDIRECT = location.origin + location.pathname;

const LS = {
  rt: 'cly_rt', tok: 'cly_tok', state: 'cly_state', who: 'cly_who'
};
const jget = (k, d) => { try { return JSON.parse(localStorage.getItem(k)) ?? d; } catch (e) { return d; } };
const jset = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const now = () => Date.now();

/* ---------------------------------------------------------------- AUTH */
function b64url(bytes) {
  let s = '';
  bytes.forEach(b => s += String.fromCharCode(b));
  return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
async function makePkce() {
  const v = b64url(crypto.getRandomValues(new Uint8Array(32)));
  const d = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(v));
  return { verifier: v, challenge: b64url(new Uint8Array(d)) };
}

async function login() {
  const { verifier, challenge } = await makePkce();
  const state = b64url(crypto.getRandomValues(new Uint8Array(12)));
  sessionStorage.setItem('cly_v', verifier);
  sessionStorage.setItem('cly_s', state);
  const p = new URLSearchParams({
    client_id: CFG.CLIENT_ID,
    response_type: 'code',
    redirect_uri: REDIRECT,
    response_mode: 'query',
    scope: SCOPES,
    state,
    code_challenge: challenge,
    code_challenge_method: 'S256'
  });
  location.assign(`${AUTH}/authorize?${p}`);
}

async function tokenCall(body) {
  const r = await fetch(`${AUTH}/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams(Object.assign({ client_id: CFG.CLIENT_ID, scope: SCOPES }, body))
  });
  const j = await r.json();
  if (!r.ok) throw new Error(j.error_description || j.error || 'échec authentification');
  jset(LS.tok, { access: j.access_token, exp: now() + (j.expires_in - 120) * 1000 });
  if (j.refresh_token) jset(LS.rt, j.refresh_token);
  return j.access_token;
}

/** Traite le retour de redirection. Renvoie true si un code a été échangé. */
async function consumeRedirect() {
  const q = new URLSearchParams(location.search);
  if (q.get('error')) {
    history.replaceState({}, '', REDIRECT);
    throw new Error(q.get('error_description') || q.get('error'));
  }
  const code = q.get('code');
  if (!code) return false;
  const state = q.get('state');
  const expected = sessionStorage.getItem('cly_s');
  const verifier = sessionStorage.getItem('cly_v');
  history.replaceState({}, '', REDIRECT);
  if (!verifier || state !== expected) throw new Error('état de connexion invalide, réessaie');
  sessionStorage.removeItem('cly_v'); sessionStorage.removeItem('cly_s');
  await tokenCall({ grant_type: 'authorization_code', code, redirect_uri: REDIRECT, code_verifier: verifier });
  return true;
}

async function getToken() {
  const t = jget(LS.tok, null);
  if (t && t.exp > now()) return t.access;
  const rt = jget(LS.rt, null);
  if (!rt) return null;
  try {
    return await tokenCall({ grant_type: 'refresh_token', refresh_token: rt });
  } catch (e) {
    localStorage.removeItem(LS.rt); localStorage.removeItem(LS.tok);
    return null;
  }
}

function logout() {
  [LS.rt, LS.tok, LS.who].forEach(k => localStorage.removeItem(k));
  location.reload();
}

async function api(path, opts = {}) {
  const tok = await getToken();
  if (!tok) throw new Error('AUTH');
  const r = await fetch(path.startsWith('http') ? path : GRAPH + path, Object.assign({}, opts, {
    headers: Object.assign({ Authorization: 'Bearer ' + tok }, opts.headers || {})
  }));
  if (r.status === 401) { localStorage.removeItem(LS.tok); throw new Error('AUTH'); }
  if (r.status === 404) return null;
  if (!r.ok) throw new Error(`Graph ${r.status}: ${(await r.text()).slice(0, 180)}`);
  return r.status === 204 ? null : r.json();
}

/* ------------------------------------------------------- CLASSIFICATION */
const PLABEL = { 1: '🔴 Haute', 2: '🟠 Moyenne', 3: '🔵 Basse' };

const KW_HI = ['urgent', 'urgente', 'asap', 'compromis', 'offre', 'signature', 'signer', 'acte', 'notaire',
  'mise en demeure', 'préavis', 'preavis', 'résiliation', 'resiliation', 'échéance', 'echeance', 'relance',
  'rappel', 'impay', 'litige', 'huissier', 'expuls', 'recommandé', 'deadline', 'au plus tard',
  'sinistre', 'fuite', 'dégât', 'degat', 'contentieux'];
const KW_MID = ['visite', 'rendez-vous', 'rdv', 'bail', 'contrat', 'état des lieux', 'etat des lieux', 'devis',
  'proposition', 'dossier', 'candidat', 'locataire', 'propriétaire', 'proprietaire', 'facture', 'paiement',
  'disponibilité', 'disponibilite', 'confirmer', 'confirmation', 'estimation', 'mandat'];
const NOISE = ['newsletter', 'no-reply', 'noreply', 'no_reply', 'mailchimp', 'sendinblue', 'sparkpost', 'marketing', 'promo'];

function categorize(m) {
  const s = m.sender.toLowerCase();
  const t = (m.subject || '').toLowerCase();
  const b = (m.preview || '').toLowerCase();
  if (/whise\.eu|immoweb|webulous|zimmo|logic-immo|immovlan/.test(s) || /intérêt pour une annonce|demande de contact/.test(t))
    return '🏠 Leads / Prospects';
  if (/compromis|acte|notaire|bail|état des lieux|etat des lieux|vente|mandat/.test(t + ' ' + b))
    return '📄 Dossiers & Contrats';
  if (/facture|paiement|virement|tva|comptab|pluxee|banque|assurance|échéance|echeance/.test(t + ' ' + s))
    return '💶 Admin & Finances';
  if (/candidature|curriculum|postul/.test(t)) return '👤 RH / Candidatures';
  if (/visite|rendez-vous|rdv|disponibilit/.test(t + ' ' + b)) return '📅 Visites & RDV';
  if (NOISE.some(n => s.includes(n)) || /newsletter|désabonn|unsubscribe|promo/.test(t + ' ' + b))
    return '📬 Newsletters / Info';
  return '✉️ Divers';
}

function autoPriority(m) {
  const s = m.sender.toLowerCase();
  const txt = ((m.subject || '') + ' ' + (m.preview || '')).toLowerCase();
  const c = m.cat;

  // Expéditeur automatique (robot) ou personne réelle ?
  const robot = /noreply|no-reply|no_reply|donotreply|notification@|newsletter|mailing|@payment\./.test(s);

  // Accusés de réception automatiques : jamais prioritaires.
  if (/canned\.response/.test(s) || /accusé de réception|bien été reçu|ne pas répondre à ce/.test(txt)) return 3;

  let sc = 0;
  if (m.importance === 'high') sc += 2;
  if (!m.isRead) sc += 1;
  if (KW_HI.some(k => txt.includes(k))) sc += 3;
  if (KW_MID.some(k => txt.includes(k))) sc += 1;
  if (c === '📄 Dossiers & Contrats') sc += 2;
  if (c === '📅 Visites & RDV') sc += 1;
  if (c === '👤 RH / Candidatures') sc -= 1;   // rarement urgent
  if (!robot) sc += 1;
  const ageDays = (now() - new Date(m.date).getTime()) / 864e5;
  if (ageDays > 3 && sc >= 2) sc += 1;         // ça traîne : ça remonte

  // Les newsletters ne remontent qu'en cas de signal fort.
  if (c === '📬 Newsletters / Info') return sc >= 5 ? 2 : 3;

  let p = sc >= 5 ? 1 : sc >= 2 ? 2 : 3;

  // Filet de sécurité : un message écrit par une personne réelle, ou un
  // lead entrant, ne doit jamais finir noyé en priorité basse.
  if (p === 3 && (!robot || c === '🏠 Leads / Prospects')) p = 2;
  return p;
}

/* -------------------------------------------------------------- ÉTAT */
/* Chaque valeur porte un timestamp -> fusion Mac/iPhone sans écrasement. */
let STATE = jget('cly_state_v1', { prio: {}, stat: {}, tasks: {}, v: 1 });
let MAILS = [];
let SYNC = { on: false, msg: 'local' };

function persistLocal() { jset('cly_state_v1', STATE); }

function setPrio(k, v) { STATE.prio[k] = { v, t: now() }; persistLocal(); queueSync(); }
function setStat(k, v) { STATE.stat[k] = { v, t: now() }; persistLocal(); queueSync(); }
function setTask(t) { STATE.tasks[t.id] = Object.assign({}, t, { t: now() }); persistLocal(); queueSync(); }

function merge(remote) {
  if (!remote) return;
  for (const bucket of ['prio', 'stat', 'tasks']) {
    const r = remote[bucket] || {};
    for (const k in r) {
      const mine = STATE[bucket][k];
      if (!mine || (r[k].t || 0) > (mine.t || 0)) STATE[bucket][k] = r[k];
    }
  }
  persistLocal();
}

const SYNC_URL = `${GRAPH}/me/drive/special/approot:/${encodeURIComponent(CFG.SYNC_FILE)}:/content`;

async function pullSync() {
  const j = await api(SYNC_URL);
  merge(j);
  SYNC = { on: true, msg: 'synchronisé' };
}
async function pushSync() {
  await api(SYNC_URL, {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(STATE)
  });
  SYNC = { on: true, msg: 'synchronisé' };
}
let syncTimer = null;
function queueSync() {
  if (!SYNC.on) return;
  clearTimeout(syncTimer);
  syncTimer = setTimeout(() => {
    pullSync().then(pushSync).then(renderAll).catch(e => {
      if (e.message !== 'AUTH') { SYNC = { on: false, msg: 'sync indisponible' }; renderStatus(); }
    });
  }, 1500);
}

/* --------------------------------------------------------------- MAILS */
const SELECT = 'id,internetMessageId,subject,from,receivedDateTime,bodyPreview,isRead,importance,hasAttachments,webLink';

async function fetchMails() {
  const out = [];
  let url = `${GRAPH}/me/mailFolders/inbox/messages?$top=50&$select=${SELECT}&$orderby=receivedDateTime desc`;
  while (url && out.length < CFG.MAIL_COUNT) {
    const j = await api(url);
    if (!j || !j.value) break;
    out.push(...j.value);
    url = j['@odata.nextLink'] || null;
  }
  MAILS = out.slice(0, CFG.MAIL_COUNT).map(m => {
    const o = {
      key: m.internetMessageId || m.id,
      subject: m.subject || '(sans objet)',
      sender: (m.from && m.from.emailAddress && m.from.emailAddress.address) || 'inconnu',
      senderName: (m.from && m.from.emailAddress && m.from.emailAddress.name) || '',
      date: m.receivedDateTime,
      preview: (m.bodyPreview || '').replace(/\s+/g, ' ').trim(),
      isRead: m.isRead, importance: m.importance,
      hasAttachments: m.hasAttachments, webLink: m.webLink
    };
    o.cat = categorize(o);
    o.auto = autoPriority(o);
    return o;
  });
}

const prioOf = m => (STATE.prio[m.key] && STATE.prio[m.key].v) || m.auto;
const statOf = m => (STATE.stat[m.key] && STATE.stat[m.key].v) || 'open';

/* -------------------------------------------------------------- RENDU */
function when(d) {
  const dt = new Date(d), n = new Date();
  const sameDay = dt.toDateString() === n.toDateString();
  const y = new Date(n - 864e5).toDateString() === dt.toDateString();
  const hm = dt.toLocaleTimeString('fr-BE', { hour: '2-digit', minute: '2-digit' });
  if (sameDay) return "Aujourd'hui " + hm;
  if (y) return 'Hier ' + hm;
  return dt.toLocaleDateString('fr-BE', { day: '2-digit', month: 'short' });
}

function filtered() {
  const p = $('fPrio').value, c = $('fCat').value, s = $('fStat').value;
  const q = $('fQ').value.trim().toLowerCase();
  return MAILS.filter(m => {
    if (p && String(prioOf(m)) !== p) return false;
    if (c && m.cat !== c) return false;
    const st = statOf(m);
    if (s === 'open' && st === 'done') return false;
    if (s && s !== 'open' && st !== s) return false;
    if (q && !(m.subject + ' ' + m.sender + ' ' + m.senderName + ' ' + m.preview).toLowerCase().includes(q)) return false;
    return true;
  });
}

function renderMails() {
  const groups = { 1: [], 2: [], 3: [] };
  filtered().forEach(m => groups[prioOf(m)].push(m));
  let h = '';
  for (const p of [1, 2, 3]) {
    if (!groups[p].length) continue;
    groups[p].sort((a, b) => new Date(b.date) - new Date(a.date));
    h += `<div class="grp">${PLABEL[p]} · ${groups[p].length}</div>`;
    for (const m of groups[p]) {
      const st = statOf(m), manual = !!STATE.prio[m.key];
      h += `<div class="item p${p}${st === 'done' ? ' done' : ''}">
        <div class="main">
          <div class="subj"><a href="${esc(m.webLink)}" target="_blank" rel="noopener">${esc(m.subject)}</a></div>
          <div class="meta">${esc(m.senderName || m.sender)} · ${when(m.date)}</div>
          <div class="snip">${esc(m.preview.slice(0, 180))}</div>
          <div class="tags"><span class="tag">${esc(m.cat)}</span>${
            !m.isRead ? '<span class="tag new">non lu</span>' : ''}${
            m.hasAttachments ? '<span class="tag">📎</span>' : ''}${
            manual ? '<span class="tag man">priorité ajustée</span>' : ''}</div>
        </div>
        <div class="ctrl">
          <select data-prio="${esc(m.key)}">${[1, 2, 3].map(v =>
            `<option value="${v}"${v === p ? ' selected' : ''}>${PLABEL[v]}</option>`).join('')}</select>
          <button data-stat="${esc(m.key)}" data-v="doing"${st === 'doing' ? ' class="on"' : ''}>En cours</button>
          <button data-stat="${esc(m.key)}" data-v="${st === 'done' ? 'open' : 'done'}"${st === 'done' ? ' class="on"' : ''}>${st === 'done' ? 'Traité ✓' : 'Traiter'}</button>
        </div></div>`;
    }
  }
  $('list').innerHTML = h || '<div class="empty">Aucun email ne correspond à ces filtres.</div>';
}

function liveTasks() {
  return Object.values(STATE.tasks).filter(t => !t.deleted);
}

function renderTasks() {
  const arr = liveTasks().sort((a, b) =>
    (a.done ? 1 : 0) - (b.done ? 1 : 0) || a.p - b.p || (a.due || '9999').localeCompare(b.due || '9999'));
  if (!arr.length) { $('tasks').innerHTML = '<div class="empty">Aucune tâche pour le moment.</div>'; return; }
  const today = new Date().toISOString().slice(0, 10);
  $('tasks').innerHTML = arr.map(t => {
    const late = t.due && !t.done && t.due < today;
    return `<div class="item p${t.p}${t.done ? ' done' : ''}">
      <div class="main">
        <div class="subj">${esc(t.title)}</div>
        <div class="tags"><span class="tag p${t.p}">${PLABEL[t.p]}</span>${
          t.due ? `<span class="tag${late ? ' p1' : ''}">📅 ${esc(t.due)}${late ? ' · en retard' : ''}</span>` : ''}</div>
      </div>
      <div class="ctrl">
        <select data-tp="${esc(t.id)}">${[1, 2, 3].map(v =>
          `<option value="${v}"${v === t.p ? ' selected' : ''}>${PLABEL[v]}</option>`).join('')}</select>
        <button data-td="${esc(t.id)}"${t.done ? ' class="on"' : ''}>${t.done ? 'Fait ✓' : 'Faire'}</button>
        <button data-tx="${esc(t.id)}">✕</button>
      </div></div>`;
  }).join('');
}

function renderKpis() {
  const live = MAILS.filter(m => statOf(m) !== 'done');
  const tk = liveTasks();
  $('k1').textContent = live.filter(m => prioOf(m) === 1).length + tk.filter(t => !t.done && t.p === 1).length;
  $('k2').textContent = live.filter(m => prioOf(m) === 2).length + tk.filter(t => !t.done && t.p === 2).length;
  $('k3').textContent = live.length + tk.filter(t => !t.done).length;
  $('k4').textContent = MAILS.filter(m => statOf(m) === 'done').length + tk.filter(t => t.done).length;
}

function renderStatus() {
  const who = jget(LS.who, '');
  const cls = SYNC.on ? 'ok' : 'warn';
  $('sub').innerHTML = `<span class="dot ${cls}"></span>${esc(who)} · ${MAILS.length} emails · ${esc(SYNC.msg)} · maj ` +
    new Date().toLocaleString('fr-BE', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' });
}

function renderAll() { renderMails(); renderTasks(); renderKpis(); renderStatus(); }

/* ------------------------------------------------------------ ÉVÉNEMENTS */
function wire() {
  $('loginBtn').onclick = () => login().catch(e => showErr(e.message));
  $('logoutBtn').onclick = logout;
  $('reloadBtn').onclick = () => boot(true);

  document.querySelectorAll('.tab').forEach(t => t.onclick = () => {
    document.querySelectorAll('.tab').forEach(x => x.classList.remove('active'));
    t.classList.add('active');
    const mail = t.dataset.tab === 'mail';
    $('pane-mail').classList.toggle('hide', !mail);
    $('pane-task').classList.toggle('hide', mail);
  });

  ['fPrio', 'fCat', 'fStat'].forEach(id => $(id).onchange = renderMails);
  $('fQ').oninput = renderMails;
  $('reset').onclick = () => {
    $('fPrio').value = ''; $('fCat').value = ''; $('fStat').value = 'open'; $('fQ').value = '';
    renderMails();
  };

  $('list').addEventListener('change', e => {
    const k = e.target.dataset.prio; if (!k) return;
    setPrio(k, +e.target.value); renderAll();
  });
  $('list').addEventListener('click', e => {
    const k = e.target.dataset.stat; if (!k) return;
    const v = e.target.dataset.v;
    setStat(k, (STATE.stat[k] && STATE.stat[k].v) === v ? 'open' : v);
    renderAll();
  });

  $('tAdd').onclick = () => {
    const v = $('tTitle').value.trim(); if (!v) return;
    setTask({ id: 't' + now() + Math.random().toString(36).slice(2, 6), title: v, p: +$('tPrio').value, due: $('tDate').value || '', done: false });
    $('tTitle').value = ''; $('tDate').value = '';
    renderAll();
  };
  $('tTitle').addEventListener('keydown', e => { if (e.key === 'Enter') $('tAdd').click(); });
  $('tasks').addEventListener('change', e => {
    const id = e.target.dataset.tp; if (!id) return;
    setTask(Object.assign({}, STATE.tasks[id], { p: +e.target.value })); renderAll();
  });
  $('tasks').addEventListener('click', e => {
    const d = e.target.dataset.td, x = e.target.dataset.tx;
    if (d) { setTask(Object.assign({}, STATE.tasks[d], { done: !STATE.tasks[d].done })); renderAll(); }
    if (x) { setTask(Object.assign({}, STATE.tasks[x], { deleted: true })); renderAll(); }
  });

  document.addEventListener('visibilitychange', () => {
    if (!document.hidden && SYNC.on) pullSync().then(renderAll).catch(() => {});
  });
}

function showErr(m, cls = 'err') {
  const e = $('msg');
  e.className = 'msg ' + cls;
  e.textContent = m;
  e.classList.remove('hide');
}

/* ------------------------------------------------------------------ BOOT */
async function boot(refresh = false) {
  if (!CFG.CLIENT_ID || CFG.CLIENT_ID.startsWith('REMPLACER')) {
    $('gate').classList.add('on');
    $('gateTitle').textContent = 'Configuration requise';
    $('gateText').textContent = "Ouvre config.js et renseigne CLIENT_ID et TENANT_ID (voir README.md).";
    $('loginBtn').classList.add('hide');
    return;
  }
  try { if (await consumeRedirect()) history.replaceState({}, '', REDIRECT); }
  catch (e) { showErr(e.message); }

  const tok = await getToken();
  if (!tok) { $('app').classList.remove('on'); $('gate').classList.add('on'); return; }
  $('gate').classList.remove('on');
  $('app').classList.add('on');
  if (!refresh) renderAll();

  try {
    const me = await api('/me?$select=displayName,mail,userPrincipalName');
    if (me) jset(LS.who, me.mail || me.userPrincipalName || me.displayName);
  } catch (e) {}

  try { await pullSync(); }
  catch (e) { if (e.message !== 'AUTH') { SYNC = { on: false, msg: 'sync indisponible (OneDrive)' }; } }

  try {
    await fetchMails();
    const cats = [...new Set(MAILS.map(m => m.cat))].sort();
    $('fCat').innerHTML = '<option value="">Toutes catégories</option>' + cats.map(c => `<option>${esc(c)}</option>`).join('');
    $('msg').classList.add('hide');
  } catch (e) {
    if (e.message === 'AUTH') { $('app').classList.remove('on'); $('gate').classList.add('on'); return; }
    showErr('Emails indisponibles : ' + e.message);
  }
  renderAll();
  if (SYNC.on) pushSync().catch(() => {});
}

wire();
boot();

if ('serviceWorker' in navigator) {
  navigator.serviceWorker.register('./sw.js').catch(() => {});
}
