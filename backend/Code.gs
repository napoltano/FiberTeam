/**
 * FiberTeam – motore sul Foglio Google (Apps Script), più aziende separate.
 * Il primo account registrato è il GESTORE: crea le aziende, le attiva o le sospende ed entra in ognuna.
 * Ogni azienda ha il suo foglio dati ("Dati_<id>") e i suoi utenti: i dati non si mescolano mai.
 *
 * Installazione (una volta sola):
 *  1. Apri il foglio "FiberTeam – Database" → Estensioni → Apps Script.
 *  2. Incolla questo file al posto del codice presente e salva.
 *  3. Esegui una volta la funzione "setup" (autorizza quando richiesto).
 *  4. Esegui il deployment → Nuovo deployment → Tipo: App web
 *     Esegui come: Me · Chi ha accesso: Chiunque → Esegui il deployment.
 *  5. Copia l'URL che finisce con /exec e incollalo in FiberTeam.
 */
const VERSION = 8;
const BACKUP_KEEP = 12;     // backup mensili conservati su Drive
const ARCHIVE_DAYS = 365;   // pratiche chiuse da più di un anno vanno nello Storico
const TOMBSTONE_DAYS = 45; // righe eliminate tenute per avvisare i dispositivi, poi tolte
const SHEET_ID = '1No2TfqW-ZhyFhbS1rrZ79EJlksufo42DiQy754ISfBA';
const SESSION_DAYS = 90;
const RUOLI_ = ['tecnico', 'backoffice', 'ufficio', 'magazziniere', 'admin'];

let SS_ = null;
function ss_() {
  if (SS_) return SS_;
  const p = PropertiesService.getScriptProperties();
  const id = SHEET_ID || p.getProperty('SHEET_ID');
  if (id) return (SS_ = SpreadsheetApp.openById(id));
  const act = SpreadsheetApp.getActiveSpreadsheet();
  if (act) return (SS_ = act);
  const it = DriveApp.searchFiles("title contains 'FiberTeam' and title contains 'Database' and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false");
  if (!it.hasNext()) throw new Error('Foglio "FiberTeam – Database" non trovato');
  const f = it.next(); p.setProperty('SHEET_ID', f.getId());
  return (SS_ = SpreadsheetApp.openById(f.getId()));
}
const SH_ = {};
function sh_(name, header) {
  if (SH_[name]) return SH_[name];
  const ss = ss_();
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold').setBackground('#fef3c7');
    s.setFrozenRows(1);
    s.getRange(1, 1, s.getMaxRows(), header.length).setNumberFormat('@');
  }
  return (SH_[name] = s);
}
const okAz_ = az => /^a[0-9a-f]{10}$/.test(String(az || ''));
const dati_ = az => { if (!okAz_(az)) throw new Error('Azienda non valida'); return sh_('Dati_' + az, ['PERCORSO', 'JSON', 'AGGIORNATO', 'ELIMINATO']); };
const storico_ = az => { if (!okAz_(az)) throw new Error('Azienda non valida'); return sh_('Storico_' + az, ['PERCORSO', 'JSON', 'ARCHIVIATO']); };
function utenti_() {
  const s = sh_('Utenti', ['ID', 'EMAIL', 'SALT', 'HASH', 'CREATO', 'ULTIMO_ACCESSO', 'AZIENDA']);
  if (!SH_.__ucol) { if (s.getRange(1, 7).getValue() !== 'AZIENDA') s.getRange(1, 7).setValue('AZIENDA').setFontWeight('bold').setBackground('#fef3c7'); SH_.__ucol = 1; }
  return s;
}
const sessioni_ = () => sh_('Sessioni', ['TOKEN', 'ID', 'SCADE']);
const aziende_ = () => sh_('Aziende', ['ID', 'NOME', 'CODICE', 'ATTIVA', 'CREATA', 'NOTE']);
/* inviti: link con email, nome e ruolo già decisi dall'amministratore dell'azienda */
const inviti_ = () => sh_('Inviti', ['TOKEN', 'EMAIL', 'NOME', 'TELEFONO', 'RUOLO', 'CREATO', 'SCADE', 'USATO', 'DA', 'AZIENDA']);
const INVITE_DAYS = 7;
function findInvite_(token) {
  const s = inviti_(), n = s.getLastRow(); if (n < 2 || !token) return null;
  const v = s.getRange(2, 1, n - 1, 10).getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === token) return { row: i + 2, token: v[i][0], email: v[i][1], nome: v[i][2], telefono: v[i][3], ruolo: v[i][4], creato: v[i][5], scade: v[i][6], usato: v[i][7], da: v[i][8], az: String(v[i][9] || '') };
  return null;
}
const inviteOk_ = inv => { if (!inv || inv.usato || !(Date.parse(inv.scade) > Date.now())) return false; const a = azById_(inv.az); return !!(a && a.attiva); };
const cache_ = () => CacheService.getScriptCache();
const props_ = () => PropertiesService.getScriptProperties();

function setup() {
  utenti_(); sessioni_(); aziende_(); inviti_();
  folder_(); photos_(); backups_();
  return 'FiberTeam pronto';
}

function folder_() {
  const f = DriveApp.getFileById(ss_().getId()).getParents();
  return f.hasNext() ? f.next() : DriveApp.getRootFolder();
}
function sub_(parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
const backups_ = () => sub_(folder_(), 'FiberTeam Backup');
const photos_ = az => az ? sub_(sub_(folder_(), 'FiberTeam Foto'), az) : sub_(folder_(), 'FiberTeam Foto');

/* ---------- HTTP ---------- */
function doGet() { return out_({ ok: true, app: 'FiberTeam', version: VERSION }); }
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return out_({ error: 'richiesta non valida' }); }
  const fn = API[b && b.action];
  if (!fn) return out_({ error: 'azione sconosciuta' });
  try { return out_(fn(b)); } catch (x) { return out_({ error: String(x && x.message || x) }); }
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- account ---------- */
function hash_(salt, pw) {
  let h = salt + '|' + pw;
  for (let i = 0; i < 500; i++) h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt));
  return h;
}
const norm_ = e => String(e || '').trim().toLowerCase();
const okEmail_ = e => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e);
function users_() {
  const s = utenti_(), n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 7).getValues().map((v, i) => ({ row: i + 2, id: v[0], email: v[1], salt: v[2], hash: v[3], creato: v[4], ultimo: v[5], az: String(v[6] || '') }));
}
function findUser_(email) { return users_().filter(u => u.email === email)[0] || null; }
function userById_(id) { return users_().filter(u => u.id === id)[0] || null; }
function userAz_(id) {
  const c = cache_(), hit = c.get('ua:' + id);
  if (hit != null) return hit === '-' ? '' : hit;
  const u = userById_(id), az = u ? u.az : '';
  c.put('ua:' + id, az || '-', 600);
  return az;
}
function newUser_(email, pw, az) {
  if (!okEmail_(email)) throw new Error('Email non valida');
  if (pw.length < 6) throw new Error('La password deve avere almeno 6 caratteri');
  if (findUser_(email)) throw new Error('Esiste già un account con questa email');
  const id = 'u' + Utilities.getUuid().replace(/-/g, '').slice(0, 12), salt = Utilities.getUuid();
  utenti_().appendRow([id, email, salt, hash_(salt, pw), new Date().toISOString(), '', az || '']);
  return id;
}
function newSession_(id) {
  const tok = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  const exp = Date.now() + SESSION_DAYS * 864e5;
  sessioni_().appendRow([tok, id, String(exp)]);
  cache_().put('s:' + tok, id, 21600);
  return tok;
}
function auth_(b) {
  const tok = String(b.token || '');
  if (!tok) throw new Error('auth');
  const c = cache_(), hit = c.get('s:' + tok);
  if (hit) return hit;
  const s = sessioni_(), n = s.getLastRow();
  if (n > 1) {
    const v = s.getRange(2, 1, n - 1, 3).getValues();
    for (const r of v) if (r[0] === tok && Number(r[2]) > Date.now()) { c.put('s:' + tok, r[1], 21600); return r[1]; }
  }
  throw new Error('auth');
}
const owner_ = () => props_().getProperty('OWNER') || '';

/* ---------- aziende ---------- */
function listAz_() {
  const c = cache_(), hit = c.get('azl');
  if (hit) return JSON.parse(hit);
  const s = aziende_(), n = s.getLastRow();
  const out = n < 2 ? [] : s.getRange(2, 1, n - 1, 6).getValues().map((v, i) => ({ row: i + 2, id: String(v[0]), nome: String(v[1]), codice: String(v[2]), attiva: String(v[3]) !== 'no', creata: String(v[4]), note: String(v[5] || '') }));
  c.put('azl', JSON.stringify(out), 300);
  return out;
}
const azById_ = id => listAz_().filter(a => a.id === id)[0] || null;
function codice_() {
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', used = {};
  listAz_().forEach(a => { used[a.codice] = 1; });
  for (;;) { let c = ''; for (let i = 0; i < 6; i++) c += A[Math.floor(Math.random() * A.length)]; if (!used[c]) return c; }
}

/* contesto di ogni richiesta: chi è, in quale azienda, con che ruolo */
function ctx_(b) {
  const id = auth_(b), sup = id === owner_();
  let az = '';
  if (sup) { az = String(b.az || ''); if (az && !azById_(az)) az = ''; }
  else {
    az = userAz_(id); const a = azById_(az);
    if (!a) throw new Error('Il tuo account non è collegato a nessuna azienda.');
    if (!a.attiva) throw new Error('Accesso sospeso: la tua azienda è disattivata. Contatta il fornitore di FiberTeam.');
  }
  return { id: id, sup: sup, az: az, role: role_(id, az, sup) };
}
const needAz_ = c => { if (!c.az) throw new Error('Scegli prima un\'azienda'); };
const isAdmin_ = c => c.sup || (c.role.attivo && c.role.ruolo === 'admin');

/* ---------- dati di un'azienda ---------- */
function getDoc_(az, path) {
  const s = dati_(az), n = s.getLastRow();
  if (n < 2) return null;
  const col = s.getRange(2, 1, n - 1, 1).getValues();
  for (let i = col.length - 1; i >= 0; i--) if (col[i][0] === path) {
    const r = s.getRange(i + 2, 1, 1, 4).getValues()[0];
    if (r[3]) return null;
    try { return JSON.parse(r[1]); } catch (x) { return null; }
  }
  return null;
}
function role_(id, az, sup) {
  if (sup) return { ruolo: 'admin', attivo: true, owner: true };
  if (!az) return { ruolo: '', attivo: false, owner: false };
  const c = cache_(), k = 'r:' + az + ':' + id, hit = c.get(k);
  if (hit) return JSON.parse(hit);
  const r = getDoc_(az, 'ruoli/' + id);
  const out = r && r.stato === 'attivo' ? { ruolo: r.ruolo || 'tecnico', attivo: true, owner: false } : { ruolo: r && r.ruolo || '', attivo: false, owner: false };
  c.put(k, JSON.stringify(out), 60);
  return out;
}
function lastWrite_(az) { return Number(cache_().get('lw:' + az) || props_().getProperty('LW_' + az) || 0); }
function touch_(az, now) { props_().setProperty('LW_' + az, String(now)); cache_().put('lw:' + az, String(now), 21600); }
function canWrite_(path, id, role) {
  const p = String(path).split('/');
  if (p.length < 2 || p.length % 2) return false;
  const col = p[0];
  if (col === 'tecnici' && p[1] === id && p.length === 2) return true;
  if (!role.attivo) return false;
  if (col === 'ruoli' || col === 'tecnici' || col === 'credenziali') return role.ruolo === 'admin';
  if (col === 'config' && p[1] === 'committenti') return role.ruolo === 'admin';
  if (role.ruolo === 'admin' || role.ruolo === 'ufficio' || role.ruolo === 'backoffice') return true;
  if (role.ruolo === 'magazziniere') return ['prodotti', 'unita', 'rfid'].indexOf(col) >= 0;
  return ['pratiche', 'esiti', 'unita', 'rfid'].indexOf(col) >= 0;
}
/* il tecnico vede e modifica solo le pratiche assegnate a lui (e le loro chiusure) */
const isTec_ = role => role.attivo && ['admin', 'ufficio', 'backoffice', 'magazziniere'].indexOf(role.ruolo) < 0;
function assigned_(json, id) {
  try { const p = JSON.parse(json || '{}'); return (Array.isArray(p.tecnici) && p.tecnici.indexOf(id) >= 0) || p.tecnicoId === id; } catch (e) { return false; }
}
function myPratiche_(all, id) {
  const mine = {}; all.forEach(r => { const p = String(r[0]); if (p.indexOf('pratiche/') === 0 && !r[3] && assigned_(r[1], id)) mine[p.slice(9)] = true; }); return mine;
}
function tecSees_(path, mine) {
  const p = String(path).split('/');
  if (p[0] === 'pratiche' || p[0] === 'esiti') return !!mine[p[1]];
  return true;
}
function canRead_(path, id, role) {
  if (role.attivo) return true;
  const p = String(path).split('/');
  return (p[0] === 'tecnici' || p[0] === 'ruoli') && p[1] === id;
}
function isObj_(v) { return v && typeof v === 'object' && !Array.isArray(v); }
function merge_(a, b) {
  const o = Object.assign({}, a);
  Object.keys(b).forEach(k => { o[k] = isObj_(o[k]) && isObj_(b[k]) ? merge_(o[k], b[k]) : b[k]; });
  return o;
}
/* scrittura fatta dal server (nuova azienda, nuovo utente) */
function putDocs_(az, docs) {
  const s = dati_(az), now = Date.now();
  const rows = docs.map(d => [d[0], JSON.stringify(d[1]), String(now), '']);
  s.getRange(s.getLastRow() + 1, 1, rows.length, 4).setNumberFormat('@').setValues(rows);
  SpreadsheetApp.flush(); touch_(az, now);
  docs.forEach(d => { const p = d[0].split('/'); if (p[0] === 'ruoli') cache_().remove('r:' + az + ':' + p[1]); });
}
function addMember_(az, email, pw, nome, ruolo, by) {
  if (RUOLI_.indexOf(ruolo) < 0) ruolo = 'tecnico';
  if (!String(nome || '').trim()) throw new Error('Scrivi nome e cognome');
  const id = newUser_(norm_(email), String(pw || ''), az), t = new Date().toISOString();
  putDocs_(az, [['tecnici/' + id, { nome: String(nome).trim(), telefono: '', email: norm_(email), createdAt: t }], ['ruoli/' + id, { ruolo: ruolo, stato: 'attivo', at: t, by: by || '' }]]);
  return id;
}

const API = {
  ping: () => ({ ok: true, version: VERSION }),

  register(b) {
    const inv = b.invito ? findInvite_(String(b.invito)) : null;
    if (b.invito && !inviteOk_(inv)) throw new Error('Questo invito è scaduto o è già stato usato: chiedine uno nuovo al responsabile.');
    const email = inv ? norm_(inv.email) : norm_(b.email), pw = String(b.password || '');
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      let az = '';
      if (inv) {
        const id = newUser_(email, pw, inv.az), at = new Date().toISOString();
        inviti_().getRange(inv.row, 8).setValue(at + ' · ' + id);
        putDocs_(inv.az, [['ruoli/' + id, { ruolo: RUOLI_.indexOf(inv.ruolo) >= 0 ? inv.ruolo : 'tecnico', stato: 'attivo', invitatoDa: inv.da || '', at: at }],
                          ['tecnici/' + id, { nome: inv.nome || '', telefono: inv.telefono || '', email: email, createdAt: at }]]);
        return { token: newSession_(id), id: id };
      }
      if (owner_()) {
        const cod = String(b.codice || '').trim().toUpperCase();
        if (!cod) throw new Error('Inserisci il codice azienda che ti ha dato il tuo responsabile.');
        const a = listAz_().filter(x => x.codice === cod)[0];
        if (!a) throw new Error('Codice azienda non valido.');
        if (!a.attiva) throw new Error('Questa azienda non è attiva.');
        az = a.id;
      }
      const id = newUser_(email, pw, az);
      if (!owner_()) props_().setProperty('OWNER', id);
      return { token: newSession_(id), id: id };
    } finally { lock.releaseLock(); }
  },

  login(b) {
    const u = findUser_(norm_(b.email));
    if (!u || hash_(u.salt, String(b.password || '')) !== u.hash) throw new Error('Email o password errate');
    if (u.id !== owner_()) { const a = azById_(u.az); if (!a) throw new Error('Account non collegato a nessuna azienda.'); if (!a.attiva) throw new Error('Accesso sospeso: la tua azienda è disattivata. Contatta il fornitore di FiberTeam.'); }
    utenti_().getRange(u.row, 6).setValue(new Date().toISOString());
    return { token: newSession_(u.id), id: u.id };
  },

  logout(b) {
    const tok = String(b.token || ''); cache_().remove('s:' + tok);
    const s = sessioni_(), n = s.getLastRow();
    if (n > 1) { const v = s.getRange(2, 1, n - 1, 1).getValues(); for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === tok) s.deleteRow(i + 2); }
    return { ok: true };
  },

  me(b) {
    const c = ctx_(b), u = userById_(c.id), a = c.az ? azById_(c.az) : null;
    return { id: c.id, email: u ? u.email : '', owner: c.sup && !!c.az, super: c.sup, az: c.az, azNome: a ? a.nome : '', codice: a && isAdmin_(c) ? a.codice : '', ruolo: c.role.ruolo, attivo: c.role.attivo };
  },

  invite(b) {
    const c = ctx_(b); needAz_(c); if (!isAdmin_(c)) throw new Error('Solo l\'amministratore può invitare');
    const email = norm_(b.email), nome = String(b.nome || '').trim().slice(0, 80), tel = String(b.telefono || '').trim().slice(0, 30);
    const ruolo = RUOLI_.indexOf(b.ruolo) >= 0 ? b.ruolo : 'tecnico';
    if (!okEmail_(email)) throw new Error('Email non valida');
    if (!nome) throw new Error('Scrivi il nome');
    if (findUser_(email)) throw new Error('Esiste già un account con questa email');
    const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    const now = new Date(), exp = new Date(now.getTime() + INVITE_DAYS * 864e5);
    inviti_().appendRow([token, email, nome, tel, ruolo, now.toISOString(), exp.toISOString(), '', c.id, c.az]);
    return { token: token, scade: exp.toISOString() };
  },
  invites(b) {
    const c = ctx_(b); if (!c.az || !isAdmin_(c)) return { items: [] };
    const s = inviti_(), n = s.getLastRow(); if (n < 2) return { items: [] };
    const items = s.getRange(2, 1, n - 1, 10).getValues().filter(v => v[0] && !v[7] && String(v[9]) === c.az && Date.parse(v[6]) > Date.now())
      .map(v => ({ token: v[0], email: v[1], nome: v[2], ruolo: v[4], creato: v[5], scade: v[6] }));
    return { items: items.reverse() };
  },
  inviteRevoke(b) {
    const c = ctx_(b); needAz_(c); if (!isAdmin_(c)) throw new Error('Non autorizzato');
    const inv = findInvite_(String(b.invito || '')); if (!inv || inv.az !== c.az) throw new Error('Invito non trovato');
    inviti_().getRange(inv.row, 8).setValue('revocato ' + new Date().toISOString()); return { ok: true };
  },
  inviteInfo(b) {
    const inv = findInvite_(String(b.token || ''));
    if (!inviteOk_(inv)) throw new Error('Questo invito è scaduto o è già stato usato: chiedine uno nuovo al responsabile.');
    const a = azById_(inv.az);
    return { email: inv.email, nome: inv.nome, ruolo: inv.ruolo, azNome: a ? a.nome : '' };
  },

  /* --- gestore: aziende --- */
  aziende(b) {
    const c = ctx_(b); if (!c.sup) throw new Error('Non autorizzato');
    const us = users_();
    return { items: listAz_().map(a => ({ id: a.id, nome: a.nome, codice: a.codice, attiva: a.attiva, creata: a.creata, note: a.note, utenti: us.filter(u => u.az === a.id).map(u => ({ id: u.id, email: u.email, ultimo: u.ultimo })) })) };
  },
  creaAzienda(b) {
    const c = ctx_(b); if (!c.sup) throw new Error('Non autorizzato');
    const nome = String(b.nome || '').trim(); if (!nome) throw new Error('Scrivi il nome dell\'azienda');
    const email = norm_(b.email), pw = String(b.password || '');
    if (!okEmail_(email)) throw new Error('Email dell\'amministratore non valida');
    if (pw.length < 6) throw new Error('La password deve avere almeno 6 caratteri');
    if (findUser_(email)) throw new Error('Esiste già un account con questa email');
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    try {
      const id = 'a' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), cod = codice_();
      aziende_().appendRow([id, nome, cod, 'si', new Date().toISOString(), String(b.note || '')]);
      cache_().remove('azl');
      putDocs_(id, [['config/app', { azienda: nome }]]);
      addMember_(id, email, pw, b.nomeAdmin || ('Amministratore ' + nome), 'admin', c.id);
      return { id: id, nome: nome, codice: cod, email: email };
    } finally { lock.releaseLock(); }
  },
  modAzienda(b) {
    const c = ctx_(b); if (!c.sup) throw new Error('Non autorizzato');
    const a = azById_(String(b.id || '')); if (!a) throw new Error('Azienda non trovata');
    const s = aziende_();
    if (b.nome != null && String(b.nome).trim()) s.getRange(a.row, 2).setValue(String(b.nome).trim());
    if (b.attiva != null) s.getRange(a.row, 4).setValue(b.attiva ? 'si' : 'no');
    if (b.note != null) s.getRange(a.row, 6).setValue(String(b.note));
    if (b.nuovoCodice) s.getRange(a.row, 3).setValue(codice_());
    cache_().remove('azl');
    return { ok: true };
  },
  nuovoCodice(b) {
    const c = ctx_(b); needAz_(c); if (!isAdmin_(c)) throw new Error('Non autorizzato');
    const a = azById_(c.az), cod = codice_();
    aziende_().getRange(a.row, 3).setValue(cod); cache_().remove('azl');
    return { codice: cod };
  },
  creaUtente(b) {
    const c = ctx_(b); needAz_(c); if (!isAdmin_(c)) throw new Error('Non autorizzato');
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    try { return { id: addMember_(c.az, b.email, b.password, b.nome, String(b.ruolo || 'tecnico'), c.id) }; }
    finally { lock.releaseLock(); }
  },

  setPassword(b) {
    const c = ctx_(b), target = b.userId || c.id;
    if (target !== c.id) {
      if (!isAdmin_(c)) throw new Error('Non autorizzato');
      const tu = userById_(target);
      if (!tu || (!c.sup && tu.az !== c.az) || target === owner_()) throw new Error('Non autorizzato');
    }
    const pw = String(b.password || '');
    if (pw.length < 6) throw new Error('La password deve avere almeno 6 caratteri');
    const u = userById_(target); if (!u) throw new Error('Utente non trovato');
    const salt = Utilities.getUuid(); utenti_().getRange(u.row, 3, 1, 2).setValues([[salt, hash_(salt, pw)]]);
    return { ok: true };
  },

  emails(b) {
    const c = ctx_(b);
    if (!c.az || !isAdmin_(c)) return { emails: {} };
    const o = {}; users_().forEach(u => { if (u.az === c.az) o[u.id] = u.email; });
    return { emails: o };
  },

  sync(b) {
    const c = ctx_(b), id = c.id, role = c.role, since = Number(b.since || 0);
    const base = { owner: c.sup && !!c.az, ruolo: role.ruolo, attivo: role.attivo, az: c.az };
    if (c.sup) maybeBackup_();
    if (!c.az) return Object.assign({ now: Date.now(), docs: [] }, base);
    if (isAdmin_(c)) maybeArchive_(c.az);
    const lw = lastWrite_(c.az);
    if (since && lw && since >= lw) return Object.assign({ now: since, docs: [] }, base);
    const s = dati_(c.az), n = s.getLastRow(), now = Date.now(), docs = [];
    if (n > 1) {
      const times = s.getRange(2, 3, n - 1, 1).getValues();
      const idx = []; times.forEach((t, i) => { if (Number(t[0]) > since) idx.push(i); });
      let rows, mine = null;
      const tec = isTec_(role);
      if (idx.length > 150 || !since || tec) { const all = s.getRange(2, 1, n - 1, 4).getValues(); rows = idx.map(i => all[i]); if (tec) mine = myPratiche_(all, id); }
      else rows = idx.map(i => s.getRange(i + 2, 1, 1, 4).getValues()[0]);
      for (const r of rows) {
        if (!canRead_(r[0], id, role)) continue;
        // pratica di un altro (o non più sua): al telefono arriva come cancellata
        if (mine && !tecSees_(r[0], mine)) { if (since) docs.push([r[0], null]); continue; }
        if (!since && r[3]) continue; docs.push([r[0], r[3] ? null : r[1]]);
      }
    }
    return Object.assign({ now: now - 8000, docs: docs }, base);
  },

  write(b) {
    const c = ctx_(b); needAz_(c);
    const id = c.id, role = c.role, ops = b.ops || [];
    const lock = LockService.getScriptLock(); lock.waitLock(25000);
    try {
      const s = dati_(c.az), n = s.getLastRow();
      const rows = n > 1 ? s.getRange(2, 1, n - 1, 4).getValues() : [];
      const idx = {}; rows.forEach((r, i) => { idx[r[0]] = i; });
      const now = Date.now(), add = [], changed = {}, errors = [];
      for (const op of ops) {
        const path = String(op.path || '');
        if (!canWrite_(path, id, role)) { errors.push(path); continue; }
        if (isTec_(role)) {
          const pp = path.split('/');
          if (pp[0] === 'pratiche' || pp[0] === 'esiti') {
            const pi = idx['pratiche/' + pp[1]];
            if (pi == null || rows[pi][3] || !assigned_(rows[pi][1], id)) { errors.push(path); continue; }
          }
        }
        let i = idx[path], cur = i != null && !rows[i][3] ? JSON.parse(rows[i][1] || '{}') : null;
        let json = '', del = '';
        if (op.op === 'delete') { del = '1'; }
        else if (op.op === 'update') { if (!cur) { errors.push(path); continue; } json = JSON.stringify(merge_(cur, op.data || {})); }
        else json = JSON.stringify(op.data || {});
        if (json.length > 49000) { errors.push(path + ' (troppo grande)'); continue; }
        const row = [path, json, String(now), del];
        if (i != null) { rows[i] = row; changed[i] = true; }
        else { idx[path] = rows.length; rows.push(row); add.push(rows.length - 1); }
      }
      Object.keys(changed).forEach(k => { s.getRange(Number(k) + 2, 1, 1, 4).setValues([rows[k]]); });
      if (add.length) s.getRange(n + 1 < 2 ? 2 : n + 1, 1, add.length, 4).setNumberFormat('@').setValues(add.map(k => rows[k]));
      if (Object.keys(changed).length || add.length) {
        SpreadsheetApp.flush(); touch_(c.az, now);
        ops.forEach(op => { const p = String(op.path || '').split('/'); if (p[0] === 'ruoli') cache_().remove('r:' + c.az + ':' + p[1]); });
      }
      return { ok: true, now: now, errors: errors };
    } finally { lock.releaseLock(); }
  },

  upload(b) {
    const c = ctx_(b); needAz_(c);
    if (!c.role.attivo) throw new Error('Non autorizzato');
    const blob = Utilities.newBlob(Utilities.base64Decode(b.b64), b.type || 'application/octet-stream', b.name || ('file-' + Date.now()));
    const f = photos_(c.az).createFile(blob);
    f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { id: 'gd:' + f.getId(), contentType: b.type };
  },

  storico(b) {
    const c = ctx_(b); needAz_(c);
    if (!c.role.attivo || c.role.ruolo === 'tecnico') throw new Error('Non autorizzato');
    const q = String(b.q || '').trim().toLowerCase();
    const s = storico_(c.az), n = s.getLastRow();
    if (n < 2) return { items: [], total: 0 };
    const v = s.getRange(2, 1, n - 1, 2).getValues(), by = {};
    v.forEach(x => { const p = String(x[0]).split('/'); if (p.length !== 2) return; (by[p[1]] = by[p[1]] || {})[p[0]] = x[1]; });
    const out = [];
    Object.keys(by).forEach(k => { const o = by[k]; const txt = ((o.pratiche || '') + ' ' + (o.esiti || '')).toLowerCase(); if (!q || txt.indexOf(q) >= 0) out.push({ id: k, pratica: o.pratiche ? JSON.parse(o.pratiche) : null, esito: o.esiti ? JSON.parse(o.esiti) : null }); });
    out.sort((a, b2) => String(b2.esito && b2.esito.completedAt || '').localeCompare(String(a.esito && a.esito.completedAt || '')));
    return { items: out.slice(0, 200), total: out.length };
  },

  archiveNow(b) {
    const c = ctx_(b); needAz_(c);
    if (!isAdmin_(c)) throw new Error('Non autorizzato');
    return archive_(c.az, Number(b.days) || ARCHIVE_DAYS);
  },

  backups(b) {
    const c = ctx_(b);
    if (!c.sup) throw new Error('I backup completi li gestisce il fornitore di FiberTeam.');
    const out = [], it = backups_().getFiles();
    while (it.hasNext()) { const f = it.next(); out.push({ nome: f.getName(), data: f.getDateCreated().toISOString(), url: f.getUrl() }); }
    out.sort((a, b2) => b2.data.localeCompare(a.data));
    return { items: out, cartella: backups_().getUrl() };
  },

  backupNow(b) {
    const c = ctx_(b);
    if (!c.sup) throw new Error('I backup completi li gestisce il fornitore di FiberTeam.');
    return backup_('manuale');
  },

  revokeSessions(b) {
    const c = ctx_(b), target = b.userId || c.id;
    if (target !== c.id) {
      if (!isAdmin_(c)) throw new Error('Non autorizzato');
      const tu = userById_(target);
      if (!tu || (!c.sup && tu.az !== c.az) || target === owner_()) throw new Error('Non autorizzato');
    }
    const keepTok = target === c.id && b.keepCurrent ? String(b.token) : '';
    const s = sessioni_(), n = s.getLastRow(); let tolte = 0;
    if (n > 1) {
      const v = s.getRange(2, 1, n - 1, 3).getValues(), keep = [];
      v.forEach(x => { if (x[1] === target && x[0] !== keepTok) { cache_().remove('s:' + x[0]); tolte++; } else keep.push(x); });
      s.getRange(2, 1, n - 1, 3).clearContent();
      if (keep.length) s.getRange(2, 1, keep.length, 3).setNumberFormat('@').setValues(keep);
    }
    return { tolte: tolte };
  },

  pfs(b) {
    const c = ctx_(b);
    if (!c.role.attivo) throw new Error('Non autorizzato');
    const it = folder_().getFilesByName('pfs-data.json');
    if (!it.hasNext()) return { missing: true };
    return { text: it.next().getBlob().getDataAsString('UTF-8') };
  }
};

/* ---------- storico: alleggerisce il foglio dati di ogni azienda ---------- */
function maybeArchive_(az) {
  const k = 'LA_' + az, last = Number(props_().getProperty(k) || 0);
  if (Date.now() - last < 864e5) return;
  props_().setProperty(k, String(Date.now()));
  try { archive_(az, ARCHIVE_DAYS); } catch (x) {}
}
function archive_(az, days) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const s = dati_(az), n = s.getLastRow();
    if (n < 2) return { archiviate: 0, tolte: 0 };
    const rows = s.getRange(2, 1, n - 1, 4).getValues(), now = Date.now();
    const cut = new Date(now - days * 864e5).toISOString(), tomb = now - TOMBSTONE_DAYS * 864e5;
    const old = {};
    rows.forEach(r => { if (String(r[0]).indexOf('esiti/') === 0 && !r[3]) { try { const e = JSON.parse(r[1]); if (e.completedAt && e.completedAt < cut) old[String(r[0]).slice(6)] = true; } catch (x) {} } });
    const toStore = [], keep = [];
    let moved = 0, purged = 0;
    rows.forEach(r => {
      const p = String(r[0]).split('/');
      if (r[3] && Number(r[2]) < tomb) { purged++; return; }
      if ((p[0] === 'esiti' || p[0] === 'pratiche') && old[p[1]] && !r[3]) {
        toStore.push([r[0], r[1], new Date(now).toISOString()]); moved++;
        keep.push([r[0], '', String(now), '1']); return;
      }
      keep.push(r);
    });
    if (!moved && !purged) return { archiviate: 0, tolte: 0 };
    if (toStore.length) { const st = storico_(az), m = st.getLastRow(); st.getRange(m + 1, 1, toStore.length, 3).setNumberFormat('@').setValues(toStore); }
    s.getRange(2, 1, n - 1, 4).clearContent();
    if (keep.length) s.getRange(2, 1, keep.length, 4).setNumberFormat('@').setValues(keep);
    SpreadsheetApp.flush(); touch_(az, now);
    return { archiviate: moved / 2, tolte: purged };
  } finally { lock.releaseLock(); }
}

/* ---------- backup mensile su Drive ---------- */
function maybeBackup_() {
  const m = new Date().toISOString().slice(0, 7);
  if (props_().getProperty('LAST_BACKUP_MONTH') === m) return;
  props_().setProperty('LAST_BACKUP_MONTH', m);
  try { backup_('mensile'); } catch (x) {}
}
function backup_(tipo) {
  const f = DriveApp.getFileById(ss_().getId()), d = new Date();
  const nome = 'FiberTeam backup ' + tipo + ' ' + Utilities.formatDate(d, 'Europe/Rome', 'yyyy-MM-dd HH.mm');
  const c = f.makeCopy(nome, backups_());
  const all = []; const it = backups_().getFiles();
  while (it.hasNext()) { const x = it.next(); if (x.getName().indexOf('FiberTeam backup mensile') === 0) all.push(x); }
  all.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  all.slice(BACKUP_KEEP).forEach(x => x.setTrashed(true));
  return { nome: nome, url: c.getUrl(), data: d.toISOString() };
}
