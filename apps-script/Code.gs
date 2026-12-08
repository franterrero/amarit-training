/**
 * Portal de Capacitación · Amarit Logistics
 * Backend en Google Apps Script + Google Sheets.
 * Preparado por Audit · TD-ACT — Asesor externo.
 *
 * Despliegue: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: Yo · Quién tiene acceso: Cualquier usuario
 * (con otra configuración los envíos fallan en silencio).
 *
 * Hojas (las crea setup()):
 *   Personal   — lista autorizada (roster): Correo | Nombre | Cargo | Área | Activo (SI/NO)
 *   Modulos    — Num | Línea | Título | VideoID (YouTube) | Publicado (SI/NO)
 *   Banco      — Modulo | Bloque | ID | Enunciado | A | B | C | D | Correcta (A-D) |
 *                RetroA | RetroB | RetroC | RetroD | RetroGeneral | Referencia
 *   Registros  — una fila por intento (estructura del F-RH-011)
 *   Usuarios   — (oculta) Correo | Nombre | Sal | Hash | Creado
 *   Progreso   — (oculta) Clave | JSON
 *   Sesiones   — (oculta) Token | Correo | Expira
 */

const CFG = {
  ATTEMPTS_PER_CYCLE: 2,
  PASS_MARK: 8,
  PER_BLOCK: 2,          // 5 bloques x 2 = 10 preguntas
  MIN_WATCH_RATIO: 0.9,  // fracción del video que debe verse
  SESSION_DAYS: 30,
  TZ: 'America/Santo_Domingo'
};

const SHEETS = {
  Personal:  ['Correo', 'Nombre', 'Cargo', 'Área', 'Activo'],
  Modulos:   ['Num', 'Línea', 'Título', 'VideoID', 'Publicado'],
  Banco:     ['Modulo', 'Bloque', 'ID', 'Enunciado', 'A', 'B', 'C', 'D', 'Correcta',
              'RetroA', 'RetroB', 'RetroC', 'RetroD', 'RetroGeneral', 'Referencia'],
  Registros: ['Fecha y hora', 'Módulo', 'Título del módulo', 'Participante', 'Correo', 'Cargo',
              'Puntaje', '%', 'Resultado', 'Intento', 'Ronda', 'Duración (min)', 'Detalle por pregunta', 'Dispositivo'],
  Usuarios:  ['Correo', 'Nombre', 'Sal', 'Hash', 'Creado'],
  Progreso:  ['Clave', 'JSON'],
  Sesiones:  ['Token', 'Correo', 'Expira']
};

/* ============ Instalación (ejecutar una vez desde el editor) ============ */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]])
        .setFontWeight('bold').setBackground('#036994').setFontColor('#FFFFFF');
      sh.setFrozenRows(1);
    }
  });
  // Hash y sal como texto sin formato: evita que Sheets los lea como fórmula (#ERROR!)
  ss.getSheetByName('Usuarios').getRange('A:E').setNumberFormat('@');
  ss.getSheetByName('Progreso').getRange('A:B').setNumberFormat('@');
  ss.getSheetByName('Sesiones').getRange('A:C').setNumberFormat('@');
  ['Usuarios', 'Progreso', 'Sesiones'].forEach(n => ss.getSheetByName(n).hideSheet());
  const def = ss.getSheetByName('Hoja 1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
}

/* ============ Entrada HTTP ============ */
function doGet() {
  return out({ ok: true, service: 'Amarit Training', time: new Date().toISOString() });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return out(fail('Solicitud no válida.')); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const h = HANDLERS[req.action];
    if (!h) return out(fail('Acción desconocida.'));
    return out(h(req));
  } catch (err) {
    return out(fail(err && err.message ? err.message : 'Error del servidor.'));
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

const HANDLERS = {
  register(r) {
    const email = normEmail(r.email), pw = String(r.password || '');
    if (!email) return fail('Escribe tu correo de trabajo.');
    const person = rosterFind(email);
    if (!person) return fail('Este correo no está en la lista de personal autorizado. Consulta con Gestión Humana.');
    if (pw.length < 8) return fail('La contraseña debe tener al menos 8 caracteres.');
    const u = userFind(email);
    if (u && u.hash) return fail('Este correo ya tiene acceso. Usa "Iniciar sesión".');
    const salt = Utilities.getUuid().replace(/-/g, '');
    const hash = hashPw(pw, salt);
    const sh = sheet('Usuarios');
    if (u) sh.getRange(u.row, 1, 1, 5).setValues([[email, person.name, salt, hash, u.created || stamp()]]);
    else sh.appendRow([email, person.name, salt, hash, stamp()]);
    return { ok: true, token: newSession(email) };
  },

  login(r) {
    const email = normEmail(r.email), pw = String(r.password || '');
    const u = userFind(email);
    if (!u || !u.hash) return fail('No encontramos un acceso con ese correo. Si es tu primera vez, usa "Primera vez aquí".');
    if (!rosterFind(email)) return fail('Tu acceso está inactivo. Consulta con Gestión Humana.');
    if (hashPw(pw, u.salt) !== u.hash) return fail('Contraseña incorrecta.');
    return { ok: true, token: newSession(email) };
  },

  logout(r) {
    const s = sessionFind(r.token);
    if (s) sheet('Sesiones').deleteRow(s.row);
    return { ok: true };
  },

  state(r) {
    const me = auth(r);
    const person = rosterFind(me);
    return { ok: true, email: me, name: person ? person.name : me, modules: moduleStates(me) };
  },

  videoStart(r) {
    const me = auth(r), num = String(r.module);
    const p = prog(me, num);
    p.videoStartedAt = Date.now();
    saveProg(me, num, p);
    return { ok: true };
  },

  videoDone(r) {
    const me = auth(r), num = String(r.module);
    const m = moduleStates(me).find(x => x.num === num);
    if (!m) return fail('Módulo no encontrado.');
    if (m.status !== 'video') return { ok: true };
    const dur = Number(r.duration) || 0, watched = Number(r.watched) || 0;
    if (!dur || watched / dur < CFG.MIN_WATCH_RATIO) return fail('Aún no se registra el video completo. Reprodúcelo hasta el final sin adelantar.');
    const p = prog(me, num);
    p.cycle = (p.cycle || 0) + 1;
    p.videoDone = true;
    p.used = 0;
    p.lastIds = [];
    saveProg(me, num, p);
    return { ok: true };
  },

  startQuiz(r) {
    const me = auth(r), num = String(r.module);
    const m = moduleStates(me).find(x => x.num === num);
    if (!m) return fail('Módulo no encontrado.');
    if (m.status !== 'quiz') return fail('La evaluación se habilita después de ver el video completo.');
    const bank = bankFor(num);
    if (bank.length < 10) return fail('El banco de preguntas de este módulo aún no está cargado.');
    const p = prog(me, num);
    const avoid = new Set(p.lastIds || []);
    const byBlock = {};
    bank.forEach(q => (byBlock[q.block] = byBlock[q.block] || []).push(q));
    let picked = [];
    Object.keys(byBlock).sort().forEach(b => {
      const pool = shuffle(byBlock[b]);
      const fresh = pool.filter(q => !avoid.has(q.id));
      const take = fresh.concat(pool.filter(q => avoid.has(q.id))).slice(0, CFG.PER_BLOCK);
      picked = picked.concat(take);
    });
    const attemptId = Utilities.getUuid();
    const attemptNo = (p.used || 0) + 1;
    CacheService.getScriptCache().put('att_' + attemptId,
      JSON.stringify({ email: me, num, ids: picked.map(q => q.id), t0: Date.now(), attemptNo, cycle: p.cycle }), 21600);
    return {
      ok: true, attemptId, title: m.title, attemptNo, attemptsPerCycle: CFG.ATTEMPTS_PER_CYCLE,
      questions: picked.map(q => ({ id: q.id, stem: q.stem, options: shuffle(q.opts.map((t, i) => ({ i, t }))) }))
    };
  },

  submitQuiz(r) {
    const me = auth(r);
    const raw = CacheService.getScriptCache().get('att_' + r.attemptId);
    if (!raw) return fail('El intento expiró. Vuelve al módulo e inicia la evaluación de nuevo.');
    const att = JSON.parse(raw);
    if (att.email !== me) return fail('Intento no válido.');
    const p = prog(me, att.num);
    if (p.passed) return fail('Este módulo ya está aprobado.');
    if ((p.cycle || 0) !== att.cycle || (p.used || 0) + 1 !== att.attemptNo) return fail('Este intento ya fue registrado.');
    const bank = bankFor(att.num), byId = {};
    bank.forEach(q => byId[q.id] = q);
    const answers = r.answers || {};
    let score = 0;
    const review = att.ids.map(id => {
      const q = byId[id];
      const chosen = answers[id] === undefined ? -1 : Number(answers[id]);
      const ok = chosen === q.correct;
      if (ok) score++;
      const fb = [chosen >= 0 ? q.fb[chosen] : 'Sin respuesta.', q.general].filter(Boolean).join(' ');
      return { id, stem: q.stem, chosen: chosen >= 0 ? q.opts[chosen] : '—', correct: ok,
               chosenLetter: chosen >= 0 ? 'ABCD'[chosen] : '-', feedback: fb, reference: q.ref ? 'Referencia: ' + q.ref : '' };
    });
    const max = att.ids.length, pass = score >= CFG.PASS_MARK;
    p.used = (p.used || 0) + 1;
    p.lastIds = att.ids;
    if (pass) { p.passed = true; p.score = score; p.passedOn = new Date().toISOString(); }
    else if (p.used >= CFG.ATTEMPTS_PER_CYCLE) { p.videoDone = false; }
    saveProg(me, att.num, p);
    CacheService.getScriptCache().remove('att_' + r.attemptId);

    const person = rosterFind(me) || {};
    const mod = modules().find(x => x.num === att.num) || {};
    sheet('Registros').appendRow([
      stamp(), att.num, mod.title || '', person.name || me, me, person.role || '',
      score + '/' + max, Math.round(score / max * 100) + '%', pass ? 'Aprobado' : 'No aprobado',
      att.attemptNo, att.cycle, Math.round((Date.now() - att.t0) / 6000) / 10,
      review.map(x => x.id + ':' + x.chosenLetter + (x.correct ? '✓' : '✗')).join(' · '),
      String(r.device || '').slice(0, 200)
    ]);
    return { ok: true, score, max, pass, attemptsLeft: pass ? 0 : Math.max(0, CFG.ATTEMPTS_PER_CYCLE - p.used),
             review: review.map(x => ({ stem: x.stem, chosen: x.chosen, correct: x.correct, feedback: x.feedback, reference: x.reference })) };
  }
};

/* ============ Estado de módulos ============ */
function moduleStates(email) {
  const mods = modules();
  let blocked = false;
  return mods.map(m => {
    const base = { num: m.num, track: m.track, title: m.title, video: m.video, cycle: 0 };
    if (!m.published) return Object.assign(base, { status: 'soon' }); // no bloquea los siguientes
    const p = prog(email, m.num);
    base.cycle = p.cycle || 0;
    if (p.passed) return Object.assign(base, { status: 'passed', score: p.score, passedOn: p.passedOn });
    if (blocked) return Object.assign(base, { status: 'locked' });
    blocked = true;
    const left = CFG.ATTEMPTS_PER_CYCLE - (p.used || 0);
    if (p.videoDone && left > 0) return Object.assign(base, { status: 'quiz', attemptsLeft: left });
    return Object.assign(base, { status: 'video', mustRewatch: (p.cycle || 0) > 0 });
  });
}

/* ============ Datos ============ */
function sheet(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
function rows(n) { const sh = sheet(n); const v = sh.getDataRange().getValues(); v.shift(); return v; }
function yes(v) { return /^(si|sí|s|yes|y|true|1|x)$/i.test(String(v).trim()); }
function normEmail(e) { return String(e || '').trim().toLowerCase(); }
function stamp() { return Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd HH:mm:ss'); }

function rosterFind(email) {
  const r = rows('Personal').find(x => normEmail(x[0]) === email && yes(x[4]));
  return r ? { email, name: String(r[1]).trim(), role: String(r[2]).trim(), area: String(r[3]).trim() } : null;
}
function userFind(email) {
  const v = rows('Usuarios');
  for (let i = 0; i < v.length; i++) if (normEmail(v[i][0]) === email)
    return { row: i + 2, name: v[i][1], salt: String(v[i][2]), hash: String(v[i][3]), created: v[i][4] };
  return null;
}
function modules() {
  return rows('Modulos').filter(r => r[0] !== '').map(r => ({
    num: String(r[0]).padStart(2, '0'), track: String(r[1]), title: String(r[2]), video: String(r[3]).trim(), published: yes(r[4])
  })).sort((a, b) => a.num.localeCompare(b.num));
}
function bankFor(num) {
  return rows('Banco').filter(r => String(r[0]).padStart(2, '0') === num && r[2] !== '').map(r => ({
    block: String(r[1]), id: String(r[2]), stem: String(r[3]), opts: [r[4], r[5], r[6], r[7]].map(String),
    correct: 'ABCD'.indexOf(String(r[8]).trim().toUpperCase()),
    fb: [r[9], r[10], r[11], r[12]].map(String), general: String(r[13] || ''), ref: String(r[14] || '')
  }));
}
function prog(email, num) {
  const key = email + '|' + num;
  const r = rows('Progreso').find(x => x[0] === key);
  return r ? JSON.parse(r[1]) : { cycle: 0, used: 0, videoDone: false, passed: false };
}
function saveProg(email, num, p) {
  const key = email + '|' + num, sh = sheet('Progreso'), v = rows('Progreso');
  for (let i = 0; i < v.length; i++) if (v[i][0] === key) { sh.getRange(i + 2, 2).setValue(JSON.stringify(p)); return; }
  sh.appendRow([key, JSON.stringify(p)]);
}

/* ============ Seguridad ============ */
function hashPw(pw, salt) {
  let h = salt + '|' + pw;
  for (let i = 0; i < 500; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8));
  }
  return 'h' + h; // prefijo de texto: Sheets nunca lo interpreta como fórmula
}
function newSession(email) {
  const token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  sheet('Sesiones').appendRow([token, email, String(Date.now() + CFG.SESSION_DAYS * 864e5)]);
  return token;
}
function sessionFind(token) {
  if (!token) return null;
  const v = rows('Sesiones');
  for (let i = 0; i < v.length; i++) if (v[i][0] === token) return { row: i + 2, email: v[i][1], exp: Number(v[i][2]) };
  return null;
}
function auth(r) {
  const s = sessionFind(r.token);
  if (!s || s.exp < Date.now()) throw sessionErr();
  if (!rosterFind(s.email)) throw sessionErr();
  return s.email;
}
function sessionErr() { const e = new Error('Tu sesión expiró. Inicia sesión de nuevo.'); e.session = true; return e; }

/* ============ Utilidades ============ */
function fail(message) { return { ok: false, message, error: /sesión expiró/.test(message) ? 'SESSION' : undefined }; }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function shuffle(a) { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; }

/* Restablecer contraseña: borra la sal y el hash; el usuario se registra de nuevo sin perder progreso. */
function resetPassword(email) {
  const u = userFind(normEmail(email));
  if (u) sheet('Usuarios').getRange(u.row, 3, 1, 2).clearContent();
}
