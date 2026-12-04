/**
 * SCOUT STUDIO · aplicación web (Google Apps Script)
 *
 * Archivos del proyecto Apps Script (Extensiones > Apps Script, dentro del Sheet "Scout Studio · Datos Sofascore"):
 *   - Code.gs   (este archivo)
 *   - Index.html (la página)
 * Publicación: Implementar > Nueva implementación > Aplicación web
 *   Ejecutar como: yo  ·  Quién tiene acceso: Cualquier persona
 *
 * Hojas que usa (se crean solas): "Jugadores" (datos de Sofascore), "_cola", "Meta", "_docs" (jugadores cargados a mano y notas).
 * Imágenes subidas (fotos, mapas de calor) y PDFs: carpetas "Scout Studio · Imágenes" e "Scout Studio · Informes" en tu Drive.
 */

var SK = "rating,goals,expectedGoals,totalShots,shotsOnTarget,shotsFromInsideTheBox,headedGoals,goalConversionPercentage,assists,expectedAssists,keyPasses,bigChancesCreated,successfulDribbles,successfulDribblesPercentage,totalPasses,accuratePasses,accuratePassesPercentage,accurateFinalThirdPasses,accurateOppositionHalfPasses,accurateLongBalls,accurateLongBallsPercentage,accurateCrosses,accurateCrossesPercentage,tackles,tacklesWonPercentage,interceptions,clearances,ballRecovery,possessionWonAttThird,blockedShots,dribbledPast,totalDuelsWon,totalDuelsWonPercentage,aerialDuelsWon,aerialDuelsWonPercentage,groundDuelsWon,groundDuelsWonPercentage,possessionLost,dispossessed,wasFouled,fouls,touches,minutesPlayed,appearances,matchesStarted,yellowCards,redCards,saves,goalsConceded,cleanSheet".split(',');
var DOCS = '_docs';
var NOMBRE_SIT = 'Scout Studio';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Scout Studio')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function ligasTodas() {
  var extra = [];
  try { extra = JSON.parse(PropertiesService.getScriptProperties().getProperty('SCOUT_LIGAS') || '[]'); } catch (e) {}
  var todas = LIGAS_BASE.slice();
  extra.forEach(function (l) { if (!todas.some(function (x) { return +x.ut === +l.ut; })) todas.push({ ut: +l.ut, nombre: l.nombre }); });
  return todas;
}
var LIGAS = { filter: function (f) { return ligasTodas().filter(f); }, map: function (f) { return ligasTodas().map(f); }, get length() { return ligasTodas().length; } };
function apiLigas() { return JSON.stringify(ligasTodas()); }
function apiAgregarLiga(ut) {
  ut = String(ut || '').replace(/\D/g, '');
  if (!ut) return JSON.stringify({ ok: false, msg: 'Poné el número de la liga (está en el link de Sofascore).' });
  var r = scGet('/api/v1/unique-tournament/' + ut);
  if (r.code !== 200 || !r.json || !r.json.uniqueTournament) return JSON.stringify({ ok: false, msg: 'Sofascore no encontró la liga ' + ut + ' (código ' + r.code + ').' });
  var t = r.json.uniqueTournament, nombre = ((t.category && t.category.name) ? t.category.name + ' · ' : '') + t.name;
  var P = PropertiesService.getScriptProperties(), extra = [];
  try { extra = JSON.parse(P.getProperty('SCOUT_LIGAS') || '[]'); } catch (e) {}
  if (!ligasTodas().some(function (l) { return +l.ut === +ut; })) { extra.push({ ut: +ut, nombre: nombre }); P.setProperty('SCOUT_LIGAS', JSON.stringify(extra)); }
  return JSON.stringify({ ok: true, ut: +ut, nombre: nombre });
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Scout Studio')
    .addItem('Actualizar todas las ligas', 'actualizarTodo')
    .addItem('Actualizar una liga…', 'actualizarUna')
    .addSeparator()
    .addItem('Activar actualización automática (lunes y jueves)', 'activarAutomatica')
    .addItem('Desactivar actualización automática', 'desactivarAutomatica')
    .addSeparator()
    .addItem('Ver estado', 'verEstado')
    .addItem('Detener actualización', 'detener')
    .addToUi();
}

var SC_HDR = {
  'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0 Safari/537.36',
  'Accept': 'application/json, text/plain, */*',
  'Referer': 'https://www.sofascore.com/',
  'Origin': 'https://www.sofascore.com'
};
var SC_HOSTS = ['https://api.sofascore.com', 'https://www.sofascore.com'];
var HOJA = 'Jugadores';
var COLS = ['id', 'sofa_id', 'nombre', 'club', 'liga', 'ut', 'season', 'pos', 'pos_det', 'nac_ts', 'altura', 'pie', 'pais', 'valor', 'stats', 'actualizado'];
var COLA_COLS = ['ut', 'liga', 'season', 'team_id', 'equipo', 'estado'];
var MAX_MS = 4.4 * 60 * 1000; // margen bajo el límite de 6 min de Apps Script
var AUTO_HORA = 4;            // la actualización automática arranca entre las 4:00 y las 5:00
var AUTO_ZONA = 'America/Argentina/Buenos_Aires';

// Los nombres de liga tienen que coincidir con los de la página.
var LIGAS_BASE = [
  { ut: 155,   nombre: 'Argentina · Liga Profesional' },
  { ut: 703,   nombre: 'Argentina · Primera Nacional' },
  { ut: 18817, nombre: 'Argentina · Reserva Liga Profesional' },
  { ut: 278,   nombre: 'Uruguay · Primera' },
  { ut: 11653, nombre: 'Chile · Primera' },
  { ut: 11541, nombre: 'Paraguay · Clausura' },
  { ut: 11540, nombre: 'Paraguay · Apertura' },
  { ut: 240,   nombre: 'Ecuador · LigaPro' }
];

/* ---------- hojas ---------- */
function hojaJugadores() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(HOJA);
  if (!h) {
    var first = ss.getSheets()[0];
    if (first.getLastRow() <= 1 && first.getLastColumn() <= COLS.length) { h = first; h.setName(HOJA); }
    else h = ss.insertSheet(HOJA, 0);
  }
  if (h.getRange(1, 1).getValue() !== 'id') {
    h.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    h.setFrozenRows(1);
  }
  return h;
}
function hojaCola() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName('_cola');
  if (!h) { h = ss.insertSheet('_cola'); h.getRange(1, 1, 1, COLA_COLS.length).setValues([COLA_COLS]).setFontWeight('bold'); }
  return h;
}
function hojaMeta() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName('Meta');
  if (!h) { h = ss.insertSheet('Meta'); h.getRange(1, 1, 1, 2).setValues([['clave', 'valor']]).setFontWeight('bold'); }
  return h;
}
function setMeta(clave, valor) {
  var h = hojaMeta(), last = h.getLastRow();
  if (last > 1) {
    var v = h.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < v.length; i++) if (v[i][0] === clave) { h.getRange(i + 2, 2).setValue(valor); return; }
  }
  h.appendRow([clave, valor]);
}
function ahora() { return Utilities.formatDate(new Date(), 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd HH:mm'); }

/* ---------- pedidos a Sofascore (prueba los dos dominios) ---------- */
function scGet(path) {
  var ult = 0;
  for (var i = 0; i < SC_HOSTS.length; i++) {
    try {
      var r = UrlFetchApp.fetch(SC_HOSTS[i] + path, { headers: SC_HDR, muteHttpExceptions: true });
      ult = r.getResponseCode();
      if (ult === 200) return { code: 200, json: JSON.parse(r.getContentText()) };
      if (ult === 404) return { code: 404, json: null };
    } catch (e) {}
  }
  return { code: ult || 500, json: null };
}
function scGetAll(paths) {
  var out = paths.map(function () { return null; }), pend = paths.map(function (p, i) { return i; });
  SC_HOSTS.forEach(function (host) {
    if (!pend.length) return;
    var sig = [];
    for (var k = 0; k < pend.length; k += 25) {
      var tanda = pend.slice(k, k + 25);
      var rs = UrlFetchApp.fetchAll(tanda.map(function (i) { return { url: host + paths[i], headers: SC_HDR, muteHttpExceptions: true }; }));
      rs.forEach(function (r, j) {
        var i = tanda[j], c = r.getResponseCode();
        if (c === 200) { try { out[i] = { code: 200, json: JSON.parse(r.getContentText()) }; } catch (e) { out[i] = { code: 500, json: null }; } }
        else if (c === 404) out[i] = { code: 404, json: null };
        else sig.push(i);
      });
    }
    pend = sig;
  });
  pend.forEach(function (i) { out[i] = { code: 403, json: null }; });
  return out;
}

/* ---------- armar la cola (liga > temporada > equipos) ---------- */
function equiposDeLiga(ut) {
  var s = scGet('/api/v1/unique-tournament/' + ut + '/seasons');
  if (s.code !== 200 || !s.json || !s.json.seasons || !s.json.seasons.length) return { error: 'Sofascore no devolvió las temporadas de ' + ut + ' (código ' + s.code + ')' };
  var season = s.json.seasons[0].id, equipos = {};
  var st = scGet('/api/v1/unique-tournament/' + ut + '/season/' + season + '/standings/total');
  if (st.code === 200 && st.json && st.json.standings) st.json.standings.forEach(function (t) { (t.rows || []).forEach(function (r) { if (r.team) equipos[r.team.id] = r.team.name; }); });
  if (!Object.keys(equipos).length) {
    ['last', 'next'].forEach(function (lado) {
      for (var pg = 0; pg < 40; pg++) {
        var ev = scGet('/api/v1/unique-tournament/' + ut + '/season/' + season + '/events/' + lado + '/' + pg);
        if (ev.code !== 200 || !ev.json) break;
        (ev.json.events || []).forEach(function (e) {
          if (e.homeTeam) equipos[e.homeTeam.id] = e.homeTeam.name;
          if (e.awayTeam) equipos[e.awayTeam.id] = e.awayTeam.name;
        });
        if (!ev.json.hasNextPage) break;
      }
    });
  }
  var lista = Object.keys(equipos).map(function (id) { return { id: +id, nombre: equipos[id] }; });
  if (!lista.length) return { error: 'No encontré equipos para la liga ' + ut };
  return { season: season, equipos: lista };
}

function prepararCola(uts) {
  var h = hojaCola();
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, COLA_COLS.length).clearContent();
  var filas = [], avisos = [];
  uts.forEach(function (ut) {
    var liga = LIGAS.filter(function (l) { return l.ut === ut; })[0];
    var r = equiposDeLiga(ut);
    if (r.error) { avisos.push(liga.nombre + ': ' + r.error); return; }
    r.equipos.forEach(function (e) { filas.push([ut, liga.nombre, r.season, e.id, e.nombre, '']); });
  });
  if (filas.length) h.getRange(2, 1, filas.length, COLA_COLS.length).setValues(filas);
  setMeta('avisos', avisos.join(' | '));
  setMeta('reintento', '');
  return avisos;
}

/* ---------- procesar un equipo ---------- */
function procesarEquipo(c, idx) {
  var pl = scGet('/api/v1/team/' + c.team_id + '/players');
  if (pl.code === 404) { // equipos "Reserve": se usa el plantel del equipo principal (parentTeam)
    var tm = scGet('/api/v1/team/' + c.team_id);
    var padre = tm.json && tm.json.team && tm.json.team.parentTeam;
    if (padre && padre.id) { pl = scGet('/api/v1/team/' + padre.id + '/players'); c.equipo = (padre.name || c.equipo) + ' (Reserva)'; }
  }
  if (pl.code !== 200 || !pl.json) throw new Error('plantel (código ' + pl.code + ')');
  var jug = (pl.json.players || []).map(function (x) { return x.player; }).filter(function (p) { return p && p.id; });
  var res = scGetAll(jug.map(function (p) { return '/api/v1/player/' + p.id + '/unique-tournament/' + c.ut + '/season/' + c.season + '/statistics/overall'; }));
  var t = ahora(), nuevas = [], bloq = 0, guardados = 0;
  jug.forEach(function (p, i) {
    var r = res[i];
    if (!r || r.code === 403) { bloq++; return; }
    var st = r.json && r.json.statistics;
    if (!st || !st.minutesPlayed) return;
    var val = p.proposedMarketValueRaw ? p.proposedMarketValueRaw.value : (p.proposedMarketValue || '');
    var id = p.id + '|' + c.ut + '|' + c.season;
    var fila = [id, p.id, p.name || '', c.equipo, c.liga, c.ut, c.season, p.position || '', (p.positionsDetailed || []).join('/'),
      p.dateOfBirthTimestamp || '', p.height || '', p.preferredFoot || '', (p.country && p.country.name) || '', val || '', JSON.stringify(st), t];
    guardados++;
    if (idx.map[id]) { var h = hojaJugadores(); h.getRange(idx.map[id], 1, 1, COLS.length).setValues([fila]); }
    else nuevas.push(fila);
  });
  if (bloq && !guardados && bloq === jug.length) throw new Error('Sofascore bloqueó las estadísticas');
  if (nuevas.length) {
    var h2 = hojaJugadores(), ini = h2.getLastRow() + 1;
    h2.getRange(ini, 1, nuevas.length, COLS.length).setValues(nuevas);
    nuevas.forEach(function (f, k) { idx.map[f[0]] = ini + k; });
  }
  return guardados;
}

/* ---------- ejecución por tandas ---------- */
function continuar() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    var t0 = Date.now(), hc = hojaCola(), n = hc.getLastRow() - 1;
    if (n < 1) { borrarTriggers(); return; }
    var cola = hc.getRange(2, 1, n, COLA_COLS.length).getValues();
    var hj = hojaJugadores(), last = hj.getLastRow(), idx = { map: {} };
    if (last > 1) hj.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { if (r[0]) idx.map[r[0]] = i + 2; });
    for (var i = 0; i < cola.length; i++) {
      if (cola[i][5]) continue;
      if (Date.now() - t0 > MAX_MS) break;
      var c = { ut: cola[i][0], liga: cola[i][1], season: cola[i][2], team_id: cola[i][3], equipo: cola[i][4] };
      try { var g = procesarEquipo(c, idx); hc.getRange(i + 2, 6).setValue('ok ' + g); cola[i][5] = 'ok'; }
      catch (e) { hc.getRange(i + 2, 6).setValue('error: ' + e.message); cola[i][5] = 'error'; }
    }
    var pend = cola.filter(function (r) { return !r[5]; }).length;
    borrarTriggers();
    if (pend) {
      ScriptApp.newTrigger('continuar').timeBased().after(60 * 1000).create();
      setMeta('estado', 'En curso · faltan ' + pend + ' equipos · ' + ahora());
    } else {
      var errores = cola.filter(function (r) { return String(r[5]).indexOf('error') === 0; });
      if (errores.length && getMeta('reintento') !== 'si') {
        // Un solo reintento de los equipos con error: Sofascore a veces corta pedidos sueltos.
        setMeta('reintento', 'si');
        cola.forEach(function (r, i) { if (String(r[5]).indexOf('error') === 0) hc.getRange(i + 2, 6).setValue(''); });
        ScriptApp.newTrigger('continuar').timeBased().after(5 * 60 * 1000).create();
        setMeta('estado', 'Reintentando ' + errores.length + ' equipos con error · ' + ahora());
      } else {
        setMeta('reintento', '');
        setMeta('estado', 'Terminado · ' + ahora());
        setMeta('actualizado', ahora());
        var rs = resumenCola();
        setMeta('resumen', rs.texto);
        avisarPorMail(rs);
      }
    }
  } finally { lock.releaseLock(); }
}
function borrarTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'continuar') ScriptApp.deleteTrigger(t); });
}


/* ---------- actualización automática (lunes y jueves) ---------- */
function autoActivar() {
  autoQuitar();
  [ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.THURSDAY].forEach(function (d) {
    ScriptApp.newTrigger('actualizacionProgramada').timeBased().onWeekDay(d).atHour(AUTO_HORA).inTimezone(AUTO_ZONA).create();
  });
  setMeta('auto', 'Activada: lunes y jueves, entre las ' + AUTO_HORA + ':00 y las ' + (AUTO_HORA + 1) + ':00 · ' + ahora());
}
function autoQuitar() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'actualizacionProgramada') ScriptApp.deleteTrigger(t); });
}
function automaticaActiva() {
  return ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'actualizacionProgramada'; });
}
function activarAutomatica() {
  autoActivar();
  var ui = SpreadsheetApp.getUi();
  ui.alert('Actualización automática activada',
    'El Sheet se va a actualizar solo los lunes y jueves, entre las ' + AUTO_HORA + ':00 y las ' + (AUTO_HORA + 1) + ':00 (hora de Buenos Aires). Tarda entre 15 y 30 minutos. Si algo falla, reintenta una vez y te manda un mail.\n\nPara ver lo nuevo en la página tocá "Recargar datos" en Datos.', ui.ButtonSet.OK);
}
function desactivarAutomatica() {
  autoQuitar();
  setMeta('auto', 'Desactivada · ' + ahora());
  SpreadsheetApp.getUi().alert('Actualización automática desactivada.');
}
// La ejecutan los disparadores. No usa menús ni cuadros de diálogo.
function actualizacionProgramada() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) { setMeta('auto_ultimo', 'Salteada: había una actualización en curso · ' + ahora()); return; }
  try {
    var enCurso = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'continuar'; });
    if (enCurso) { setMeta('auto_ultimo', 'Salteada: había una actualización en curso · ' + ahora()); return; }
    var av = prepararCola(LIGAS.map(function (l) { return l.ut; }));
    if (hojaCola().getLastRow() < 2) {
      setMeta('estado', 'Falló: Sofascore no devolvió equipos · ' + ahora());
      setMeta('auto_ultimo', 'Falló · ' + ahora() + ' · ' + av.join(' | '));
      avisarPorMail({ ok: 0, err: 0, errs: av, texto: 'Sofascore no devolvió ningún equipo.' });
      return;
    }
    borrarTriggers();
    ScriptApp.newTrigger('continuar').timeBased().after(60 * 1000).create();
    setMeta('estado', 'Automática iniciada · ' + ahora());
    setMeta('auto_ultimo', 'Iniciada · ' + ahora() + (av.length ? ' · avisos: ' + av.join(' | ') : ''));
  } finally { lock.releaseLock(); }
}

/* ---------- menú del Sheet ---------- */
function actualizarTodo() {
  var ui = SpreadsheetApp.getUi();
  var av = prepararCola(LIGAS.map(function (l) { return l.ut; }));
  ui.alert('Actualización iniciada', 'Se procesa por tandas y sigue sola hasta terminar (puede tardar 15-30 minutos). Podés cerrar el Sheet.' + (av.length ? '\n\nAvisos:\n' + av.join('\n') : ''), ui.ButtonSet.OK);
  continuar();
}
function actualizarUna() {
  var ui = SpreadsheetApp.getUi();
  var lista = LIGAS.map(function (l, i) { return (i + 1) + ') ' + l.nombre; }).join('\n');
  var r = ui.prompt('Actualizar una liga', 'Escribí el número:\n\n' + lista, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var l = ligasTodas()[parseInt(r.getResponseText(), 10) - 1];
  if (!l) { ui.alert('Número inválido.'); return; }
  var av = prepararCola([l.ut]);
  ui.alert('Actualizando ' + l.nombre, 'Sigue sola hasta terminar.' + (av.length ? '\n\n' + av.join('\n') : ''), ui.ButtonSet.OK);
  continuar();
}
function resumenCola() {
  var hc = hojaCola(), n = hc.getLastRow() - 1, ok = 0, err = 0, pend = 0, errs = [];
  if (n > 0) hc.getRange(2, 1, n, COLA_COLS.length).getValues().forEach(function (r) {
    if (!r[5]) pend++; else if (String(r[5]).indexOf('error') === 0) { err++; errs.push(r[4] + ': ' + r[5]); } else ok++;
  });
  var hj = hojaJugadores(), por = {}, total = 0;
  if (hj.getLastRow() > 1) hj.getRange(2, 5, hj.getLastRow() - 1, 1).getValues().forEach(function (r) { por[r[0]] = (por[r[0]] || 0) + 1; total++; });
  return { ok: ok, err: err, pend: pend, errs: errs, por: por, total: total,
    texto: 'Equipos: ' + ok + ' ok · ' + pend + ' pendientes · ' + err + ' con error · Jugadores: ' + total };
}
// Manda un mail al dueño del Sheet solo si algo salió mal (errores o ningún equipo).
function avisarPorMail(rs) {
  if (!rs.err && rs.ok) return;
  try {
    var mail = Session.getEffectiveUser().getEmail();
    if (!mail) return;
    MailApp.sendEmail(mail, 'Scout Studio: la actualización terminó con errores',
      rs.texto + '\n\n' + (rs.errs || []).slice(0, 15).join('\n') +
      '\n\nPuede ser que Sofascore haya bloqueado pedidos. Probá de nuevo desde el menú Scout Studio > Actualizar todas las ligas.');
  } catch (e) {}
}

function verEstado() {
  var ui = SpreadsheetApp.getUi(), rs = resumenCola();
  var txt = 'Automática: ' + (automaticaActiva() ? 'activada (lunes y jueves, ' + AUTO_HORA + ':00)' : 'desactivada') +
    '\nÚltima corrida automática: ' + (getMeta('auto_ultimo') || 'todavía ninguna') +
    '\nEstado: ' + (getMeta('estado') || '–') +
    '\nÚltima actualización completa: ' + (getMeta('actualizado') || '–') +
    '\n\nEquipos: ' + rs.ok + ' ok · ' + rs.pend + ' pendientes · ' + rs.err + ' con error\n\nJugadores por liga:\n' +
    Object.keys(rs.por).map(function (k) { return '  ' + k + ': ' + rs.por[k]; }).join('\n') +
    (rs.errs.length ? '\n\nErrores:\n' + rs.errs.slice(0, 12).join('\n') : '');
  ui.alert('Estado', txt, ui.ButtonSet.OK);
}
function detener() { borrarTriggers(); setMeta('reintento', ''); setMeta('estado', 'Detenido · ' + ahora()); try { SpreadsheetApp.getUi().alert('Actualización detenida.'); } catch (e) {} }

/* =====================================================================
 *  API de la página (google.script.run)
 * ===================================================================== */
function getMeta(clave) {
  var h = hojaMeta(), last = h.getLastRow();
  if (last < 2) return '';
  var v = h.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === clave) return String(v[i][1]);
  return '';
}
function colIdx(h) { var o = {}; h.getRange(1, 1, 1, COLS.length).getValues()[0].forEach(function (c, i) { o[c] = i; }); return o; }

// Ligas presentes en el Sheet, jugadores por liga, última actualización
function apiMeta() {
  var h = hojaJugadores(), last = h.getLastRow(), ix = colIdx(h);
  var cnt = {}, upd = {}, total = 0;
  if (last > 1) {
    var lig = h.getRange(2, ix.liga + 1, last - 1, 1).getValues();
    var act = h.getRange(2, ix.actualizado + 1, last - 1, 1).getValues();
    for (var i = 0; i < lig.length; i++) {
      var l = lig[i][0]; if (!l) continue;
      cnt[l] = (cnt[l] || 0) + 1; total++;
      var a = act[i][0] instanceof Date ? Utilities.formatDate(act[i][0], 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd HH:mm') : String(act[i][0] || '');
      if (a > (upd[l] || '')) upd[l] = a;
    }
  }
  var orden = LIGAS.map(function (x) { return x.nombre; }).filter(function (n) { return cnt[n]; });
  Object.keys(cnt).forEach(function (n) { if (orden.indexOf(n) < 0) orden.push(n); });
  var ligaUpd = {}, mx = '';
  orden.forEach(function (n) { ligaUpd[n] = (upd[n] || '').slice(0, 10); if ((upd[n] || '') > mx) mx = upd[n]; });
  return JSON.stringify({ ligas: orden, cuenta: cnt, ligaUpd: ligaUpd, updated: mx.slice(0, 10), stamp: total + '|' + mx });
}

// Jugadores de una liga, en el formato compacto que usa la página
function apiLiga(nombre) {
  var h = hojaJugadores(), last = h.getLastRow(), ix = colIdx(h), out = { rows: [], pd: {} };
  if (last < 2) return JSON.stringify(out);
  var lig = h.getRange(2, ix.liga + 1, last - 1, 1).getValues(), bloques = [], ini = -1;
  for (var i = 0; i <= lig.length; i++) {
    var ok = i < lig.length && lig[i][0] === nombre;
    if (ok && ini < 0) ini = i;
    if (!ok && ini >= 0) { bloques.push([ini + 2, i - ini]); ini = -1; }
  }
  var by = {}, actPor = {}, num = function (v) { return v === '' || v == null || isNaN(+v) ? null : +v; };
  bloques.forEach(function (b) {
    h.getRange(b[0], 1, b[1], COLS.length).getValues().forEach(function (r) {
      var sid = r[ix.sofa_id]; if (!sid) return;
      var act = r[ix.actualizado] instanceof Date ? Utilities.formatDate(r[ix.actualizado], 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd HH:mm') : String(r[ix.actualizado] || '');
      if (actPor[sid] && actPor[sid] > act) return;
      actPor[sid] = act;
      var st; try { st = JSON.parse(r[ix.stats]); } catch (e) { return; }
      if (!st || !st.minutesPlayed) return;
      var row = [+sid, r[ix.nombre], r[ix.club], r[ix.pos] || 'F', num(r[ix.altura]), r[ix.pie] || null, num(r[ix.nac_ts]), r[ix.pais] || null, num(r[ix.valor])];
      SK.forEach(function (k) { row.push(st[k] == null ? null : st[k]); });
      by[sid] = row;
      if (r[ix.pos_det]) out.pd[sid] = String(r[ix.pos_det]);
    });
  });
  Object.keys(by).forEach(function (k) { out.rows.push(by[k]); });
  return JSON.stringify(out);
}

/* ---- jugadores cargados a mano y notas: hoja "_docs" (col, id, json) ---- */
function hojaDocs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(DOCS);
  if (!h) { h = ss.insertSheet(DOCS); h.getRange(1, 1, 1, 3).setValues([['col', 'id', 'json']]).setFontWeight('bold'); }
  return h;
}
function apiDocs() {
  var h = hojaDocs(), last = h.getLastRow(), out = { players: {}, notes: {}, flags: {} };
  if (last > 1) h.getRange(2, 1, last - 1, 3).getValues().forEach(function (r) {
    if (!out[r[0]]) return;
    try { out[r[0]][r[1]] = JSON.parse(r[2]); } catch (e) {}
  });
  return JSON.stringify(out);
}
function apiSet(col, id, json) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var h = hojaDocs(), last = h.getLastRow(), fila = 0;
    if (last > 1) { var v = h.getRange(2, 1, last - 1, 2).getValues(); for (var i = 0; i < v.length; i++) if (v[i][0] === col && v[i][1] === id) { fila = i + 2; break; } }
    if (fila) h.getRange(fila, 1, 1, 3).setValues([[col, id, json]]); else h.appendRow([col, id, json]);
  } finally { lock.releaseLock(); }
  return 'ok';
}
function apiDelete(col, id) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var h = hojaDocs(), last = h.getLastRow();
    if (last > 1) { var v = h.getRange(2, 1, last - 1, 2).getValues(); for (var i = v.length - 1; i >= 0; i--) if (v[i][0] === col && v[i][1] === id) h.deleteRow(i + 2); }
  } finally { lock.releaseLock(); }
  return 'ok';
}

/* ---- imágenes y PDFs en Drive ---- */
function carpeta(nombre) {
  var it = DriveApp.getFoldersByName(nombre);
  while (it.hasNext()) { var f = it.next(); if (!f.isTrashed()) return f; }
  return DriveApp.createFolder(nombre);
}
function apiSubirImg(b64, mime) {
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime || 'image/png', 'img_' + Date.now() + '.png');
  var f = carpeta('Scout Studio · Imágenes').createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return JSON.stringify({ id: f.getId(), url: 'https://lh3.googleusercontent.com/d/' + f.getId() });
}
function apiGuardarPdf(nombre, b64) {
  var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/pdf', nombre);
  var f = carpeta('Scout Studio · Informes').createFile(blob);
  return JSON.stringify({ id: f.getId(), url: f.getUrl(), descarga: 'https://drive.google.com/uc?export=download&id=' + f.getId() });
}
// Trae imágenes de otros sitios (fotos de Sofascore, Drive) como data URL, para poder armar los PDF
function apiProxyImgs(urls) {
  var ok = /^https:\/\/(api\.sofascore\.app|api\.sofascore\.com|www\.sofascore\.com|img\.sofascore\.com|lh3\.googleusercontent\.com|imagecache\.365scores\.com|drive\.google\.com)\//;
  urls = urls.filter(function (u) { return ok.test(u); });
  var rs = UrlFetchApp.fetchAll(urls.map(function (u) { return { url: u, headers: { 'User-Agent': SC_HDR['User-Agent'], 'Referer': 'https://www.sofascore.com/' }, muteHttpExceptions: true, followRedirects: true }; }));
  var out = {};
  rs.forEach(function (r, i) {
    if (r.getResponseCode() !== 200) return;
    var ct = r.getHeaders()['Content-Type'] || r.getHeaders()['content-type'] || 'image/jpeg';
    if (String(ct).indexOf('image') !== 0) return;
    out[urls[i]] = 'data:' + String(ct).split(';')[0] + ';base64,' + Utilities.base64Encode(r.getContent());
  });
  return JSON.stringify(out);
}

/* ---- fotos de 365Scores (se guardan en la hoja "Fotos365": sofa_id, url, club, actualizado) ---- */
function hojaFotos() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName('Fotos365');
  if (!h) { h = ss.insertSheet('Fotos365'); h.getRange(1, 1, 1, 4).setValues([['sofa_id', 'url', 'club', 'actualizado']]).setFontWeight('bold'); }
  return h;
}
function apiFotos() {
  var h = hojaFotos(), last = h.getLastRow(), out = {};
  if (last > 1) h.getRange(2, 1, last - 1, 2).getValues().forEach(function (r) { if (r[0] && r[1]) out[r[0]] = r[1]; });
  return JSON.stringify(out);
}
function fold365(t) { return String(t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(); }
function tok365(t) { return fold365(t).split(' ').filter(Boolean); }
function apiFotos365(liga) {
  var h = hojaJugadores(), last = h.getLastRow(), ix = colIdx(h);
  if (last < 2) return JSON.stringify({ ok: false, msg: 'No hay jugadores.' });
  var vals = h.getRange(2, 1, last - 1, COLS.length).getValues(), clubs = {};
  vals.forEach(function (r) {
    if (r[ix.liga] !== liga || !r[ix.sofa_id]) return;
    (clubs[r[ix.club]] = clubs[r[ix.club]] || []).push({ sid: String(r[ix.sofa_id]), nombre: String(r[ix.nombre]) });
  });
  var nombres = Object.keys(clubs);
  var base = 'https://webws.365scores.com/web/', q = 'appTypeId=5&langId=29&timezoneName=America/Buenos_Aires&userCountryId=10';
  var hdr = { 'User-Agent': 'Mozilla/5.0' };
  var quitar = function (n) { return n.replace(/^(club atl[eé]tico|club deportivo|club social y deportivo|club|ca|cd|csd|deportivo|asociaci[oó]n atl[eé]tica|sociedad deportiva)\s+/i, '').replace(/\s+(fc|f\.c\.|sad|s\.a\.d\.)$/i, '').trim(); };
  var consulta = nombres.map(function (n) { return quitar(n); });
  var rs = UrlFetchApp.fetchAll(consulta.map(function (n) { return { url: base + 'search/?' + q + '&query=' + encodeURIComponent(n), headers: hdr, muteHttpExceptions: true }; }));
  var ids = nombres.map(function (n, i) {
    try {
      if (rs[i].getResponseCode() !== 200) return null;
      var cs = (JSON.parse(rs[i].getContentText()).competitors || []).filter(function (c) { return c.sportId === 1; });
      var ex = cs.filter(function (c) { return fold365(c.name) === fold365(consulta[i]) || fold365(c.name) === fold365(n); })[0];
      var c0 = ex || cs.filter(function (c) { return c.countryId === 10; })[0] || cs[0];
      return c0 ? c0.id : null;
    } catch (e) { return null; }
  });
  var ok = [], sin = [];
  ids.forEach(function (id, i) { if (id) ok.push(i); else sin.push(nombres[i]); });
  var rs2 = UrlFetchApp.fetchAll(ok.map(function (i) { return { url: base + 'squads/?' + q + '&competitors=' + ids[i], headers: hdr, muteHttpExceptions: true }; }));
  var nuevas = {}, hoy = ahora();
  rs2.forEach(function (r, k) {
    var club = nombres[ok[k]];
    try {
      if (r.getResponseCode() !== 200) return;
      var ats = [];
      (JSON.parse(r.getContentText()).squads || []).forEach(function (s) { (s.athletes || []).forEach(function (a) { if (a.name && a.imageVersion) ats.push(a); }); });
      clubs[club].forEach(function (p) {
        var w = tok365(p.nombre), ult = w[w.length - 1];
        var hit = ats.filter(function (a) { var aw = tok365(a.name); return aw.indexOf(ult) >= 0 && aw[0][0] === w[0][0]; });
        if (hit.length === 1) nuevas[p.sid] = [p.sid, 'https://imagecache.365scores.com/image/upload/f_png,w_200,h_200,c_limit,q_auto:eco,d_Athletes:default.png/v' + hit[0].imageVersion + '/Athletes/' + hit[0].id, club, hoy];
      });
    } catch (e) {}
  });
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var hf = hojaFotos(), lf = hf.getLastRow(), idx = {};
    if (lf > 1) hf.getRange(2, 1, lf - 1, 1).getValues().forEach(function (r, i) { idx[r[0]] = i + 2; });
    var add = [];
    Object.keys(nuevas).forEach(function (sid) { if (idx[sid]) hf.getRange(idx[sid], 1, 1, 4).setValues([nuevas[sid]]); else add.push(nuevas[sid]); });
    if (add.length) hf.getRange(hf.getLastRow() + 1, 1, add.length, 4).setValues(add);
  } finally { lock.releaseLock(); }
  return JSON.stringify({ ok: true, fotos: Object.keys(nuevas).length, jugadores: nombres.reduce(function (a, n) { return a + clubs[n].length; }, 0), clubes: nombres.length, sinClub: sin });
}

/* ---- actualización de datos de Sofascore desde la página ---- */
function apiActualizar(ut) {
  var enCurso = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'continuar'; });
  if (enCurso) return JSON.stringify({ ok: false, msg: 'Ya hay una actualización en curso. Esperá a que termine (mirá el estado acá abajo).' });
  var uts = ut ? [+ut] : LIGAS.map(function (l) { return l.ut; });
  var av = prepararCola(uts);
  var c = resumenCola();
  if (!c.pend) return JSON.stringify({ ok: false, msg: 'Sofascore no devolvió equipos. ' + av.join(' | ') });
  borrarTriggers();
  ScriptApp.newTrigger('continuar').timeBased().after(30 * 1000).create();
  setMeta('estado', 'Pedido desde la página (' + uts.length + ' liga/s) · ' + ahora());
  return JSON.stringify({ ok: true, msg: 'Listo, empezó. Arranca en unos segundos y sigue solo (1 a 3 minutos por liga). Mientras tanto podés usar la página; cuando termine tocá "Recargar datos".' + (av.length ? ' Avisos: ' + av.join(' | ') : '') });
}
function apiEstado() {
  var c = resumenCola(), enCurso = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'continuar'; });
  return JSON.stringify({ estado: getMeta('estado'), actualizado: getMeta('actualizado'), avisos: getMeta('avisos'), enCurso: enCurso, ok: c.ok, pend: c.pend, err: c.err, errs: c.errs.slice(0, 6), auto: automaticaActiva(), autoUltimo: getMeta('auto_ultimo'), resumen: getMeta('resumen') });
}
function apiAuto(on) {
  if (on) autoActivar(); else { autoQuitar(); setMeta('auto', 'Desactivada · ' + ahora()); }
  return JSON.stringify({ ok: true, auto: automaticaActiva() });
}
