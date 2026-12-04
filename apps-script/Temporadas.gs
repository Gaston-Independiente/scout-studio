/**
 * SCOUT STUDIO · Temporadas anteriores
 *
 * Archivo NUEVO del proyecto de Apps Script (al lado de Code.gs). No reemplaza nada de Code.gs.
 *   - Lista las temporadas de cada liga (Sofascore) y cuántos jugadores hay cargados de cada una.
 *   - Trae una temporada anterior completa a la hoja "Temporadas" (los jugadores de esa temporada,
 *     aunque ya no estén en el club), por tandas y en segundo plano.
 *   - Devuelve los jugadores de una liga en una temporada, en el mismo formato que apiLiga.
 *
 * La hoja "Jugadores" y la actualización automática (lunes y jueves) no cambian: siguen con la temporada actual.
 *
 * Incluye su propio doPost: deja usar desde la página (Vercel) todas las funciones que empiezan con "api",
 * incluidas las nuevas. Como este archivo queda debajo de Code.gs, su doPost es el que vale.
 */

var T_HOJA = 'Temporadas';
var T_COLA = '_colaTemp';
var T_COLA_COLS = ['ut', 'liga', 'season', 'jugadores', 'estado'];
var T_COLS = ['id', 'sofa_id', 'nombre', 'club', 'liga', 'ut', 'season', 'pos', 'pos_det', 'nac_ts', 'altura', 'pie', 'pais', 'valor', 'stats', 'actualizado'];
var T_SK = "rating,goals,expectedGoals,totalShots,shotsOnTarget,shotsFromInsideTheBox,headedGoals,goalConversionPercentage,assists,expectedAssists,keyPasses,bigChancesCreated,successfulDribbles,successfulDribblesPercentage,totalPasses,accuratePasses,accuratePassesPercentage,accurateFinalThirdPasses,accurateOppositionHalfPasses,accurateLongBalls,accurateLongBallsPercentage,accurateCrosses,accurateCrossesPercentage,tackles,tacklesWonPercentage,interceptions,clearances,ballRecovery,possessionWonAttThird,blockedShots,dribbledPast,totalDuelsWon,totalDuelsWonPercentage,aerialDuelsWon,aerialDuelsWonPercentage,groundDuelsWon,groundDuelsWonPercentage,possessionLost,dispossessed,wasFouled,fouls,touches,minutesPlayed,appearances,matchesStarted,yellowCards,redCards,saves,goalsConceded,cleanSheet".split(',');
var T_MAX_MS = 4 * 60 * 1000;
var T_TANDA = 20;
var T_ZONA = 'America/Argentina/Buenos_Aires';
var T_HDR = {
  'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0 Safari/537.36',
  'Accept': 'application/json, text/plain, */*',
  'Referer': 'https://www.sofascore.com/',
  'Origin': 'https://www.sofascore.com'
};
var T_HOSTS = ['https://api.sofascore.com', 'https://www.sofascore.com'];

/* =====================================================================
 *  Entrada desde la página publicada en Vercel
 * ===================================================================== */
function doPost(e) {
  var out;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = String(body.fn || ''), args = body.args || [];
    var g = (typeof globalThis !== 'undefined') ? globalThis : this;
    if (!/^api[A-Za-z0-9_]+$/.test(fn) || typeof g[fn] !== 'function') out = { ok: false, error: 'Función no permitida: ' + fn };
    else out = { ok: true, result: g[fn].apply(null, args) };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- utilidades ---------- */
function tAhora() { return Utilities.formatDate(new Date(), T_ZONA, 'yyyy-MM-dd HH:mm'); }
function tGet(path) {
  var ult = 0;
  for (var i = 0; i < T_HOSTS.length; i++) {
    try {
      var r = UrlFetchApp.fetch(T_HOSTS[i] + path, { headers: T_HDR, muteHttpExceptions: true });
      ult = r.getResponseCode();
      if (ult === 200) return { code: 200, json: JSON.parse(r.getContentText()) };
      if (ult === 404) return { code: 404, json: null };
    } catch (e) {}
  }
  return { code: ult || 500, json: null };
}
function tGetAll(paths) {
  var out = paths.map(function () { return null; }), pend = paths.map(function (p, i) { return i; });
  T_HOSTS.forEach(function (host) {
    if (!pend.length) return;
    var sig = [];
    for (var k = 0; k < pend.length; k += 25) {
      var tanda = pend.slice(k, k + 25);
      var rs = UrlFetchApp.fetchAll(tanda.map(function (i) { return { url: host + paths[i], headers: T_HDR, muteHttpExceptions: true }; }));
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
function tLigas() {
  if (typeof ligasTodas === 'function') return ligasTodas();
  if (typeof LIGAS_BASE !== 'undefined') return LIGAS_BASE.slice();
  return [];
}
function tSetMeta(k, v) { PropertiesService.getScriptProperties().setProperty('TEMP_' + k, String(v)); }
function tGetMeta(k) { return PropertiesService.getScriptProperties().getProperty('TEMP_' + k) || ''; }
function tFecha(v) { return v instanceof Date ? Utilities.formatDate(v, T_ZONA, 'yyyy-MM-dd HH:mm') : String(v || ''); }

/* ---------- hojas ---------- */
function tHoja() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(T_HOJA);
  if (!h) { h = ss.insertSheet(T_HOJA); h.getRange(1, 1, 1, T_COLS.length).setValues([T_COLS]).setFontWeight('bold'); h.setFrozenRows(1); }
  return h;
}
function tCola() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), h = ss.getSheetByName(T_COLA);
  if (!h) { h = ss.insertSheet(T_COLA); h.getRange(1, 1, 1, T_COLA_COLS.length).setValues([T_COLA_COLS]).setFontWeight('bold'); }
  return h;
}
// Índice de columnas por nombre de encabezado (sirve para "Jugadores" y "Temporadas")
function tIdx(h) {
  var o = {}, n = Math.max(h.getLastColumn(), 1);
  h.getRange(1, 1, 1, n).getValues()[0].forEach(function (c, i) { if (c) o[String(c)] = i; });
  return o;
}
function tHojas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), out = [];
  [ss.getSheetByName('Jugadores'), ss.getSheetByName(T_HOJA)].forEach(function (h) { if (h && h.getLastRow() > 1) out.push(h); });
  return out;
}

/* ---------- temporadas de Sofascore (con caché de 6 horas) ---------- */
function tTemporadasSofa(ut) {
  var c = CacheService.getScriptCache(), k = 'tsea_' + ut, v = c.get(k);
  if (v) { try { return JSON.parse(v); } catch (e) {} }
  var r = tGet('/api/v1/unique-tournament/' + ut + '/seasons');
  if (r.code !== 200 || !r.json || !r.json.seasons) return [];
  var lista = r.json.seasons.slice(0, 10).map(function (s) { return { id: s.id, year: String(s.year || ''), name: String(s.name || '') }; });
  try { c.put(k, JSON.stringify(lista), 6 * 3600); } catch (e) {}
  return lista;
}

/* =====================================================================
 *  API de la página
 * ===================================================================== */

// Ligas, sus temporadas y cuántos jugadores hay cargados de cada una
function apiTemporadas() {
  var cnt = {};
  tHojas().forEach(function (h) {
    var ix = tIdx(h), last = h.getLastRow();
    if (ix.ut == null || ix.season == null) return;
    var a = Math.min(ix.ut, ix.season), b = Math.max(ix.ut, ix.season);
    h.getRange(2, a + 1, last - 1, b - a + 1).getValues().forEach(function (r) {
      var ut = r[ix.ut - a], se = r[ix.season - a];
      if (!ut || !se || isNaN(+se)) return; // «base» = carga inicial sin temporada: no se ofrece
      var k = (+ut) + '|' + (+se);
      cnt[k] = (cnt[k] || 0) + 1;
    });
  });
  var ligas = tLigas().map(function (l) {
    var sofa = tTemporadasSofa(l.ut), vistos = {};
    var temps = sofa.map(function (s, i) { vistos[s.id] = 1; return { id: s.id, year: s.year, name: s.name, actual: i === 0, n: cnt[l.ut + '|' + s.id] || 0 }; });
    Object.keys(cnt).forEach(function (k) {
      var p = k.split('|');
      if (+p[0] === +l.ut && !vistos[+p[1]]) temps.push({ id: +p[1], year: '?', name: 'Temporada ' + p[1], actual: false, n: cnt[k] });
    });
    return { nombre: l.nombre, ut: +l.ut, temps: temps };
  });
  return JSON.stringify({ ligas: ligas });
}

// Jugadores de una liga en una temporada (mismo formato que apiLiga)
function apiLigaTemp(nombre, season) {
  season = +season;
  var out = { rows: [], pd: {} }, by = {}, actPor = {};
  var num = function (v) { return v === '' || v == null || isNaN(+v) ? null : +v; };
  tHojas().forEach(function (h) {
    var ix = tIdx(h), last = h.getLastRow();
    if (ix.liga == null || ix.season == null) return;
    var a = Math.min(ix.liga, ix.season), b = Math.max(ix.liga, ix.season);
    var cl = h.getRange(2, a + 1, last - 1, b - a + 1).getValues(), bloques = [], ini = -1;
    for (var i = 0; i <= cl.length; i++) {
      var ok = i < cl.length && cl[i][ix.liga - a] === nombre && +cl[i][ix.season - a] === season;
      if (ok && ini < 0) ini = i;
      if (!ok && ini >= 0) { bloques.push([ini + 2, i - ini]); ini = -1; }
    }
    var nc = h.getLastColumn();
    bloques.forEach(function (bl) {
      h.getRange(bl[0], 1, bl[1], nc).getValues().forEach(function (r) {
        var sid = r[ix.sofa_id]; if (!sid) return;
        var act = tFecha(r[ix.actualizado]);
        if (actPor[sid] && actPor[sid] > act) return;
        var st; try { st = JSON.parse(r[ix.stats]); } catch (e) { return; }
        if (!st || !st.minutesPlayed) return;
        actPor[sid] = act;
        var row = [+sid, r[ix.nombre], r[ix.club], r[ix.pos] || 'F', num(r[ix.altura]), r[ix.pie] || null, num(r[ix.nac_ts]), r[ix.pais] || null, num(r[ix.valor])];
        T_SK.forEach(function (k) { row.push(st[k] == null ? null : st[k]); });
        by[sid] = row;
        if (r[ix.pos_det]) out.pd[sid] = String(r[ix.pos_det]);
      });
    });
  });
  Object.keys(by).forEach(function (k) { out.rows.push(by[k]); });
  return JSON.stringify(out);
}

// Arma la cola para traer una temporada anterior completa y la arranca en segundo plano
function apiTraerTemporada(ut, season) {
  ut = +ut; season = +season;
  var enCurso = ScriptApp.getProjectTriggers().some(function (t) { var f = t.getHandlerFunction(); return f === 'continuarTemp' || f === 'continuar'; });
  if (enCurso) return JSON.stringify({ ok: false, msg: 'Hay una actualización en curso. Esperá a que termine y probá de nuevo.' });
  var liga = tLigas().filter(function (l) { return +l.ut === ut; })[0];
  if (!liga) return JSON.stringify({ ok: false, msg: 'No encontré la liga ' + ut + '.' });
  var temp = tTemporadasSofa(ut).filter(function (s) { return +s.id === season; })[0];
  var etiqueta = temp ? (temp.year + ' · ' + temp.name) : ('temporada ' + season);

  // Lista de jugadores de esa temporada (incluye los que ya se fueron del club)
  var jug = {}, orden = [];
  for (var pg = 0; pg < 40; pg++) {
    var r = tGet('/api/v1/unique-tournament/' + ut + '/season/' + season + '/statistics?limit=100&offset=' + (pg * 100) + '&order=-rating&accumulation=total&group=summary');
    if (r.code !== 200 || !r.json) { if (pg === 0) return JSON.stringify({ ok: false, msg: 'Sofascore no devolvió los jugadores de ' + liga.nombre + ' ' + etiqueta + ' (código ' + r.code + ').' }); break; }
    (r.json.results || []).forEach(function (x) {
      if (!x.player || !x.player.id) return;
      var id = x.player.id, eq = (x.team && x.team.name) || '';
      if (!jug[id]) { jug[id] = { id: id, n: x.player.name || '', e: eq }; orden.push(id); }
      else if (eq && jug[id].e.indexOf(eq) < 0) jug[id].e += ' / ' + eq;
    });
    if (!r.json.pages || pg + 1 >= r.json.pages) break;
  }
  if (!orden.length) return JSON.stringify({ ok: false, msg: 'Sofascore no tiene jugadores para ' + liga.nombre + ' ' + etiqueta + '.' });

  var h = tCola();
  if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, T_COLA_COLS.length).clearContent();
  var filas = [];
  for (var i = 0; i < orden.length; i += T_TANDA) filas.push([ut, liga.nombre, season, JSON.stringify(orden.slice(i, i + T_TANDA).map(function (id) { return jug[id]; })), '']);
  h.getRange(2, 1, filas.length, T_COLA_COLS.length).setValues(filas);
  tSetMeta('estado', 'Trayendo ' + liga.nombre + ' ' + etiqueta + ' · ' + orden.length + ' jugadores · ' + tAhora());
  tSetMeta('recargar', '');
  tBorrarTriggers();
  ScriptApp.newTrigger('continuarTemp').timeBased().after(30 * 1000).create();
  return JSON.stringify({ ok: true, msg: 'Listo, empezó: ' + liga.nombre + ' ' + etiqueta + ' (' + orden.length + ' jugadores). Sigue solo en segundo plano; podés usar la página mientras tanto.' });
}

function apiEstadoTemp() {
  var h = tCola(), n = h.getLastRow() - 1, ok = 0, err = 0, pend = 0, errs = [];
  if (n > 0) h.getRange(2, 1, n, T_COLA_COLS.length).getValues().forEach(function (r) {
    if (!r[0]) return;
    if (!r[4]) pend++; else if (String(r[4]).indexOf('error') === 0) { err++; errs.push(r[1] + ': ' + r[4]); } else ok++;
  });
  var enCurso = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'continuarTemp'; });
  var rec = tGetMeta('recargar') === 'si';
  if (rec && !enCurso) tSetMeta('recargar', '');
  return JSON.stringify({ estado: tGetMeta('estado'), enCurso: enCurso, ok: ok, pend: pend, err: err, errs: errs.slice(0, 5), recargar: rec });
}

/* ---------- proceso por tandas (lo corre el disparador) ---------- */
function tBorrarTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'continuarTemp') ScriptApp.deleteTrigger(t); });
}
// Datos personales ya cargados en "Jugadores" (así no se piden de nuevo a Sofascore)
function tBios() {
  var h = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Jugadores'), m = {};
  if (!h || h.getLastRow() < 2) return m;
  var ix = tIdx(h), ks = ['sofa_id', 'pos', 'pos_det', 'nac_ts', 'altura', 'pie', 'pais', 'valor'];
  if (ks.some(function (k) { return ix[k] == null; })) return m;
  var a = Math.min.apply(null, ks.map(function (k) { return ix[k]; })), b = Math.max.apply(null, ks.map(function (k) { return ix[k]; }));
  h.getRange(2, a + 1, h.getLastRow() - 1, b - a + 1).getValues().forEach(function (r) {
    var sid = r[ix.sofa_id - a]; if (!sid) return;
    m[sid] = { pos: r[ix.pos - a], pd: r[ix.pos_det - a], nac: r[ix.nac_ts - a], alt: r[ix.altura - a], pie: r[ix.pie - a], pais: r[ix.pais - a], val: r[ix.valor - a] };
  });
  return m;
}
function tProcesar(c, bios, idx) {
  var lista = JSON.parse(c.jugadores || '[]');
  var stats = tGetAll(lista.map(function (p) { return '/api/v1/player/' + p.id + '/unique-tournament/' + c.ut + '/season/' + c.season + '/statistics/overall'; }));
  var falta = lista.filter(function (p) { return !bios[p.id]; });
  var info = falta.length ? tGetAll(falta.map(function (p) { return '/api/v1/player/' + p.id; })) : [];
  falta.forEach(function (p, i) {
    var pl = info[i] && info[i].json && info[i].json.player;
    if (!pl) return;
    bios[p.id] = { pos: pl.position || '', pd: (pl.positionsDetailed || []).join('/'), nac: pl.dateOfBirthTimestamp || '', alt: pl.height || '', pie: pl.preferredFoot || '',
      pais: (pl.country && pl.country.name) || '', val: pl.proposedMarketValueRaw ? pl.proposedMarketValueRaw.value : (pl.proposedMarketValue || '') };
  });
  var h = tHoja(), t = tAhora(), nuevas = [], guardados = 0, bloq = 0;
  lista.forEach(function (p, i) {
    var r = stats[i];
    if (!r || r.code === 403) { bloq++; return; }
    var st = r.json && r.json.statistics;
    if (!st || !st.minutesPlayed) return;
    var b = bios[p.id] || {};
    var id = p.id + '|' + c.ut + '|' + c.season;
    var fila = [id, p.id, p.n, p.e, c.liga, c.ut, c.season, b.pos || '', b.pd || '', b.nac || '', b.alt || '', b.pie || '', b.pais || '', b.val || '', JSON.stringify(st), t];
    guardados++;
    if (idx[id]) h.getRange(idx[id], 1, 1, T_COLS.length).setValues([fila]); else nuevas.push(fila);
  });
  if (bloq && !guardados && bloq === lista.length) throw new Error('Sofascore bloqueó las estadísticas');
  if (nuevas.length) {
    var ini = h.getLastRow() + 1;
    h.getRange(ini, 1, nuevas.length, T_COLS.length).setValues(nuevas);
    nuevas.forEach(function (f, k) { idx[f[0]] = ini + k; });
  }
  return guardados;
}
function continuarTemp() {
  // Si está corriendo la actualización normal (lunes y jueves o «Actualizar»), espera 5 minutos y vuelve a probar.
  var principal = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'continuar'; });
  if (principal) { tBorrarTriggers(); ScriptApp.newTrigger('continuarTemp').timeBased().after(5 * 60 * 1000).create(); tSetMeta('estado', 'En pausa: hay una actualización normal en curso · ' + tAhora()); return; }
  // Usa su propio candado (no el del script) para no frenar la actualización normal.
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) { tBorrarTriggers(); ScriptApp.newTrigger('continuarTemp').timeBased().after(2 * 60 * 1000).create(); return; }
  try {
    var t0 = Date.now(), hc = tCola(), n = hc.getLastRow() - 1;
    if (n < 1) { tBorrarTriggers(); return; }
    var cola = hc.getRange(2, 1, n, T_COLA_COLS.length).getValues();
    var h = tHoja(), idx = {};
    if (h.getLastRow() > 1) h.getRange(2, 1, h.getLastRow() - 1, 1).getValues().forEach(function (r, i) { if (r[0]) idx[r[0]] = i + 2; });
    var bios = tBios();
    for (var i = 0; i < cola.length; i++) {
      if (!cola[i][0] || cola[i][4]) continue;
      if (Date.now() - t0 > T_MAX_MS) break;
      var c = { ut: cola[i][0], liga: cola[i][1], season: cola[i][2], jugadores: cola[i][3] };
      try { var g = tProcesar(c, bios, idx); hc.getRange(i + 2, 5).setValue('ok ' + g); cola[i][4] = 'ok'; }
      catch (e) { hc.getRange(i + 2, 5).setValue('error: ' + e.message); cola[i][4] = 'error'; }
    }
    var pend = cola.filter(function (r) { return r[0] && !r[4]; }).length;
    tBorrarTriggers();
    if (pend) {
      ScriptApp.newTrigger('continuarTemp').timeBased().after(60 * 1000).create();
      tSetMeta('estado', 'En curso · faltan ' + pend + ' tandas · ' + tAhora());
    } else {
      var errores = cola.filter(function (r) { return String(r[4]).indexOf('error') === 0; }).length;
      tSetMeta('estado', 'Terminado · ' + tAhora() + (errores ? ' · ' + errores + ' tandas con error (volvé a tocar «Traer» para reintentar)' : ''));
      tSetMeta('recargar', 'si');
    }
  } finally { lock.releaseLock(); }
}
