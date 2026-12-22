// ═══════════════════════════════════════════════════════════════════════════
// RECORRIDOS MLP — informe diario de los tracks de los móviles de Minera Los Pelambres
// ═══════════════════════════════════════════════════════════════════════════
// Para un día y un móvil trae TODAS las posiciones de Orvis (API Wialon,
// messages/load_interval, con el token ORVIS_TOKEN que ya usa la revisión de
// satélites) y mide cada punto contra las geocercas de la pestaña
// «Geocercas MLP» del Unificador:
//   · fuera   — el punto no está dentro de ninguna geocerca MLP
//   · ok      — dentro de geocerca y bajo el máximo de operación − MLP_PREALERTA_KMH
//   · cerca   — a MLP_PREALERTA_KMH km/h o menos del máximo (zona 50 → 47 a 50)
//   · exceso  — sobre el máximo (el límite de la geocerca, ver mlpMaxOperacion_)
// Si un punto cae en varias geocercas manda la de menor límite.
// La pestaña «Recorrido MLP» no se usa: GPS Chile nunca empezó a enviar posiciones.
//
// Sin patente → resumen de la flota MLP del día (sin puntos).
// Con patente → recorrido completo de ese móvil: puntos, excesos, geocercas.
// Cada cálculo se guarda en caché: 3 min si es hoy, 6 h si es un día pasado.

const REC_MLP_GAP_SEG = 300;     // más de 5 min sin posición = detenido o sin señal: no se une el tramo
const REC_MLP_MOV_KMH = 3;       // desde esta velocidad cuenta como "en movimiento"
const REC_MLP_SALTO_KMH = 200;   // velocidad entre dos puntos sobre esto = salto de GPS (no suma km)
const REC_MLP_PUNTO_SEG = 15;    // puntos "ok"/"fuera" se envían cada ≥ 15 s (los de exceso/cerca, todos)
const REC_MLP_TZ = 'America/Santiago';

function getRecorridosMLP(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };

  const hoy = Utilities.formatDate(new Date(), REC_MLP_TZ, 'yyyy-MM-dd');
  const fecha = /^\d{4}-\d{2}-\d{2}$/.test(String((params && params.fecha) || '')) ? params.fecha : hoy;
  if (fecha > hoy) return { error: 'La fecha no puede ser futura.' };
  const ttl = fecha === hoy ? 180 : 21600;

  const moviles = recMlpMoviles_();
  const geocercas = getCached('mlp_geocercas', leerGeocercasMLP_, 600) || [];
  if (!geocercas.length) return { error: 'La pestaña «Geocercas MLP» del Unificador está vacía.' };

  let sid = null;
  const sesion = function() { if (!sid) sid = orvisSesion_(); return sid; };
  try {
    const pat = excesosPatenteNorm_(params && params.patente);
    if (pat) {
      const m = moviles.filter(function(x) { return x.patente === pat; })[0] ||
        { patente: pat, movil: '', conductor: '' };
      const r = getCached('recmlp2_' + fecha + '_' + pat, function() {
        return recMlpCalcular_(fecha, m, geocercas, sesion);
      }, ttl);
      return Object.assign({ fecha: fecha, esHoy: fecha === hoy, lastUpdated: new Date().toISOString() }, r);
    }

    // Resumen de la flota: un cálculo por patente (cada uno queda en caché
    // para cuando se abra el detalle de ese móvil).
    const flota = moviles.map(function(m) {
      try {
        const r = getCached('recmlp2_' + fecha + '_' + m.patente, function() {
          return recMlpCalcular_(fecha, m, geocercas, sesion);
        }, ttl);
        return Object.assign({}, m, { resumen: r.resumen, sinUnidad: !!r.sinUnidad });
      } catch (e) {
        return Object.assign({}, m, { error: String(e && e.message || e) });
      }
    });
    return { fecha: fecha, esHoy: fecha === hoy, flota: flota, lastUpdated: new Date().toISOString() };
  } finally {
    if (sid) { try { orvisLlamar_('core/logout', {}, sid); } catch (e) {} }
  }
}

// Móviles MLP según Flota (titular y reemplazo): una entrada por patente.
function recMlpMoviles_() {
  const set = mlpPatentes_();
  return Object.keys(set).map(function(p) {
    const i = set[p] || {};
    return { patente: p, movil: i.movil ? 'MLP ' + String(i.movil).replace(/^MLP\s*/i, '') : '', conductor: i.conductor || '' };
  }).sort(function(a, b) {
    return (a.movil || 'zz').localeCompare(b.movil || 'zz', 'es', { numeric: true }) || a.patente.localeCompare(b.patente);
  });
}

function recMlpGeocerca_(lat, lng, geocercas) {
  let g = null;
  for (let i = 0; i < geocercas.length; i++) {
    const c = geocercas[i], b = c.bbox;
    if (lat < b[0] || lat > b[2] || lng < b[1] || lng > b[3]) continue;
    const ok = c.tipo === 'Tramo' ? mlpDistTramo_(lat, lng, c.pts) <= c.ancho / 2 : mlpEnPoligono_(lat, lng, c.pts);
    if (ok && (!g || c.lim < g.lim)) g = c;
  }
  return g;
}

function recMlpEstado_(vel, g) {
  if (!g) return 'fuera';
  const max = mlpMaxOperacion_(g.lim);
  if (vel > max + MLP_TOLERANCIA_KMH) return 'exceso';
  if (vel >= max - MLP_PREALERTA_KMH) return 'cerca';
  return 'ok';
}

function recMlpCalcular_(fecha, movil, geocercas, sesion) {
  const sid = sesion();
  const unidades = orvisMapaUnidades_(sid);
  const idUnidad = unidades[movil.patente];
  const base = { patente: movil.patente, movil: movil.movil, conductor: movil.conductor };
  if (!idUnidad) return Object.assign(base, { sinUnidad: true, resumen: recMlpResumenVacio_(), puntos: [], excesos: [], geocercas: [] });

  const ini = Utilities.parseDate(fecha + ' 00:00:00', REC_MLP_TZ, 'yyyy-MM-dd HH:mm:ss').getTime() / 1000;
  const r = orvisLlamar_('messages/load_interval', {
    itemId: idUnidad, timeFrom: ini, timeTo: ini + 86399,
    flags: 0, flagsMask: 0xFF00, loadCount: 0xFFFFFFFF
  }, sid);

  // Posiciones válidas, en orden y sin repetidos.
  const pts = [];
  let ultT = -1;
  (r.messages || []).forEach(function(m) {
    const p = m && m.pos;
    if (!p || typeof p.y !== 'number' || typeof p.x !== 'number' || (!p.y && !p.x)) return;
    if (m.t <= ultT) return;
    ultT = m.t;
    pts.push({ t: m.t, lat: p.y, lng: p.x, vel: Math.max(0, Math.round(p.s || 0)), sats: p.sc != null ? p.sc : null });
  });

  const usadas = {};   // id geocerca → estadística
  const excesos = [];
  const salida = [];   // [tSeg, lat, lng, vel, idGeocerca|0]
  let km = 0, segMov = 0, segGeo = 0, segGeoOk = 0, segCerca = 0, segExceso = 0, velMax = 0, ev = null, ultEnviado = null;

  pts.forEach(function(p, i) {
    const g = recMlpGeocerca_(p.lat, p.lng, geocercas);
    const est = recMlpEstado_(p.vel, g);
    p.g = g; p.est = est;
    velMax = Math.max(velMax, p.vel);

    // Tiempo que "representa" este punto: hasta el siguiente (si no hay corte).
    const sig = pts[i + 1];
    const dtMov = sig && sig.t - p.t <= REC_MLP_GAP_SEG ? sig.t - p.t : 0;
    if (sig && dtMov) {
      const d = excesosDistKm_({ y: p.lat, x: p.lng }, { y: sig.lat, x: sig.lng });
      if (d / (dtMov / 3600) <= REC_MLP_SALTO_KMH) km += d;
    }
    if (p.vel >= REC_MLP_MOV_KMH) segMov += dtMov;

    if (g) {
      // El último punto de un tramo no tiene "siguiente": pesa 10 s para que un
      // exceso de un solo punto no quede con 0 s (y 100 % de cumplimiento).
      const dt = dtMov || 10;
      const u = usadas[g.id] || (usadas[g.id] = { id: g.id, seg: 0, segExceso: 0, segCerca: 0, velMax: 0, sumVel: 0, n: 0, excesos: 0 });
      u.seg += dt; u.velMax = Math.max(u.velMax, p.vel); u.sumVel += p.vel; u.n++;
      segGeo += dt;
      if (est === 'exceso') { u.segExceso += dt; segExceso += dt; }
      else { segGeoOk += dt; if (est === 'cerca') { u.segCerca += dt; segCerca += dt; } }
    }

    // Eventos de exceso: puntos seguidos sobre el máximo en la misma geocerca.
    if (est === 'exceso') {
      if (ev && ev.gid === g.id && p.t - ev.finT <= MLP_CORTE_EVENTO_SEG) {
        ev.finT = p.t; ev.puntos++;
        if (p.vel > ev.velMax) { ev.velMax = p.vel; ev.lat = p.lat; ev.lng = p.lng; }
        if (p.sats != null) ev.satsMin = ev.satsMin == null ? p.sats : Math.min(ev.satsMin, p.sats);
      } else {
        ev = { gid: g.id, iniT: p.t, finT: p.t, velMax: p.vel, lat: p.lat, lng: p.lng, puntos: 1, satsMin: p.sats };
        excesos.push(ev);
        usadas[g.id].excesos++;
      }
    } else if (ev && (!g || ev.gid !== g.id || p.t - ev.finT > MLP_CORTE_EVENTO_SEG)) {
      ev = null;
    }

    // Puntos para el mapa: todos los relevantes, el resto adelgazado.
    const prev = salida.length ? salida[salida.length - 1] : null;
    const cambia = !prev || (prev[4] || 0) !== (g ? g.id : 0) || ultEnviado !== est;
    if (est === 'exceso' || est === 'cerca' || cambia || !sig || p.t - prev[0] >= REC_MLP_PUNTO_SEG ||
        (sig && sig.t - p.t > REC_MLP_GAP_SEG)) {
      salida.push([p.t, Math.round(p.lat * 1e6) / 1e6, Math.round(p.lng * 1e6) / 1e6, p.vel, g ? g.id : 0]);
      ultEnviado = est;
    }
  });

  const porId = {};
  geocercas.forEach(function(g) { porId[g.id] = g; });
  const excesosOut = excesos.map(function(e) {
    const g = porId[e.gid], max = mlpMaxOperacion_(g.lim);
    return {
      ini: mlpFmt_(new Date(e.iniT * 1000)), fin: mlpFmt_(new Date(e.finT * 1000)), t: e.iniT,
      durSeg: e.finT - e.iniT, puntos: e.puntos, velMax: e.velMax, lim: g.lim, maxOp: max,
      exc: e.velMax - max, gid: g.id, geocerca: g.nombre, zona: g.zona, sector: g.sector,
      lat: e.lat, lng: e.lng, satsMin: e.satsMin
    };
  });
  const geoOut = Object.keys(usadas).map(function(k) {
    const u = usadas[k], g = porId[k];
    return {
      id: g.id, nombre: g.nombre, zona: g.zona, sector: g.sector, lim: g.lim, maxOp: mlpMaxOperacion_(g.lim),
      tipo: g.tipo, ancho: g.ancho, pts: g.pts,
      seg: u.seg, segExceso: u.segExceso, segCerca: u.segCerca, velMax: u.velMax,
      velProm: u.n ? Math.round(u.sumVel / u.n) : 0, excesos: u.excesos
    };
  }).sort(function(a, b) { return b.excesos - a.excesos || b.seg - a.seg; });

  const mayor = excesosOut.reduce(function(a, e) { return !a || e.exc > a.exc ? e : a; }, null);
  return Object.assign(base, {
    resumen: {
      puntos: pts.length,
      primero: pts.length ? mlpFmt_(new Date(pts[0].t * 1000)) : '',
      ultimo: pts.length ? mlpFmt_(new Date(pts[pts.length - 1].t * 1000)) : '',
      km: Math.round(km * 10) / 10, segMov: segMov, velMax: velMax,
      segGeo: segGeo, segExceso: segExceso, segCerca: segCerca,
      cumplimiento: segGeo ? Math.round(segGeoOk / segGeo * 1000) / 10 : null,
      excesos: excesosOut.length,
      mayorExceso: mayor ? { exc: mayor.exc, velMax: mayor.velMax, maxOp: mayor.maxOp, geocerca: mayor.geocerca, ini: mayor.ini } : null
    },
    puntos: salida, excesos: excesosOut, geocercas: geoOut
  });
}

function recMlpResumenVacio_() {
  return { puntos: 0, primero: '', ultimo: '', km: 0, segMov: 0, velMax: 0, segGeo: 0, segExceso: 0, segCerca: 0,
    cumplimiento: null, excesos: 0, mayorExceso: null };
}
