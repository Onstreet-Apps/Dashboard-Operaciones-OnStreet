// ═══════════════════════════════════════════════════════════════════════════
// RECORRIDOS MLP — informe diario de ruta de los móviles de Minera Los Pelambres
// ═══════════════════════════════════════════════════════════════════════════
// Para un día y un móvil trae TODAS las posiciones de Orvis (API Wialon,
// messages/load_interval, token ORVIS_TOKEN) y a cada punto le asigna un límite:
//   1. Dentro de una geocerca de «Geocercas MLP» → el límite de la geocerca
//      (lo que mide la mina; si hay varias, la de menor límite).
//   2. Fuera de las geocercas → límite legal ESTIMADO con OpenStreetMap
//      (capa local OsmMLPDatos.js), igual que el informe de ruta de Gerencia de Operaciones:
//        · velocidad señalizada en la vía (maxspeed)            → según señal
//        · calle de convivencia (living_street)                  → 30
//        · calle residencial o camino junto a un poblado         → 50 (urbano, art. 145)
//        · autopista (motorway, o trunk de una sola dirección)   → 120
//        · resto de caminos                                      → 100 (rural, art. 150)
//      Sin vía de OSM a menos de REC_OSM_RADIO_M metros → sin límite (no se juzga).
// Exceso = sobre el límite, sin tolerancia. Severidad (Ley de Tránsito):
//   leve hasta +10 km/h · grave +11 a +20 · gravísima sobre +20.
// El día se corta en viajes en cada detención de REC_MLP_PARADA_SEG o más.
// La pestaña «Recorrido MLP» no se usa: GPS Chile nunca empezó a enviar posiciones.
//
// Sin patente → resumen de la flota MLP del día (sin puntos).
// Con patente → informe completo de ese móvil.
// Caché: 3 min si es hoy, 6 h si es un día pasado (no se guarda si falló la capa OSM).

const REC_MLP_GAP_SEG = 300;      // más de 5 min sin posición: no se une el tramo en el mapa
const REC_MLP_MOV_KMH = 3;        // desde esta velocidad cuenta como "en movimiento"
const REC_MLP_SALTO_KMH = 200;    // velocidad entre dos puntos sobre esto = salto de GPS (no suma km)
const REC_MLP_PUNTO_SEG = 15;     // puntos sin novedad se envían cada ≥ 15 s (los cercanos al límite, todos)
const REC_MLP_PARADA_SEG = 900;   // detención (o falta de señal) de 15 min o más separa viajes
const REC_MLP_VIAJE_MIN_KM = 0.5; // movimientos más cortos (maniobras) no cuentan como viaje
const REC_MLP_CORTE_EXC_SEG = 120; // lecturas sobre el límite a ≤ 2 min = la misma pasada
const REC_MLP_TZ = 'America/Santiago';
const REC_MLP_CACHE = 'recmlp3_';
const REC_MLP_FLOTA_MAX_MS = 270000; // el resumen de flota corta a los 4,5 min y el dashboard pide el resto

const REC_OSM_RADIO_M = 40;       // distancia máxima del punto a la vía de OSM
const REC_OSM_RADIO_POBLADO = { city: 3000, town: 1500, suburb: 800, village: 700, hamlet: 350, neighbourhood: 300 };
const REC_FUENTES = {
  g: 'Geocerca MLP', u: 'Poblado / zona urbana', r: 'Camino rural', a: 'Autopista',
  c: 'Calle de convivencia', s: 'Señalizado en el mapa', x: 'Sin límite identificado'
};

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
  const calcular = function(m) {
    const key = REC_MLP_CACHE + fecha + '_' + m.patente;
    const r = getCached(key, function() { return recMlpCalcular_(fecha, m, geocercas, sesion); }, ttl);
    if (r && r.resumen && r.resumen.osmError) { try { CacheService.getScriptCache().remove('os_v20_' + key); } catch (e) {} }
    return r;
  };
  try {
    const pat = excesosPatenteNorm_(params && params.patente);
    if (pat) {
      const m = moviles.filter(function(x) { return x.patente === pat; })[0] || { patente: pat, movil: '', conductor: '' };
      return Object.assign({ fecha: fecha, esHoy: fecha === hoy, lastUpdated: new Date().toISOString() }, calcular(m));
    }

    // Resumen de la flota: un cálculo por patente (queda en caché para el detalle).
    // Si se acerca el límite de 6 min de Apps Script, el resto queda "pendiente"
    // y el dashboard vuelve a pedir (lo ya calculado sale de la caché).
    const t0 = Date.now();
    let incompleto = false;
    const flota = moviles.map(function(m) {
      if (Date.now() - t0 > REC_MLP_FLOTA_MAX_MS) { incompleto = true; return Object.assign({}, m, { pendiente: true }); }
      try {
        const r = calcular(m);
        return Object.assign({}, m, { resumen: r.resumen, sinUnidad: !!r.sinUnidad });
      } catch (e) {
        return Object.assign({}, m, { error: String(e && e.message || e) });
      }
    });
    return { fecha: fecha, esHoy: fecha === hoy, flota: flota, incompleto: incompleto, lastUpdated: new Date().toISOString() };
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

function recMlpSeveridad_(exc) { return exc <= 0 ? '' : exc <= 10 ? 'leve' : exc <= 20 ? 'grave' : 'gravisima'; }

// ── OpenStreetMap ───────────────────────────────────────────────────────────
// Capa de caminos y poblados de la zona MLP (Los Vilos – Illapel – Canela –
// Salamanca – Caimanes – mina), descargada UNA vez de OpenStreetMap y guardada
// comprimida en OsmMLPDatos.js (OSM_MLP_DATOS). No se consulta Overpass en vivo:
// su servidor principal rechaza las peticiones de Apps Script y los espejos
// públicos se caen seguido. Fuera de esa zona los puntos quedan "sin límite".
const REC_OSM_HW = ['motorway', 'motorway_link', 'trunk', 'trunk_link', 'primary', 'primary_link', 'secondary', 'secondary_link',
  'tertiary', 'tertiary_link', 'unclassified', 'residential', 'living_street', 'road'];
const REC_OSM_PLACE = ['city', 'town', 'village', 'hamlet', 'suburb', 'neighbourhood', 'locality'];
let REC_OSM_CAPA_ = null;

function recOsmCapa_() {
  if (REC_OSM_CAPA_) return REC_OSM_CAPA_;
  if (typeof OSM_MLP_DATOS === 'undefined') throw new Error('falta la capa de caminos OsmMLPDatos.js');
  const json = Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(OSM_MLP_DATOS), 'application/x-gzip')).getDataAsString();
  const d = JSON.parse(json);
  const vias = d.v.map(function(r) {
    let la = r[5], ln = r[6];
    const g = [[la / 1e5, ln / 1e5]], bb = [la, ln, la, ln];
    for (let i = 7; i < r.length; i += 2) {
      la += r[i]; ln += r[i + 1];
      g.push([la / 1e5, ln / 1e5]);
      if (la < bb[0]) bb[0] = la; if (ln < bb[1]) bb[1] = ln; if (la > bb[2]) bb[2] = la; if (ln > bb[3]) bb[3] = ln;
    }
    return { t: { highway: REC_OSM_HW[r[0]], maxspeed: r[1] ? String(r[1]) : '', oneway: r[2] ? 'yes' : '', name: d.n[r[3]] || '', ref: d.n[r[4]] || '' },
      g: g, bb: [bb[0] / 1e5, bb[1] / 1e5, bb[2] / 1e5, bb[3] / 1e5] };
  });
  const poblados = d.p.map(function(r) { return { n: d.n[r[0]], p: REC_OSM_PLACE[r[1]], lat: r[2] / 1e5, lng: r[3] / 1e5 }; });
  REC_OSM_CAPA_ = { vias: vias, poblados: poblados };
  return REC_OSM_CAPA_;
}

// Vías y poblados de la capa que quedan cerca de la ruta del día.
function recOsmConsultar_(pts) {
  const capa = recOsmCapa_(), m = 0.03;
  const bb = [Infinity, Infinity, -Infinity, -Infinity];
  pts.forEach(function(p) { bb[0] = Math.min(bb[0], p.lat); bb[1] = Math.min(bb[1], p.lng); bb[2] = Math.max(bb[2], p.lat); bb[3] = Math.max(bb[3], p.lng); });
  bb[0] -= m; bb[1] -= m; bb[2] += m; bb[3] += m;
  return {
    vias: capa.vias.filter(function(v) { return v.bb[2] >= bb[0] && v.bb[0] <= bb[2] && v.bb[3] >= bb[1] && v.bb[1] <= bb[3]; }),
    poblados: capa.poblados.filter(function(c) { return c.lat >= bb[0] && c.lat <= bb[2] && c.lng >= bb[1] && c.lng <= bb[3]; })
  };
}

// "60", "60 km/h", "CL:urban"… → km/h (null si no hay número).
function recOsmMaxspeed_(v) {
  const s = String(v || '').toLowerCase();
  if (!s) return null;
  if (/urban/.test(s)) return 50;
  if (/rural/.test(s)) return 100;
  if (/motorway/.test(s)) return 120;
  if (/living_street/.test(s)) return 30;
  const m = s.match(/\d+/);
  if (!m) return null;
  const n = +m[0];
  return /mph/.test(s) ? Math.round(n * 1.609) : n;
}

function recOsmIndice_(osm) {
  const celda = 0.002, idx = {};
  const k = function(a, b) { return a + '|' + b; };
  osm.vias.forEach(function(v, iv) {
    for (let i = 0; i < v.g.length - 1; i++) {
      const a = v.g[i], b = v.g[i + 1];
      const la0 = Math.floor((Math.min(a[0], b[0]) - 0.0005) / celda), la1 = Math.floor((Math.max(a[0], b[0]) + 0.0005) / celda);
      const ln0 = Math.floor((Math.min(a[1], b[1]) - 0.0005) / celda), ln1 = Math.floor((Math.max(a[1], b[1]) + 0.0005) / celda);
      for (let x = la0; x <= la1; x++) for (let y = ln0; y <= ln1; y++) (idx[k(x, y)] = idx[k(x, y)] || []).push([iv, i]);
    }
  });
  return { celda: celda, idx: idx, k: k };
}

// Distancia (m) y rumbo (°) del segmento a-b respecto al punto.
function recSegDist_(lat, lng, a, b) {
  const kLat = 111320, kLng = 111320 * Math.cos(lat * Math.PI / 180);
  const ax = (a[1] - lng) * kLng, ay = (a[0] - lat) * kLat, bx = (b[1] - lng) * kLng, by = (b[0] - lat) * kLat;
  const dx = bx - ax, dy = by - ay, l2 = dx * dx + dy * dy;
  let t = l2 ? -(ax * dx + ay * dy) / l2 : 0;
  t = Math.max(0, Math.min(1, t));
  const px = ax + t * dx, py = ay + t * dy;
  return { d: Math.sqrt(px * px + py * py), rumbo: (Math.atan2(dx, dy) * 180 / Math.PI + 360) % 360 };
}

// Vía más cercana al punto (con su rumbo parecido al del móvil si va andando).
function recOsmVia_(p, osm, ind) {
  const cx = Math.floor(p.lat / ind.celda), cy = Math.floor(p.lng / ind.celda);
  let mejor = null, residenciales = {};
  for (let x = cx - 1; x <= cx + 1; x++) for (let y = cy - 1; y <= cy + 1; y++) {
    (ind.idx[ind.k(x, y)] || []).forEach(function(s) {
      const v = osm.vias[s[0]];
      const r = recSegDist_(p.lat, p.lng, v.g[s[1]], v.g[s[1] + 1]);
      if (r.d > REC_OSM_RADIO_M + 40) return;
      if (/^(residential|living_street)$/.test(v.t.highway) && r.d <= 80) residenciales[s[0]] = true;
      if (r.d > REC_OSM_RADIO_M) return;
      let pen = 0;
      if (p.vel >= 10 && p.curso != null) {
        const dif = Math.abs(((p.curso - r.rumbo) % 180 + 180) % 180);
        pen = 30 * Math.sin(Math.min(dif, 180 - dif) * Math.PI / 180);
      }
      if (!mejor || r.d + pen < mejor.score) mejor = { score: r.d + pen, v: v };
    });
  }
  return mejor ? { via: mejor.v, nRes: Object.keys(residenciales).length } : null;
}

function recOsmPobladoCerca_(lat, lng, osm) {
  for (let i = 0; i < osm.poblados.length; i++) {
    const c = osm.poblados[i], r = REC_OSM_RADIO_POBLADO[c.p];
    if (!r) continue;
    if (excesosDistKm_({ y: lat, x: lng }, { y: c.lat, x: c.lng }) * 1000 <= r) return c;
  }
  return null;
}

function recOsmLugar_(lat, lng, osm) {
  let mejor = null, dMin = 5;
  (osm ? osm.poblados : []).forEach(function(c) {
    const d = excesosDistKm_({ y: lat, x: lng }, { y: c.lat, x: c.lng });
    const peso = c.p === 'locality' ? d * 1.5 : d; // preferir poblados a parajes
    if (peso < dMin) { dMin = peso; mejor = c; }
  });
  return mejor ? mejor.n : '';
}

// Límite legal estimado para un punto fuera de geocercas.
function recOsmLimite_(p, osm, ind) {
  const r = recOsmVia_(p, osm, ind);
  if (!r) return { lim: null, fuente: 'x', via: '' };
  const t = r.via.t, hw = t.highway || '';
  const via = t.ref || t.name || '';
  const ms = recOsmMaxspeed_(t.maxspeed) || recOsmMaxspeed_(t['maxspeed:forward']);
  if (ms) return { lim: ms, fuente: 's', via: via };
  if (hw === 'living_street') return { lim: 30, fuente: 'c', via: via };
  if (hw === 'motorway' || hw === 'motorway_link' || (hw === 'trunk' && t.oneway === 'yes')) return { lim: 120, fuente: 'a', via: via };
  if (hw === 'residential' || r.nRes >= 2 || recOsmPobladoCerca_(p.lat, p.lng, osm)) return { lim: 50, fuente: 'u', via: via };
  return { lim: 100, fuente: 'r', via: via };
}

// ── Cálculo del informe de un móvil ─────────────────────────────────────────
function recMlpCalcular_(fecha, movil, geocercas, sesion) {
  const sid = sesion();
  const unidades = orvisMapaUnidades_(sid);
  const idUnidad = unidades[movil.patente];
  const base = { patente: movil.patente, movil: movil.movil, conductor: movil.conductor };
  if (!idUnidad) return Object.assign(base, { sinUnidad: true, resumen: recMlpResumenVacio_(), puntos: [], excesos: [], geocercas: [], viajes: [], paradas: [], tipos: [] });

  const ini = Utilities.parseDate(fecha + ' 00:00:00', REC_MLP_TZ, 'yyyy-MM-dd HH:mm:ss').getTime() / 1000;
  const r = orvisLlamar_('messages/load_interval', {
    itemId: idUnidad, timeFrom: ini, timeTo: ini + 86399,
    flags: 0, flagsMask: 0xFF00, loadCount: 0xFFFFFFFF
  }, sid);

  const pts = [];
  let ultT = -1;
  (r.messages || []).forEach(function(m) {
    const p = m && m.pos;
    if (!p || typeof p.y !== 'number' || typeof p.x !== 'number' || (!p.y && !p.x)) return;
    if (m.t <= ultT) return;
    ultT = m.t;
    pts.push({ t: m.t, lat: p.y, lng: p.x, vel: Math.max(0, Math.round(p.s || 0)), sats: p.sc != null ? p.sc : null, curso: p.c != null ? p.c : null });
  });
  if (!pts.length) return Object.assign(base, { resumen: recMlpResumenVacio_(), puntos: [], excesos: [], geocercas: [], viajes: [], paradas: [], tipos: [] });

  // 1) Geocercas MLP.
  const fuera = [];
  pts.forEach(function(p) {
    p.g = recMlpGeocerca_(p.lat, p.lng, geocercas);
    if (p.g) { p.lim = mlpMaxOperacion_(p.g.lim); p.fuente = 'g'; p.via = ''; }
    else fuera.push(p);
  });
  // 2) Fuera de geocercas: límite legal estimado con OSM.
  let osm = null, osmError = '';
  if (fuera.length) {
    try {
      osm = recOsmConsultar_(fuera);
      const ind = recOsmIndice_(osm);
      fuera.forEach(function(p) { const l = recOsmLimite_(p, osm, ind); p.lim = l.lim; p.fuente = l.fuente; p.via = l.via; });
    } catch (e) {
      osmError = String(e && e.message || e);
      fuera.forEach(function(p) { p.lim = null; p.fuente = 'x'; p.via = ''; });
    }
  }

  // 3) Recorrido: km, tiempos, estadísticas por tipo de tramo y por geocerca.
  const usadas = {}, tipos = {};
  let km = 0, segMov = 0, segLim = 0, segLimOk = 0, segGeo = 0, segGeoOk = 0, segCerca = 0, segSinLim = 0, velMax = 0, pMax = null, lecturasSobre = 0;
  const intervalos = [];
  pts.forEach(function(p, i) {
    const sig = pts[i + 1];
    const dtMov = sig && sig.t - p.t <= REC_MLP_GAP_SEG ? sig.t - p.t : 0;
    if (sig) intervalos.push(sig.t - p.t);
    if (sig && dtMov) {
      const d = excesosDistKm_({ y: p.lat, x: p.lng }, { y: sig.lat, x: sig.lng });
      if (d / (dtMov / 3600) <= REC_MLP_SALTO_KMH) { km += d; p.kmAcum = km; }
    }
    p.kmAcum = km;
    if (p.vel >= REC_MLP_MOV_KMH) segMov += dtMov;
    if (p.vel > velMax) { velMax = p.vel; pMax = p; }
    const dt = p.vel >= REC_MLP_MOV_KMH ? (dtMov || 10) : 0; // detenido no cuenta para el cumplimiento
    p.exc = p.lim != null ? p.vel - p.lim : null;
    const sobre = p.exc != null && p.exc > 0;
    if (sobre) lecturasSobre++;
    if (p.lim != null) {
      segLim += dt; if (!sobre) segLimOk += dt;
      if (!sobre && p.exc >= -MLP_PREALERTA_KMH && p.vel >= REC_MLP_MOV_KMH) segCerca += dt;
    } else segSinLim += dt;
    const kt = p.fuente === 'g' ? 'g' + p.lim : p.fuente === 's' ? 's' + p.lim : p.fuente;
    const tp = tipos[kt] || (tipos[kt] = { clave: kt, fuente: p.fuente, lim: p.lim, lecturas: 0, sobre: 0, max: 0 });
    if (p.vel >= REC_MLP_MOV_KMH) { tp.lecturas++; if (sobre) tp.sobre++; tp.max = Math.max(tp.max, p.vel); }
    if (p.g) {
      const u = usadas[p.g.id] || (usadas[p.g.id] = { id: p.g.id, seg: 0, segExceso: 0, velMax: 0, sumVel: 0, n: 0, excesos: 0 });
      u.seg += dt; u.velMax = Math.max(u.velMax, p.vel);
      if (p.vel >= REC_MLP_MOV_KMH) { u.sumVel += p.vel; u.n++; }
      segGeo += dt; if (sobre) u.segExceso += dt; else segGeoOk += dt;
    }
  });
  intervalos.sort(function(a, b) { return a - b; });
  const intervaloSeg = intervalos.length ? intervalos[Math.floor(intervalos.length / 2)] : null;

  // 4) Paradas (detención o sin señal ≥ 15 min) y viajes entre ellas.
  const paradas = [];
  let iQuieto = -1;
  for (let i = 0; i < pts.length; i++) {
    const p = pts[i], sig = pts[i + 1];
    if (p.vel < REC_MLP_MOV_KMH) { if (iQuieto < 0) iQuieto = i; }
    const finQuieto = iQuieto >= 0 && (!sig || sig.vel >= REC_MLP_MOV_KMH);
    if (finQuieto) {
      const hasta = sig ? sig.t : p.t;
      if (hasta - pts[iQuieto].t >= REC_MLP_PARADA_SEG) paradas.push({ a: iQuieto, b: sig ? i + 1 : i, ini: pts[iQuieto].t, fin: hasta });
      iQuieto = -1;
    } else if (iQuieto < 0 && sig && sig.t - p.t >= REC_MLP_PARADA_SEG) {
      paradas.push({ a: i, b: i + 1, ini: p.t, fin: sig.t }); // sin señal (contacto apagado)
    }
  }
  const viajes = [];
  let desde = 0;
  paradas.concat([{ a: pts.length - 1, b: pts.length, ini: null, fin: null }]).forEach(function(pa) {
    const a = desde, b = Math.min(pa.a, pts.length - 1);
    if (b > a && pts[b].kmAcum - pts[a].kmAcum >= REC_MLP_VIAJE_MIN_KM) viajes.push({ a: a, b: b });
    desde = pa.b;
  });

  // 5) Excesos: lecturas sobre el límite a ≤ 2 min = una pasada.
  const pasadas = [];
  let ev = null;
  pts.forEach(function(p, i) {
    if (!(p.exc > 0)) return;
    if (ev && p.t - ev.tFin <= REC_MLP_CORTE_EXC_SEG) {
      ev.tFin = p.t; ev.lecturas++; ev.ib = i;
      if (p.exc > ev.pMax.exc) ev.pMax = p;
      if (p.sats != null) ev.satsMin = ev.satsMin == null ? p.sats : Math.min(ev.satsMin, p.sats);
    } else {
      ev = { t: p.t, tFin: p.t, lecturas: 1, pMax: p, ia: i, ib: i, satsMin: p.sats };
      pasadas.push(ev);
    }
  });
  const viajeDe = function(i) { for (let k = 0; k < viajes.length; k++) if (i >= viajes[k].a && i <= viajes[k].b) return k + 1; return null; };
  const excesosOut = pasadas.map(function(e) {
    const p = e.pMax;
    if (p.g) usadas[p.g.id].excesos++;
    return {
      t: e.t, tFin: e.tFin, ini: mlpFmt_(new Date(e.t * 1000)), fin: mlpFmt_(new Date(e.tFin * 1000)),
      durSeg: e.tFin - e.t, lecturas: e.lecturas, velMax: p.vel, lim: p.lim, exc: p.exc, sev: recMlpSeveridad_(p.exc),
      fuente: p.fuente, gid: p.g ? p.g.id : null, geocerca: p.g ? p.g.nombre : '',
      via: p.via || '', lugar: osm ? recOsmLugar_(p.lat, p.lng, osm) : '',
      lat: p.lat, lng: p.lng, satsMin: e.satsMin, viaje: viajeDe(e.ia)
    };
  });

  const lugar = function(p) { return (osm ? recOsmLugar_(p.lat, p.lng, osm) : '') || (p.g ? p.g.sector : '') || ''; };
  const viajesOut = viajes.map(function(v, k) {
    const a = pts[v.a], b = pts[v.b];
    let vm = 0, mov = 0;
    for (let i = v.a; i <= v.b; i++) {
      vm = Math.max(vm, pts[i].vel);
      const sig = pts[i + 1];
      if (i < v.b && pts[i].vel >= REC_MLP_MOV_KMH && sig.t - pts[i].t <= REC_MLP_GAP_SEG) mov += sig.t - pts[i].t;
    }
    const exs = excesosOut.filter(function(e) { return e.viaje === k + 1; });
    return {
      n: k + 1, tIni: a.t, tFin: b.t, ini: mlpFmt_(new Date(a.t * 1000)), fin: mlpFmt_(new Date(b.t * 1000)),
      desde: lugar(a), hasta: lugar(b), km: Math.round((b.kmAcum - a.kmAcum) * 10) / 10, segMov: mov, velMax: vm,
      excesos: exs.length, leve: exs.filter(function(e) { return e.sev === 'leve'; }).length,
      grave: exs.filter(function(e) { return e.sev === 'grave'; }).length,
      gravisima: exs.filter(function(e) { return e.sev === 'gravisima'; }).length
    };
  });
  const paradasOut = paradas.filter(function(pa) { return pa.ini > pts[0].t || pa.fin < pts[pts.length - 1].t; }).map(function(pa) {
    const p = pts[pa.a];
    return { tIni: pa.ini, tFin: pa.fin, ini: mlpFmt_(new Date(pa.ini * 1000)), fin: mlpFmt_(new Date(pa.fin * 1000)),
      durSeg: pa.fin - pa.ini, lugar: lugar(p), lat: p.lat, lng: p.lng };
  });

  // 6) Puntos para el mapa: [t, lat, lng, vel, idGeocerca|0, límite|null, fuente].
  const salida = [];
  let ultEst = null;
  pts.forEach(function(p, i) {
    const prev = salida.length ? salida[salida.length - 1] : null, sig = pts[i + 1];
    const est = p.exc == null ? 'x' : p.exc > 0 ? recMlpSeveridad_(p.exc) : p.exc >= -0.2 * p.lim ? 'cerca' : 'ok';
    const cambia = !prev || prev[5] !== p.lim || ultEst !== est;
    if (est !== 'ok' && est !== 'x' || cambia || !sig || p.t - prev[0] >= REC_MLP_PUNTO_SEG || (sig && sig.t - p.t > REC_MLP_GAP_SEG) ||
        (prev && p.t - prev[0] > REC_MLP_GAP_SEG)) {
      salida.push([p.t, Math.round(p.lat * 1e6) / 1e6, Math.round(p.lng * 1e6) / 1e6, p.vel, p.g ? p.g.id : 0, p.lim, p.fuente]);
      ultEst = est;
    }
  });

  const porId = {};
  geocercas.forEach(function(g) { porId[g.id] = g; });
  const geoOut = Object.keys(usadas).map(function(k) {
    const u = usadas[k], g = porId[k];
    return {
      id: g.id, nombre: g.nombre, zona: g.zona, sector: g.sector, lim: g.lim, maxOp: mlpMaxOperacion_(g.lim),
      tipo: g.tipo, ancho: g.ancho, pts: g.pts,
      seg: u.seg, segExceso: u.segExceso, velMax: u.velMax, velProm: u.n ? Math.round(u.sumVel / u.n) : 0, excesos: u.excesos
    };
  }).sort(function(a, b) { return b.excesos - a.excesos || b.seg - a.seg; });

  const tiposOut = Object.keys(tipos).map(function(k) {
    const t = tipos[k];
    return { clave: k, fuente: t.fuente, nombre: REC_FUENTES[t.fuente] + (t.fuente === 'g' ? ' ' + t.lim + ' km/h' : ''),
      lim: t.lim, lecturas: t.lecturas, sobre: t.sobre, max: t.max };
  }).filter(function(t) { return t.lecturas; }).sort(function(a, b) {
    return (a.fuente === 'g' ? 0 : 1) - (b.fuente === 'g' ? 0 : 1) || (a.lim || 999) - (b.lim || 999);
  });

  const mayor = excesosOut.reduce(function(a, e) { return !a || e.exc > a.exc ? e : a; }, null);
  const parMax = paradasOut.reduce(function(a, p) { return !a || p.durSeg > a.durSeg ? p : a; }, null);
  const sev = function(s) { return excesosOut.filter(function(e) { return e.sev === s; }).length; };
  return Object.assign(base, {
    resumen: {
      puntos: pts.length, intervaloSeg: intervaloSeg,
      primero: mlpFmt_(new Date(pts[0].t * 1000)), ultimo: mlpFmt_(new Date(pts[pts.length - 1].t * 1000)),
      km: Math.round(km * 10) / 10, segMov: segMov, velMax: velMax, velMaxLim: pMax ? pMax.lim : null,
      velMaxLugar: pMax ? ((pMax.via ? pMax.via + ' · ' : '') + lugar(pMax)) : '',
      lecturasSobre: lecturasSobre, excesos: excesosOut.length,
      leve: sev('leve'), grave: sev('grave'), gravisima: sev('gravisima'),
      excesosGeo: excesosOut.filter(function(e) { return e.fuente === 'g'; }).length,
      cumplimiento: segLim ? Math.round(segLimOk / segLim * 1000) / 10 : null,
      cumplGeo: segGeo ? Math.round(segGeoOk / segGeo * 1000) / 10 : null,
      segGeo: segGeo, segCerca: segCerca, segSinLim: segSinLim,
      viajes: viajesOut.length, paradaMax: parMax ? { durSeg: parMax.durSeg, lugar: parMax.lugar } : null,
      mayorExceso: mayor ? { exc: mayor.exc, velMax: mayor.velMax, lim: mayor.lim, sev: mayor.sev, lugar: mayor.lugar || mayor.geocerca, ini: mayor.ini } : null,
      osmError: osmError
    },
    puntos: salida, excesos: excesosOut, geocercas: geoOut, viajes: viajesOut, paradas: paradasOut, tipos: tiposOut
  });
}

function recMlpResumenVacio_() {
  return { puntos: 0, intervaloSeg: null, primero: '', ultimo: '', km: 0, segMov: 0, velMax: 0, velMaxLim: null, velMaxLugar: '',
    lecturasSobre: 0, excesos: 0, leve: 0, grave: 0, gravisima: 0, excesosGeo: 0, cumplimiento: null, cumplGeo: null,
    segGeo: 0, segCerca: 0, segSinLim: 0, viajes: 0, paradaMax: null, mayorExceso: null, osmError: '' };
}
