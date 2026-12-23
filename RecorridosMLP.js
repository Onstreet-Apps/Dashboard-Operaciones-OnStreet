// ═══════════════════════════════════════════════════════════════════════════
// RECORRIDOS MLP — informe diario de ruta de los móviles de Minera Los Pelambres
// ═══════════════════════════════════════════════════════════════════════════
// Solo datos de Orvis y geocercas de la minera:
//   · Posiciones: TODAS las del día desde Orvis (API Wialon, messages/load_interval,
//     token ORVIS_TOKEN).
//   · Geocercas: las que la minera entregó y están cargadas en Orvis (zonas de los
//     recursos de la cuenta). El límite de cada una sale de la notificación
//     "MLP NN" que la vigila; si no, del número en su nombre o descripción.
//     Si Orvis no responde se usa la pestaña «Geocercas MLP» como respaldo.
//   · Dentro de una geocerca → su límite (si hay varias, la de menor límite).
//     Fuera de las geocercas no hay límite de la minera: el tramo no se juzga.
// Exceso = sobre el límite, sin tolerancia. Severidad (Ley de Tránsito):
//   leve hasta +10 km/h · grave +11 a +20 · gravísima sobre +20.
// El día se corta en viajes en cada detención de REC_MLP_PARADA_SEG o más.
// La pestaña «Recorrido MLP» no se usa: GPS Chile nunca empezó a enviar posiciones.
//
// Sin patente → resumen de la flota MLP del día (sin puntos).
// Con patente → informe completo de ese móvil.
// Caché: 3 min si es hoy, 6 h si es un día pasado.

const REC_MLP_GAP_SEG = 300;      // más de 5 min sin posición: no se une el tramo en el mapa
const REC_MLP_MOV_KMH = 3;        // desde esta velocidad cuenta como "en movimiento"
const REC_MLP_SALTO_KMH = 200;    // velocidad entre dos puntos sobre esto = salto de GPS (no suma km)
const REC_MLP_PUNTO_SEG = 15;     // puntos sin novedad se envían cada ≥ 15 s (los cercanos al límite, todos)
const REC_MLP_PARADA_SEG = 900;   // detención (o falta de señal) de 15 min o más separa viajes
const REC_MLP_VIAJE_MIN_KM = 0.5; // movimientos más cortos (maniobras) no cuentan como viaje
const REC_MLP_CORTE_EXC_SEG = 120; // lecturas sobre el límite a ≤ 2 min = la misma pasada
const REC_MLP_TZ = 'America/Santiago';
const REC_MLP_CACHE = 'recmlp6_';
const REC_MLP_FLOTA_MAX_MS = 270000; // el resumen de flota corta a los 4,5 min y el dashboard pide el resto
const REC_MLP_LUGAR_KM = 3;       // fuera de geocercas, el lugar es la geocerca más cercana a ≤ 3 km
const REC_FUENTES = { g: 'Geocerca MLP', x: 'Fuera de geocercas MLP (no se juzga)' };

function getRecorridosMLP(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };

  const hoy = Utilities.formatDate(new Date(), REC_MLP_TZ, 'yyyy-MM-dd');
  const fecha = /^\d{4}-\d{2}-\d{2}$/.test(String((params && params.fecha) || '')) ? params.fecha : hoy;
  if (fecha > hoy) return { error: 'La fecha no puede ser futura.' };
  const ttl = fecha === hoy ? 180 : 21600;

  const moviles = recMlpMoviles_();
  let sid = null;
  const sesion = function() { if (!sid) sid = orvisSesion_(); return sid; };
  try {
    const geo = recMlpGeocercas_(sesion);
    const geocercas = geo.lista;
    if (!geocercas.length) return { error: 'No se pudieron leer las geocercas MLP de Orvis' + (geo.error ? ' (' + geo.error + ')' : '') + '.' };
    const meta = { fecha: fecha, esHoy: fecha === hoy, origenGeocercas: geo.origen, errorGeocercas: geo.error, nGeocercas: geocercas.length, diagGeocercas: geo.diag,
      lastUpdated: new Date().toISOString() };
    // La caché del informe se separa por origen: si Orvis vuelve, no se reutiliza lo calculado con la hoja.
    const calcular = function(m) {
      const key = REC_MLP_CACHE + geo.origen + '_' + fecha + '_' + m.patente;
      return getCached(key, function() { return recMlpCalcular_(fecha, m, geocercas, sesion); }, ttl);
    };
    const pat = excesosPatenteNorm_(params && params.patente);
    if (pat) {
      const m = moviles.filter(function(x) { return x.patente === pat; })[0] || { patente: pat, movil: '', conductor: '' };
      return Object.assign({}, meta, calcular(m));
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
    return Object.assign({}, meta, { flota: flota, incompleto: incompleto });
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

// ── Geocercas MLP desde Orvis ───────────────────────────────────────────────
// Zonas (geofences) de los recursos de la cuenta Orvis. Son MLP las que vigila
// alguna notificación "MLP NN" (su límite = NN) o, si no, las que dicen MLP /
// Pelambres en el nombre o la descripción y traen un límite en el texto.
// Tipos de zona Wialon: 1 línea (tramo de ancho w m), 2 polígono, 3 círculo.
const REC_MLP_REGION = [-32.6, -72.0, -30.8, -69.9]; // zona de operación MLP: zonas fuera de esto no son de la minera

function recMlpGeocercasOrvis_(sid) {
  const r = orvisLlamar_('core/search_items', {
    spec: { itemsType: 'avl_resource', propName: 'sys_name', propValueMask: '*', sortType: 'sys_name' },
    force: 1, flags: 0x1 | 0x400 | 0x1000, from: 0, to: 0
  }, sid);
  const recursos = {};
  (r.items || []).forEach(function(res) { recursos[res.id] = res; });
  const diag = { recursos: Object.keys(recursos).length, zonas: 0, notificaciones: [], porNombre: 0, fueraRegion: 0, sinPuntos: 0 };
  const elegidas = {}; // "idRecurso_idZona" → { lim, por }
  const elegir = function(resId, zonaId, lim, por) {
    const k = resId + '_' + zonaId, e = elegidas[k];
    if (!e || lim < e.lim) elegidas[k] = { res: +resId, zona: +zonaId, lim: lim, por: por };
  };
  // 1) Zonas vigiladas por notificaciones "MLP NN" (pueden estar en otro recurso: "idRecurso_idZona").
  Object.keys(recursos).forEach(function(rid) {
    const res = recursos[rid];
    diag.zonas += Object.keys(res.zl || {}).length;
    Object.keys(res.unf || {}).forEach(function(k) {
      const n = res.unf[k] || {}, nom = String(n.n || '');
      const p = (n.trg && n.trg.p) || {};
      const m = nom.match(/MLP\D{0,3}(\d{2,3})/i);
      const lim = m ? +m[1] : (/MLP|pelambres/i.test(nom) && +p.max_speed ? +p.max_speed : null);
      if (!lim) return;
      const refs = recMlpIdsZona_(p, res.id);
      diag.notificaciones.push(nom + ' (' + refs.length + ' zonas)');
      refs.forEach(function(z) { elegir(z[0], z[1], lim, 'notificación'); });
    });
  });
  // 2) Zonas con MLP / Pelambres o "NN km/h" en el nombre (respaldo si no hay notificaciones).
  Object.keys(recursos).forEach(function(rid) {
    const zl = recursos[rid].zl || {};
    Object.keys(zl).forEach(function(k) {
      const z = zl[k] || {}, id = z.id != null ? z.id : +k;
      if (elegidas[rid + '_' + id]) return;
      const txt = String(z.n || '') + ' ' + String(z.d || '');
      const m = /MLP|pelambres/i.test(txt) ? txt.match(/\b(\d{2,3})\s*(?:km\/?h|kph)?\b/i) : txt.match(/\b(\d{2,3})\s*km\s*\/?\s*h\b/i);
      if (m && +m[1] >= 10 && +m[1] <= 120) { elegir(rid, id, +m[1], 'nombre'); diag.porNombre++; }
    });
  });
  // 3) Puntos de las zonas elegidas, por recurso.
  const porRecurso = {};
  Object.keys(elegidas).forEach(function(k) { const e = elegidas[k]; (porRecurso[e.res] = porRecurso[e.res] || []).push(e.zona); });
  const out = [], R = REC_MLP_REGION;
  Object.keys(porRecurso).forEach(function(rid) {
    if (!recursos[rid]) return;
    const datos = orvisLlamar_('resource/get_zone_data', { itemId: +rid, col: porRecurso[rid], flags: 0x1C }, sid);
    const lista = Array.isArray(datos) ? datos : Object.keys(datos || {}).map(function(k) { return datos[k]; });
    lista.forEach(function(z) {
      const e = z && elegidas[rid + '_' + z.id];
      const p = (z && z.p) || [];
      if (!e) return;
      if (!p.length) { diag.sinPuntos++; return; }
      let pts, tipo = 'Polígono', ancho = MLP_ANCHO_TRAMO_DEF;
      if (z.t === 3) {
        const c = p[0], rad = +c.r || +z.w || 50, kLat = 111320, kLng = 111320 * Math.cos(c.y * Math.PI / 180);
        pts = [];
        for (let i = 0; i < 24; i++) {
          const a = i / 24 * 2 * Math.PI;
          pts.push([c.y + rad * Math.cos(a) / kLat, c.x + rad * Math.sin(a) / kLng]);
        }
      } else {
        pts = p.map(function(q) { return [+q.y, +q.x]; });
        if (z.t === 1 || pts.length < 3) { tipo = 'Tramo'; ancho = +z.w || MLP_ANCHO_TRAMO_DEF; }
      }
      if (pts.length < 2) { diag.sinPuntos++; return; }
      const bb = mlpBbox_(pts, tipo === 'Tramo' ? ancho / 111000 : 0);
      if (bb[2] < R[0] || bb[0] > R[2] || bb[3] < R[1] || bb[1] > R[3]) { diag.fueraRegion++; return; }
      const c = recMlpCamposDesc_(z.d);
      out.push({
        id: out.length + 1, idOrvis: rid + '_' + z.id, nombre: String(z.n || 'Geocerca ' + z.id).trim(),
        zona: c.zona || '', sector: c.sector || '', lim: e.lim, tipo: tipo, ancho: ancho, pts: pts, bbox: bb, por: e.por
      });
    });
  });
  diag.usadas = out.length;
  diag.porLimite = {};
  out.forEach(function(g) { diag.porLimite[g.lim] = (diag.porLimite[g.lim] || 0) + 1; });
  if (!out.length) throw new Error('Orvis no tiene geocercas MLP en la zona de la minera · ' + recMlpDiagTxt_(diag));
  return { lista: out, diag: diag };
}

// Descripción de la zona en Orvis: "Velocidad máxima: 30 km/h<br>Sector: Salamanca<br>Zona Exterior<br>…"
// (a veces con el HTML escapado: &lt;br&gt;) → { sector, zona, texto }.
function recMlpCamposDesc_(d) {
  const txt = String(d || '').replace(/&lt;/gi, '<').replace(/&gt;/gi, '>').replace(/&amp;/gi, '&').replace(/&nbsp;/gi, ' ');
  const lineas = txt.split(/<br\s*\/?>|\r?\n/i).map(function(l) { return l.replace(/<[^>]*>/g, '').trim(); }).filter(Boolean);
  const out = { texto: lineas.join(' · ') };
  lineas.forEach(function(l) {
    let m = l.match(/^sector\s*:?\s*(.+)$/i); if (m) out.sector = m[1].trim();
    m = l.match(/^zona\s*:?\s*(.+)$/i); if (m) out.zona = m[1].trim();
  });
  if (!out.sector && lineas.length === 1 && !/:/.test(lineas[0])) out.sector = lineas[0];
  return out;
}

// Zonas que nombra el disparador de una notificación: [[idRecurso, idZona], …].
// Acepta "3,7,9" (del mismo recurso) y "12345_7" (zona 7 del recurso 12345).
function recMlpIdsZona_(p, resId) {
  const out = [];
  const leer = function(v) {
    if (v == null) return;
    if (Array.isArray(v)) { v.forEach(leer); return; }
    if (typeof v === 'object') { Object.keys(v).forEach(function(k) { leer(/^\d+(_\d+)?$/.test(k) ? k : v[k]); }); return; }
    String(v).split(/[,;\s]+/).forEach(function(s) {
      const m = s.match(/^(\d+)_(\d+)$/);
      if (m) out.push([+m[1], +m[2]]); else if (/^\d+$/.test(s)) out.push([resId, +s]);
    });
  };
  Object.keys(p || {}).forEach(function(k) { if (/geozone|zone_id/i.test(k)) leer(p[k]); });
  return out;
}

function recMlpDiagTxt_(d) {
  if (!d) return '';
  const lims = Object.keys(d.porLimite || {}).map(function(l) { return l + ' km/h: ' + d.porLimite[l]; }).join(', ');
  return d.recursos + ' recurso(s), ' + d.zonas + ' zonas en total; notificaciones MLP: ' + (d.notificaciones.length ? d.notificaciones.join(', ') : 'ninguna') +
    '; por nombre: ' + d.porNombre + '; descartadas fuera de la zona MLP: ' + d.fueraRegion + '; sin puntos: ' + d.sinPuntos +
    (d.usadas != null ? '; usadas: ' + d.usadas + (lims ? ' (' + lims + ')' : '') : '');
}

// Geocercas para el informe: Orvis (6 h en caché); si falla, la pestaña «Geocercas MLP».
function recMlpGeocercas_(sesion) {
  let error = '';
  try {
    const r = getCached('mlp_geocercas_orvis3', function() { return recMlpGeocercasOrvis_(sesion()); }, 21600);
    if (r && r.lista && r.lista.length) return { lista: r.lista, origen: 'orvis', error: '', diag: recMlpDiagTxt_(r.diag) };
  } catch (e) { error = String(e && e.message || e); }
  return { lista: getCached('mlp_geocercas', leerGeocercasMLP_, 600) || [], origen: 'hoja', error: error, diag: '' };
}

// Nombre del lugar: la geocerca donde está o, fuera, la más cercana a ≤ REC_MLP_LUGAR_KM.
function recMlpLugar_(p, geocercas) {
  if (p.g) return p.g.nombre;
  let mejor = null, dMin = REC_MLP_LUGAR_KM;
  geocercas.forEach(function(g) {
    const b = g.bbox, m = REC_MLP_LUGAR_KM / 111;
    if (p.lat < b[0] - m || p.lat > b[2] + m || p.lng < b[1] - m || p.lng > b[3] + m) return;
    g.pts.forEach(function(q) {
      const d = excesosDistKm_({ y: p.lat, x: p.lng }, { y: q[0], x: q[1] });
      if (d < dMin) { dMin = d; mejor = g; }
    });
  });
  return mejor ? 'cerca de ' + mejor.nombre : '';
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

  // 1) Geocercas MLP: dentro → su límite; fuera → sin límite (no se juzga).
  pts.forEach(function(p) {
    p.g = recMlpGeocerca_(p.lat, p.lng, geocercas);
    if (p.g) { p.lim = mlpMaxOperacion_(p.g.lim); p.fuente = 'g'; }
    else { p.lim = null; p.fuente = 'x'; }
  });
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
    const kt = p.fuente === 'g' ? 'g' + p.lim : p.fuente;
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
  const lugar = function(p) { return recMlpLugar_(p, geocercas); };
  const viajeDe = function(i) { for (let k = 0; k < viajes.length; k++) if (i >= viajes[k].a && i <= viajes[k].b) return k + 1; return null; };
  const excesosOut = pasadas.map(function(e) {
    const p = e.pMax;
    if (p.g) usadas[p.g.id].excesos++;
    return {
      t: e.t, tFin: e.tFin, ini: mlpFmt_(new Date(e.t * 1000)), fin: mlpFmt_(new Date(e.tFin * 1000)),
      durSeg: e.tFin - e.t, lecturas: e.lecturas, velMax: p.vel, lim: p.lim, exc: p.exc, sev: recMlpSeveridad_(p.exc),
      fuente: p.fuente, gid: p.g ? p.g.id : null, geocerca: p.g ? p.g.nombre : '',
      lugar: p.g ? (p.g.sector || '') : lugar(p),
      lat: p.lat, lng: p.lng, satsMin: e.satsMin, viaje: viajeDe(e.ia)
    };
  });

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
      velMaxLugar: pMax ? lugar(pMax) : '',
      lecturasSobre: lecturasSobre, excesos: excesosOut.length,
      leve: sev('leve'), grave: sev('grave'), gravisima: sev('gravisima'),
      excesosGeo: excesosOut.filter(function(e) { return e.fuente === 'g'; }).length,
      cumplimiento: segLim ? Math.round(segLimOk / segLim * 1000) / 10 : null,
      cumplGeo: segGeo ? Math.round(segGeoOk / segGeo * 1000) / 10 : null,
      segGeo: segGeo, segCerca: segCerca, segSinLim: segSinLim,
      viajes: viajesOut.length, paradaMax: parMax ? { durSeg: parMax.durSeg, lugar: parMax.lugar } : null,
      mayorExceso: mayor ? { exc: mayor.exc, velMax: mayor.velMax, lim: mayor.lim, sev: mayor.sev, lugar: mayor.geocerca || mayor.lugar, ini: mayor.ini } : null
    },
    puntos: salida, excesos: excesosOut, geocercas: geoOut, viajes: viajesOut, paradas: paradasOut, tipos: tiposOut
  });
}

function recMlpResumenVacio_() {
  return { puntos: 0, intervaloSeg: null, primero: '', ultimo: '', km: 0, segMov: 0, velMax: 0, velMaxLim: null, velMaxLugar: '',
    lecturasSobre: 0, excesos: 0, leve: 0, grave: 0, gravisima: 0, excesosGeo: 0, cumplimiento: null, cumplGeo: null,
    segGeo: 0, segCerca: 0, segSinLim: 0, viajes: 0, paradaMax: null, mayorExceso: null };
}
