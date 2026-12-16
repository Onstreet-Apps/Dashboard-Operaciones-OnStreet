// ============================================================================
// INFORME DE EXCESOS DE VELOCIDAD (correo breve para el directorio)
// ----------------------------------------------------------------------------
// Lee la pestaña "Excesos de velocidad" del Unificador (la misma que usa el
// dashboard) y arma dos tipos de correo HTML:
//   • INFORME DIARIO: cuántos excesos hubo hoy, de qué conductor y vehículo y cuántas veces,
//     mañana / tarde, y variación % respecto del día anterior a la misma hora.
//   • INFORME DETALLADO: evolución semanal o mensual comparada con el período anterior,
//     conclusiones y gráficos por día, conductor, tipo de vía y hora.
// Los gráficos son imágenes PNG generadas por Google (servicio Charts), así se ven
// en Gmail y Outlook.
// ============================================================================

const INF_UNIFICADOR_ID = '1IzNAVAWVB38YJ1Iy9ZLDhCAJ8xjIDlBbYXI7L9Nc3Sc';
const INF_TAB = 'Excesos de velocidad';
const INF_FILA_ENC = 8;
const INF_ZONA = 'America/Santiago';
const INF_COLORES = { val: '#dc2626', des: '#94a3b8', pen: '#f59e0b', marca: '#fb5a07', tinta: '#0f172a', suave: '#64748b' };

// ---------- Lectura ----------
function infLeerExcesos_() {
  const sh = SpreadsheetApp.openById(INF_UNIFICADOR_ID).getSheetByName(INF_TAB);
  if (!sh) throw new Error('No se encontró la hoja "' + INF_TAB + '"');
  const n = sh.getLastRow() - INF_FILA_ENC;
  if (n <= 0) return [];
  const vals = sh.getRange(INF_FILA_ENC, 1, n + 1, sh.getLastColumn()).getDisplayValues();
  return infNormalizar_(vals[0], vals.slice(1));
}

// Convierte filas de la hoja en objetos simples. Separado de la lectura para poder probarlo fuera de Apps Script.
function infNormalizar_(enc, filas) {
  const i = {}; enc.forEach(function(h, k) { i[String(h).trim()] = k; });
  const t = function(r, h) { return i[h] == null ? '' : String(r[i[h]] || '').trim(); };
  const num = function(s) { const x = parseFloat(String(s).replace(',', '.')); return isNaN(x) ? null : x; };
  const out = [];
  filas.forEach(function(r) {
    if (!t(r, 'ID evento')) return;
    const m = t(r, 'Fecha y hora GPS').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (!m) return;
    const dia = m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    const hm = t(r, 'Fecha y hora GPS').match(/\s(\d{1,2}):(\d{2})/);
    const dec = t(r, 'Decisión');
    const vacio = function(s) { return !s || /^sin asignaci/i.test(s); };
    let cond = [t(r, 'Conductor vigente'), t(r, 'Conductor según inicio de ruta'), t(r, 'Conductor GPS original')].filter(function(s) { return !vacio(s); })[0] || 'Sin asignación';
    const lim = num(t(r, 'Límite vía km/h'));
    out.push({
      dia: dia, hora: hm ? +hm[1] : null, hhmm: hm ? ('0' + hm[1]).slice(-2) + ':' + hm[2] : '', conductor: cond, patente: t(r, 'Patente'), cliente: t(r, 'Cliente'),
      estado: dec === 'Validado' ? 'val' : dec === 'Desestimado' ? 'des' : 'pen',
      vel: num(t(r, 'Velocidad km/h')), lim: lim, exc: num(t(r, 'Exceso km/h')),
      zona: lim == null ? 'Sin dato' : lim <= 50 ? 'Zona urbana (≤ 50)' : lim <= 70 ? 'Otras vías (60–70)' : 'Carretera (≥ 80)'
    });
  });
  return out;
}

// ---------- Cálculo ----------
function infSumarDias_(iso, d) { const x = new Date(iso + 'T12:00:00Z'); x.setUTCDate(x.getUTCDate() + d); return x.toISOString().slice(0, 10); }
function infEsVal_(e) { return e.estado === 'val'; }
function infResumen_(lista) {
  const val = lista.filter(infEsVal_);
  const exc = val.map(function(e) { return e.exc; }).filter(function(x) { return x != null; });
  return {
    total: lista.length, val: val.length,
    des: lista.filter(function(e) { return e.estado === 'des'; }).length,
    pen: lista.filter(function(e) { return e.estado === 'pen'; }).length,
    excProm: exc.length ? Math.round(exc.reduce(function(a, b) { return a + b; }, 0) / exc.length) : null,
    excMax: exc.length ? Math.max.apply(null, exc) : null,
    conductores: Object.keys(val.reduce(function(o, e) { o[e.conductor] = 1; return o; }, {})).length
  };
}
function infNormPeriodo_(p) { return p === 'mes' ? 'mes' : 'semana'; }

// periodo: 'semana' (últimos 7 días vs 7 previos) o 'mes' (mes en curso vs mismo tramo del mes anterior)
function infCalcular_(excesos, hoy, periodo) {
  periodo = infNormPeriodo_(periodo);
  const en = function(a, b) { return excesos.filter(function(e) { return e.dia >= a && e.dia <= b; }); };
  let ini, antIni, antFin, iniGraf;
  if (periodo === 'semana') {
    ini = infSumarDias_(hoy, -6); antIni = infSumarDias_(hoy, -13); antFin = infSumarDias_(hoy, -7);
    iniGraf = infSumarDias_(hoy, -13); // 14 días: se ve esta semana y la anterior
  } else {
    ini = hoy.slice(0, 8) + '01';
    const ma = new Date(hoy + 'T12:00:00Z'); ma.setUTCDate(1); ma.setUTCMonth(ma.getUTCMonth() - 1);
    antIni = ma.toISOString().slice(0, 10);
    const diasMesAnt = new Date(Date.UTC(ma.getUTCFullYear(), ma.getUTCMonth() + 1, 0)).getUTCDate();
    antFin = infSumarDias_(antIni, Math.min(+hoy.slice(8, 10), diasMesAnt) - 1);
    iniGraf = infSumarDias_(hoy, -29); // 30 días
  }
  const hoyL = en(hoy, hoy), perL = en(ini, hoy), antL = en(antIni, antFin);

  // --- Hoy ---
  const hoyCond = {};
  hoyL.forEach(function(e) {
    const c = hoyCond[e.conductor] || (hoyCond[e.conductor] = { nombre: e.conductor, total: 0, val: 0, pen: 0, des: 0, excMax: null, patentes: {} });
    c.total++; c[e.estado]++;
    if (e.estado !== 'des' && e.exc != null) c.excMax = Math.max(c.excMax || 0, e.exc);
    if (e.patente) c.patentes[e.patente] = 1;
  });
  const hoyRanking = Object.keys(hoyCond).map(function(k) { return hoyCond[k]; })
    .sort(function(a, b) { return b.val - a.val || b.pen - a.pen || b.total - a.total || a.nombre.localeCompare(b.nombre); });
  const hoyVeh = {};
  hoyL.forEach(function(e) {
    const k = e.patente || 'Sin patente';
    const v = hoyVeh[k] || (hoyVeh[k] = { patente: k, cliente: e.cliente || '', conductores: {}, total: 0, val: 0, pen: 0, des: 0, excMax: null });
    v.total++; v[e.estado]++; v.conductores[e.conductor] = 1;
    if (e.estado !== 'des' && e.exc != null) v.excMax = Math.max(v.excMax || 0, e.exc);
  });
  const hoyVehiculos = Object.keys(hoyVeh).map(function(k) { return hoyVeh[k]; })
    .sort(function(a, b) { return b.val - a.val || b.pen - a.pen || b.total - a.total || a.patente.localeCompare(b.patente); });
  const hoyDetalle = hoyL.filter(function(e) { return e.estado !== 'des'; })
    .sort(function(a, b) { return (a.hhmm || '').localeCompare(b.hhmm || ''); });
  // promedio diario de validados del período (solo días con alertas, sin contar hoy)
  const diasAct = {}; perL.forEach(function(e) { if (e.dia !== hoy) diasAct[e.dia] = (diasAct[e.dia] || 0) + (infEsVal_(e) ? 1 : 0); });
  const nDias = Object.keys(diasAct).length;
  const promDia = nDias ? Object.keys(diasAct).reduce(function(a, k) { return a + diasAct[k]; }, 0) / nDias : null;

  // --- Período ---
  const porDia = [];
  for (let d = iniGraf; d <= hoy; d = infSumarDias_(d, 1)) {
    const l = excesos.filter(function(e) { return e.dia === d; });
    porDia.push({ dia: d, val: l.filter(infEsVal_).length, total: l.length, enPeriodo: d >= ini });
  }
  const cond = {};
  perL.forEach(function(e) {
    const c = cond[e.conductor] || (cond[e.conductor] = { nombre: e.conductor, val: 0, total: 0, hoyVal: 0, excMax: null });
    c.total++;
    if (infEsVal_(e)) { c.val++; if (e.dia === hoy) c.hoyVal++; if (e.exc != null) c.excMax = Math.max(c.excMax || 0, e.exc); }
  });
  const ranking = Object.keys(cond).map(function(k) { return cond[k]; }).filter(function(c) { return c.val; })
    .sort(function(a, b) { return b.val - a.val || b.total - a.total || a.nombre.localeCompare(b.nombre); });
  const valP = perL.filter(infEsVal_);
  const porHora = []; for (let h = 0; h < 24; h++) porHora.push(0);
  valP.forEach(function(e) { if (e.hora != null) porHora[e.hora]++; });
  let maxEx = null; valP.forEach(function(e) { if (e.exc != null && (!maxEx || e.exc > maxEx.exc)) maxEx = e; });
  const zonas = {}; valP.forEach(function(e) { zonas[e.zona] = (zonas[e.zona] || 0) + 1; });

  return { hoy: hoy, periodo: periodo, ini: ini, antIni: antIni, antFin: antFin,
    rHoy: infResumen_(hoyL), rPer: infResumen_(perL), rAnt: infResumen_(antL),
    hoyRanking: hoyRanking, hoyVehiculos: hoyVehiculos, hoyDetalle: hoyDetalle, promDia: promDia,
    porDia: porDia, ranking: ranking, zonas: zonas, porHora: porHora, maxEx: maxEx };
}

// ---------- Cálculo del INFORME DIARIO ----------
// «Exceso» = alerta validada o por revisar (las desestimadas no son excesos reales).
// Mañana = antes de las 12:00; tarde = desde las 12:00.
// corte 'HH:mm': hora en que se saca el informe; se compara con el día anterior hasta esa misma hora.
const INF_MEDIODIA = 12;
function infCalcularDiario_(excesos, hoy, corte) {
  const esExc = function(e) { return e.estado !== 'des'; };
  const tramo = function(e) { return e.hora != null && e.hora < INF_MEDIODIA ? 'man' : 'tar'; };
  const hoyL = excesos.filter(function(e) { return e.dia === hoy; });
  // día anterior con operación (si ayer fue domingo o feriado sin alertas, se usa el último día con alertas)
  const previos = excesos.filter(function(e) { return e.dia < hoy; }).map(function(e) { return e.dia; }).sort();
  const ayer = previos.length ? previos[previos.length - 1] : null;
  const ayerL = ayer ? excesos.filter(function(e) { return e.dia === ayer; }) : [];
  const hastaCorte = function(e) { return !corte || !e.hhmm || e.hhmm <= corte; };
  const cuenta = function(l) {
    const x = l.filter(esExc);
    return { total: l.length, exc: x.length, val: x.filter(infEsVal_).length, pen: x.filter(function(e) { return e.estado === 'pen'; }).length,
      des: l.length - x.length, man: x.filter(function(e) { return tramo(e) === 'man'; }).length, tar: x.filter(function(e) { return tramo(e) === 'tar'; }).length,
      excMax: x.reduce(function(m, e) { return e.exc != null && e.exc > (m || 0) ? e.exc : m; }, null) };
  };
  const rHoy = cuenta(hoyL), rAyerMH = cuenta(ayerL.filter(hastaCorte)), rAyer = cuenta(ayerL);
  const varPct = function(a, b) { return b ? Math.round((a - b) * 100 / b) : null; };

  const agrupar = function(clave) {
    const g = {};
    hoyL.forEach(function(e) {
      const k = clave(e);
      const x = g[k] || (g[k] = { clave: k, nombre: e.conductor, patente: e.patente || '', cliente: e.cliente || '', conductores: {}, patentes: {},
        man: 0, tar: 0, total: 0, val: 0, pen: 0, des: 0, excMax: null, ayer: 0 });
      x.conductores[e.conductor] = 1; if (e.patente) x.patentes[e.patente] = 1;
      if (!esExc(e)) { x.des++; return; }
      x.total++; x[tramo(e)]++; x[e.estado]++;
      if (e.exc != null) x.excMax = Math.max(x.excMax || 0, e.exc);
    });
    ayerL.filter(esExc).forEach(function(e) { const x = g[clave(e)]; if (x) x.ayer++; });
    const todos = Object.keys(g).map(function(k) { return g[k]; });
    return {
      con: todos.filter(function(x) { return x.total; }).sort(function(a, b) { return b.total - a.total || b.val - a.val || a.clave.localeCompare(b.clave); }),
      soloDes: todos.filter(function(x) { return !x.total; }).length
    };
  };
  const cond = agrupar(function(e) { return e.conductor; });
  const veh = agrupar(function(e) { return e.patente || 'Sin patente'; });
  const detalle = hoyL.filter(esExc).sort(function(a, b) { return (a.hhmm || '').localeCompare(b.hhmm || ''); });
  return { hoy: hoy, ayer: ayer, corte: corte || '', rHoy: rHoy, rAyerMH: rAyerMH, rAyer: rAyer,
    varMH: varPct(rHoy.exc, rAyerMH.exc), varAyer: varPct(rHoy.exc, rAyer.exc),
    conductores: cond.con, condSoloDes: cond.soloDes, vehiculos: veh.con, vehSoloDes: veh.soloDes, detalle: detalle };
}

// ---------- Textos ----------
function infNombrePer_(c) { return c.periodo === 'mes' ? 'mes' : 'semana'; }
function infEtiquetaPer_(c) { return c.periodo === 'mes' ? 'Mes en curso' : 'Últimos 7 días'; }
function infEtiquetaAnt_(c) { return c.periodo === 'mes' ? 'Mismo tramo mes anterior' : '7 días previos'; }
function infUno_(x) { return x == null ? '—' : (Math.round(x * 10) / 10).toString().replace('.', ','); }

function infFraseHoy_(c) {
  const r = c.rHoy;
  if (!r.total) return 'Hoy no se han registrado alertas de exceso.';
  let t = 'Hoy van <b>' + r.total + ' alertas</b> del GPS: <b style="color:' + INF_COLORES.val + '">' + r.val + ' validadas</b>, ' + r.des + ' desestimadas' +
    (r.pen ? ' y <b style="color:' + INF_COLORES.pen + '">' + r.pen + ' por revisar</b>' : '') + '.';
  if (c.promDia != null) {
    const dif = r.val - c.promDia;
    t += ' El promedio diario ' + (c.periodo === 'mes' ? 'del mes' : 'de la semana') + ' es <b>' + infUno_(c.promDia) + '</b> validados, así que hoy está ' +
      (Math.abs(dif) < 0.5 ? '<b>en el promedio</b>' : '<b>' + (dif > 0 ? 'sobre' : 'bajo') + ' el promedio</b>') + '.';
  }
  if (r.pen) t += ' Las cifras de hoy pueden cambiar cuando se revisen las alertas pendientes.';
  return t;
}

function infConclusiones_(c) {
  const r = c.rPer, a = c.rAnt, out = [];
  const pct = function(x, y) { return y ? Math.round(x * 100 / y) : 0; };
  const v = a.val ? Math.round((r.val - a.val) * 100 / a.val) : null;
  out.push((c.periodo === 'mes' ? 'En lo que va del mes' : 'En los últimos 7 días') + ' hay <b>' + r.val + ' excesos validados</b>' +
    (v == null ? '' : v === 0 ? ', igual que ' + (c.periodo === 'mes' ? 'en el mismo tramo del mes anterior' : 'en los 7 días previos') + ' (' + a.val + ')' :
      ', un <b>' + Math.abs(v) + '% ' + (v > 0 ? 'más' : 'menos') + '</b> que ' + (c.periodo === 'mes' ? 'en el mismo tramo del mes anterior' : 'en los 7 días previos') + ' (' + a.val + ')') + '.');
  if (r.total) out.push('El <b>' + pct(r.val, r.total) + '%</b> de las alertas del GPS terminó como exceso real; el resto se desestimó en la revisión' + (r.pen ? ' (quedan <b>' + r.pen + ' por revisar</b>)' : '') + '.');
  const top3 = c.ranking.filter(function(x) { return !/^sin asignaci/i.test(x.nombre); }).slice(0, 3);
  if (top3.length && r.val) {
    const suma = top3.reduce(function(s, x) { return s + x.val; }, 0);
    out.push('<b>' + infEsc_(top3[0].nombre) + '</b> encabeza ' + (c.periodo === 'mes' ? 'el mes' : 'la semana') + ' con ' + top3[0].val + ' validados; los ' + top3.length + ' primeros conductores suman el <b>' + pct(suma, r.val) + '%</b> del total.');
  }
  const sinAsig = c.ranking.filter(function(x) { return /^sin asignaci/i.test(x.nombre); })[0];
  if (sinAsig) out.push('<b>' + sinAsig.val + '</b> excesos validados no tienen conductor asignado (' + pct(sinAsig.val, r.val) + '%).');
  const zs = Object.keys(c.zonas).sort(function(x, y) { return c.zonas[y] - c.zonas[x]; });
  if (zs.length) out.push('La mayoría ocurre en <b>' + zs[0].toLowerCase().replace(/ \(.*\)/, '') + '</b>: ' + pct(c.zonas[zs[0]], r.val) + '% de los validados.');
  let mejor = 0, franja = null;
  for (let h = 0; h < 24; h += 3) { const n = c.porHora[h] + c.porHora[h + 1] + c.porHora[h + 2]; if (n > mejor) { mejor = n; franja = h; } }
  if (franja != null) out.push('La franja con más excesos es <b>' + ('0' + franja).slice(-2) + ':00–' + ('0' + (franja + 3)).slice(-2) + ':00</b> (' + pct(mejor, r.val) + '%).');
  if (c.maxEx) out.push('Mayor exceso: <b>+' + c.maxEx.exc + ' km/h</b> (' + c.maxEx.vel + ' en zona de ' + c.maxEx.lim + '), ' + (/^sin asignaci/i.test(c.maxEx.conductor) ? 'conductor sin asignar' : infEsc_(c.maxEx.conductor)) + ', ' + infCorta_(c.maxEx.dia) + '.');
  return out;
}

// ---------- Gráficos (imágenes PNG generadas por Google en el servidor) ----------
// tipo 'diario': solo el gráfico de hoy por conductor. 'semana'/'mes': evolución, conductores, vía y hora.
function infGraficos_(c, tipo) {
  const C = INF_COLORES, img = {};
  const W = 640;
  let dt;
  if (tipo === 'diario') {
    const l = c.conductores.slice(0, 15);
    if (l.length) {
      dt = Charts.newDataTable().addColumn(Charts.ColumnType.STRING, 'Conductor')
        .addColumn(Charts.ColumnType.NUMBER, 'Mañana').addColumn(Charts.ColumnType.NUMBER, 'Tarde');
      l.forEach(function(x) { dt.addRow([x.nombre, x.man, x.tar]); });
      img.hoy = Charts.newBarChart().setDataTable(dt.build()).setStacked().setColors(['#f59e0b', '#dc2626'])
        .setDimensions(W, 70 + l.length * 30).setLegendPosition(Charts.Position.BOTTOM)
        .build().getAs('image/png').setName('hoy.png');
    }
    return img;
  }
  // 1) Evolución diaria: validadas vs desestimadas/por revisar (barras apiladas)
  dt = Charts.newDataTable().addColumn(Charts.ColumnType.STRING, 'Día')
    .addColumn(Charts.ColumnType.NUMBER, 'Validadas').addColumn(Charts.ColumnType.NUMBER, 'Desestimadas o por revisar');
  c.porDia.forEach(function(d) { dt.addRow([infCorta_(d.dia), d.val, d.total - d.val]); });
  img.diaria = Charts.newColumnChart().setDataTable(dt.build()).setStacked().setColors([C.val, '#cbd5e1'])
    .setDimensions(W, 280).setLegendPosition(Charts.Position.BOTTOM).setXAxisTitle('').setYAxisTitle('Alertas')
    .build().getAs('image/png').setName('diaria.png');
  // 2) Top conductores del período (barras horizontales)
  const top = c.ranking.slice(0, 10);
  if (top.length) {
    dt = Charts.newDataTable().addColumn(Charts.ColumnType.STRING, 'Conductor')
      .addColumn(Charts.ColumnType.NUMBER, 'Validados').addColumn(Charts.ColumnType.NUMBER, 'Desestimados o por revisar');
    top.forEach(function(x) { dt.addRow([x.nombre, x.val, x.total - x.val]); });
    img.conductores = Charts.newBarChart().setDataTable(dt.build()).setStacked().setColors([C.val, '#cbd5e1'])
      .setDimensions(W, 60 + top.length * 32).setLegendPosition(Charts.Position.BOTTOM)
      .build().getAs('image/png').setName('conductores.png');
  }
  // 3) Tipo de vía (torta)
  const orden = ['Zona urbana (≤ 50)', 'Otras vías (60–70)', 'Carretera (≥ 80)', 'Sin dato'];
  const colZ = { 'Zona urbana (≤ 50)': C.marca, 'Otras vías (60–70)': '#7c3aed', 'Carretera (≥ 80)': '#2563eb', 'Sin dato': '#94a3b8' };
  const zs = orden.filter(function(k) { return c.zonas[k]; });
  if (zs.length) {
    dt = Charts.newDataTable().addColumn(Charts.ColumnType.STRING, 'Tipo de vía').addColumn(Charts.ColumnType.NUMBER, 'Validados');
    zs.forEach(function(k) { dt.addRow([k, c.zonas[k]]); });
    img.via = Charts.newPieChart().setDataTable(dt.build()).setColors(zs.map(function(k) { return colZ[k]; }))
      .setDimensions(310, 230).setLegendPosition(Charts.Position.RIGHT).build().getAs('image/png').setName('via.png');
  }
  // 4) Hora del día (validados del período)
  dt = Charts.newDataTable().addColumn(Charts.ColumnType.STRING, 'Hora').addColumn(Charts.ColumnType.NUMBER, 'Validados');
  for (let h = 6; h <= 22; h++) dt.addRow([('0' + h).slice(-2) + 'h', c.porHora[h]]);
  img.hora = Charts.newColumnChart().setDataTable(dt.build()).setColors([C.marca]).setDimensions(310, 230)
    .setLegendPosition(Charts.Position.NONE).build().getAs('image/png').setName('hora.png');
  return img;
}

// ---------- HTML del correo ----------
function infEsc_(s) { return String(s == null ? '' : s).replace(/[&<>"]/g, function(c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); }
function infFechaLarga_(iso) {
  const meses = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  return +iso.slice(8, 10) + ' de ' + meses[+iso.slice(5, 7) - 1] + ' de ' + iso.slice(0, 4);
}
function infCorta_(iso) { return iso.slice(8, 10) + '/' + iso.slice(5, 7); }
function infPct_(a, b) { return b ? Math.round(a * 100 / b) + '%' : '—'; }

// Piezas comunes a los dos informes
function infPiezas_() {
  const C = INF_COLORES;
  const P = { C: C };
  P.td = 'padding:7px 10px;border-bottom:1px solid #e2e8f0;font-size:14px;';
  P.th = 'padding:7px 10px;border-bottom:2px solid #0f172a;font-size:12px;text-transform:uppercase;letter-spacing:.4px;color:' + C.suave + ';text-align:center;';
  P.kpi = function(valor, etq, color) {
    return '<td style="padding:12px;text-align:center;background:#f8fafc;border-radius:8px;width:25%">' +
      '<div style="font-size:30px;font-weight:800;color:' + color + ';line-height:1.1">' + valor + '</div>' +
      '<div style="font-size:12px;color:' + C.suave + ';margin-top:4px">' + etq + '</div></td>';
  };
  P.kpis = function(cel) { return '<table role="presentation" width="100%" cellspacing="8" cellpadding="0" style="border-collapse:separate"><tr>' + cel.join('') + '</tr></table>'; };
  P.h2 = function(t) { return '<h2 style="font-size:15px;margin:24px 0 10px;color:' + C.tinta + ';border-left:4px solid ' + C.marca + ';padding-left:8px">' + t + '</h2>'; };
  P.chip = function(est) {
    const m = { val: ['Validado', C.val, '#fee2e2'], pen: ['Por revisar', '#b45309', '#fef3c7'], des: ['Desestimado', C.suave, '#f1f5f9'] }[est];
    return '<span style="display:inline-block;padding:2px 8px;border-radius:10px;font-size:12px;font-weight:700;color:' + m[1] + ';background:' + m[2] + '">' + m[0] + '</span>';
  };
  P.n = function(x, color) { return x ? '<b style="color:' + color + '">' + x + '</b>' : '<span style="color:#cbd5e1">0</span>'; };
  P.nota = function(t) { return '<p style="font-size:12px;color:' + C.suave + ';margin:6px 0 0">' + t + '</p>'; };
  P.marco = function(titulo, sub, cuerpo, enviadoPor) {
    return '<!DOCTYPE html><html><body style="margin:0;padding:0;background:#f1f5f9">' +
      '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#f1f5f9"><tr><td align="center" style="padding:20px 10px">' +
      '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="max-width:680px;background:#ffffff;border-radius:12px;font-family:Segoe UI,Arial,sans-serif;color:' + C.tinta + '">' +
      '<tr><td style="background:#0b1220;border-radius:12px 12px 0 0;padding:18px 24px">' +
      '<div style="font-size:12px;letter-spacing:1px;color:' + C.marca + ';font-weight:700">ON STREET · GESTIÓN DE RIESGO</div>' +
      '<div style="font-size:22px;font-weight:800;color:#ffffff;margin-top:4px">' + titulo + '</div>' +
      '<div style="font-size:13px;color:#cbd5e1;margin-top:2px">' + sub + '</div></td></tr>' +
      '<tr><td style="padding:12px 20px 24px">' + cuerpo +
      '<p style="font-size:11px;color:#94a3b8;margin:24px 0 0;border-top:1px solid #e2e8f0;padding-top:10px">Fuente: alertas de exceso del GPS (Orvis) registradas en el Unificador y revisadas por los jefes de operaciones en el Dashboard OnStreet. ' +
      '«Validado» = exceso confirmado; «Desestimado» = descartado en la revisión (p. ej., límite mal asignado); «Por revisar» = aún sin decisión.' + (enviadoPor ? ' Enviado por ' + infEsc_(enviadoPor) + '.' : '') + '</p>' +
      '</td></tr></table></td></tr></table></body></html>';
  };
  return P;
}

// ===== INFORME DIARIO: cuántos excesos, de qué conductor y cuántas veces; mañana / tarde; vs día anterior =====
// src(nombre) → cómo se referencia cada gráfico: 'cid:nombre' en el correo, o data:URL en la vista previa.
function infHtmlDiario_(c, src, enviadoPor) {
  const P = infPiezas_(), C = P.C, td = P.td, th = P.th, r = c.rHoy;
  const ayerTxt = c.ayer ? infCorta_(c.ayer) : '';
  const varTxt = function(v) {
    if (v == null) return '<span style="color:' + C.suave + '">sin dato</span>';
    if (v === 0) return '<b>igual</b>';
    return '<b style="color:' + (v > 0 ? C.val : '#16a34a') + '">' + (v > 0 ? '▲ +' : '▼ ') + v + '%</b>';
  };
  const kpiVar = '<td style="padding:12px;text-align:center;background:#f8fafc;border-radius:8px;width:25%">' +
    '<div style="font-size:26px;font-weight:800;line-height:1.1">' + varTxt(c.varMH) + '</div>' +
    '<div style="font-size:12px;color:' + C.suave + ';margin-top:4px">vs ' + (c.ayer ? ayerTxt : 'día anterior') + (c.corte ? '<br>a la misma hora' : '') + '</div></td>';
  let h = P.kpis([P.kpi(r.exc, 'excesos<br>hoy', C.val), P.kpi(r.man, 'en la mañana<br>(antes de 12:00)', C.tinta),
    P.kpi(r.tar, 'en la tarde<br>(desde 12:00)', C.tinta), kpiVar]);

  // Frase resumen
  let f = '';
  if (!r.exc) f = 'Hoy no hay excesos' + (r.des ? ' (' + r.des + ' alertas del GPS fueron desestimadas)' : '') + '.';
  else {
    f = 'Hoy van <b>' + r.exc + ' excesos</b> de <b>' + c.conductores.length + ' conductor' + (c.conductores.length === 1 ? '' : 'es') + '</b>: ' +
      r.man + ' en la mañana y ' + r.tar + ' en la tarde.';
    if (r.pen) f += ' De ellos, <b style="color:' + C.val + '">' + r.val + ' están validados</b> y <b style="color:' + C.pen + '">' + r.pen + ' por revisar</b>.';
    else f += ' Todos están validados.';
  }
  if (c.ayer) {
    f += ' El ' + ayerTxt + ' ' + (c.corte ? 'a esta misma hora (' + c.corte + ') iban <b>' + c.rAyerMH.exc + '</b>' : 'hubo <b>' + c.rAyerMH.exc + '</b>') +
      (c.varMH == null ? '' : c.varMH === 0 ? ', igual que hoy' : ', así que hoy hay un <b>' + Math.abs(c.varMH) + '% ' + (c.varMH > 0 ? 'más' : 'menos') + '</b>') + '.';
    if (c.corte && c.rAyer.exc !== c.rAyerMH.exc) f += ' Ese día cerró con <b>' + c.rAyer.exc + '</b> excesos.';
  }
  if (r.des) f += ' <span style="color:' + C.suave + '">No se cuentan ' + r.des + ' alertas desestimadas.</span>';
  h += '<p style="font-size:14px;line-height:1.5;margin:8px 4px 0">' + f + '</p>';
  if (!r.exc) return P.marco('Excesos de velocidad · informe diario', infFechaLarga_(c.hoy) + (c.corte ? ' · corte ' + c.corte : ''), h, enviadoPor);

  // Por conductor
  const fCant = function(n, color) { return n ? '<b style="color:' + color + '">' + n + '</b>' : '<span style="color:#cbd5e1">0</span>'; };
  const fAyer = function(x) {
    const d = x.total - x.ayer;
    return '<span style="color:' + C.suave + '">' + x.ayer + '</span>' + (d > 0 ? ' <span style="font-size:11px;color:' + C.val + '">▲</span>' : d < 0 ? ' <span style="font-size:11px;color:#16a34a">▼</span>' : '');
  };
  h += P.h2('Excesos por conductor') +
    (src('hoy') ? '<img src="' + src('hoy') + '" width="640" alt="Excesos de hoy por conductor, mañana y tarde" style="display:block;max-width:100%;height:auto;border:0;margin-bottom:6px">' : '') +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse">' +
    '<tr><td style="' + th + 'text-align:left">Conductor</td><td style="' + th + '">Mañana</td><td style="' + th + '">Tarde</td><td style="' + th + '">Total</td><td style="' + th + '">' + (c.ayer ? 'Día ' + ayerTxt : 'Día ant.') + '</td><td style="' + th + '">Máx.</td></tr>' +
    c.conductores.map(function(x) {
      return '<tr><td style="' + td + '">' + infEsc_(x.nombre) + '<div style="color:' + C.suave + ';font-size:12px">' + infEsc_(Object.keys(x.patentes).join(', ')) +
        (x.pen ? ' · <span style="color:' + C.pen + '">' + x.pen + ' por revisar</span>' : '') + '</div></td>' +
        '<td style="' + td + 'text-align:center">' + fCant(x.man, C.tinta) + '</td>' +
        '<td style="' + td + 'text-align:center">' + fCant(x.tar, C.tinta) + '</td>' +
        '<td style="' + td + 'text-align:center;font-size:16px"><b style="color:' + C.val + '">' + x.total + '</b></td>' +
        '<td style="' + td + 'text-align:center">' + fAyer(x) + '</td>' +
        '<td style="' + td + 'text-align:center">' + (x.excMax != null ? '+' + x.excMax : '—') + '</td></tr>';
    }).join('') +
    '<tr><td style="' + td + 'font-weight:800">Total</td><td style="' + td + 'text-align:center;font-weight:800">' + r.man + '</td>' +
    '<td style="' + td + 'text-align:center;font-weight:800">' + r.tar + '</td><td style="' + td + 'text-align:center;font-weight:800;font-size:16px;color:' + C.val + '">' + r.exc + '</td>' +
    '<td style="' + td + 'text-align:center;font-weight:800;color:' + C.suave + '">' + c.rAyer.exc + '</td><td style="' + td + '"></td></tr></table>' +
    P.nota('Total = validados + por revisar. «Día ' + (ayerTxt || 'anterior') + '»: excesos de ese conductor el día anterior completo (▲ hoy tiene más, ▼ hoy tiene menos). Máx.: mayor exceso de hoy (km/h sobre el límite).' +
      (c.condSoloDes ? ' Otros ' + c.condSoloDes + ' conductores tuvieron solo alertas desestimadas.' : ''));

  // Por vehículo
  h += P.h2('Excesos por vehículo') +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse">' +
    '<tr><td style="' + th + 'text-align:left">Patente</td><td style="' + th + 'text-align:left">Cliente · conductor</td><td style="' + th + '">Mañana</td><td style="' + th + '">Tarde</td><td style="' + th + '">Total</td></tr>' +
    c.vehiculos.map(function(v) {
      return '<tr><td style="' + td + 'font-weight:700;white-space:nowrap">' + infEsc_(v.clave) + '</td>' +
        '<td style="' + td + '">' + (v.cliente ? '<span style="color:' + C.suave + '">' + infEsc_(v.cliente) + ' · </span>' : '') + infEsc_(Object.keys(v.conductores).join(', ')) + '</td>' +
        '<td style="' + td + 'text-align:center">' + fCant(v.man, C.tinta) + '</td>' +
        '<td style="' + td + 'text-align:center">' + fCant(v.tar, C.tinta) + '</td>' +
        '<td style="' + td + 'text-align:center"><b style="color:' + C.val + '">' + v.total + '</b></td></tr>';
    }).join('') + '</table>';

  // Detalle
  h += P.h2('Detalle de cada exceso') +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse">' +
    '<tr><td style="' + th + 'text-align:left">Hora</td><td style="' + th + 'text-align:left">Conductor</td><td style="' + th + '">Vel. / límite</td><td style="' + th + '">Exceso</td><td style="' + th + '">Estado</td></tr>' +
    c.detalle.map(function(e, k) {
      const corteTramo = k > 0 && (c.detalle[k - 1].hora < INF_MEDIODIA) && !(e.hora < INF_MEDIODIA);
      return (k === 0 && e.hora < INF_MEDIODIA ? '<tr><td colspan="5" style="padding:8px 10px 4px;font-size:12px;font-weight:700;color:' + C.marca + '">MAÑANA</td></tr>' : '') +
        (corteTramo || (k === 0 && !(e.hora < INF_MEDIODIA)) ? '<tr><td colspan="5" style="padding:12px 10px 4px;font-size:12px;font-weight:700;color:' + C.marca + '">TARDE</td></tr>' : '') +
        '<tr><td style="' + td + '">' + infEsc_(e.hhmm) + '</td>' +
        '<td style="' + td + '">' + infEsc_(e.conductor) + ' <span style="color:' + C.suave + ';font-size:12px">' + infEsc_(e.patente) + '</span></td>' +
        '<td style="' + td + 'text-align:center">' + (e.vel != null ? e.vel : '—') + ' / ' + (e.lim != null ? e.lim : '—') + '</td>' +
        '<td style="' + td + 'text-align:center"><b>' + (e.exc != null ? '+' + e.exc : '—') + '</b></td>' +
        '<td style="' + td + 'text-align:center">' + P.chip(e.estado) + '</td></tr>';
    }).join('') + '</table>';
  return P.marco('Excesos de velocidad · informe diario', infFechaLarga_(c.hoy) + (c.corte ? ' · corte ' + c.corte : ''), h, enviadoPor);
}

// ===== INFORME DETALLADO: evolución semanal o mensual =====
function infHtmlDetallado_(c, src, enviadoPor, corte) {
  const P = infPiezas_(), C = P.C, td = P.td, th = P.th;
  const r = c.rPer, a = c.rAnt, esMes = c.periodo === 'mes';
  const im = function(n, w, alt) { return src(n) ? '<img src="' + src(n) + '" width="' + w + '" alt="' + alt + '" style="display:block;max-width:100%;height:auto;border:0">' : ''; };
  const flecha = function(x, y) {
    if (y == null || x == null || x === y) return '';
    const sube = x > y; // más excesos = peor (rojo)
    return ' <span style="font-size:12px;color:' + (sube ? C.val : '#16a34a') + '">' + (sube ? '▲' : '▼') + '</span>';
  };
  const fila = function(etq, f, comparar) {
    return '<tr><td style="' + td + 'color:' + C.suave + '">' + etq + '</td>' +
      '<td style="' + td + 'text-align:center">' + f(r) + (comparar ? flecha(comparar(r), comparar(a)) : '') + '</td>' +
      '<td style="' + td + 'text-align:center;color:' + C.suave + '">' + f(a) + '</td></tr>';
  };
  const tablaComp = '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse">' +
    '<tr><td style="' + th + 'text-align:left"></td><td style="' + th + '">' + infEtiquetaPer_(c) + '<br><span style="text-transform:none;font-weight:400">' + infCorta_(c.ini) + ' – ' + infCorta_(c.hoy) + '</span></td>' +
    '<td style="' + th + '">' + infEtiquetaAnt_(c) + '<br><span style="text-transform:none;font-weight:400">' + infCorta_(c.antIni) + ' – ' + infCorta_(c.antFin) + '</span></td></tr>' +
    fila('Alertas registradas', function(x) { return x.total; }) +
    fila('<b style="color:' + C.val + '">Validadas (exceso real)</b>', function(x) { return '<b>' + x.val + '</b>'; }, function(x) { return x.val; }) +
    fila('Desestimadas', function(x) { return x.des; }) +
    fila('Por revisar', function(x) { return x.pen ? '<b style="color:' + C.pen + '">' + x.pen + '</b>' : '0'; }) +
    fila('% validadas', function(x) { return infPct_(x.val, x.total); }) +
    fila('Exceso promedio (validadas)', function(x) { return x.excProm != null ? '+' + x.excProm + ' km/h' : '—'; }, function(x) { return x.excProm; }) +
    fila('Exceso máximo (validadas)', function(x) { return x.excMax != null ? '+' + x.excMax + ' km/h' : '—'; }) +
    fila('Conductores con validados', function(x) { return x.conductores; }, function(x) { return x.conductores; }) + '</table>' +
    P.nota('▲ rojo = empeora respecto del período anterior · ▼ verde = mejora.');
  const concl = '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="background:#fff7ed;border-left:4px solid ' + C.marca + ';border-radius:6px;margin-top:10px"><tr><td style="padding:12px 16px">' +
    '<div style="font-size:13px;font-weight:800;color:' + C.marca + ';letter-spacing:.5px;margin-bottom:6px">CONCLUSIONES</div>' +
    infConclusiones_(c).map(function(t) { return '<div style="font-size:14px;line-height:1.45;margin:4px 0">• ' + t + '</div>'; }).join('') + '</td></tr></table>';
  const top = c.ranking.slice(0, 10);
  const tablaCond = top.length ? '<table role="presentation" width="100%" cellspacing="0" cellpadding="0" style="border-collapse:collapse;margin-top:6px">' +
    '<tr><td style="' + th + 'text-align:left">Conductor</td><td style="' + th + '">' + (esMes ? 'Mes' : '7 días') + '</td><td style="' + th + '">Hoy</td><td style="' + th + '">Máx.</td></tr>' +
    top.map(function(x, k) {
      return '<tr><td style="' + td + '"><span style="color:' + C.suave + '">' + (k + 1) + '.</span> ' + infEsc_(x.nombre) + '</td>' +
        '<td style="' + td + 'text-align:center"><b style="color:' + C.val + '">' + x.val + '</b> <span style="color:' + C.suave + '">/ ' + x.total + '</span></td>' +
        '<td style="' + td + 'text-align:center">' + (x.hoyVal ? '<b style="color:' + C.val + '">' + x.hoyVal + '</b>' : '0') + '</td>' +
        '<td style="' + td + 'text-align:center">' + (x.excMax != null ? '+' + x.excMax : '—') + '</td></tr>';
    }).join('') + '</table>' + P.nota('Validados / alertas del conductor en el período. Máx.: mayor exceso validado (km/h sobre el límite).' +
      (c.ranking.length > 10 ? ' Top 10 de ' + c.ranking.length + ' conductores.' : '')) : '<p style="font-size:14px;color:' + C.suave + '">Sin excesos validados en el período.</p>';
  const cuerpo = P.kpis([P.kpi(r.val, 'excesos validados', C.val), P.kpi(infPct_(r.val, r.total), 'de las alertas<br>se validaron', C.tinta),
      P.kpi(r.excProm != null ? '+' + r.excProm : '—', 'km/h sobre el límite<br>(promedio)', C.tinta), P.kpi(r.conductores, 'conductores con<br>excesos validados', C.tinta)]) +
    concl +
    P.h2('Comparación con el período anterior') + tablaComp +
    P.h2('Evolución diaria (últimos ' + c.porDia.length + ' días)') + im('diaria', 640, 'Evolución diaria de excesos') +
    P.h2('Excesos por conductor (' + (esMes ? 'mes en curso' : 'últimos 7 días') + ')') + im('conductores', 640, 'Excesos por conductor') + tablaCond +
    P.h2('¿Dónde y a qué hora? (validados del período)') +
    '<table role="presentation" width="100%" cellspacing="0" cellpadding="0"><tr>' +
    '<td width="50%" valign="top">' + (Object.keys(c.zonas).length ? '<div style="font-size:12px;color:' + C.suave + ';text-align:center">Por tipo de vía</div>' + im('via', 310, 'Por tipo de vía') : '') + '</td>' +
    '<td width="50%" valign="top"><div style="font-size:12px;color:' + C.suave + ';text-align:center">Por hora del día</div>' + im('hora', 310, 'Por hora del día') + '</td></tr></table>';
  return P.marco('Excesos de velocidad · análisis ' + (esMes ? 'mensual' : 'semanal'),
    infCorta_(c.ini) + ' al ' + infFechaLarga_(c.hoy) + (corte ? ' · corte ' + corte : ''), cuerpo, enviadoPor);
}

// ---------- Envío ----------
// tipo: 'diario' | 'semana' | 'mes'
function infNormTipo_(t) { return t === 'mes' || t === 'semana' ? t : 'diario'; }
function infAsunto_(c, tipo) {
  if (tipo === 'diario') {
    return 'Excesos de velocidad · informe diario ' + infCorta_(c.hoy) + (c.corte ? ' (' + c.corte + ')' : '') + ': ' + c.rHoy.exc + ' excesos' +
      (c.varMH == null ? '' : ' (' + (c.varMH > 0 ? '+' : '') + c.varMH + '% vs ' + infCorta_(c.ayer) + ')');
  }
  const v = c.rAnt.val ? Math.round((c.rPer.val - c.rAnt.val) * 100 / c.rAnt.val) : null;
  return 'Excesos de velocidad · análisis ' + (tipo === 'mes' ? 'mensual' : 'semanal') + ' ' + infCorta_(c.ini) + '–' + infCorta_(c.hoy) + ': ' +
    c.rPer.val + ' validados' + (v == null ? '' : ' (' + (v > 0 ? '+' : '') + v + '%)');
}
function infHtmlTipo_(c, tipo, src, enviadoPor, corte) {
  return tipo === 'diario' ? infHtmlDiario_(c, src, enviadoPor) : infHtmlDetallado_(c, src, enviadoPor, corte);
}
function infPreparar_(tipo) {
  tipo = infNormTipo_(tipo);
  const ahora = new Date();
  const hoy = Utilities.formatDate(ahora, INF_ZONA, 'yyyy-MM-dd');
  const corte = Utilities.formatDate(ahora, INF_ZONA, 'HH:mm');
  const ex = infLeerExcesos_();
  const c = tipo === 'diario' ? infCalcularDiario_(ex, hoy, corte) : infCalcular_(ex, hoy, tipo === 'mes' ? 'mes' : 'semana');
  return { tipo: tipo, hoy: hoy, corte: corte, c: c, img: infGraficos_(c, tipo), asunto: infAsunto_(c, tipo) };
}
function infLimpiarCorreos_(lista) {
  return (lista || []).map(function(s) { return String(s).trim().toLowerCase(); })
    .filter(function(s, k, a) { return /^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$/.test(s) && a.indexOf(s) === k; });
}
// destinatarios: arreglo de correos. Devuelve { ok, enviadoA, asunto }.
function enviarInformeExcesos_(destinatarios, enviadoPor, tipo) {
  const lista = infLimpiarCorreos_(destinatarios);
  if (!lista.length) throw new Error('No hay destinatarios válidos');
  const p = infPreparar_(tipo);
  const imgs = {}; Object.keys(p.img).forEach(function(k) { if (p.img[k]) imgs[k] = p.img[k]; });
  MailApp.sendEmail({ to: lista.join(','), subject: p.asunto, name: 'OnStreet · Excesos de velocidad',
    htmlBody: infHtmlTipo_(p.c, p.tipo, function(n) { return imgs[n] ? 'cid:' + n : ''; }, enviadoPor, p.corte), inlineImages: imgs,
    body: p.asunto + '. Ábrelo en un cliente de correo que muestre HTML.' });
  return { ok: true, enviadoA: lista, asunto: p.asunto };
}
// Vista previa (mismo HTML, con los gráficos incrustados como data:URL para verlos en el navegador)
function vistaInformeExcesos_(tipo) {
  const p = infPreparar_(tipo);
  return { asunto: p.asunto, html: infHtmlTipo_(p.c, p.tipo, function(n) { return p.img[n] ? 'data:image/png;base64,' + Utilities.base64Encode(p.img[n].getBytes()) : ''; }, '', p.corte) };
}

// ---------- Funciones que llama el dashboard (botones "Informe diario" e "Informe detallado" de la pestaña Excesos) ----------
// params.tipo: 'diario' (por defecto), 'semana' o 'mes'
const INF_PROP_DEST = 'INFORME_EXCESOS_DESTINATARIOS';
const INF_DEST_DEF = ['rvera@onstreet.cl', 'aarancibia@onstreet.cl'];
function getInformeExcesosConfig(params) {
  const u = verificarToken_((params && params.token) || null);
  if (!u) return { error: 'token_invalido' };
  const g = PropertiesService.getScriptProperties().getProperty(INF_PROP_DEST);
  return { destinatarios: g ? JSON.parse(g) : INF_DEST_DEF };
}
function getInformeExcesosVista(params) {
  const u = verificarToken_((params && params.token) || null);
  if (!u) return { error: 'token_invalido' };
  try { return vistaInformeExcesos_(params && params.tipo); } catch (e) { return { error: String(e && e.message || e) }; }
}
function enviarInformeExcesos(params) {
  const u = verificarToken_((params && params.token) || null);
  if (!u) return { error: 'token_invalido' };
  let dest = params && params.destinatarios;
  if (typeof dest === 'string') dest = dest.split(/[\s,;]+/);
  const lista = infLimpiarCorreos_(dest);
  if (!lista.length) return { error: 'Agrega al menos un correo válido' };
  if (lista.length > 30) return { error: 'Máximo 30 destinatarios' };
  PropertiesService.getScriptProperties().setProperty(INF_PROP_DEST, JSON.stringify(lista)); // queda guardada para la próxima vez
  try { return enviarInformeExcesos_(lista, u.nombre || u.email || '', params && params.tipo); } catch (e) { return { error: String(e && e.message || e) }; }
}

// PRUEBAS desde el editor: envían el informe solo a Sebastián.
function probarInformeDiario() { Logger.log(JSON.stringify(enviarInformeExcesos_(['sibacache@onstreet.cl'], 'prueba desde el editor', 'diario'))); }
function probarInformeSemanal() { Logger.log(JSON.stringify(enviarInformeExcesos_(['sibacache@onstreet.cl'], 'prueba desde el editor', 'semana'))); }
function probarInformeMensual() { Logger.log(JSON.stringify(enviarInformeExcesos_(['sibacache@onstreet.cl'], 'prueba desde el editor', 'mes'))); }

// Para pruebas fuera de Apps Script (Node)
if (typeof module !== 'undefined') module.exports = { infNormalizar_: infNormalizar_, infCalcular_: infCalcular_, infCalcularDiario_: infCalcularDiario_, infHtmlDiario_: infHtmlDiario_, infHtmlDetallado_: infHtmlDetallado_, infConclusiones_: infConclusiones_, infAsunto_: infAsunto_ };
