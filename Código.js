/**
 * ON STREET — Apps Script v18
 */
// Proyecto conectado con VS Code mediante clasp

const SHEETS = {
  unificador:           '1IzNAVAWVB38YJ1Iy9ZLDhCAJ8xjIDlBbYXI7L9Nc3Sc',
  supervisiones:        '1Ox_gLRbPqVxxuFt2b5lJ5lvPtrXhIy7RNSworQd8Kog',
  bitacora:             '1juemCEa5J9oHyKEWbH0dui2OO6x3sk7qZINqOVedoic',
  finalizados:          '1wNm1No20TkwfZKcC1JtpMdnJ-hA5raWT78C9-hc9C0Y',
  dashboardApi:         '1sr4hSF3GJwdvoOqCSL8lDOUhvt2uPHjiB8vA16VncXw',
  gpsRealTime:          '1r5r9p2byBh15ovWwpgL75FTLUxD6Zlb-HmFtCqPhu3k',
  informesGPS:          '1sbkeem-7PiPpfYsZByzosdrcacsdKQqSYbiQRKuRakY',
  transformCalendarios: '1vtTdj3RSdTNhYPVlpuzQ5bY7_D3aMRFyTiQWlb2oMRI',
  flotaPanel:           '1wcSDazwh82as49Ti1tFKiFdPY1D8od42dxGUHFWFW_A',
  iniciosNuevo:         '1e9T1xnXJeE9ayTfNqqeEHGV-fR17QV9Kurclz94wmZY'  // "Inicios de Rutas" (nueva forma de inicio)
};

// Nueva forma de inicio/término de ruta (en prueba): se leen EN ADICIÓN a
// "Inicio de Ruta" / "Termino de Ruta" del Unificador, sin reemplazarlas.
const INICIOS_NUEVO_TAB = 'Inicio';                 // en SHEETS.iniciosNuevo
const FINALIZADOS_SHEET_TAB = 'Finalizados';        // en SHEETS.finalizados
const FINALIZADOS_FILAS_RECIENTES = 3000;           // la hoja es enorme: solo se leen las últimas filas

// La pestaña de supervisiones cambia cada año ("Resumen Supervisiones 2026",
// "Resumen Supervisiones 2027", ...). Se usa la del año en curso y, si todavía
// no existe (primeros días de enero), la del año anterior.
const SUPERVISIONES_TAB_PREFIX = 'Resumen Supervisiones ';

function supervisionesTab_(ss) {
  ss = ss || SpreadsheetApp.openById(SHEETS.supervisiones);
  const anio = new Date().getFullYear();
  if (ss.getSheetByName(SUPERVISIONES_TAB_PREFIX + anio)) return SUPERVISIONES_TAB_PREFIX + anio;
  if (ss.getSheetByName(SUPERVISIONES_TAB_PREFIX + (anio - 1))) return SUPERVISIONES_TAB_PREFIX + (anio - 1);
  return SUPERVISIONES_TAB_PREFIX + anio;
}

// Igual para el Panel Flota: "Panel 2026", "Panel 2027", ... Antes se leía la
// primera pestaña, que obligaba a reordenarlas a mano al cambiar de año.
function hojaPanelFlota_(ss) {
  const anio = new Date().getFullYear();
  return ss.getSheetByName('Panel ' + anio) ||
         ss.getSheetByName('Panel ' + (anio - 1)) ||
         ss.getSheets()[0];
}

// Registros de prueba (p. ej. cliente "Cliente Prueba RV" o ID con "PRUEBA")
// que se cargan en las hojas reales y no deben aparecer en el dashboard.
function esRegistroPrueba_(valores) {
  return valores.some(function(v){ return /\bprueba\b/.test(normalize_(v)); });
}
const FINALIZADOS_TAB = 'Finalizados Dashboard'; // pestaña interna en Unificador
const CACHE_DURATION_SECONDS = 300;
const CACHE_GPS_SECONDS = 60;
const CACHE_MAX_BYTES = 95000;
const BITACORA_MONTHS_BACK = 12;
const FINALIZADOS_DAYS_BACK = 30;
const TENDENCIAS_DAYS_BACK = 60;
const KM_DAYS_BACK = 31;

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const source = params.source || null;
  const callback = params.callback || null;

  // Manifest para PWA / Add to Home Screen
  if (source === 'manifest') {
    const url = ScriptApp.getService().getUrl();
    const iconSvg = "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 512 512'%3E%3Crect width='512' height='512' rx='114' fill='%23E8521A'/%3E%3Ctext x='256' y='338' font-family='system-ui%2C-apple-system%2Csans-serif' font-size='224' font-weight='700' fill='white' text-anchor='middle'%3EOS%3C/text%3E%3C/svg%3E";
    const manifest = {
      name: 'Dashboard On Street',
      short_name: 'Dashboard OS',
      description: 'Operación · Bitácora · Supervisiones · Kilómetros',
      start_url: url,
      id: url,
      scope: url,
      display: 'standalone',
      orientation: 'portrait-primary',
      background_color: '#f7f6f2',
      theme_color: '#E8521A',
      icons: [
        { src: iconSvg, sizes: 'any', type: 'image/svg+xml', purpose: 'any' },
        { src: iconSvg, sizes: 'any', type: 'image/svg+xml', purpose: 'maskable' }
      ]
    };
    return ContentService
      .createTextOutput(JSON.stringify(manifest))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // Si NO viene source, muestra el dashboard visual
  if (!source) {
    return HtmlService
      .createHtmlOutputFromFile('Index')
      .setTitle('Dashboard On Street')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  let result;

  const fechaParam = params.fecha || null;
  const fechaSuffix = fechaParam ? fechaParam : 'today';

  try {
    if (source === 'ping') {
      result = {
        ok: true,
        message: 'Apps Script v17 funcionando',
        time: new Date().toISOString(),
        user: Session.getActiveUser().getEmail() || '(sin email)'
      };

    } else if (source === 'login') {
      result = iniciarSesion(params.email || '', params.password || '');

    } else if (source === 'register') {
      result = registrarUsuario(params.nombre || '', params.email || '', params.password || '');

    } else if (source === 'logout') {
      result = cerrarSesion(params.token || null);

    } else if (source === 'reset_request') {
      result = solicitarReset(params.email || '');

    } else if (source === 'reset_confirm') {
      result = confirmarReset(params.token || '', params.password || '');

    } else if (source === 'all') {
      const tokenParam = params.token || null;
      const usuario = verificarToken_(tokenParam);
      if (!usuario) {
        result = { authError: 'token_invalido' };
      } else {
      function safeRead(fn, fallback) {
        try { return fn(); } catch (e) { return fallback !== undefined ? fallback : { error: e.toString() }; }
      }
      // Medición: cada sección deja su línea "[carga] ..." desde getCached;
      // acá se suman Monday y el total. Se ve en Ejecuciones → doGet.
      const tCarga = Date.now();
      const flotaInfo = safeRead(function() { return getCached('flota', readFlota, CACHE_DURATION_SECONDS); }, { flota: [], jefePorMovil: {}, jefePorNombre: {}, kams: [] });
      const tMonday = Date.now();
      // refrescarMonday=1 lo manda solo el botón "Actualizar ahora": consulta Monday en vivo.
      const forzarMonday = String(params.refrescarMonday || '') === '1';
      const mondayBundle = safeRead(function() { return readMondayParallelBundle_(forzarMonday); },{ mondaySupervisiones: {}, mondayPlanes: { planes: [], colEstadoId: null } });
      console.log('[carga] monday: ' + (Date.now() - tMonday) + ' ms');

      result = {
        unificador: safeRead(function() { return getCached('unificador_' + fechaSuffix, function() { return readUnificador(flotaInfo, fechaParam); }, CACHE_DURATION_SECONDS); }, null),
        gps:        safeRead(function() { return getCached('gps', function() { return readGPS(flotaInfo); }, CACHE_GPS_SECONDS); }, null),
        historico:  safeRead(function() { return getCached('historico_' + fechaSuffix, function() { return readFinalizados(fechaParam); }, CACHE_DURATION_SECONDS); }, null),
        supervisiones: safeRead(function() { return getCached('supervisiones', function() { return readSupervisiones(flotaInfo); }, CACHE_DURATION_SECONDS); }, null),
        mondaySupervisiones: mondayBundle.mondaySupervisiones,
        mondayPlanes: mondayBundle.mondayPlanes,
        bitacora:   safeRead(function() { return getCached('bitacora_' + fechaSuffix, function() { return readBitacora(fechaParam); }, CACHE_DURATION_SECONDS); }, null),
        segundaRuta: safeRead(function() { return getCached('segunda_ruta_' + fechaSuffix, function() { return readSegundaRuta(fechaParam); }, CACHE_DURATION_SECONDS); }, null),
        // kilómetros se carga bajo demanda vía source=kilometros para no ralentizar la carga inicial
        kams: flotaInfo.kams || [],
        usuario: usuario,
        fechaConsultada: fechaParam || formatDateISO(new Date()),
        lastUpdated: new Date().toISOString()
      };
      console.log('[carga] TOTAL datos: ' + (Date.now() - tCarga) + ' ms');
      }

    } else if (source === 'tab_operacion') {
      result = getTabOperacion({ token: params.token || null, fecha: params.fecha || null });

    } else if (source === 'tab_gps') {
      result = getTabGps({ token: params.token || null });

    } else if (source === 'tab_bitacora') {
      result = getTabBitacora({ token: params.token || null, fecha: params.fecha || null });

    } else if (source === 'tab_supervisiones') {
      result = getTabSupervisiones({ token: params.token || null });

    } else if (source === 'tab_planificacion') {
      result = getTabPlanificacion({ token: params.token || null });

    } else if (source === 'planificacion_add') {
      result = agregarPlanificacionSupervision({
        token: params.token || null,
        fecha: params.fecha || null,
        cliente: params.cliente || null,
        movil: params.movil || null,
        estado: params.estado || null,
        supervisores: params.supervisores || null
      });

    } else if (source === 'planificacion_delete') {
      result = eliminarPlanificacionSupervision({
        token: params.token || null,
        rowIndex: params.rowIndex || null,
        fecha: params.fecha || null,
        movil: params.movil || null
      });

    } else if (source === 'unificador') {
      result = {
        unificador: getCached(
          'unificador_' + fechaSuffix,
          function () {
            return readUnificador(
              getCached('flota', readFlota, CACHE_DURATION_SECONDS),
              fechaParam
            );
          },
          CACHE_DURATION_SECONDS
        ),
        lastUpdated: new Date().toISOString()
      };

    } else if (source === 'gps') {
      result = {
        gps: getCached(
          'gps',
          function () {
            return readGPS(getCached('flota', readFlota, CACHE_DURATION_SECONDS));
          },
          CACHE_GPS_SECONDS
        ),
        lastUpdated: new Date().toISOString()
      };

    } else if (source === 'historico') {
      result = {
        historico: getCached(
          'historico_' + fechaSuffix,
          function () { return readFinalizados(fechaParam); },
          CACHE_DURATION_SECONDS
        ),
        lastUpdated: new Date().toISOString()
      };

    } else if (source === 'supervisiones') {
      result = {
        supervisiones: getCached(
          'supervisiones',
          function () {
            return readSupervisiones(
              getCached('flota', readFlota, CACHE_DURATION_SECONDS)
            );
          },
          CACHE_DURATION_SECONDS
        ),
        lastUpdated: new Date().toISOString()
      };

    } else if (source === 'bitacora') {
      result = {
        bitacora: getCached(
          'bitacora_' + fechaSuffix,
          function () { return readBitacora(fechaParam); },
          CACHE_DURATION_SECONDS
        ),
        lastUpdated: new Date().toISOString()
      };

    } else if (source === 'kilometros') {
      result = {
        kilometros: getCached(
          'kilometros',
          function () {
            return readKilometros(
              getCached('flota', readFlota, CACHE_DURATION_SECONDS)
            );
          },
          CACHE_DURATION_SECONDS
        ),
        lastUpdated: new Date().toISOString()
      };

    } else if (source === 'flotaPanel') {
      result = {
        flotaPanel: getCached('flota_panel', readFlotaPanel, CACHE_DURATION_SECONDS),
        flotaPotenciales: getCached('flota_potenciales', readFlotaClientesPotenciales, CACHE_DURATION_SECONDS),
        lastUpdated: new Date().toISOString()
      };

    } else if (source === 'excesos') {
      result = getExcesosVelocidad({ token: params.token || null });

    } else if (source === 'excesos_nuevos') {
      result = getExcesosNuevos({ token: params.token || null });

    } else if (source === 'informe_excesos_config') {
      result = getInformeExcesosConfig({ token: params.token || null });

    } else if (source === 'informe_excesos_vista') {
      result = getInformeExcesosVista({ token: params.token || null, tipo: params.tipo || '' });

    } else if (source === 'informe_excesos_enviar') {
      result = enviarInformeExcesos({ token: params.token || null, tipo: params.tipo || '', destinatarios: params.destinatarios || '' });

    } else if (source === 'excesos_mlp') {
      result = getExcesosMLP({ token: params.token || null, dias: params.dias || '' });

    } else if (source === 'exceso_decidir') {
      result = decidirExcesoVelocidad({
        token: params.token || null, id: params.id || '', fila: params.fila || '',
        decision: params.decision || '', motivo: params.motivo || '', medida: params.medida || ''
      });

    } else if (source === 'exceso_gps') {
      result = revisarGpsExceso({ token: params.token || null, id: params.id || '', fila: params.fila || '' });

    } else if (source === 'exceso_verificar') {
      result = verificarLimiteExceso({
        token: params.token || null, id: params.id || '', fila: params.fila || '',
        resultado: params.resultado || '', limite: params.limite || '', comentario: params.comentario || ''
      });

    } else if (source === 'flota_mes_update') {
      result = actualizarFlotaMes({ token: params.token || null, fila: params.fila || null, mes: params.mes || null, valor: params.valor || '' });

    } else if (source === 'flota_potencial_update') {
      result = actualizarFlotaPotencial({ token: params.token || null, fila: params.fila || null, campo: params.campo || null, valor: params.valor || '' });

    } else if (source === 'flota_potencial_add') {
      result = agregarFlotaPotencial({ token: params.token || null, nombre: params.nombre || '' });

    } else if (source === 'flota_potencial_delete') {
      result = eliminarFlotaPotencial({ token: params.token || null, fila: params.fila || null, nombre: params.nombre || '' });

    } else if (source === 'update_inicio') {
      const rowIdx    = parseInt(e.parameter.rowIdx    || '0', 10);
      const conductor = e.parameter.conductor != null ? String(e.parameter.conductor) : null;
      const comuna    = e.parameter.comuna    != null ? String(e.parameter.comuna)    : null;
      const lugar     = e.parameter.lugar     != null ? String(e.parameter.lugar)     : null;
      result = updateInicioRuta(rowIdx, conductor, comuna, lugar);

    } else if (source === 'update_flota') {
      const cliente   = String(e.parameter.cliente   || '');
      const movil     = String(e.parameter.movil     || '');
      const conductor = String(e.parameter.conductor || '');
      result = updateFlotaConductor(cliente, movil, conductor);

    } else if (source === 'confirmar_titular') {
      var ctUser = params.token ? verificarToken_(params.token) : null;
      result = confirmarTitularDeHecho(
        String(e.parameter.cliente   || ''),
        String(e.parameter.movil     || ''),
        String(e.parameter.conductor || ''),
        String(e.parameter.rutas     || ''),
        String(e.parameter.desde     || ''),
        ctUser ? (ctUser.nombre || ctUser.email || '') : ''
      );

    } else if (source === 'alta_movil') {
      var amUser = verificarToken_(params.token || null);
      if (!amUser) { result = { error: 'token_invalido' }; }
      else {
        result = altaMovil({
          cliente: e.parameter.cliente, movil: e.parameter.movil,
          sucursal: e.parameter.sucursal, kam: e.parameter.kam,
          conductor: e.parameter.conductor, fechaInicio: e.parameter.fechaInicio
        });
      }

    } else if (source === 'baja_movil') {
      var bmUser = verificarToken_(params.token || null);
      if (!bmUser) { result = { error: 'token_invalido' }; }
      else {
        result = bajaMovil({
          movilId: e.parameter.movilId, fechaTermino: e.parameter.fechaTermino
        });
      }

    } else if (source === 'moviles_activos') {
      result = listarMovilesActivos({ token: params.token || null });

    } else if (source === 'reporte_perdida_ruta') {
      const cliente     = String(e.parameter.cliente     || '');
      const fechaInicio = String(e.parameter.fechaInicio || '');
      const fechaFin    = String(e.parameter.fechaFin    || '');
      result = readPerdidaRutaData(cliente, fechaInicio, fechaFin);

    } else if (source === 'notif_check_planes') {
      const ncToken = params.token || null;
      const ncUser  = verificarToken_(ncToken);
      if (!ncUser || String(ncUser.rol || '').toLowerCase().indexOf('admin') < 0) {
        result = { error: 'token_invalido' };
      } else {
        result = revisarYNotificarPlanesNuevos();
      }

    } else if (source === 'monday_update_plan') {
      const upToken  = params.token || null;
      const upUser   = verificarToken_(upToken);
      if (!upUser) {
        result = { error: 'token_invalido' };
      } else {
        const itemId  = String(params.itemId  || '');
        const colId_  = String(params.colId   || '');
        const newVal  = String(params.value   || '');
        result = updateMondayPlanEstado_(itemId, colId_, newVal);
      }

    } else if (source === 'monday_update_plan_local') {
      const upToken = params.token || null;
      const upUser  = verificarToken_(upToken);
      if (!upUser) {
        result = { error: 'token_invalido' };
      } else {
        const planKey = String(params.planKey || '');
        const newVal  = String(params.value   || '');
        if (!planKey || !newVal) {
          result = { error: 'missing_params' };
        } else {
          setEstadoLocal_(planKey, newVal);
          result = { ok: true };
        }
      }

    } else {
      result = { error: 'source no reconocido' };
    }

  } catch (err) {
    result = {
      error: err.toString(),
      stack: (err.stack || '').slice(0, 800)
    };
  }

  return respond(result, callback);
}

// Callable desde el HTML via google.script.run.getDashboardData(params)
function getDashboardData(params) {
  const token = (params && params.token) || null;
  const usuario = verificarToken_(token);
  if (!usuario) return { authError: 'token_invalido' };

  const fechaParam = (params && params.fecha) || null;
  const fechaSuffix = fechaParam || 'today';
  function safeRead(fn, fallback) {
    try { return fn(); } catch (e) { return (fallback !== undefined) ? fallback : { error: e.toString() }; }
  }
  const flotaInfo = safeRead(function() { return getCached('flota', readFlota, CACHE_DURATION_SECONDS); }, { flota: [], jefePorMovil: {}, jefePorNombre: {}, kams: [] });
  const forzarMonday = String((params && params.refrescarMonday) || '') === '1';
  const mondayBundle = safeRead(function() { return readMondayParallelBundle_(forzarMonday); }, { mondaySupervisiones: {}, mondayPlanes: { planes: [], colEstadoId: null } });
  return {
    unificador:   safeRead(function() { return getCached('unificador_'   + fechaSuffix, function() { return readUnificador(flotaInfo, fechaParam); },   CACHE_DURATION_SECONDS); }, null),
    gps:          safeRead(function() { return getCached('gps',                          function() { return readGPS(flotaInfo); },                      CACHE_GPS_SECONDS); },     null),
    historico:    safeRead(function() { return getCached('historico_'    + fechaSuffix, function() { return readFinalizados(fechaParam); },              CACHE_DURATION_SECONDS); }, null),
    supervisiones:safeRead(function() { return getCached('supervisiones',               function() { return readSupervisiones(flotaInfo); },             CACHE_DURATION_SECONDS); }, null),
    mondaySupervisiones: mondayBundle.mondaySupervisiones,
    mondayPlanes: mondayBundle.mondayPlanes,
    bitacora:     safeRead(function() { return getCached('bitacora_'     + fechaSuffix, function() { return readBitacora(fechaParam); },                 CACHE_DURATION_SECONDS); }, null),
    segundaRuta:  safeRead(function() { return getCached('segunda_ruta_' + fechaSuffix, function() { return readSegundaRuta(fechaParam); },              CACHE_DURATION_SECONDS); }, null),
    kams: flotaInfo.kams || [],
    usuario: usuario,
    fechaConsultada: fechaParam || formatDateISO(new Date()),
    lastUpdated: new Date().toISOString()
  };
}

// Callable desde el HTML via google.script.run.getKilometrosData()
function getKilometrosData() {
  function safeRead(fn) { try { return fn(); } catch (e) { return { error: e.toString() }; } }
  const flotaInfo = safeRead(function() { return getCached('flota', readFlota, CACHE_DURATION_SECONDS); });
  return {
    kilometros: safeRead(function() { return getCached('kilometros', function() { return readKilometros(flotaInfo); }, CACHE_DURATION_SECONDS); })
  };
}

// ============================================================================
// LECTOR: PANEL FLOTA (spreadsheet externo "Panel Flota On Street")
// Estructura real (confirmada por captura del sheet): bloques por cliente,
// cada uno con filas de vehículos y, al cierre del bloque, filas "Contrato"
// con datos/subtotales. Columnas: A Cliente, B N°OM, C Nombre Oficina,
// D Marca Modelo, E Año, F Patente, G Formato, H KMs, I..T ENE..DIC.
// Los móviles "Disponibles" y "Reemplazo" están al final del mismo listado,
// bajo los pseudo-clientes "On Street" y "Reemplazo", con el mismo formato.
// ============================================================================
var FLOTA_PANEL_MESES_ = ['ENE','FEB','MAR','ABR','MAY','JUN','JUL','AGO','SEP','OCT','NOV','DIC'];
var FLOTA_PANEL_COL_ = { cliente:0, om:1, oficina:2, marcaModelo:3, anio:4, patente:5, formato:6, kms:7, mesInicio:8 };
var FLOTA_PANEL_OFICINA_COORDS_ = [
  ['iquique', -20.22, -70.14], ['calama', -22.46, -68.93], ['antofagasta', -23.65, -70.40],
  ['copiapo', -27.37, -70.33], ['la serena', -29.91, -71.25], ['coquimbo', -29.96, -71.34],
  ['mlp', -31.77, -70.96], ['los pelambres', -31.77, -70.96],
  ['quinta cordillera', -32.83, -70.60], ['quillota', -32.88, -71.25], ['quilpue', -33.05, -71.44],
  ['vina del mar', -33.03, -71.55], ['valparaiso', -33.05, -71.63], ['quinta costa', -33.05, -71.63],
  ['lampa', -33.28, -70.87], ['santiago', -33.45, -70.66], ['merced', -33.44, -70.65], ['rm', -33.45, -70.66],
  ['maipu', -33.51, -70.76], ['talagante', -33.66, -70.93], ['san bernardo', -33.59, -70.70],
  ['san antonio', -33.59, -71.61], ['rancagua', -34.17, -70.74], ['o higgins', -34.17, -70.74],
  ['san fernando', -34.58, -70.99], ['curico', -34.98, -71.24], ['talca', -35.43, -71.66],
  ['linares', -35.85, -71.60], ['san carlos', -36.42, -71.96], ['nuble', -36.61, -72.10],
  ['chillan', -36.61, -72.10], ['concepcion', -36.83, -73.05], ['coronel', -37.02, -73.14],
  ['los angeles', -37.46, -72.35], ['temuco', -38.73, -72.60], ['valdivia', -39.82, -73.24],
  ['osorno', -40.57, -73.13], ['puerto montt', -41.47, -72.93], ['pto montt', -41.47, -72.93],
  ['castro', -42.48, -73.76], ['coyhaique', -45.57, -72.07]
];

function normalizarOficinaFlota_(s) {
  return String(s || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/ñ/g, 'n').replace(/[^a-z0-9]+/g, ' ').trim();
}

function detectarUbicacionOficinaFlota_(oficina, cliente) {
  var n = normalizarOficinaFlota_((cliente || '') + ' ' + (oficina || ''));
  for (var i = 0; i < FLOTA_PANEL_OFICINA_COORDS_.length; i++) {
    var c = FLOTA_PANEL_OFICINA_COORDS_[i];
    if (n.indexOf(c[0]) >= 0) return { lat: c[1], lng: c[2], match: c[0] };
  }
  return null;
}

function parseFlotaKms_(value) {
  if (value === null || value === undefined || value === '') return 0;
  if (typeof value === 'number') return Math.round(value);

  var s = String(value).trim().replace(/\s/g, '');
  if (!s) return 0;

  if (s.indexOf(',') >= 0) {
    return Math.round(parseFloat(s.replace(/\./g, '').replace(',', '.'))) || 0;
  }

  var parts = s.split('.');
  if (parts.length > 1) {
    var groups = parts.slice(1);
    var looksLikeThousands = parts[0].length <= 3 && groups.every(function(p) { return p.length === 3; });
    if (looksLikeThousands) return parseInt(parts.join(''), 10) || 0;
    return Math.round(parseFloat(s)) || 0;
  }

  return parseInt(s.replace(/[^\d-]/g, ''), 10) || 0;
}

// Busca en una fila el inicio de una sección (por texto de marcador) y
// devuelve su índice de fila, o -1 si no aparece en esa hoja.
function buscarFilaMarcador_(values, textoMarcador) {
  const t = textoMarcador.toLowerCase();
  for (let i = 0; i < values.length; i++) {
    for (let j = 0; j < values[i].length; j++) {
      if (String(values[i][j] || '').trim().toLowerCase().indexOf(t) === 0) return i;
    }
  }
  return -1;
}

function readFlotaPanel() {
  const ss = SpreadsheetApp.openById(SHEETS.flotaPanel);
  const sheet = hojaPanelFlota_(ss);
  const values = sheet.getDataRange().getValues();
  const C = FLOTA_PANEL_COL_;

  // La tabla de vehículos puede venir seguida, en la misma hoja, de secciones
  // con columnas totalmente distintas ("Desglose Flota Total", "Clientes
  // Potenciales"). Si están en otra pestaña ya no aparecen acá y esto no
  // recorta nada; si siguen en esta misma hoja, hay que cortar antes de
  // llegar a ellas o se leen como vehículos falsos.
  const filaDesglose = buscarFilaMarcador_(values, 'desglose flota total');
  const filaPotenciales = buscarFilaMarcador_(values, 'clientes potenciales');
  const candidatos = [filaDesglose, filaPotenciales].filter(function(f){ return f >= 0; });
  const limiteFilas = candidatos.length ? Math.min.apply(null, candidatos) : values.length;

  const vehiculos = [];
  const clientesSet = {};
  let currentClient = '';

  for (let i = 0; i < limiteFilas; i++) {
    const row = values[i];
    const c0 = String(row[C.cliente] || '').trim();
    const patente = String(row[C.patente] || '').trim();

    if (patente.toLowerCase() === 'patente') continue; // fila de encabezado repetida
    if (!patente) continue; // fila de contrato/subtotales, separador, o vacía

    if (c0) currentClient = c0.replace(/^\d+\.?-?\s*/, '').trim() || c0;
    if (!currentClient) continue;

    const meses = {};
    FLOTA_PANEL_MESES_.forEach(function(m, idx) { meses[m] = String(row[C.mesInicio + idx] || '').trim(); });

    const oficina = String(row[C.oficina] || '').trim();
    const ubicacion = detectarUbicacionOficinaFlota_(oficina, currentClient);

    vehiculos.push({
      fila: i + 1,
      cliente: currentClient,
      om: row[C.om],
      oficina: oficina,
      marcaModelo: String(row[C.marcaModelo] || '').trim(),
      anio: row[C.anio],
      patente: patente,
      formato: String(row[C.formato] || '').trim(),
      kms: parseFlotaKms_(row[C.kms]),
      ubicacion: ubicacion,
      ordenNorteSur: ubicacion ? ubicacion.lat : null,
      meses: meses
    });
    clientesSet[currentClient] = true;
  }

  return {
    vehiculos: vehiculos,
    clientes: Object.keys(clientesSet).sort(),
    mesActual: FLOTA_PANEL_MESES_[new Date().getMonth()],
    lastUpdated: new Date().toISOString()
  };
}

// ── Escritura: cambiar el estado (OP/D/RT/etc.) de un vehículo en un mes ────
function actualizarFlotaMes(params) {
  const token = (params && params.token) || null;
  const usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };

  const fila = parseInt((params && params.fila) || '0', 10);
  const mes = String((params && params.mes) || '').trim().toUpperCase();
  const valor = String((params && params.valor) || '').trim().toUpperCase();
  const mesIdx = FLOTA_PANEL_MESES_.indexOf(mes);
  if (!fila || fila < 2 || mesIdx < 0) return { error: 'parametros_invalidos' };

  const ss = SpreadsheetApp.openById(SHEETS.flotaPanel);
  const sheet = hojaPanelFlota_(ss);
  const col = FLOTA_PANEL_COL_.mesInicio + mesIdx + 1; // 1-based para getRange
  sheet.getRange(fila, col).setValue(valor);
  CacheService.getScriptCache().remove('os_v20_flota_panel');
  return { ok: true, fila: fila, mes: mes, valor: valor };
}

// ============================================================================
// LECTOR: CLIENTES POTENCIALES (tabla dentro del spreadsheet de Flota — en
// su propia pestaña o al pie de la principal, según cómo se haya organizado
// el sheet). Se busca en TODAS las pestañas y se mapean las columnas por el
// texto de la fila de encabezado, en vez de asumir índices fijos.
// ============================================================================
function encontrarHojaFlotaPotenciales_(ss) {
  const sheets = ss.getSheets();
  // Preferir la(s) pestaña(s) cuyo nombre incluya "potencial" (p.ej. "Potenciales"),
  // y si ninguna califica, revisar todas igual — por si el nombre de la pestaña cambia.
  const conNombre = sheets.filter(function(s){ return s.getName().toLowerCase().indexOf('potencial') >= 0; });
  const candidatas = conNombre.length ? conNombre : sheets;

  for (let s = 0; s < candidatas.length; s++) {
    const values = candidatas[s].getDataRange().getValues();
    for (let i = 0; i < Math.min(values.length, 10); i++) {
      const row = values[i];
      let col = -1;
      for (let j = 0; j < row.length; j++) {
        const v = String(row[j] || '').trim().toLowerCase();
        if (v === 'patente' || v.indexOf('clientes potenciales') === 0) { col = j; break; }
      }
      if (col < 0) continue;
      // La columna del nombre es la primera celda no vacía de esa misma fila
      // (el marcador "Clientes Potenciales..." o, si ya no está, el encabezado
      // del propio nombre del cliente potencial).
      let colNombre = 0;
      for (let k = 0; k < row.length; k++) { if (String(row[k] || '').trim()) { colNombre = k; break; } }
      return { sheet: candidatas[s], values: values, row: i, col: colNombre };
    }
  }
  return null;
}

function mapearColumnasFlotaPotenciales_(headerRow, colInicio) {
  const colMap = { nombre: colInicio };
  for (let j = colInicio + 1; j < headerRow.length; j++) {
    const label = normalizarOficinaFlota_(headerRow[j]);
    if (label === 'marca modelo') colMap.marcaModelo = j;
    else if (label === 'ano') colMap.anio = j;
    else if (label === 'formato') colMap.formato = j;
    else if (label === 'patente') colMap.patente = j;
    else if (label.indexOf('kms') === 0 || label.indexOf('km') === 0) colMap.kms = j;
    else if (label.indexOf('prob') === 0) colMap.prob = j;
    else if (label.indexOf('tipo negocio') === 0) colMap.tipoNegocio = j;
  }
  return colMap;
}

function readFlotaClientesPotenciales() {
  const ss = SpreadsheetApp.openById(SHEETS.flotaPanel);
  const header = encontrarHojaFlotaPotenciales_(ss);
  if (!header) return { items: [] };

  const values = header.values;
  const colMap = mapearColumnasFlotaPotenciales_(values[header.row], header.col);

  const items = [];
  for (let i = header.row + 1; i < values.length; i++) {
    const row = values[i];
    const nombre = String(row[colMap.nombre] || '').trim();
    if (!nombre) break; // fin de la tabla (fila vacía)
    if (nombre.toLowerCase() === 'total') break;
    items.push({
      fila: i + 1,
      nombre: nombre,
      marcaModelo: colMap.marcaModelo != null ? String(row[colMap.marcaModelo] || '').trim() : '',
      anio: colMap.anio != null ? String(row[colMap.anio] || '').trim() : '',
      formato: colMap.formato != null ? String(row[colMap.formato] || '').trim() : '',
      patente: colMap.patente != null ? String(row[colMap.patente] || '').trim() : '',
      kms: colMap.kms != null ? parseFlotaKms_(row[colMap.kms]) : 0,
      prob: colMap.prob != null ? String(row[colMap.prob] || '').trim() : '',
      tipoNegocio: colMap.tipoNegocio != null ? String(row[colMap.tipoNegocio] || '').trim() : ''
    });
  }

  return { items: items };
}

// ── Escritura: editar un campo de un cliente potencial ──────────────────────
var FLOTA_POTENCIAL_CAMPOS_ = ['nombre','marcaModelo','anio','formato','patente','kms','prob','tipoNegocio'];

function actualizarFlotaPotencial(params) {
  const token = (params && params.token) || null;
  const usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };

  const fila = parseInt((params && params.fila) || '0', 10);
  const campo = String((params && params.campo) || '').trim();
  const valor = (params && params.valor != null) ? String(params.valor) : '';
  if (!fila || fila < 1 || FLOTA_POTENCIAL_CAMPOS_.indexOf(campo) < 0) return { error: 'parametros_invalidos' };

  const ss = SpreadsheetApp.openById(SHEETS.flotaPanel);
  const header = encontrarHojaFlotaPotenciales_(ss);
  if (!header) return { error: 'tabla_no_encontrada' };

  const colMap = mapearColumnasFlotaPotenciales_(header.values[header.row], header.col);
  const colIdx = colMap[campo];
  if (colIdx == null) return { error: 'columna_no_encontrada' };

  header.sheet.getRange(fila, colIdx + 1).setValue(valor);
  CacheService.getScriptCache().remove('os_v20_flota_potenciales');
  return { ok: true, fila: fila, campo: campo, valor: valor };
}

// ── Escritura: agregar un nuevo cliente potencial (fila nueva) ──────────────
function agregarFlotaPotencial(params) {
  const token = (params && params.token) || null;
  const usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };

  const nombre = String((params && params.nombre) || '').trim();
  if (!nombre) return { error: 'nombre_requerido' };

  const ss = SpreadsheetApp.openById(SHEETS.flotaPanel);
  const header = encontrarHojaFlotaPotenciales_(ss);
  if (!header) return { error: 'tabla_no_encontrada' };

  const values = header.values;
  const colMap = mapearColumnasFlotaPotenciales_(values[header.row], header.col);

  // Busca la primera fila vacía o "Total" para insertar justo antes (empuja esa fila hacia abajo).
  let insertAt = values.length;
  let hayQuePushear = false;
  for (let i = header.row + 1; i < values.length; i++) {
    const v = String(values[i][colMap.nombre] || '').trim();
    if (!v || v.toLowerCase() === 'total') { insertAt = i; hayQuePushear = true; break; }
  }

  const filaSheet = insertAt + 1; // 1-based
  if (hayQuePushear) header.sheet.insertRowBefore(filaSheet);
  header.sheet.getRange(filaSheet, colMap.nombre + 1).setValue(nombre);

  CacheService.getScriptCache().remove('os_v20_flota_potenciales');
  return { ok: true, fila: filaSheet, nombre: nombre };
}

// ── Escritura: eliminar un cliente potencial ─────────────────────────────────
function eliminarFlotaPotencial(params) {
  const token = (params && params.token) || null;
  const usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };

  const fila = parseInt((params && params.fila) || '0', 10);
  const nombreEsperado = String((params && params.nombre) || '').trim();
  if (!fila || fila < 2) return { error: 'fila_invalida' };

  const ss = SpreadsheetApp.openById(SHEETS.flotaPanel);
  const header = encontrarHojaFlotaPotenciales_(ss);
  if (!header) return { error: 'tabla_no_encontrada' };
  if (fila - 1 >= header.values.length) return { error: 'fila_no_existe' };

  const colMap = mapearColumnasFlotaPotenciales_(header.values[header.row], header.col);
  const nombreCelda = String(header.values[fila - 1][colMap.nombre] || '').trim();
  if (nombreEsperado && nombreCelda !== nombreEsperado) return { error: 'fila_no_coincide' };

  header.sheet.deleteRow(fila);
  CacheService.getScriptCache().remove('os_v20_flota_potenciales');
  return { ok: true };
}

function getFlotaPanelData() {
  function safeRead(fn) { try { return fn(); } catch (e) { return { error: e.toString() }; } }
  return {
    flotaPanel: safeRead(function() { return getCached('flota_panel', readFlotaPanel, CACHE_DURATION_SECONDS); }),
    flotaPotenciales: safeRead(function() { return getCached('flota_potenciales', readFlotaClientesPotenciales, CACHE_DURATION_SECONDS); }),
    lastUpdated: new Date().toISOString()
  };
}

// ── Tab loaders — callable via google.script.run (carga progresiva por pestaña) ──

function getTabOperacion(params) {
  var token = (params && params.token) || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { authError: 'token_invalido' };
  var fechaParam = (params && params.fecha) || null;
  var fechaSuffix = fechaParam || 'today';
  function safeRead(fn) { try { return fn(); } catch(e) { return null; } }
  var flotaInfo = safeRead(function() { return getCached('flota', readFlota, CACHE_DURATION_SECONDS); }) || { flota: [], jefePorMovil: {}, jefePorNombre: {}, kams: [] };
  return {
    unificador:  safeRead(function() { return getCached('unificador_'   + fechaSuffix, function() { return readUnificador(flotaInfo, fechaParam); }, CACHE_DURATION_SECONDS); }),
    historico:   safeRead(function() { return getCached('historico_'    + fechaSuffix, function() { return readFinalizados(fechaParam); },           CACHE_DURATION_SECONDS); }),
    segundaRuta: safeRead(function() { return getCached('segunda_ruta_' + fechaSuffix, function() { return readSegundaRuta(fechaParam); },           CACHE_DURATION_SECONDS); }),
    kams: flotaInfo.kams || [],
    usuario: usuario,
    fechaConsultada: fechaParam || formatDateISO(new Date()),
    lastUpdated: new Date().toISOString()
  };
}

function getTabGps(params) {
  var token = (params && params.token) || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { authError: 'token_invalido' };
  function safeRead(fn) { try { return fn(); } catch(e) { return null; } }
  var flotaInfo = safeRead(function() { return getCached('flota', readFlota, CACHE_DURATION_SECONDS); }) || { flota: [], jefePorMovil: {}, jefePorNombre: {}, kams: [] };
  return {
    gps: safeRead(function() { return getCached('gps', function() { return readGPS(flotaInfo); }, CACHE_GPS_SECONDS); }),
    lastUpdated: new Date().toISOString()
  };
}

function getTabBitacora(params) {
  var token = (params && params.token) || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { authError: 'token_invalido' };
  var fechaParam = (params && params.fecha) || null;
  var fechaSuffix = fechaParam || 'today';
  function safeRead(fn) { try { return fn(); } catch(e) { return null; } }
  return {
    bitacora: safeRead(function() { return getCached('bitacora_' + fechaSuffix, function() { return readBitacora(fechaParam); }, CACHE_DURATION_SECONDS); }),
    lastUpdated: new Date().toISOString()
  };
}

// ── MONDAY.COM API ─────────────────────────────────────────────────────────
// Token se guarda con: PropertiesService.getScriptProperties().setProperty('MONDAY_TOKEN','...')
// Ejecuta setupMondayToken() una vez desde el editor de GAS para guardarlo.
var MONDAY_API_URL_           = 'https://api.monday.com/v2';
var MONDAY_CACHE_KEY_         = 'monday_su_v8';    // byMovil (tableros Rápida+Integral — reservado)
var MONDAY_CACHE_SEC_         = 3600;
var MONDAY_BOARD_RAPIDA_      = '5678712035';
var MONDAY_BOARD_INTEGRAL_    = '5623247223';
var MONDAY_BOARD_CONSOLIDADO_ = '5859805996';      // tablero consolidado Supervisiones
var MONDAY_CONSOL_CACHE_KEY_  = 'monday_consol_v3';
// 2400s (40 min), no 1800 — el trigger refrescarCacheMonday pasó de cada 15 a
// cada 30 min (ver más abajo) para chocar menos con los doGet de usuarios;
// el TTL necesita quedar por encima de ese intervalo o la caché podría
// vencer justo antes de que el trigger la renueve.
var MONDAY_CONSOL_CACHE_SEC_  = 2400;
var MONDAY_BOARD_PLANES_      = '8505742190';
var MONDAY_PLANES_CACHE_KEY_  = 'monday_planes_v5';
var MONDAY_PLANES_CACHE_SEC_  = 2400;
var MONDAY_RAPIDA_CACHE_KEY_  = 'monday_rapida_v2';
var MONDAY_INTEGRAL_CACHE_KEY_= 'monday_integral_v2';
var MONDAY_SUP_CACHE_SEC_     = 2400;
var MONDAY_PLAN_ESTADO_PFX_   = 'pe_';        // PropertiesService key prefix para estados locales

function setupMondayToken() {
  var token = 'PEGA_TU_TOKEN_AQUI';
  PropertiesService.getScriptProperties().setProperty('MONDAY_TOKEN', token);
  Logger.log('Token guardado.');
}

function readMondaySupervisions_() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get(MONDAY_CACHE_KEY_);
  if (cached) { try { return JSON.parse(cached); } catch(e) {} }

  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) return {};

  // query_params.order_by → 500 más recientes por fecha (tablero tiene >500 items)
  var ob = 'query_params: {order_by: [{column_id: "date", direction: desc}]}';
  var query = '{ rapida: boards(ids: [' + MONDAY_BOARD_RAPIDA_ + ']) { columns { id title } items_page(limit: 500, ' + ob + ') { items { column_values { id text } } } } integral: boards(ids: [' + MONDAY_BOARD_INTEGRAL_ + ']) { columns { id title } items_page(limit: 500, ' + ob + ') { items { column_values { id text } } } } }';

  var resp;
  try {
    resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
      method: 'POST',
      headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
      payload: JSON.stringify({ query: query }),
      muteHttpExceptions: true
    });
  } catch(e) { return {}; }

  if (resp.getResponseCode() !== 200) return {};
  var raw;
  try { raw = JSON.parse(resp.getContentText()); } catch(e) { return {}; }
  if (!raw.data) return {};

  var byMovil = {};

  ['rapida', 'integral'].forEach(function(tipo) {
    var boards = raw.data[tipo];
    if (!boards || !boards[0]) return;
    var board  = boards[0];
    var cols   = board.columns || [];

    function colId(title) {
      var c = cols.find(function(c){ return c.title === title; });
      return c ? c.id : null;
    }

    var idCliente   = colId('Cliente');
    var idFecha     = colId('Fecha');
    var idSuperv    = colId('Nombre Supervisor');
    var idComent    = tipo === 'rapida' ? colId('Comentario') : null;
    // Todas las columnas "Móviles X" (una por cliente)
    var movilColIds = cols
      .filter(function(c){ return c.title && c.title.indexOf('Móviles ') === 0; })
      .map(function(c){ return c.id; });

    var items = (board.items_page && board.items_page.items) || [];
    items.forEach(function(item) {
      var cv = {};
      (item.column_values || []).forEach(function(v){ cv[v.id] = v.text || ''; });

      var fecha   = idFecha   ? cv[idFecha]   : '';
      var cliente = idCliente ? cv[idCliente] : '';
      var superv  = idSuperv  ? cv[idSuperv]  : '';
      var coment  = idComent  ? cv[idComent]  : '';
      if (!cliente || !fecha) return;

      // Extraer móvil: primera columna "Móviles X" con valor
      var movil = '';
      for (var i = 0; i < movilColIds.length; i++) {
        if (cv[movilColIds[i]]) { movil = cv[movilColIds[i]]; break; }
      }

      // Clave = cliente|movil (minúsculas), igual que en el Dashboard
      var key = (cliente + '|' + movil).toLowerCase();
      if (!byMovil[key]) byMovil[key] = [];
      byMovil[key].push({
        tipo:       tipo === 'rapida' ? 'Rápida' : 'Integral',
        fecha:      fecha,
        supervisor: superv,
        comentario: coment,
        cliente:    cliente,
        movil:      movil
      });
    });
  });

  // Ordenar por fecha desc y quedarse con las 5 más recientes por móvil
  Object.keys(byMovil).forEach(function(k) {
    byMovil[k].sort(function(a, b){ return (b.fecha||'').localeCompare(a.fecha||''); });
    byMovil[k] = byMovil[k].slice(0, 5);
  });

  try { cache.put(MONDAY_CACHE_KEY_, JSON.stringify(byMovil), MONDAY_CACHE_SEC_); } catch(e) { /* objeto demasiado grande */ }
  return byMovil;
}

function debugMondayAPI() {
  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) { Logger.log('SIN TOKEN'); return; }
  // Buscar items del Integral que tengan "La Araucana" en cualquier col de móvil
  // Columnas clave Integral: Cliente=selecci_n_m_ltiple57__1, Fecha=date, Móviles La Araucana=selecci_n_m_ltiple_3__1
  var colIds = '["selecci_n_m_ltiple57__1","date","nombre_supervisor","selecci_n_m_ltiple_3__1"]';
  var query = '{ integral: boards(ids: [' + MONDAY_BOARD_INTEGRAL_ + ']) { items_page(limit: 500) { items { id name column_values(ids: ' + colIds + ') { id text } } } } }';
  var resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
    method: 'POST',
    headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
    payload: JSON.stringify({ query: query }),
    muteHttpExceptions: true
  });
  var raw = JSON.parse(resp.getContentText());
  var items = raw.data.integral[0].items_page.items;
  Logger.log('Total items Integral: ' + items.length);
  var count = 0;
  items.forEach(function(item) {
    var cv = {};
    item.column_values.forEach(function(v){ cv[v.id] = v.text || ''; });
    var cliente = cv['selecci_n_m_ltiple57__1'];
    var movil   = cv['selecci_n_m_ltiple_3__1'];
    var fecha   = cv['date'];
    var sup     = cv['nombre_supervisor'];
    if (cliente && cliente.indexOf('Araucana') >= 0) {
      Logger.log('cliente="' + cliente + '" movil="' + movil + '" fecha="' + fecha + '" sup="' + sup + '"');
      count++;
    }
  });
  Logger.log('Items La Araucana en Integral: ' + count);
}

function readMondayConsolidado_() {
  var cache  = CacheService.getScriptCache();
  var cached = cache.get(MONDAY_CONSOL_CACHE_KEY_);
  if (cached) { try { return JSON.parse(cached); } catch(e) {} }

  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) return {};

  var ob    = 'query_params: {order_by: [{column_id: "__last_updated__", direction: desc}]}';
  // name → para extraer tipo (Rápida/Integral) del nombre del item
  var query = '{ boards(ids: [' + MONDAY_BOARD_CONSOLIDADO_ + ']) { columns { id title } items_page(limit: 500, ' + ob + ') { items { name column_values { id text } } } } }';

  var resp;
  try {
    resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
      method: 'POST',
      headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
      payload: JSON.stringify({ query: query }),
      muteHttpExceptions: true
    });
  } catch(e) { return {}; }

  if (resp.getResponseCode() !== 200) return {};
  var raw; try { raw = JSON.parse(resp.getContentText()); } catch(e) { return {}; }
  if (!raw.data || !raw.data.boards || !raw.data.boards[0]) return {};

  var byMovil = parseMondayConsolidadoBoard_(raw.data.boards[0]);
  try { cache.put(MONDAY_CONSOL_CACHE_KEY_, JSON.stringify(byMovil), MONDAY_CONSOL_CACHE_SEC_); } catch(e) {}
  return byMovil;
}

// Parseo puro (sin fetch ni cache) — reutilizado por readMondayConsolidado_() y
// por readMondayParallelBundle_(), que dispara las 4 consultas de Monday a la vez.
function parseMondayConsolidadoBoard_(board) {
  var cols  = board.columns || [];

  Logger.log('[Consolidado] Columnas: ' + cols.map(function(c){ return c.id + '=' + c.title; }).join(' | '));

  function colId(titles) {
    if (!Array.isArray(titles)) titles = [titles];
    for (var i = 0; i < titles.length; i++) {
      var t = titles[i];
      var c = cols.find(function(col){ return col.title && col.title.toLowerCase() === t.toLowerCase(); });
      if (c) return c.id;
    }
    return null;
  }

  var idCliente   = colId(['Cliente']);
  var idFecha     = colId(['Fecha','Fecha de Supervisión','Fecha Supervisión']);
  var idSuperv    = colId(['Nombre Supervisor','Supervisor','Nombre supervisor']);
  var idOtroSup   = colId(['Otro Supervisor','Otro supervisor']);
  var idComent    = colId(['Comentario','Observación','Observaciones','Notas']);
  var idMovilDir  = colId(['Móvil','Movil','Nombre Móvil']);
  var idOtroMovil = colId(['Otro Móvil','Otro Movil','Otro movil']);
  var idLugar     = colId(['Lugar de Atención','Lugar de atencion','Lugar']);
  var idConductor = colId(['Nombre Conductor','Conductor','Nombre conductor']);
  var movilColIds = cols.filter(function(c){ return c.title && c.title.indexOf('Móviles ') === 0; }).map(function(c){ return c.id; });

  var items  = (board.items_page && board.items_page.items) || [];
  var byMovil = {};

  items.forEach(function(item) {
    var cv = {};
    (item.column_values || []).forEach(function(v){ cv[v.id] = v.text || ''; });

    var cliente  = idCliente   ? cv[idCliente]   : '';
    var fecha    = idFecha     ? cv[idFecha]      : '';
    var superv   = idSuperv    ? cv[idSuperv]     : '';
    var otroSup  = idOtroSup   ? cv[idOtroSup]   : '';
    var coment   = idComent    ? cv[idComent]     : '';
    var lugar    = idLugar     ? cv[idLugar]      : '';
    var conductor= idConductor ? cv[idConductor]  : '';
    if (!cliente || !fecha) return;

    var movil = '';
    if (idMovilDir && cv[idMovilDir]) { movil = cv[idMovilDir]; }
    if (!movil || movil.toLowerCase() === 'otro') {
      var otroMovil = idOtroMovil ? cv[idOtroMovil] : '';
      if (otroMovil) movil = otroMovil;
    }
    if (!movil) {
      for (var i = 0; i < movilColIds.length; i++) { if (cv[movilColIds[i]]) { movil = cv[movilColIds[i]]; break; } }
    }

    // Supervisor: si dice "Otro" usar el campo libre
    if (superv && superv.indexOf('Otro') >= 0 && otroSup) {
      superv = superv.replace('Otro', otroSup).replace(/,\s*,/, ',').trim().replace(/,$/, '').trim();
    }

    // Tipo desde el nombre del item ("Supervisión rápida..." / "Supervisión integral...")
    var nombre   = (item.name || '').toLowerCase();
    var tipoNorm = nombre.indexOf('integral') >= 0 ? 'Integral'
                 : (nombre.indexOf('rápida') >= 0 || nombre.indexOf('rapida') >= 0) ? 'Rápida'
                 : 'Supervisión';

    var key = (cliente + '|' + movil).toLowerCase();
    if (!byMovil[key]) byMovil[key] = [];
    byMovil[key].push({
      tipo:       tipoNorm,
      fecha:      fecha,
      supervisor: superv,
      comentario: coment,
      cliente:    cliente,
      movil:      movil,
      lugar:      lugar,
      conductor:  conductor
    });
  });

  // Ordenar por fecha desc y mantener 5 más recientes por móvil
  Object.keys(byMovil).forEach(function(k) {
    byMovil[k].sort(function(a, b){ return (b.fecha||'').localeCompare(a.fecha||''); });
    byMovil[k] = byMovil[k].slice(0, 5);
  });

  return byMovil;
}

function debugPlanes() {
  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) { Logger.log('SIN TOKEN'); return; }
  var query = '{ boards(ids: [' + MONDAY_BOARD_PLANES_ + ']) { columns { id title type } items_page(limit: 3, query_params: {order_by: [{column_id: "__last_updated__", direction: desc}]}) { items { id name column_values { id text } } } } }';
  var resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
    method: 'POST',
    headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
    payload: JSON.stringify({ query: query }),
    muteHttpExceptions: true
  });
  var raw = JSON.parse(resp.getContentText());
  var board = raw.data.boards[0];
  Logger.log('=== COLUMNAS PLANES ===');
  board.columns.forEach(function(c){ Logger.log(c.id + ' | ' + c.type + ' | ' + c.title); });
  Logger.log('=== ITEMS DE MUESTRA ===');
  (board.items_page.items || []).forEach(function(item) {
    Logger.log('Item: ' + item.name);
    item.column_values.forEach(function(cv){
      if (cv.text) Logger.log('  ' + cv.id + ' → "' + cv.text + '"');
    });
  });
}

function debugConsolidado() {
  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) { Logger.log('SIN TOKEN'); return; }
  var query = '{ boards(ids: [' + MONDAY_BOARD_CONSOLIDADO_ + ']) { columns { id title type } items_page(limit: 3) { items { id name column_values { id text value } } } } }';
  var resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
    method: 'POST',
    headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
    payload: JSON.stringify({ query: query }),
    muteHttpExceptions: true
  });
  var raw = JSON.parse(resp.getContentText());
  var board = raw.data.boards[0];
  Logger.log('=== COLUMNAS ===');
  board.columns.forEach(function(c){ Logger.log(c.id + ' | ' + c.type + ' | ' + c.title); });
  Logger.log('=== ITEM DE MUESTRA ===');
  (board.items_page.items || []).forEach(function(item) {
    Logger.log('Item: ' + item.name);
    item.column_values.forEach(function(cv){
      if (cv.text) Logger.log('  ' + cv.id + ' → "' + cv.text + '" (value=' + cv.value + ')');
    });
  });
}

function debugSupervisionBoard_(boardId, label) {
  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) { Logger.log('SIN TOKEN'); return; }
  var ob = 'query_params: {order_by: [{column_id: "__last_updated__", direction: desc}]}';
  var query = '{ boards(ids: [' + boardId + ']) { columns { id title type } items_page(limit: 3, ' + ob + ') { items { id name column_values { id text value } subitems { id name column_values { id text } } } } } }';
  var resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
    method: 'POST',
    headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
    payload: JSON.stringify({ query: query }),
    muteHttpExceptions: true
  });
  var raw = JSON.parse(resp.getContentText());
  if (!raw.data || !raw.data.boards || !raw.data.boards[0]) { Logger.log('ERROR: ' + resp.getContentText()); return; }
  var board = raw.data.boards[0];
  Logger.log('=== COLUMNAS ' + label + ' (' + boardId + ') ===');
  board.columns.forEach(function(c){ Logger.log(c.id + ' | ' + c.type + ' | ' + c.title); });
  Logger.log('=== ITEMS DE MUESTRA ===');
  (board.items_page.items || []).forEach(function(item) {
    Logger.log('Item: ' + item.name);
    item.column_values.forEach(function(cv){
      if (cv.text) Logger.log('  ' + cv.id + ' → "' + cv.text + '"');
    });
    if (item.subitems && item.subitems.length) {
      Logger.log('  Subitems (' + item.subitems.length + '):');
      item.subitems.slice(0, 3).forEach(function(s) {
        Logger.log('    Subitem: ' + s.name);
        s.column_values.forEach(function(cv){ if (cv.text) Logger.log('      ' + cv.id + ' → "' + cv.text + '"'); });
      });
    }
  });
}

function debugIntegral() { debugSupervisionBoard_(MONDAY_BOARD_INTEGRAL_, 'INTEGRAL'); }
function debugRapida()    { debugSupervisionBoard_(MONDAY_BOARD_RAPIDA_,   'RAPIDA');   }

function readMondayPlanesAccion_() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get(MONDAY_PLANES_CACHE_KEY_);
  if (cached) { try { return JSON.parse(cached); } catch(e) {} }

  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) return { planes: [], colEstadoId: null };

  // __last_updated__ es una columna especial de Monday (siempre existe) → trae los 500 más recientes
  var ob = 'query_params: {order_by: [{column_id: "__last_updated__", direction: desc}]}';
  var query = '{ boards(ids: [' + MONDAY_BOARD_PLANES_ + ']) { columns { id title } items_page(limit: 500, ' + ob + ') { items { id name column_values { id text } } } } }';
  var resp;
  try {
    resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
      method: 'POST',
      headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
      payload: JSON.stringify({ query: query }),
      muteHttpExceptions: true
    });
  } catch(e) { return { planes: [], colEstadoId: null }; }

  if (resp.getResponseCode() !== 200) return { planes: [], colEstadoId: null };
  var raw; try { raw = JSON.parse(resp.getContentText()); } catch(e) { return { planes: [], colEstadoId: null }; }
  if (!raw.data || !raw.data.boards || !raw.data.boards[0]) return { planes: [], colEstadoId: null };

  var board = raw.data.boards[0];
  var cols  = board.columns || [];

  Logger.log('[Planes] Columnas: ' + cols.map(function(c){ return c.id + '=' + c.title; }).join(', '));

  function colId(titles) {
    if (!Array.isArray(titles)) titles = [titles];
    for (var i = 0; i < titles.length; i++) {
      var t = titles[i];
      var c = cols.find(function(col){ return col.title === t; });
      if (c) return c.id;
    }
    return null;
  }

  var idCliente      = colId(['Cliente']);
  var idFecha        = colId(['Fecha de Supervisión','Fecha Supervisión','Fecha']);
  var idFechaLim     = colId(['Fecha límite','Fecha Límite','Límite']);
  var idEstado       = colId(['Estado','Status','Estatus']);
  var idDescr        = colId(['¿Qué?','Qué','Detalle','Problema','Observación','Descripción']);
  var idAccion       = colId(['Checklist original','Checklist','Origen']);
  var idResponsable  = colId(['Responsable','Encargado','Supervisor Original','Supervisor']);
  var idMovilDir     = colId(['Móvil','Nombre Móvil','Movil']);
  var movilColIds  = cols.filter(function(c){ return c.title && c.title.indexOf('Móviles ') === 0; }).map(function(c){ return c.id; });

  Logger.log('[Planes] idCliente=' + idCliente + ' idFecha=' + idFecha + ' idEstado=' + idEstado + ' idMovilDir=' + idMovilDir + ' idAccion=' + idAccion);

  var items = (board.items_page && board.items_page.items) || [];
  var planes = [];

  items.forEach(function(item) {
    var cv = {};
    (item.column_values || []).forEach(function(v){ cv[v.id] = v.text || ''; });

    var movil = '';
    if (idMovilDir && cv[idMovilDir]) { movil = cv[idMovilDir]; }
    if (!movil) {
      for (var i = 0; i < movilColIds.length; i++) { if (cv[movilColIds[i]]) { movil = cv[movilColIds[i]]; break; } }
    }

    // Limpiar responsable: quitar punto y coma final (Monday concatena con ";")
    var respRaw = idResponsable ? (cv[idResponsable] || '') : '';
    var responsable = respRaw.replace(/\s*;\s*/g, ', ').replace(/,\s*$/, '').trim();

    planes.push({
      id:          item.id,
      name:        item.name || '',
      accion:      idAccion      ? cv[idAccion]      : '',
      cliente:     idCliente     ? cv[idCliente]     : '',
      movil:       movil,
      fecha:       idFecha       ? cv[idFecha]       : '',
      fechaLim:    idFechaLim    ? cv[idFechaLim]    : '',
      estado:      idEstado      ? cv[idEstado]      : '',
      descripcion: idDescr       ? cv[idDescr]       : '',
      responsable: responsable
    });
  });

  planes.sort(function(a,b){ return (b.fecha||'').localeCompare(a.fecha||''); });

  var result = { planes: planes, colEstadoId: idEstado };
  try { cache.put(MONDAY_PLANES_CACHE_KEY_, JSON.stringify(result), MONDAY_PLANES_CACHE_SEC_); } catch(e) {}
  return result;
}

// Wrapper público para google.script.run (sin underscore)
function updateMondayPlanEstadoGas(params) {
  var token   = (params && params.token)  || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };
  return updateMondayPlanEstado_(
    String((params && params.itemId) || ''),
    String((params && params.colId)  || ''),
    String((params && params.value)  || '')
  );
}

function updateMondayPlanEstado_(itemId, colEstadoId, value) {
  if (!itemId || !colEstadoId || !value) return { error: 'missing_params' };
  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) return { error: 'no_token' };

  var mutation = 'mutation { change_simple_column_value(board_id: ' + MONDAY_BOARD_PLANES_ + ', item_id: ' + itemId + ', column_id: "' + colEstadoId + '", value: ' + JSON.stringify(value) + ') { id } }';
  var resp;
  try {
    resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
      method: 'POST',
      headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
      payload: JSON.stringify({ query: mutation }),
      muteHttpExceptions: true
    });
  } catch(e) { return { error: e.toString() }; }

  if (resp.getResponseCode() !== 200) return { error: 'http_' + resp.getResponseCode() };
  try { CacheService.getScriptCache().remove(MONDAY_PLANES_CACHE_KEY_); } catch(e) {}
  var raw; try { raw = JSON.parse(resp.getContentText()); } catch(e) { return { error: 'json_parse' }; }
  if (raw.errors && raw.errors.length) return { error: JSON.stringify(raw.errors[0]) };
  return { ok: true };
}

// ── Estado local (PropertiesService) para planes de Rápida/Integral ─────────
function updatePlanEstadoLocalGas(params) {
  var token   = (params && params.token)   || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };
  var planKey = String((params && params.planKey) || '');
  var value   = String((params && params.value)   || '');
  if (!planKey || !value) return { error: 'missing_params' };
  setEstadoLocal_(planKey, value);
  return { ok: true };
}

// Antes hacía un getProperty() por cada plan: con cientos de planes eran
// cientos de llamadas a PropertiesService en CADA carga del dashboard (y en
// revisarYNotificarPlanesNuevos / refrescarCacheMonday), aunque Monday
// estuviera en caché. Ahora se leen todas las propiedades una sola vez por
// ejecución con getProperties() y se buscan en memoria.
var estadosLocalesCache_ = null;
function getEstadoLocal_(planKey) {
  if (!estadosLocalesCache_) estadosLocalesCache_ = PropertiesService.getScriptProperties().getProperties();
  return estadosLocalesCache_[MONDAY_PLAN_ESTADO_PFX_ + planKey] || '';
}
function setEstadoLocal_(planKey, value) {
  PropertiesService.getScriptProperties().setProperty(MONDAY_PLAN_ESTADO_PFX_ + planKey, value);
  if (estadosLocalesCache_) estadosLocalesCache_[MONDAY_PLAN_ESTADO_PFX_ + planKey] = value;
}

// ── Helper compartido: fetch Monday board ────────────────────────────────────
function fetchMondayBoard_(boardId, limit) {
  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) return null;
  var ob    = 'query_params: {order_by: [{column_id: "__last_updated__", direction: desc}]}';
  var query = '{ boards(ids: [' + boardId + ']) { columns { id title type } items_page(limit: ' + (limit||200) + ', ' + ob + ') { items { id name column_values { id text } } } } }';
  var resp;
  try {
    resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
      method: 'POST',
      headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
      payload: JSON.stringify({ query: query }),
      muteHttpExceptions: true
    });
  } catch(e) { return null; }
  if (resp.getResponseCode() !== 200) return null;
  var raw; try { raw = JSON.parse(resp.getContentText()); } catch(e) { return null; }
  if (!raw.data || !raw.data.boards || !raw.data.boards[0]) return null;
  return raw.data.boards[0];
}

// ── Helper: primer móvil no vacío de columnas "Móviles X" ───────────────────
function extractMovil_(cv, movilCols) {
  for (var i = 0; i < movilCols.length; i++) {
    if (cv[movilCols[i]]) return cv[movilCols[i]];
  }
  return '';
}

// ── Planes desde Supervisión Rápida ─────────────────────────────────────────
function readMondayRapida_() {
  var cache  = CacheService.getScriptCache();
  var cached = cache.get(MONDAY_RAPIDA_CACHE_KEY_);
  var planes;
  if (cached) { try { planes = JSON.parse(cached); } catch(e) { planes = null; } }
  if (!planes) {
    planes = fetchMondayRapidaPlanes_();
    try { cache.put(MONDAY_RAPIDA_CACHE_KEY_, JSON.stringify(planes), MONDAY_SUP_CACHE_SEC_); } catch(e) {}
  }
  // Merge estados locales (siempre frescos)
  planes.forEach(function(p) {
    var est = getEstadoLocal_(p.planKey);
    if (est) p.estado = est;
  });
  return planes;
}

function fetchMondayRapidaPlanes_() {
  var board = fetchMondayBoard_(MONDAY_BOARD_RAPIDA_, 500);
  if (!board) return [];
  return parseMondayRapidaBoard_(board);
}

// Parseo puro (sin fetch) — reutilizado por readMondayParallelBundle_()
function parseMondayRapidaBoard_(board) {
  var cols = board.columns || [];

  var idCliente    = null, idFecha = null, idSupervisor = null;
  var movilCols    = [];
  cols.forEach(function(c) {
    var t = c.title || '';
    if (t === 'Cliente')           idCliente    = c.id;
    if (t === 'Fecha')             idFecha      = c.id;
    if (t === 'Nombre Supervisor') idSupervisor = c.id;
    if (t.indexOf('Móviles ') === 0) movilCols.push(c.id);
  });

  // Detectar slots de Plan de Acción dinámicamente por patrón
  // Responsable N / ¿Qué? N°N / Fecha límite para solución N°N
  var slotMap = {};
  cols.forEach(function(c) {
    var t = c.title || '';
    var tl = t.toLowerCase();
    // Responsable N
    var mR = t.match(/^Responsable\s+(\d+)$/i);
    if (mR) { var n = mR[1]; slotMap[n] = slotMap[n] || {}; slotMap[n].num = parseInt(n,10); slotMap[n].respId = c.id; return; }
    // ¿Qué? con número (N°1, N.1, #1, etc.)
    var mQ = t.match(/qué\?.*?(\d+)/i);
    if (mQ) { var n = mQ[1]; slotMap[n] = slotMap[n] || {}; slotMap[n].num = parseInt(n,10); slotMap[n].queId = c.id; return; }
    // Fecha límite con número
    var mF = tl.indexOf('fecha') >= 0 && tl.indexOf('soluci') >= 0 ? t.match(/(\d+)/) : null;
    if (mF) { var n = mF[1]; slotMap[n] = slotMap[n] || {}; slotMap[n].num = parseInt(n,10); slotMap[n].fechaId = c.id; }
  });
  var slots = Object.keys(slotMap).sort().map(function(k){ return slotMap[k]; });

  var planes = [];
  (board.items_page.items || []).forEach(function(item) {
    var cv = {};
    (item.column_values || []).forEach(function(v){ cv[v.id] = v.text || ''; });
    var cliente = idCliente ? cv[idCliente] : '';
    var movil   = extractMovil_(cv, movilCols);
    var fecha   = idFecha   ? cv[idFecha]   : '';

    slots.forEach(function(s) {
      var qué  = s.queId  ? cv[s.queId]  : '';
      var resp = s.respId ? cv[s.respId] : '';
      if (!qué || !resp) return;          // Rápida: ambos requeridos
      var planKey = 'r_' + item.id + '_' + s.num;
      planes.push({
        id:          item.id + '_' + s.num,
        planKey:     planKey,
        source:      'rapida',
        name:        qué.split('\n')[0].substring(0, 120),
        accion:      'Supervisión Rápida',
        cliente:     cliente,
        movil:       movil,
        fecha:       fecha,
        fechaLim:    s.fechaId ? cv[s.fechaId] : '',
        estado:      'Pendiente',
        descripcion: qué,
        responsable: resp
      });
    });
  });

  planes.sort(function(a,b){ return (b.fecha||'').localeCompare(a.fecha||''); });
  return planes;
}

// ── Planes desde Supervisión Integral ───────────────────────────────────────
function readMondayIntegral_() {
  var cache  = CacheService.getScriptCache();
  var cached = cache.get(MONDAY_INTEGRAL_CACHE_KEY_);
  var planes;
  if (cached) { try { planes = JSON.parse(cached); } catch(e) { planes = null; } }
  if (!planes) {
    planes = fetchMondayIntegralPlanes_();
    try { cache.put(MONDAY_INTEGRAL_CACHE_KEY_, JSON.stringify(planes), MONDAY_SUP_CACHE_SEC_); } catch(e) {}
  }
  planes.forEach(function(p) {
    var est = getEstadoLocal_(p.planKey);
    if (est) p.estado = est;
  });
  return planes;
}

function fetchMondayIntegralPlanes_() {
  var board = fetchMondayBoard_(MONDAY_BOARD_INTEGRAL_, 100);
  if (!board) return [];
  return parseMondayIntegralBoard_(board);
}

// Parseo puro (sin fetch) — reutilizado por readMondayParallelBundle_()
function parseMondayIntegralBoard_(board) {
  var cols = board.columns || [];

  function extractSuffix(title) {
    var m = (title || '').match(/\(([^)]+)\)$/);
    return m ? m[1].toLowerCase().trim() : '';
  }

  // Construir triplets dinámicamente desde columnas ¿Qué? (NombreItem)
  var triplets = [];
  cols.forEach(function(queCol) {
    if (!queCol.title || queCol.title.indexOf('¿Qué?') !== 0) return;
    var suffix = extractSuffix(queCol.title);
    if (!suffix) return; // Saltar columnas genéricas ¿Qué? sin sufijo parentético
    var nombre = queCol.title.replace(/^¿Qué\?\s*/, '').replace(/^\(/, '').replace(/\)$/, '').trim() || queCol.title;
    var respId = null, fechaId = null;
    cols.forEach(function(c) {
      if (!c.title) return;
      var cs = extractSuffix(c.title);
      if (cs !== suffix) return;
      var ct = c.title.toLowerCase();
      if (ct.indexOf('responsable') >= 0 || ct.indexOf('resposable') >= 0) respId = c.id;
      // Solo usar columnas que sean fecha LÍMITE/SOLUCIÓN, no la fecha de supervisión
      if (c.type === 'date' && ct.indexOf('fecha') >= 0 && (ct.indexOf('límite') >= 0 || ct.indexOf('limite') >= 0 || ct.indexOf('soluci') >= 0)) fechaId = c.id;
    });
    triplets.push({ nombre: nombre, queId: queCol.id, respId: respId, fechaId: fechaId });
  });

  var idCliente    = null, idFecha = null, idSupervisor = null;
  var movilCols    = [];
  cols.forEach(function(c) {
    if (c.title === 'Cliente')           idCliente    = c.id;
    if (c.title === 'Fecha')             idFecha      = c.id;
    if (c.title === 'Nombre Supervisor') idSupervisor = c.id;
    if (c.title && c.title.indexOf('Móviles ') === 0) movilCols.push(c.id);
  });

  var planes = [];
  (board.items_page.items || []).forEach(function(item) {
    var cv = {};
    (item.column_values || []).forEach(function(v){ cv[v.id] = v.text || ''; });
    var cliente = idCliente ? cv[idCliente] : '';
    var movil   = extractMovil_(cv, movilCols);
    var fecha   = idFecha   ? cv[idFecha]   : '';

    triplets.forEach(function(t) {
      var qué  = cv[t.queId] || '';
      var resp = t.respId ? (cv[t.respId] || '') : '';
      if (!qué && !resp) return;          // Integral: al menos uno
      var planKey = 'i_' + item.id + '_' + t.queId;
      planes.push({
        id:          item.id + '_' + t.queId,
        planKey:     planKey,
        source:      'integral',
        name:        t.nombre,
        accion:      'Supervisión Integral',
        cliente:     cliente,
        movil:       movil,
        fecha:       fecha,
        fechaLim:    t.fechaId ? cv[t.fechaId] : '',
        estado:      'Pendiente',
        descripcion: qué,
        responsable: resp
      });
    });
  });

  planes.sort(function(a,b){ return (b.fecha||'').localeCompare(a.fecha||''); });
  return planes;
}

// ── Planes board filtrado: solo Inicio/Fin de Mes y Inicio/Término de Ruta ──
function readMondayChecklists_() {
  var cache  = CacheService.getScriptCache();
  var cached = cache.get(MONDAY_PLANES_CACHE_KEY_);
  var result;
  if (cached) { try { result = JSON.parse(cached); } catch(e) { result = null; } }
  if (!result) {
    result = fetchMondayChecklistsRaw_();
    try { cache.put(MONDAY_PLANES_CACHE_KEY_, JSON.stringify(result), MONDAY_PLANES_CACHE_SEC_); } catch(e) {}
  }
  // Merge estados locales: override Monday estado si el usuario guardó uno localmente
  (result.planes || []).forEach(function(p) {
    var est = getEstadoLocal_(p.planKey);
    if (est) p.estado = est;
  });
  return result;
}

function fetchMondayChecklistsRaw_() {
  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');
  if (!token) return { planes: [], colEstadoId: null };
  var ob    = 'query_params: {order_by: [{column_id: "__last_updated__", direction: desc}]}';
  var query = '{ boards(ids: [' + MONDAY_BOARD_PLANES_ + ']) { columns { id title } items_page(limit: 500, ' + ob + ') { items { id name column_values { id text } } } } }';
  var resp;
  try {
    resp = UrlFetchApp.fetch(MONDAY_API_URL_, {
      method: 'POST',
      headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
      payload: JSON.stringify({ query: query }),
      muteHttpExceptions: true
    });
  } catch(e) { return { planes: [], colEstadoId: null }; }
  if (resp.getResponseCode() !== 200) return { planes: [], colEstadoId: null };
  var raw; try { raw = JSON.parse(resp.getContentText()); } catch(e) { return { planes: [], colEstadoId: null }; }
  if (!raw.data || !raw.data.boards || !raw.data.boards[0]) return { planes: [], colEstadoId: null };

  return parseMondayChecklistsBoard_(raw.data.boards[0]);
}

// Parseo puro (sin fetch) — reutilizado por readMondayParallelBundle_()
function parseMondayChecklistsBoard_(board) {
  var cols  = board.columns || [];

  function colId(titles) {
    if (!Array.isArray(titles)) titles = [titles];
    for (var i = 0; i < titles.length; i++) {
      var c = cols.filter(function(x){ return x.title === titles[i]; })[0];
      if (c) return c.id;
    }
    return null;
  }

  var idCliente    = colId(['Cliente']);
  var idFecha      = colId(['Fecha de Supervisión','Fecha Supervisión','Fecha']);
  var idFechaLim   = colId(['Fecha límite','Fecha Límite','Límite']);
  var idEstado     = colId(['Estado','Status','Estatus']);
  var idDescr      = colId(['¿Qué?','Qué','Detalle']);
  var idAccion     = colId(['Checklist original','Checklist','Origen']);
  var idResponsable= colId(['Responsable','Encargado','Supervisor Original','Supervisor']);
  var idMovilDir   = colId(['Móvil','Nombre Móvil','Movil']);
  var movilCols    = cols.filter(function(c){ return c.title && c.title.indexOf('Móviles ') === 0; }).map(function(c){ return c.id; });

  // Palabras clave para filtrar solo checklists de Ruta/Mes
  var KEYWORDS = ['inicio de ruta','inicio ruta','término de ruta','termino de ruta','inicio de mes','fin de mes','checklist inicio','checklist fin'];

  var planes = [];
  (board.items_page.items || []).forEach(function(item) {
    var cv = {};
    (item.column_values || []).forEach(function(v){ cv[v.id] = v.text || ''; });
    var accionVal  = idAccion ? (cv[idAccion] || '') : '';
    var accionLC   = accionVal.toLowerCase();
    var nameLC     = (item.name || '').toLowerCase();
    // Filtrar: solo planes de checklists de ruta/mes — busca en accion Y en nombre del ítem
    var esChecklist = KEYWORDS.some(function(k){ return accionLC.indexOf(k) >= 0 || nameLC.indexOf(k) >= 0; });
    if (!esChecklist) return;

    var movil = '';
    if (idMovilDir && cv[idMovilDir]) { movil = cv[idMovilDir]; }
    if (!movil) { movil = extractMovil_(cv, movilCols); }

    var respRaw = idResponsable ? (cv[idResponsable] || '') : '';
    var responsable = respRaw.replace(/\s*;\s*/g, ', ').replace(/,\s*$/, '').trim();

    planes.push({
      id:          item.id,
      planKey:     'c_' + item.id,
      source:      'checklist',
      name:        item.name || '',
      accion:      accionVal || (nameLC.indexOf('inicio') >= 0 || nameLC.indexOf('fin') >= 0 || nameLC.indexOf('término') >= 0 ? item.name : ''),
      cliente:     idCliente ? cv[idCliente] : '',
      movil:       movil,
      fecha:       idFecha    ? cv[idFecha]    : '',
      fechaLim:    idFechaLim ? cv[idFechaLim] : '',
      estado:      idEstado   ? cv[idEstado]   : '',
      descripcion: idDescr    ? cv[idDescr]    : '',
      responsable: responsable
    });
  });

  planes.sort(function(a,b){ return (b.fecha||'').localeCompare(a.fecha||''); });
  return { planes: planes, colEstadoId: idEstado };
}

// ── Orquestador: las 4 consultas de Monday (consolidado, checklists, rápida,
// integral) en una sola llamada. Antes se pedían una tras otra (safeRead x4),
// sumando sus tiempos de red. Con lo que no está en caché se arma un solo
// UrlFetchApp.fetchAll(), que Apps Script sí ejecuta en paralelo dentro de la
// misma ejecución (a diferencia de 4 llamadas sueltas al script, que se
// encolan). Usa las mismas claves/TTL de caché que las funciones individuales,
// así quedan consistentes entre sí sin importar por qué camino se llenaron.
function mondayRequest_(query, token) {
  return {
    url: MONDAY_API_URL_,
    method: 'POST',
    headers: { Authorization: token, 'Content-Type': 'application/json', 'API-Version': '2024-01' },
    payload: JSON.stringify({ query: query }),
    muteHttpExceptions: true
  };
}

// forzarRefresco = true (lo usa refrescarCacheMonday): ignora lo que haya en
// caché y vuelve a pedir los 4 tableros, pisando la caché al terminar.
function readMondayParallelBundle_(forzarRefresco) {
  var EMPTY_CHK = { planes: [], colEstadoId: null };
  var cache = CacheService.getScriptCache();

  var consolidadoByMovil = null, checklists = null, rapida = null, integral = null;

  if (!forzarRefresco) {
    var cConsol = cache.get(MONDAY_CONSOL_CACHE_KEY_);
    if (cConsol) { try { consolidadoByMovil = JSON.parse(cConsol); } catch(e) {} }
    var cChk = cache.get(MONDAY_PLANES_CACHE_KEY_);
    if (cChk) { try { checklists = JSON.parse(cChk); } catch(e) {} }
    var cRapida = cache.get(MONDAY_RAPIDA_CACHE_KEY_);
    if (cRapida) { try { rapida = JSON.parse(cRapida); } catch(e) {} }
    var cIntegral = cache.get(MONDAY_INTEGRAL_CACHE_KEY_);
    if (cIntegral) { try { integral = JSON.parse(cIntegral); } catch(e) {} }
  }

  var token = PropertiesService.getScriptProperties().getProperty('MONDAY_TOKEN');

  if (token && (consolidadoByMovil === null || checklists === null || rapida === null || integral === null)) {
    var ob = 'query_params: {order_by: [{column_id: "__last_updated__", direction: desc}]}';
    var jobs = [];
    var requests = [];

    if (consolidadoByMovil === null) {
      jobs.push('consolidado');
      requests.push(mondayRequest_('{ boards(ids: [' + MONDAY_BOARD_CONSOLIDADO_ + ']) { columns { id title } items_page(limit: 500, ' + ob + ') { items { name column_values { id text } } } } }', token));
    }
    if (checklists === null) {
      jobs.push('checklists');
      requests.push(mondayRequest_('{ boards(ids: [' + MONDAY_BOARD_PLANES_ + ']) { columns { id title } items_page(limit: 500, ' + ob + ') { items { id name column_values { id text } } } } }', token));
    }
    if (rapida === null) {
      jobs.push('rapida');
      requests.push(mondayRequest_('{ boards(ids: [' + MONDAY_BOARD_RAPIDA_ + ']) { columns { id title type } items_page(limit: 500, ' + ob + ') { items { id name column_values { id text } } } } }', token));
    }
    if (integral === null) {
      jobs.push('integral');
      requests.push(mondayRequest_('{ boards(ids: [' + MONDAY_BOARD_INTEGRAL_ + ']) { columns { id title type } items_page(limit: 100, ' + ob + ') { items { id name column_values { id text } } } } }', token));
    }

    var responses;
    try { responses = UrlFetchApp.fetchAll(requests); } catch(e) { responses = []; }

    for (var i = 0; i < jobs.length; i++) {
      var resp = responses[i];
      if (!resp || resp.getResponseCode() !== 200) continue;
      var raw;
      try { raw = JSON.parse(resp.getContentText()); } catch(e) { continue; }
      if (!raw.data || !raw.data.boards || !raw.data.boards[0]) continue;
      var board = raw.data.boards[0];

      if (jobs[i] === 'consolidado') {
        consolidadoByMovil = parseMondayConsolidadoBoard_(board);
        try { cache.put(MONDAY_CONSOL_CACHE_KEY_, JSON.stringify(consolidadoByMovil), MONDAY_CONSOL_CACHE_SEC_); } catch(e) {}
      } else if (jobs[i] === 'checklists') {
        checklists = parseMondayChecklistsBoard_(board);
        try { cache.put(MONDAY_PLANES_CACHE_KEY_, JSON.stringify(checklists), MONDAY_PLANES_CACHE_SEC_); } catch(e) {}
      } else if (jobs[i] === 'rapida') {
        rapida = parseMondayRapidaBoard_(board);
        try { cache.put(MONDAY_RAPIDA_CACHE_KEY_, JSON.stringify(rapida), MONDAY_SUP_CACHE_SEC_); } catch(e) {}
      } else if (jobs[i] === 'integral') {
        integral = parseMondayIntegralBoard_(board);
        try { cache.put(MONDAY_INTEGRAL_CACHE_KEY_, JSON.stringify(integral), MONDAY_SUP_CACHE_SEC_); } catch(e) {}
      }
    }
  }

  // Refresco forzado ("Actualizar ahora" o el trigger) y Monday falló en algún
  // tablero: mejor mostrar lo último que había en caché que dejarlo vacío.
  if (forzarRefresco) {
    var desdeCache_ = function(key) { try { var c = cache.get(key); return c ? JSON.parse(c) : null; } catch(e) { return null; } }
    if (consolidadoByMovil === null) consolidadoByMovil = desdeCache_(MONDAY_CONSOL_CACHE_KEY_);
    if (checklists === null)         checklists         = desdeCache_(MONDAY_PLANES_CACHE_KEY_);
    if (rapida === null)             rapida             = desdeCache_(MONDAY_RAPIDA_CACHE_KEY_);
    if (integral === null)           integral           = desdeCache_(MONDAY_INTEGRAL_CACHE_KEY_);
  }

  consolidadoByMovil = consolidadoByMovil || {};
  checklists = checklists || EMPTY_CHK;
  rapida = rapida || [];
  integral = integral || [];

  // Igual que en readMondayRapida_/readMondayIntegral_/readMondayChecklists_:
  // los estados guardados localmente (PropertiesService) pisan el de Monday.
  function applyLocalEstados(arr) {
    arr.forEach(function(p) {
      var est = getEstadoLocal_(p.planKey);
      if (est) p.estado = est;
    });
    return arr;
  }
  applyLocalEstados(rapida);
  applyLocalEstados(integral);
  applyLocalEstados(checklists.planes || []);

  var todosLosPlanes = rapida.concat(integral).concat(checklists.planes || []);
  todosLosPlanes.sort(function(a, b) { return (b.fecha || '').localeCompare(a.fecha || ''); });

  return {
    mondaySupervisiones: consolidadoByMovil,
    mondayPlanes: { planes: todosLosPlanes, colEstadoId: checklists.colEstadoId }
  };
}

// ── Trigger: mantener la caché de Monday siempre tibia ──────────────────────
// Diagnóstico real (diagnosticoCargaCompleta): las 4 consultas a Monday.com
// tardan ~24 segundos cuando la caché está fría — eso solo, sin nada más,
// explica casi toda la carga de la página cuando le tocaba a un usuario
// justo cuando la caché había vencido. Paralelizarlas con fetchAll() no
// ayuda: el cuello de botella es lo que tarda Monday en responder consultas
// de hasta 500 ítems con todas sus columnas, no el orden en que se piden.
//
// La solución es la misma que ya se usa para Bitácora: un trigger de tiempo
// corre en segundo plano, refresca la caché ANTES de que venza, y así
// ninguna carga de usuario dispara jamás la consulta en vivo. refrescarCacheMonday()
// borra los 4 caches y los vuelve a llenar; al correr cada 30 min — menos que
// el TTL de 2400s (40 min) de los 4 — la caché nunca llega a estar vacía
// cuando alguien abre el dashboard.
//
// Panel de Ejecuciones real: con este trigger (y revisarYNotificarPlanesNuevos)
// cada 15 min, un doGet de usuario que coincidía con cualquiera de los dos
// quedaba en cola detrás y tardaba 20-35s en vez de 3-6s. Bajarlos a cada 30
// min reduce a la mitad cuánto tiempo por hora el proyecto está "ocupado" por
// un trigger cuando entra un usuario — no elimina el choque (Apps Script sigue
// sin ejecutar dos cosas del mismo proyecto en paralelo), pero lo hace bastante
// menos frecuente.
//
// SETUP (una sola vez): correr "setupMondayCacheTrigger" desde el editor.
// Ojo: NO borra la caché antes de consultar — antes la vaciaba y recién
// después pedía los tableros (20-40s), y cualquier usuario que abriera el
// dashboard en ese intervalo encontraba la caché vacía y esperaba la consulta
// en vivo. Ahora se piden los datos nuevos y se pisa la caché al final.
function refrescarCacheMonday() {
  var t0 = new Date().getTime();
  readMondayParallelBundle_(true);
  Logger.log('refrescarCacheMonday: ' + (new Date().getTime() - t0) + ' ms');
}

function setupMondayCacheTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'refrescarCacheMonday') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('refrescarCacheMonday').timeBased().everyMinutes(30).create();
  Logger.log('Trigger instalado: refrescarCacheMonday cada 30 min');
}

// ============================================================================
// NOTIFICACIONES: nuevo plan de acción asignado a un responsable
// ============================================================================
var NOTIF_RESPONSABLES_TAB   = 'Responsables';        // hoja: Nombre | Email
var NOTIF_NOTIFICADOS_TAB    = 'PlanesNotificados';    // hoja: PlanId | Notificado el
var NOTIF_SIN_EMAIL_TAB      = 'PlanesSinEmail';       // hoja: Notado el | PlanId | Responsable | Cliente | Móvil | Descripción
var NOTIF_DASHBOARD_URL      = 'https://dashboard-operaciones-on-street.vercel.app';

function getOrCreateSheet_(nombre, headers) {
  var ss = SpreadsheetApp.openById(SHEETS.dashboardApi);
  var sheet = ss.getSheetByName(nombre);
  if (!sheet) {
    sheet = ss.insertSheet(nombre);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

// Nombre de responsable (normalizado) → email, desde la hoja "Responsables"
function getResponsableEmailMap_() {
  var sheet = getOrCreateSheet_(NOTIF_RESPONSABLES_TAB, ['Nombre', 'Email']);
  var data  = sheet.getDataRange().getValues();
  var map = {};
  for (var i = 1; i < data.length; i++) {
    var nombre = String(data[i][0] || '').trim();
    var email  = String(data[i][1] || '').trim();
    if (nombre && email) map[normalize_(nombre)] = email;
  }
  return map;
}

function getPlanesYaNotificados_() {
  var sheet = getOrCreateSheet_(NOTIF_NOTIFICADOS_TAB, ['PlanId', 'Notificado el']);
  var data  = sheet.getDataRange().getValues();
  var set = {};
  for (var i = 1; i < data.length; i++) { if (data[i][0]) set[String(data[i][0])] = true; }
  return { sheet: sheet, set: set };
}

// Escribe muchas filas de una sola vez (evita cientos de appendRow() sueltos, que
// satura el servicio Sheets y termina en "Exception: Service Spreadsheets failed").
function appendRowsBatch_(sheet, rows) {
  if (!rows.length) return;
  var startRow = sheet.getLastRow() + 1;
  sheet.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);
}

// Todas las fuentes de Planes de Acción, en una sola lista (mismo criterio que getTabSupervisiones)
function obtenerTodosLosPlanes_() {
  function safeRead(fn) { try { return fn(); } catch(e) { return null; } }
  var chk      = safeRead(function() { return readMondayChecklists_(); }) || { planes: [] };
  var rapida   = safeRead(function() { return readMondayRapida_(); })    || [];
  var integral = safeRead(function() { return readMondayIntegral_(); })  || [];
  return rapida.concat(integral).concat(chk.planes || []);
}

// Divide "Álvaro Arancibia, Ramón Vera" / "Álvaro Arancibia y Ramón Vera" en nombres individuales
function splitResponsables_(responsable) {
  return String(responsable || '')
    .split(/,| y |&/i)
    .map(function(s){ return s.trim(); })
    .filter(Boolean);
}

function enviarEmailPlanNuevo_(email, nombreResp, plan) {
  var fechaLimFmt = plan.fechaLim ? plan.fechaLim.substring(0, 10).split('-').reverse().join('/') : 'sin definir';
  var meta = [plan.cliente, plan.movil].filter(Boolean).join(' · ');
  MailApp.sendEmail({
    to: email,
    name: 'Dashboard On Street',
    subject: 'Nuevo plan de acción asignado — ' + (plan.cliente || 'Dashboard On Street'),
    htmlBody:
      '<div style="font-family:Arial,sans-serif;max-width:560px;margin:0 auto;padding:24px">' +
      '<h2 style="color:#E84717;margin:0 0 16px">Dashboard On Street</h2>' +
      '<p style="color:#333">Hola ' + nombreResp + ', te agregaron como responsable de un nuevo plan de acción:</p>' +
      '<div style="background:#f7f6f2;border-radius:10px;padding:16px 18px;margin:16px 0">' +
      (meta ? '<div style="font-size:12px;color:#888;margin-bottom:6px">' + meta + '</div>' : '') +
      '<div style="font-size:15px;color:#1a1a1a;font-weight:600;margin-bottom:6px">' + (plan.descripcion || plan.name || '—') + '</div>' +
      '<div style="font-size:13px;color:#5f5e5a">Fecha límite: <strong>' + fechaLimFmt + '</strong></div>' +
      '</div>' +
      '<p style="margin:24px 0"><a href="' + NOTIF_DASHBOARD_URL + '" style="background:#E84717;color:#fff;padding:12px 28px;border-radius:8px;text-decoration:none;font-weight:bold;display:inline-block">Ver en el Dashboard</a></p>' +
      '<p style="color:#999;font-size:12px">Dashboard On Street · notificación automática</p>' +
      '</div>'
  });
}

// Solo lectura: NO manda emails ni escribe nada. Corré esto desde el editor
// para ver, antes de que dispare el trigger, cuántos planes va a considerar
// "nuevos" revisarYNotificarPlanesNuevos() — sirve para detectar si hay un
// desfase de tipos/formato entre los ids de Monday y los guardados en la
// hoja de notificados (lo que explicaría por qué el trigger tarda 35s: si
// cree que hay muchos planes "nuevos" en cada corrida, manda esa cantidad
// de emails en serie cada vez, no solo la primera vez).
function diagnosticoPlanesNotificados() {
  var t0 = new Date().getTime();
  var planes = obtenerTodosLosPlanes_();
  Logger.log('planes totales (rapida+integral+checklists): ' + planes.length + ' | ' + (new Date().getTime()-t0) + ' ms');
  var notif = getPlanesYaNotificados_();
  Logger.log('ids ya marcados como notificados: ' + Object.keys(notif.set).length);
  var nuevos = planes.filter(function(p) { return p.id && !notif.set[String(p.id)]; });
  Logger.log('planes que el trigger consideraría NUEVOS ahora mismo: ' + nuevos.length);
  if (nuevos.length) {
    Logger.log('primeros ids "nuevos" (para comparar formato): ' + nuevos.slice(0, 5).map(function(p){ return String(p.id); }).join(', '));
  }
  var idsMuestraNotificados = Object.keys(notif.set).slice(0, 5);
  Logger.log('primeros ids ya notificados (para comparar formato): ' + idsMuestraNotificados.join(', '));
  Logger.log('=== TOTAL: ' + (new Date().getTime()-t0) + ' ms ===');
  return { totalPlanes: planes.length, yaNotificados: Object.keys(notif.set).length, nuevosAhora: nuevos.length };
}

// Ejecutar manualmente desde el editor para ver cómo llega el email de "plan nuevo" a tu correo.
// Cambiá el email de destino en la línea de abajo si querés probar con otro.
function probarEmailPlanNuevo() {
  var destino = 'lsepulveda@onstreet.cl';
  var planEjemplo = {
    cliente:     'La Araucana Móvil',
    movil:       'Agencia Coronel',
    descripcion: '(PRUEBA) Reparar puerta mampara porque no cierra',
    name:        '(PRUEBA) Reparar puerta mampara porque no cierra',
    fechaLim:    formatDateISO(new Date(new Date().getTime() + 5 * 24 * 60 * 60 * 1000))
  };
  enviarEmailPlanNuevo_(destino, 'Luciana', planEjemplo);
  Logger.log('Email de prueba enviado a ' + destino);
}

// Detecta planes de acción nuevos (no notificados aún) y avisa por email al/los responsable/s.
// Pensada para correr con un trigger de tiempo (ver setupNotificacionesPlanesTrigger).
function revisarYNotificarPlanesNuevos() {
  var planes = obtenerTodosLosPlanes_();
  var notif  = getPlanesYaNotificados_();
  var nuevos = planes.filter(function(p) { return p.id && !notif.set[String(p.id)]; });
  if (!nuevos.length) return { ok: true, nuevos: 0 };

  var emailMap = getResponsableEmailMap_();
  var ahora = new Date();
  var enviados = 0;
  var filasNotificados = [];
  var filasSinEmail = [];

  nuevos.forEach(function(p) {
    var nombres = splitResponsables_(p.responsable);
    var algunoEncontrado = false;
    nombres.forEach(function(nombre) {
      var email = emailMap[normalize_(nombre)];
      if (email) {
        try { enviarEmailPlanNuevo_(email, nombre, p); enviados++; algunoEncontrado = true; }
        catch(e) { Logger.log('Error enviando email a ' + email + ': ' + e); }
      }
    });
    if (!algunoEncontrado && nombres.length) {
      filasSinEmail.push([ahora, p.id, p.responsable || '', p.cliente || '', p.movil || '', p.descripcion || p.name || '']);
    }
    filasNotificados.push([p.id, ahora]);
  });

  if (filasSinEmail.length) appendRowsBatch_(getOrCreateSheet_(NOTIF_SIN_EMAIL_TAB, ['Notado el', 'PlanId', 'Responsable', 'Cliente', 'Móvil', 'Descripción']), filasSinEmail);
  appendRowsBatch_(notif.sheet, filasNotificados);

  return { ok: true, nuevos: nuevos.length, emailsEnviados: enviados };
}

// Ejecutar UNA VEZ desde el editor de Apps Script ANTES de instalar el trigger.
// Marca todos los planes ya existentes como "ya notificados" (sin mandar mails)
// para que revisarYNotificarPlanesNuevos() solo avise de los que se creen de ahora en más.
function inicializarPlanesNotificados() {
  var planes = obtenerTodosLosPlanes_();
  var notif  = getPlanesYaNotificados_();
  var ahora  = new Date();
  var filas  = [];
  planes.forEach(function(p) {
    if (p.id && !notif.set[String(p.id)]) {
      filas.push([p.id, ahora]);
      notif.set[String(p.id)] = true; // evita duplicados si `planes` repite algún id
    }
  });
  appendRowsBatch_(notif.sheet, filas);
  Logger.log('Planes marcados como ya vistos (sin email): ' + filas.length);
  return { ok: true, marcados: filas.length };
}

// Ejecutar UNA VEZ desde el editor de Apps Script para instalar el trigger periódico.
// 30 min y no 15: en el panel de Ejecuciones esta función tardó hasta 35.5s, y
// cada vez que coincidía con un doGet de usuario lo dejaba en cola. Que un plan
// nuevo se avise 15 minutos más tarde no se nota; que la página tarde 30s sí.
function setupNotificacionesPlanesTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'revisarYNotificarPlanesNuevos') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('revisarYNotificarPlanesNuevos').timeBased().everyMinutes(30).create();
  Logger.log('Trigger instalado: revisarYNotificarPlanesNuevos cada 30 min');
}

function getTabSupervisiones(params) {
  var token = (params && params.token) || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { authError: 'token_invalido' };
  function safeRead(fn) { try { return fn(); } catch(e) { return null; } }
  var flotaInfo = safeRead(function() { return getCached('flota', readFlota, CACHE_DURATION_SECONDS); }) || { flota: [], jefePorMovil: {}, jefePorNombre: {}, kams: [] };

  return {
    supervisiones:       safeRead(function() { return getCached('supervisiones', function() { return readSupervisiones(flotaInfo); }, CACHE_DURATION_SECONDS); }),
    mondaySupervisiones: safeRead(function() { return readMondayConsolidado_(); }),
    mondayPlanes: (function() {
      var chk      = safeRead(function() { return readMondayChecklists_(); }) || { planes: [], colEstadoId: null };
      var rapida   = safeRead(function() { return readMondayRapida_(); })    || [];
      var integral = safeRead(function() { return readMondayIntegral_(); })  || [];
      var all      = rapida.concat(integral).concat(chk.planes);
      all.sort(function(a,b){ return (b.fecha||'').localeCompare(a.fecha||''); });
      return { planes: all, colEstadoId: chk.colEstadoId };
    })(),
    lastUpdated: new Date().toISOString()
  };
}

// Callable desde google.script.run y desde doGet source=reporte_perdida_ruta
// fechaInicio / fechaFin: "YYYY-MM-DD"
function readPerdidaRutaData(cliente, fechaInicio, fechaFin) {
  if (!fechaInicio || !fechaFin) throw new Error('Rango de fechas inválido');
  const nc = normalize_(cliente || '');

  var dbg = {};

  // ── Fase 1: calendario_planificado (Supabase, sincronizada desde
  // CalendarioTransformado por sincronizarCalendarioASupabase) →
  // calMap[normalize(movil)+"|"+fechaISO] = maxPermitidas
  var calMap = {}; // key → { maxPermitidas, movilRaw }
  var planificadas = 0;
  try {
    const calRows = supabaseSelect_('calendario_planificado',
      'select=movil,fecha,horario_inicio_1,horario_fin_1,horario_inicio_2,horario_fin_2' +
      '&fecha=gte.' + fechaInicio + '&fecha=lte.' + fechaFin);
    dbg.calExiste = true;
    dbg.calTotalRows = calRows.length;

    calRows.forEach(function(row) {
      var movilRaw = row.movil || '';
      if (nc && normalize_(movilRaw).indexOf(nc) === -1) return;
      var fechaISOCal = row.fecha;
      var calKey = normalize_(movilRaw) + '|' + fechaISOCal;
      var entry = calMap[calKey] || { maxPermitidas: 0, movilRaw: movilRaw };
      entry.maxPermitidas++;
      planificadas++;
      // Segunda ruta fuera del horario de la primera → una más
      var ini2 = parseHHMM(row.horario_inicio_2);
      var fin2 = parseHHMM(row.horario_fin_2);
      if (ini2 !== null && fin2 !== null) {
        var ini1 = parseHHMM(row.horario_inicio_1);
        var fin1 = parseHHMM(row.horario_fin_1);
        var dentro = ini1 !== null && fin1 !== null && ini2 >= ini1 && fin2 <= fin1;
        if (!dentro) { entry.maxPermitidas++; planificadas++; }
      }
      calMap[calKey] = entry;
    });
  } catch(e) { Logger.log('readPerdidaRuta calMap: ' + e); dbg.calError = String(e); }

  // ── Fase 2: Finalizados (Supabase) → finMap[normalize(cliente+" "+notacion)+"|"+fechaISO] = { count, movilRaw, fechaISO }
  var finMap = {}; // key → { count, movilRaw, fechaISO }
  var ejecutadas = 0;
  try {
    const filas = supabaseSelect_('rutas_finalizadas',
      'select=cliente,movil,fecha&fecha=gte.' + fechaInicio + '&fecha=lte.' + fechaFin);
    dbg.finExiste = true;
    dbg.finTotalRows = filas.length;

    filas.forEach(function(r) {
      if (nc && normalize_(r.cliente || '') !== nc) return;
      var movilFull = (r.cliente || '') + (r.movil ? ' ' + r.movil : '');
      var finKey = normalize_(movilFull) + '|' + r.fecha;
      var fe = finMap[finKey] || { count: 0, movilRaw: movilFull.trim(), fechaISO: r.fecha };
      fe.count++;
      finMap[finKey] = fe;
      ejecutadas++;
    });
  } catch(e) { Logger.log('readPerdidaRuta finMap: ' + e); dbg.finError = String(e); }

  // ── Fase 3: cruzar para encontrar rutas demás
  var rutasExtra = [];
  Object.keys(finMap).forEach(function(key) {
    var fin = finMap[key];
    var cal = calMap[key];
    var maxPermitidas = cal ? cal.maxPermitidas : 0;
    var extra = fin.count - maxPermitidas;
    if (extra > 0) {
      rutasExtra.push({ fecha: fin.fechaISO, movil: fin.movilRaw, planificadas: maxPermitidas, ejecutadas: fin.count, extra: extra });
    }
  });
  rutasExtra.sort(function(a, b) { return a.fecha < b.fecha ? -1 : a.fecha > b.fecha ? 1 : 0; });

  const noEjecutadas = Math.max(0, planificadas - ejecutadas);
  const pct = planificadas > 0 ? (noEjecutadas / planificadas * 100).toFixed(1) : '0.0';
  return { ok: true, planificadas: planificadas, ejecutadas: ejecutadas, noEjecutadas: noEjecutadas, porcentajePerdida: pct, rutasExtra: rutasExtra, _dbg: dbg };
}

function respond(obj, callback) {
  const json = JSON.stringify(obj);
  if (json.length > 100000) console.log('[carga] respuesta: ' + Math.round(json.length / 1024) + ' KB');
  if (callback && /^[a-zA-Z_$][a-zA-Z0-9_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

// Lo que no cabe en una sola entrada de CacheService (100 KB por valor) se
// guarda partido en trozos: cada trozo en `<clave>_c0`, `<clave>_c1`, ... y
// en `<clave>` solo un índice "__chunks:N". Antes Operación, Histórico y
// Bitácora (150-450 KB) no se cacheaban nunca y se recalculaban en cada
// carga. Los trozos se escriben antes que el índice, y si al leer falta
// alguno (vencido o desalojado) se recalcula, así nunca se arma un JSON a
// medias. Para invalidar basta con borrar `<clave>` (lo que ya hacen
// clearWriteCaches_ y clearCache); los trozos huérfanos vencen solos.
const CACHE_CHUNK_CHARS = 30000;       // 30k caracteres ≤ 90 KB aunque haya tildes/emoji
const CACHE_MAX_CHUNKED_CHARS = 1500000;

function getCached(key, fn, durationSec) {
  const t0 = Date.now();
  const cache = CacheService.getScriptCache();
  const cacheKey = 'os_v20_' + key;
  const cached = cache.get(cacheKey);
  if (cached) {
    if (cached.indexOf('__chunks:') === 0) {
      const n = parseInt(cached.slice(9), 10);
      const keys = [];
      for (let i = 0; i < n; i++) keys.push(cacheKey + '_c' + i);
      const parts = cache.getAll(keys);
      let json = '';
      let completo = n > 0;
      for (let i = 0; i < n; i++) {
        const p = parts[keys[i]];
        if (p == null) { completo = false; break; }
        json += p;
      }
      if (completo) {
        try { const d = JSON.parse(json); console.log('[carga] ' + key + ': caché (' + n + ' trozos) ' + (Date.now() - t0) + ' ms'); return d; } catch (e) {}
      }
    } else {
      try { const d = JSON.parse(cached); console.log('[carga] ' + key + ': caché ' + (Date.now() - t0) + ' ms'); return d; } catch (e) {}
    }
  }
  const data = fn();
  console.log('[carga] ' + key + ': RECALCULADO ' + (Date.now() - t0) + ' ms');
  const json = JSON.stringify(data);
  const ttl = durationSec || CACHE_DURATION_SECONDS;
  try {
    if (json.length < CACHE_MAX_BYTES) {
      cache.put(cacheKey, json, ttl);
    } else if (json.length < CACHE_MAX_CHUNKED_CHARS) {
      const trozos = {};
      let n = 0;
      for (let i = 0; i < json.length; i += CACHE_CHUNK_CHARS) {
        trozos[cacheKey + '_c' + n] = json.slice(i, i + CACHE_CHUNK_CHARS);
        n++;
      }
      cache.putAll(trozos, ttl);
      cache.put(cacheKey, '__chunks:' + n, ttl);
    } else {
      Logger.log('⚠️ getCached: "' + key + '" pesa ' + json.length + ' caracteres, no cabe en caché ni en trozos — se recalcula siempre');
    }
  } catch (e) {
    Logger.log('⚠️ getCached: no se pudo guardar "' + key + '" en caché: ' + e);
  }
  return data;
}

// Corre esto UNA VEZ desde el editor (Ejecutar) para saber, con datos reales,
// qué partes del dashboard pesan demasiado para cachear y/o tardan mucho en
// calcularse. Con esto se decide dónde realmente conviene migrar a Supabase,
// en vez de adivinar.
function diagnosticoRendimiento() {
  var flotaInfo = readFlota();
  function medir(nombre, fn) {
    var t0 = new Date().getTime();
    var data;
    try { data = fn(); } catch (e) { Logger.log('❌ ' + nombre + ': ERROR — ' + e); return; }
    var ms = new Date().getTime() - t0;
    var bytes = JSON.stringify(data).length;
    var cabeEnCache = bytes < CACHE_MAX_CHUNKED_CHARS; // incluye lo que se guarda en trozos (ver getCached)
    Logger.log((cabeEnCache ? '✅' : '🚫') + ' ' + nombre + ': ' + ms + ' ms, ' + bytes + ' bytes' +
      (cabeEnCache ? '' : ' — NO CABE EN CACHÉ (límite ' + CACHE_MAX_CHUNKED_CHARS + '), se recalcula siempre'));
  }
  Logger.log('=== Diagnóstico de rendimiento (' + flotaInfo.flota.length + ' móviles en Flota) ===');
  medir('unificador (Operación)', function(){ return readUnificador(flotaInfo, null); });
  medir('historico (Finalizados)', function(){ return readFinalizados(null); });
  medir('supervisiones', function(){ return readSupervisiones(flotaInfo); });
  medir('bitacora', function(){ return readBitacora(null); });
  medir('kilometros', function(){ return readKilometros(flotaInfo); });
  medir('gps', function(){ return readGPS(flotaInfo); });
  medir('monday (4 consultas en paralelo)', function(){ return readMondayParallelBundle_(); });
  Logger.log('=== Fin del diagnóstico ===');
}

// Corré esto con la caché fría (clearCache() primero) para ver, con datos
// reales, cuánto tarda el server en armar TODO lo que carga source=all /
// getDashboardData en una sola ejecución — el mismo camino que usa el
// dashboard al abrir la página. Sirve para separar "tarda el servidor" de
// "tarda la red / el navegador", que el cronómetro de la página no distingue.
function diagnosticoCargaCompleta() {
  var t0 = new Date().getTime();
  var flotaInfo = getCached('flota', readFlota, CACHE_DURATION_SECONDS);
  Logger.log('flota: ' + (new Date().getTime() - t0) + ' ms (acumulado)');

  var t1 = new Date().getTime();
  getCached('unificador_today', function() { return readUnificador(flotaInfo, null); }, CACHE_DURATION_SECONDS);
  Logger.log('+ unificador: ' + (new Date().getTime() - t1) + ' ms | acumulado: ' + (new Date().getTime() - t0) + ' ms');

  var t2 = new Date().getTime();
  getCached('gps', function() { return readGPS(flotaInfo); }, CACHE_GPS_SECONDS);
  Logger.log('+ gps: ' + (new Date().getTime() - t2) + ' ms | acumulado: ' + (new Date().getTime() - t0) + ' ms');

  var t3 = new Date().getTime();
  getCached('historico_today', function() { return readFinalizados(null); }, CACHE_DURATION_SECONDS);
  Logger.log('+ historico: ' + (new Date().getTime() - t3) + ' ms | acumulado: ' + (new Date().getTime() - t0) + ' ms');

  var t4 = new Date().getTime();
  getCached('supervisiones', function() { return readSupervisiones(flotaInfo); }, CACHE_DURATION_SECONDS);
  Logger.log('+ supervisiones: ' + (new Date().getTime() - t4) + ' ms | acumulado: ' + (new Date().getTime() - t0) + ' ms');

  var t5 = new Date().getTime();
  readMondayParallelBundle_();
  Logger.log('+ monday (paralelo): ' + (new Date().getTime() - t5) + ' ms | acumulado: ' + (new Date().getTime() - t0) + ' ms');

  var t6 = new Date().getTime();
  getCached('bitacora_today', function() { return readBitacora(null); }, CACHE_DURATION_SECONDS);
  Logger.log('+ bitacora: ' + (new Date().getTime() - t6) + ' ms | acumulado: ' + (new Date().getTime() - t0) + ' ms');

  var t7 = new Date().getTime();
  getCached('segunda_ruta_today', function() { return readSegundaRuta(null); }, CACHE_DURATION_SECONDS);
  Logger.log('+ segundaRuta: ' + (new Date().getTime() - t7) + ' ms | acumulado: ' + (new Date().getTime() - t0) + ' ms');

  Logger.log('=== TOTAL EJECUCIÓN SERVER: ' + (new Date().getTime() - t0) + ' ms ===');
}

// Normaliza un string: lowercase, sin tildes, sin paréntesis, espacios colapsados
function normalize_(s) {
  if (!s) return '';
  return String(s)
    .toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/[\(\)]/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

// ============================================================================
// LECTOR: FLOTA
// ============================================================================
// Lee de Supabase (tabla `moviles`) en vez de abrir la Sheet en cada doGet —
// sincronizarFlotaASupabase() mantiene `moviles` al día cada 5 min a partir
// de la pestaña "Flota", que el staff sigue editando exactamente igual que
// siempre (ver ese trigger más abajo, junto a las funciones de Supabase).
// Solo trae los que siguen listados en la Sheet (en_flota = true): los que se
// borran de "Flota" desaparecen del dashboard igual que antes.
//
// `nombre` ya no sale de una columna separada de la Sheet ("Nombre Móvil"):
// en la práctica esa columna casi siempre terminaba repitiendo el valor de
// "Móvil", así que se arma igual que el fallback que ya usaba esta función
// (cliente + ' ' + movil).
function leerBajasFlota_() {
  const sheet = SpreadsheetApp.openById(SHEETS.unificador).getSheetByName('Flota');
  if (!sheet) throw new Error('Pestaña "Flota" no encontrada');
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(normalize_);
  const clienteIdx = headers.indexOf('cliente');
  const movilIdx = headers.indexOf('movil');
  const bajaIdx = headers.indexOf('baja desde');
  const conductorIdx = headers.indexOf('conductor');
  const kamIdx = headers.indexOf('kam');
  const sucursalIdx = headers.indexOf('sucursal');

  const bajas = new Map();
  if (bajaIdx < 0) return bajas;
  values.slice(1).forEach(function(row) {
    const cliente = String(row[clienteIdx] || '').trim();
    const movil = String(row[movilIdx] || '').trim();
    const fechaBaja = parseFlexibleDate(row[bajaIdx]);
    if (!cliente || !movil || !fechaBaja || isNaN(fechaBaja.getTime())) return;
    const kam = String(row[kamIdx] || '').trim();
    bajas.set(claveFlota_(cliente, movil), {
      cliente, movil, nombre: cliente + ' ' + movil,
      conductor: String(row[conductorIdx] || '').trim(),
      kam, jefeOperaciones: kam, sucursal: String(row[sucursalIdx] || '').trim(),
      bajaDesde: formatDateISO(fechaBaja)
    });
  });
  return bajas;
}

function readFlota() {
  const bajas = leerBajasFlota_();
  const rows = supabaseSelect_('moviles',
    'select=cliente,movil,sucursal,kam,conductor_actual&estado=neq.dado_de_baja&en_flota=eq.true&order=cliente.asc');

  const flota = [];
  const jefePorMovil = {};
  const jefePorNombre = {};

  rows.forEach(function(r) {
    const cliente = r.cliente || '';
    const movil = r.movil || '';
    if (!cliente || !movil) return;
    const nombre = cliente + ' ' + movil;
    const kam = r.kam || '';
    const key = (cliente + '|' + movil).toLowerCase();
    const claveBaja = claveFlota_(cliente, movil);
    const baja = bajas.get(claveBaja);
    bajas.delete(claveBaja);

    flota.push({
      cliente: cliente, movil: movil, nombre: nombre,
      conductor: r.conductor_actual || '',
      kam: kam, jefeOperaciones: kam,
      sucursal: r.sucursal || '',
      bajaDesde: baja ? baja.bajaDesde : ''
    });

    jefePorMovil[key] = kam;
    if (nombre) jefePorNombre[nombre.toLowerCase()] = kam;
  });

  // Conserva las unidades fechadas para las consultas anteriores a su baja.
  bajas.forEach(function(fila) {
    flota.push(fila);
    jefePorMovil[(fila.cliente + '|' + fila.movil).toLowerCase()] = fila.kam;
    jefePorNombre[fila.nombre.toLowerCase()] = fila.kam;
  });

  // Lista única de KAMs (para el selector global del dashboard)
  const kamsSet = {};
  flota.forEach(function(f){ if(f.kam) kamsSet[f.kam] = true; });
  const kams = Object.keys(kamsSet).sort();

  return { flota: flota, jefePorMovil: jefePorMovil, jefePorNombre: jefePorNombre, kams: kams };
}

function movilVigente_(movil, fechaISO) {
  return !movil || !movil.bajaDesde || fechaISO < movil.bajaDesde;
}

function claveFlota_(cliente, movil) {
  return normalize_(cliente) + '|' + normalize_(movil);
}

function indexarBajasFlota_(flota, clave) {
  return new Map(flota.filter(movil => movil.bajaDesde).map(movil => [clave(movil), movil]));
}

// ============================================================================
// LECTOR: UNIFICADOR
// ============================================================================
function readUnificador(flotaInfo, fechaParam) {
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  flotaInfo = flotaInfo || readFlota();
  const flota = flotaInfo.flota;
  const bajas = indexarBajasFlota_(flota, fila => claveFlota_(fila.cliente, fila.movil));

  const targetDate = fechaParam ? parseFlexibleDate(fechaParam) : new Date();
  if (!targetDate || isNaN(targetDate.getTime())) throw new Error('Fecha inválida: ' + fechaParam);
  targetDate.setHours(0, 0, 0, 0);
  const today = targetDate;

  const iniciosAntiguos = readRouteEvents(ss, 'Inicio de Ruta', today, {
    fecha: 'Fecha', cliente: 'Cliente', movil: 'Móvil',
    conductor: 'Nombre Conductor', hora: 'Hora', comuna: 'Comuna',
    comentario: 'Comentario', lugar: 'Lugar de Atención',
    idItem: 'Id Item', otroConductor: 'Otro Conductor', reemplazaACol: 'Reemplaza a'
  });

  // ↓ Ahora también leemos "Hora" en términos para detectar orden cronológico
  const terminosAntiguos = readRouteEvents(ss, 'Termino de Ruta', today, {
    fecha: 'Fecha', cliente: 'Cliente', movil: 'Móvil',
    conductor: 'Nombre Conductor', hora: 'Hora', comentario: 'Comentario',
    indicadores: 'Indicadores', comuna: 'Comuna'
  });

  // Nueva forma de inicio/término (en prueba): se suman a las hojas de siempre.
  // Si una misma ruta quedó registrada en ambos sistemas se cuenta una sola vez.
  // De las fuentes nuevas solo se toman móviles que existen en Flota: así los
  // registros de prueba (clientes/móviles inventados) no aparecen en el dashboard.
  const enFlota = new Set(flota.map(function(f){ return normalize_(f.cliente) + '|' + normalize_(f.movil); }));
  const soloFlota = function(e){ return enFlota.has(normalize_(e.cliente) + '|' + normalize_(e.movil)); };
  // App nueva: se toma de «Registro Ruta Consolidado» (Unificador), que usa la fecha REAL de envío,
  // acepta registros atrasados de días sin registro y corrige nombres de móvil. Si esa pestaña no
  // existe o falla, se vuelve a leer como antes (fecha elegida por el conductor).
  const appIni = leerAppConsolidado_(ss, today, 'Inicio');
  const appTer = leerAppConsolidado_(ss, today, 'Término');
  const inicios = fusionarEventosRuta_(iniciosAntiguos, (appIni || leerIniciosNuevo_(today)).filter(soloFlota));
  const terminos = fusionarEventosRuta_(terminosAntiguos, (appTer || leerTerminosFinalizados_(today)).filter(soloFlota));

  // Historial de inicios (para sugerir titular: un reemplazo con racha larga)
  let histInicios = {};
  try { histInicios = readHistorialInicios_(ss, today, 200); } catch (e) { histInicios = {}; }

  // Agrupar por móvil (un móvil puede tener varios inicios y términos en el mismo día)
  const iniciosPorMovil = {};
  const terminosPorMovil = {};
  inicios.forEach(function(e){
    const k = normalize_(e.cliente) + '|' + normalize_(e.movil);
    if (!iniciosPorMovil[k]) iniciosPorMovil[k] = [];
    iniciosPorMovil[k].push(e);
  });
  terminos.forEach(function(e){
    const k = normalize_(e.cliente) + '|' + normalize_(e.movil);
    if (!terminosPorMovil[k]) terminosPorMovil[k] = [];
    terminosPorMovil[k].push(e);
  });
  // Respaldo: para días ya cerrados, "Finalizados" se archiva 1 vez (trigger 1 AM) leyendo
  // directamente "Termino de Ruta". Si un móvil no tiene término en la lectura en vivo pero
  // sí quedó archivado ahí, se toma como confirmación de que la ruta sí se cerró.
  const esConsultaHoy = formatDateISO(today) === formatDateISO(new Date());
  if (!esConsultaHoy) {
    const finalizadosPorMovil = readFinalizadosPorDia_(today);
    Object.keys(finalizadosPorMovil).forEach(function(key){
      if (!terminosPorMovil[key] || terminosPorMovil[key].length === 0) {
        const fin = finalizadosPorMovil[key];
        terminosPorMovil[key] = [{
          cliente: fin.cliente, movil: fin.movil, conductor: fin.conductor,
          hora: fin.horaTermino, comuna: fin.comuna, comentario: '', indicadores: '', rowIdx: 0
        }];
      }
    });
  }

  // Ordenar cronológicamente por hora dentro de cada móvil
  function sortByHora(arr){ arr.sort(function(a, b){ return String(a.hora || '').localeCompare(String(b.hora || '')); }); }
  Object.keys(iniciosPorMovil).forEach(function(k){ sortByHora(iniciosPorMovil[k]); });
  Object.keys(terminosPorMovil).forEach(function(k){ sortByHora(terminosPorMovil[k]); });

  const moviles = flota.map(function(f) {
    const key = normalize_(f.cliente) + '|' + normalize_(f.movil);
    const inisArr = iniciosPorMovil[key] || [];
    const tersArr = terminosPorMovil[key] || [];
    const cantInicios = inisArr.length;
    const cantTerminos = tersArr.length;

    // ─── Detectar conductor distinto al titular ───
    const condTitular = normalize_(f.conductor || '');
    const alertasInicio = inisArr.map(function(ini){
      const cond = normalize_(ini.conductor || '');
      const esReemplazo = condTitular && cond && cond !== condTitular;
      // reemplazaA: usa "Reemplaza a" o "Otro Conductor" del sheet, sino infiere desde el titular
      const reemplazaA = ini.reemplazaACol || ini.otroConductor || (esReemplazo ? (f.conductor || '') : '');
      return {
        hora: ini.hora || '',
        conductor: ini.conductor || '',
        esReemplazo: esReemplazo,
        reemplazaA: reemplazaA,
        movilReemplazado: '',
        comuna: ini.comuna || '',
        lugar: ini.lugar || '',
        idItem: ini.idItem || '',
        origen: ini.origen || 'antiguo',
        rowIdx: ini.rowIdx || 0,
        _sheetRow: ini.rowIdx || 0
      };
    });
    const tieneReemplazo = alertasInicio.some(function(a){ return a.esReemplazo; });

    // ─── Detectar doble inicio sin término registrado ───
    // Hay doble inicio cuando hay más rutas iniciadas que (términos + 1).
    // Ejemplos: 2i/0t → sí | 2i/1t → no (una cerró, la otra activa) | 3i/1t → sí
    const dobleInicioSinTermino = cantInicios > cantTerminos + 1;

    // ─── Consolidar indicadores: sumar atenciones de TODOS los términos ───
    let totalAtenciones = 0;
    const breakdownAcc = {};
    tersArr.forEach(function(ter){
      const ind = parsearIndicadores_(ter.indicadores);
      totalAtenciones += ind.total;
      ind.breakdown.forEach(function(it){
        breakdownAcc[it.key] = (breakdownAcc[it.key] || 0) + it.value;
      });
    });
    const breakdown = Object.keys(breakdownAcc)
      .map(function(k){ return { key: k, value: breakdownAcc[k] }; })
      .sort(function(a, b){ return b.value - a.value; });

    // ─── Titular sugerido: racha de un conductor de reemplazo ───
    const rachaReemplazo = calcularRachaReemplazo_(histInicios[key] || [], f.conductor || '');
    const sugerenciaTitular = (rachaReemplazo && rachaReemplazo.sugerido)
      ? { conductor: rachaReemplazo.conductor, rutas: rachaReemplazo.rutas, desde: rachaReemplazo.desde }
      : null;

    const conductorActual = cantInicios > 0 ? inisArr[cantInicios - 1].conductor :
                            (cantTerminos > 0 ? tersArr[cantTerminos - 1].conductor : f.conductor);
    const horaPrimerInicio = cantInicios > 0 ? inisArr[0].hora : '';
    const comunaActual = cantInicios > 0 ? inisArr[cantInicios - 1].comuna :
                        (cantTerminos > 0 ? tersArr[cantTerminos - 1].comuna : '');
    const lugarActual = cantInicios > 0 ? inisArr[cantInicios - 1].lugar : '';

    return {
      cliente: f.cliente, movil: f.movil, nombre: f.nombre,
      conductor: conductorActual,
      conductorTitular: f.conductor || '',
      hora: horaPrimerInicio,
      comuna: comunaActual, lugar: lugarActual,
      kam: f.kam, jefeOperaciones: f.jefeOperaciones, sucursal: f.sucursal,

      // Backward compat (0/1)
      inicio: cantInicios > 0 ? 1 : 0,
      termino: cantTerminos > 0 ? 1 : 0,

      // Contadores reales
      cantInicios: cantInicios,
      cantTerminos: cantTerminos,
      rutasEnCurso: Math.max(0, cantInicios - cantTerminos),

      // Alertas
      alertasInicio: alertasInicio,
      tieneReemplazo: tieneReemplazo,
      rachaReemplazo: rachaReemplazo,
      sugerenciaTitular: sugerenciaTitular,
      dobleInicioSinTermino: dobleInicioSinTermino,
      multiplesRutas: cantInicios > 1,

      // Atenciones consolidadas
      actividadTotal: totalAtenciones,
      atenciones: totalAtenciones,
      breakdown: breakdown,

      indicadoresRaw: cantTerminos > 0 ? String(tersArr[cantTerminos - 1].indicadores || '').slice(0, 300) : '',
      comentarioInicio: cantInicios > 0 ? String(inisArr[0].comentario || '').slice(0, 150) : '',
      comentarioTermino: cantTerminos > 0 ? String(tersArr[cantTerminos - 1].comentario || '').slice(0, 150) : '',
      horaTermino: cantTerminos > 0 ? (tersArr[cantTerminos - 1].hora || '') : '',
      origenInicios: inisArr.map(function(e){ return e.origen || 'antiguo'; }),
      origenTerminos: tersArr.map(function(e){ return e.origen || 'antiguo'; }),
      lastInicioRowIdx: cantInicios > 0 ? (inisArr[cantInicios - 1].rowIdx || 0) : 0,
      lastInicioIdItem: cantInicios > 0 ? (inisArr[cantInicios - 1].idItem || '') : '',
      esMovilDeReemplazo: false,
      _canEditFlota: !!(f.conductor)
    };
  });

  // Detectar móviles de reemplazo: entradas en Inicio de Ruta que no matchearon ningún vehículo de Flota
  const flotaKeys = new Set(moviles.map(function(m){ return (m.cliente + '|' + m.movil).toLowerCase(); }));
  const movilesDeReemplazo = [];
  Object.keys(iniciosPorMovil).forEach(function(k){
    if (flotaKeys.has(k)) return;
    const inisArr = iniciosPorMovil[k];
    const tersArr = terminosPorMovil[k] || [];
    const ini = inisArr[inisArr.length - 1];
    const cantI = inisArr.length, cantT = tersArr.length;
    movilesDeReemplazo.push({
      cliente: ini.cliente, movil: ini.movil,
      nombre: ini.cliente + ' ' + ini.movil,
      conductor: ini.conductor || '',
      conductorTitular: ini.otroConductor || '',
      hora: ini.hora || '', comuna: ini.comuna || '', lugar: ini.lugar || '',
      kam: '', sucursal: '', jefeOperaciones: '',
      inicio: 1, termino: cantT > 0 ? 1 : 0,
      cantInicios: cantI, cantTerminos: cantT,
      rutasEnCurso: Math.max(0, cantI - cantT),
      atenciones: 0, actividadTotal: 0, breakdown: [],
      tieneReemplazo: false, esMovilDeReemplazo: true,
      dobleInicioSinTermino: false, multiplesRutas: cantI > 1,
      alertasInicio: inisArr.map(function(i){ return { hora: i.hora, conductor: i.conductor, esReemplazo: false, reemplazaA: '', origen: i.origen || 'antiguo', _sheetRow: i.rowIdx || 0, rowIdx: i.rowIdx || 0 }; }),
      lastInicioRowIdx: ini.rowIdx || 0, lastInicioIdItem: ini.idItem || '',
      _canEditFlota: false
    });
  });

  const totalInicios = inicios.length;
  const totalTerminos = terminos.length;
  // Ojo: NO usar Object.keys(iniciosPorMovil/terminosPorMovil).length acá —
  // esos mapas incluyen entradas de "Inicio de Ruta" que no matchean ningún
  // vehículo de Flota (los que terminan en movilesDeReemplazo), así que
  // inflan el conteo respecto al total real de la flota (moviles.length) y
  // desincronizan la tarjeta KPI del tooltip de detalle (que sí filtra sobre
  // `moviles`). Se cuenta directo sobre `moviles` para que ambos coincidan.
  const movilesConInicio = moviles.filter(function(m){ return m.inicio === 1; }).length;
  const movilesConTermino = moviles.filter(function(m){ return m.termino === 1; }).length;
  const movilesConDobles = moviles.filter(function(m){ return m.multiplesRutas; }).length;
  const movilesConReemplazo = moviles.filter(function(m){ return m.tieneReemplazo; }).length;
  const movilesConDobleInicioSinTermino = moviles.filter(function(m){ return m.dobleInicioSinTermino; }).length;
  const totalActividad = moviles.reduce(function(s, m){ return s + (m.actividadTotal || 0); }, 0);

  // Omitir del monitoreo de inicios solo a los móviles dados de baja sin inicio para esa fecha.
  const fechaISO = formatDateISO(today);
  const movilesParaInicio = moviles.filter(movil => movil.inicio === 1 ||
    movilVigente_(bajas.get(claveFlota_(movil.cliente, movil.movil)), fechaISO));

  return {
    moviles: movilesParaInicio,
    movilesDeReemplazo: movilesDeReemplazo,
    fecha: formatDateDDMMYYYY(today),
    stats: {
      flotaTotal: movilesParaInicio.length,
      iniciosHoy: totalInicios,
      terminosHoy: totalTerminos,
      movilesConInicio: movilesConInicio,
      movilesConTermino: movilesConTermino,
      movilesConDobles: movilesConDobles,
      movilesConReemplazo: movilesConReemplazo,
      movilesConDobleInicioSinTermino: movilesConDobleInicioSinTermino,
      rutasEnCurso: Math.max(0, totalInicios - totalTerminos),
      totalActividad: totalActividad,
      totalAtenciones: totalActividad,
      // Seguimiento de la nueva forma de inicio/término: cuántos vinieron de cada sistema
      iniciosPorOrigen: contarPorOrigen_(inicios),
      terminosPorOrigen: contarPorOrigen_(terminos)
    }
  };
}

// Parsea el campo Indicadores y devuelve {total, breakdown}.
//
// Acepta cualquiera de estos formatos por celda:
//   - JSON estricto:                  {"Atenciones": 23, "Trámites": 5}
//   - JSON-like sin comillas en keys: {Atenciones: 23, Trámites: 5}
//   - JSON-like con keys vacías:      {"Total Afiliados Ejecutivo 1": 2, "Total Afiliados Ejecutivo 2": ,}
//   - Texto plano:                    "Atenciones: 23, Trámites: 5"
//   - Número directo
//
// Reglas:
//   1. Solo cuenta pares "clave: número entero positivo o cero" (ignora vacíos, null, strings).
//   2. Si existe un campo consolidador ("Total atenciones", "Total personas atendidas",
//      "Total Pacientes Atendidos", "Total Atenciones") cuyo valor coincide aproximadamente
//      con la suma del resto, usa ese como total y el resto como breakdown
//      (evita doble conteo).
//   3. Si no hay consolidador, suma todos los campos.
//   4. breakdown es array de {key, value} solo con valores > 0, ordenado desc.
function parsearIndicadores_(v) {
  if (v === null || v === undefined || v === '') return { total: 0, breakdown: [] };
  if (typeof v === 'number') return { total: Math.max(0, Math.floor(v)), breakdown: [] };
  const s = String(v).trim();
  if (!s) return { total: 0, breakdown: [] };
  if (/^\d+$/.test(s)) return { total: parseInt(s, 10), breakdown: [] };

  // Regex tolerante: captura "key": número  o  key: número
  // Permite letras, dígitos, espacios, paréntesis, guiones, puntos, %, <, >, /, & en el nombre.
  const re = /["']?([A-Za-z0-9ÁÉÍÓÚáéíóúÑñ\u00C0-\u017F\(\)\-\.\s<>%\/&]+?)["']?\s*:\s*([0-9]+)(?=\s*[,\}\n\r]|\s*$)/g;
  const items = [];
  let m;
  while ((m = re.exec(s)) !== null) {
    const key = m[1].trim().replace(/^["']|["']$/g, '');
    const val = parseInt(m[2], 10);
    if (!isNaN(val) && val > 0 && key) {
      items.push({ key: key, value: val });
    }
  }
  if (items.length === 0) return { total: 0, breakdown: [] };

  // Detectar consolidador
  const CONSOLIDATORS = [
    'total atenciones', 'total personas atendidas',
    'total pacientes atendidos', 'total pacientes con necesidad de derivacion a especialista'
  ];
  // Campos demográficos: son desgloses de las mismas personas, no atenciones adicionales
  const DEMO_EXACT = ['hombre', 'mujer', 'sexo masculino', 'sexo femenino'];
  const DEMO_PREFIX = ['rango'];
  function isDemografico_(key) {
    const n = normalize_(key);
    if (DEMO_EXACT.indexOf(n) >= 0) return true;
    for (var d = 0; d < DEMO_PREFIX.length; d++) { if (n.indexOf(DEMO_PREFIX[d]) === 0) return true; }
    return false;
  }

  let consolidadorIdx = -1;
  for (let i = 0; i < items.length; i++) {
    if (CONSOLIDATORS.indexOf(normalize_(items[i].key)) >= 0) {
      consolidadorIdx = i;
      break;
    }
  }

  let total, breakdown;
  if (consolidadorIdx >= 0) {
    const cons = items[consolidadorIdx];
    // Verificar que el consolidador no sea sospechoso: si la suma del resto es
    // 0 (no hay desglose), igual usar el consolidador como total.
    const otros = items.filter(function(_, i){ return i !== consolidadorIdx; });
    const sumaOtros = otros.reduce(function(a, b){ return a + b.value; }, 0);
    // Si la suma del resto es muy distinta al consolidador (>2x o <0.5x), preferir la suma.
    // Esto cubre casos raros donde "Total atenciones" no calza con el detalle.
    if (sumaOtros > 0 && (sumaOtros > cons.value * 2 || sumaOtros < cons.value * 0.5)) {
      total = sumaOtros;
      breakdown = otros.slice().sort(function(a, b){ return b.value - a.value; });
    } else {
      total = cons.value;
      breakdown = otros.sort(function(a, b){ return b.value - a.value; });
    }
  } else {
    // Sin consolidador: sumar solo campos de atenciones, excluir demográficos
    const atencItems = items.filter(function(it){ return !isDemografico_(it.key); });
    total = atencItems.reduce(function(a, b){ return a + b.value; }, 0);
    breakdown = atencItems.slice().sort(function(a, b){ return b.value - a.value; });
  }
  return { total: total, breakdown: breakdown };
}

function readRouteEvents(ss, sheetName, targetDate, colMap) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Pestaña "' + sheetName + '" no encontrada');
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
  const headers = values[0].map(h => String(h || '').trim());
  const idx = {};
  Object.keys(colMap).forEach(field => { idx[field] = headers.indexOf(colMap[field]); });

  if (idx.fecha === -1) throw new Error('Columna "' + colMap.fecha + '" no encontrada en ' + sheetName);

  // Columnas donde se marcan los registros de prueba (aunque el colMap no las pida)
  const colsPrueba = ['Id Item', 'ID', 'Cliente', 'Móvil']
    .map(function(h){ return headers.indexOf(h); })
    .filter(function(i){ return i >= 0; });

  const targetDay = formatDateISO(targetDate);
  const eventos = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const fechaRaw = row[idx.fecha];
    if (!fechaRaw) continue;
    const fecha = parseFlexibleDate(fechaRaw);
    if (!fecha || isNaN(fecha.getTime())) continue;
    if (formatDateISO(fecha) !== targetDay) continue;
    if (esRegistroPrueba_(colsPrueba.map(function(c){ return row[c]; }))) continue;

    const evt = { fecha: targetDay, rowIdx: i + 1 };
    Object.keys(idx).forEach(field => {
      if (field === 'fecha') return;
      if (idx[field] >= 0) {
        const v = row[idx[field]];
        if (field === 'hora') evt[field] = formatTime(v);
        else evt[field] = String(v || '').trim();
      }
    });
    // Si no hay columna Hora separada, extrae el tiempo del campo Fecha (datetime)
    if (!evt.hora && fechaRaw instanceof Date) evt.hora = formatTime(fechaRaw);
    eventos.push(evt);
  }
  return eventos;
}

// Hora "HH:MM" de un valor de celda, o '' si no trae hora (una fecha a medianoche
// no cuenta como hora real).
function horaDeCelda_(v) {
  if (!v) return '';
  if (v instanceof Date) return (v.getHours() || v.getMinutes()) ? formatTime(v) : '';
  const m = String(v).match(/(\d{1,2}):(\d{2})/);
  return m ? m[1].padStart(2, '0') + ':' + m[2] : '';
}

// Lee eventos de ruta (inicios o términos) de una hoja externa para un día.
// - colMap: campo -> [posibles encabezados] (se comparan normalizados).
// - opts.ultimasFilas: si se indica, solo lee el encabezado + las últimas N filas.
// - opts.horaDesde: campos (de colMap) de donde sacar la hora si no hay campo 'hora'.
// - opts.origen: etiqueta que se guarda en cada evento.
// Nunca lanza: si algo falla, deja log y devuelve [] para no romper el dashboard.
function leerEventosHojaExterna_(spreadsheetId, tabName, targetDate, colMap, opts) {
  opts = opts || {};
  try {
    const sheet = SpreadsheetApp.openById(spreadsheetId).getSheetByName(tabName);
    if (!sheet) { Logger.log('leerEventosHojaExterna_: pestaña "' + tabName + '" no encontrada'); return []; }
    const lastRow = sheet.getLastRow(), lastCol = sheet.getLastColumn();
    if (lastRow < 2) return [];

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return normalize_(h); });
    const idx = {};
    Object.keys(colMap).forEach(function(field){
      idx[field] = -1;
      for (let i = 0; i < colMap[field].length && idx[field] < 0; i++) idx[field] = headers.indexOf(normalize_(colMap[field][i]));
    });
    if (idx.fecha < 0 || idx.cliente < 0 || idx.movil < 0) {
      Logger.log('leerEventosHojaExterna_: faltan columnas Fecha/Cliente/Móvil en "' + tabName + '"');
      return [];
    }

    const desde = opts.ultimasFilas ? Math.max(2, lastRow - opts.ultimasFilas + 1) : 2;
    const values = sheet.getRange(desde, 1, lastRow - desde + 1, lastCol).getValues();

    const targetDay = formatDateISO(targetDate);
    const eventos = [];
    values.forEach(function(row){
      const fecha = parseFlexibleDate(row[idx.fecha]);
      if (!fecha || isNaN(fecha.getTime()) || formatDateISO(fecha) !== targetDay) return;
      const evt = { fecha: targetDay, rowIdx: 0, origen: opts.origen || 'nuevo' };
      Object.keys(idx).forEach(function(field){
        if (field === 'fecha' || idx[field] < 0) return;
        const v = row[idx[field]];
        evt[field] = field === 'hora' ? horaDeCelda_(v) : String(v || '').trim();
      });
      if (!evt.hora) {
        const fuentes = ['fecha'].concat(opts.horaDesde || []);
        for (let i = 0; i < fuentes.length && !evt.hora; i++) {
          if (idx[fuentes[i]] >= 0) evt.hora = horaDeCelda_(row[idx[fuentes[i]]]);
        }
      }
      if (evt.cliente && evt.movil) eventos.push(evt);
    });
    return eventos;
  } catch (e) {
    Logger.log('leerEventosHojaExterna_(' + tabName + '): ' + e);
    return [];
  }
}

// Eventos de la app nueva desde la pestaña «Registro Ruta Consolidado» del Unificador
// (la arma el script RegistroRutaConsolidado.gs cada 5 minutos). Devuelve null si no se puede leer.
// Columnas: Fecha (dd-MM-yyyy), Hora, Tipo, Cliente, Móvil, Cliente Móvil, Conductor, Vía,
// Fecha indicada, Patente, Observación, Comuna, Lugar, Comentario, Indicadores.
function leerAppConsolidado_(ss, targetDate, tipo) {
  try {
    const sh = ss.getSheetByName('Registro Ruta Consolidado');
    if (!sh || sh.getLastRow() < 2) return null;
    const v = sh.getRange(1, 1, sh.getLastRow(), Math.min(15, sh.getLastColumn())).getDisplayValues();
    const h = v[0].map(function(x){ return normalize_(x); });
    const c = function(n){ return h.indexOf(normalize_(n)); };
    const iF = c('Fecha'), iH = c('Hora'), iT = c('Tipo'), iC = c('Cliente'), iM = c('Móvil'), iCo = c('Conductor'), iV = c('Vía');
    if (iF < 0 || iT < 0 || iC < 0 || iM < 0 || iV < 0) return null;
    const iCom = c('Comuna'), iLug = c('Lugar'), iCmt = c('Comentario'), iInd = c('Indicadores');
    const d = targetDate, objetivo = ('0' + d.getDate()).slice(-2) + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + d.getFullYear();
    const targetDay = formatDateISO(targetDate), out = [];
    for (let i = 1; i < v.length; i++) {
      const r = v[i];
      if (r[iF] !== objetivo || r[iT] !== tipo || r[iV] !== 'App') continue;
      out.push({
        fecha: targetDay, rowIdx: 0, origen: 'nuevo',
        cliente: r[iC], movil: r[iM], conductor: iCo >= 0 ? r[iCo] : '', hora: iH >= 0 ? r[iH] : '',
        comuna: iCom >= 0 ? r[iCom] : '', lugar: iLug >= 0 ? r[iLug] : '',
        comentario: iCmt >= 0 ? r[iCmt] : '', indicadores: iInd >= 0 ? r[iInd] : ''
      });
    }
    return out;
  } catch (e) {
    Logger.log('leerAppConsolidado_: ' + e);
    return null;
  }
}

// Inicios de la nueva forma de inicio de ruta (planilla "Inicios de Rutas").
function leerIniciosNuevo_(targetDate) {
  return leerEventosHojaExterna_(SHEETS.iniciosNuevo, INICIOS_NUEVO_TAB, targetDate, {
    fecha: ['Fecha'], cliente: ['Cliente'], movil: ['Móvil', 'Movil'],
    // La app nueva aún no guarda la hora; cuando la agregue, cualquiera de estos nombres sirve.
    // Si en cambio la mete dentro de "Fecha" o "Enviado a Ruta" (fecha + hora), también se toma.
    conductor: ['Conductor', 'Nombre Conductor'],
    hora: ['Hora', 'Hora Inicio', 'Hora de Inicio', 'Hora Inicio Ruta', 'Hora de Inicio de Ruta', 'Hora Envio', 'Hora Envío'],
    comuna: ['Comuna'], lugar: ['Lugar de Atencion', 'Lugar de Atención'],
    comentario: ['Comentario'], enviado: ['Enviado a Ruta'], region: ['Region', 'Región']
  }, { horaDesde: ['enviado'], origen: 'nuevo' });
}

// Términos registrados directamente en la planilla "Finalizados".
function leerTerminosFinalizados_(targetDate) {
  return leerEventosHojaExterna_(SHEETS.finalizados, FINALIZADOS_SHEET_TAB, targetDate, {
    fecha: ['Fecha'], cliente: ['Cliente'], movil: ['Notacion', 'Notación', 'Móvil', 'Movil'],
    conductor: ['Conductor', 'Nombre Conductor'], hora: ['Hora Termino', 'Hora Término'],
    comuna: ['Comuna'], comentario: ['Comentario'], indicadores: ['Indicadores'],
    region: ['Region', 'Región'], idItem: ['ID']
  }, { ultimasFilas: FINALIZADOS_FILAS_RECIENTES, origen: 'nuevo' });
}

// Junta eventos del sistema antiguo y del nuevo sin contar dos veces la misma ruta.
// Por móvil, se ordenan ambas listas por hora y se emparejan 1 a 1: el par queda como
// un solo evento (origen 'ambos', datos del antiguo y huecos completados con el nuevo);
// lo que sobra de cualquiera de las dos listas se agrega tal cual.
function fusionarEventosRuta_(antiguos, nuevos) {
  function agrupar(arr) {
    const g = {};
    arr.forEach(function(e){
      const k = normalize_(e.cliente) + '|' + normalize_(e.movil);
      (g[k] = g[k] || []).push(e);
    });
    Object.keys(g).forEach(function(k){
      g[k].sort(function(a, b){ return String(a.hora || '').localeCompare(String(b.hora || '')); });
    });
    return g;
  }
  const gA = agrupar(antiguos), gN = agrupar(nuevos);
  const keys = {};
  Object.keys(gA).concat(Object.keys(gN)).forEach(function(k){ keys[k] = true; });

  const out = [];
  Object.keys(keys).forEach(function(k){
    const a = gA[k] || [], n = gN[k] || [];
    for (let i = 0; i < Math.max(a.length, n.length); i++) {
      if (a[i] && n[i]) {
        const e = Object.assign({}, a[i], { origen: 'ambos' });
        Object.keys(n[i]).forEach(function(f){ if (!e[f] && n[i][f]) e[f] = n[i][f]; });
        out.push(e);
      } else if (a[i]) {
        out.push(Object.assign({}, a[i], { origen: 'antiguo' }));
      } else {
        out.push(n[i]);
      }
    }
  });
  return out;
}

// Cuenta eventos por origen: { antiguo, nuevo, ambos }.
function contarPorOrigen_(eventos) {
  const c = { antiguo: 0, nuevo: 0, ambos: 0 };
  eventos.forEach(function(e){ if (c[e.origen] !== undefined) c[e.origen]++; });
  return c;
}

// Nombres de conductor que no son una persona real (no pueden ser titular sugerido)
function esConductorValido_(c) {
  const n = normalize_(c);
  if (!n) return false;
  return ['otro', 'otros', 'n/a', 'na', 's/i', 'si', 'sin conductor', 'sin informacion',
          'conductor', 'reemplazo', 'pendiente', '-', '.', 'x'].indexOf(n) < 0;
}

// Historial de "quién manejó cada móvil cada día" en los últimos `dias` días.
// Fuente principal: archivo "Finalizados" (SHEETS.finalizados) — acumula histórico.
// Se completa con "Inicio de Ruta" en vivo para los días que aún no se archivaron.
// Devuelve, por móvil, [{ f: Date, c: conductor }] con UNA entrada por día,
// ordenada del más reciente al más viejo. Para sugerir titular.
function readHistorialInicios_(ss, hastaFecha, dias) {
  ss = ss || SpreadsheetApp.openById(SHEETS.unificador);
  const corte = new Date(hastaFecha ? hastaFecha.getTime() : Date.now());
  corte.setHours(0, 0, 0, 0);
  corte.setDate(corte.getDate() - (dias || 200));

  // porMovil[key][fechaISO] = conductor (primer registro del día gana)
  const porMovil = {};
  function add_(cliente, movil, fecha, cond) {
    if (!cliente || !movil || !cond) return;
    if (!fecha || isNaN(fecha.getTime()) || fecha < corte) return;
    const key = normalize_(cliente) + '|' + normalize_(movil);
    const fiso = formatDateISO(fecha);
    if (!porMovil[key]) porMovil[key] = {};
    if (!(fiso in porMovil[key])) porMovil[key][fiso] = String(cond).trim();
  }
  function scan_(sheet, cols) {
    if (!sheet) return;
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const values = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
    const hN = values[0].map(function(h){ return normalize_(h); });
    function idx_(names){ for (var i = 0; i < names.length; i++){ var k = hN.indexOf(normalize_(names[i])); if (k >= 0) return k; } return -1; }
    const iF = idx_(cols.fecha), iC = idx_(cols.cliente), iM = idx_(cols.movil), iK = idx_(cols.conductor);
    if (iF < 0 || iC < 0 || iM < 0 || iK < 0) return;
    for (var i = 1; i < values.length; i++) {
      add_(String(values[i][iC] || '').trim(), String(values[i][iM] || '').trim(),
           parseFlexibleDate(values[i][iF]), String(values[i][iK] || '').trim());
    }
  }

  // 1) Archivo histórico (Supabase — filtra por fecha con índice, no trae todo)
  try {
    const filas = supabaseSelect_('rutas_finalizadas',
      'select=fecha,cliente,movil,conductor&fecha=gte.' + formatDateISO(corte) + '&order=fecha.desc&limit=5000');
    filas.forEach(function(r) { add_(r.cliente, r.movil, parseFlexibleDate(r.fecha), r.conductor); });
  } catch (e) { /* seguir con lo que haya */ }

  // 2) Días recientes aún no archivados
  scan_(ss.getSheetByName('Inicio de Ruta'),
        { fecha: ['Fecha'], cliente: ['Cliente'], movil: ['Móvil', 'Movil'], conductor: ['Nombre Conductor', 'Conductor'] });

  // 3) Nueva forma de inicio de ruta (planilla "Inicios de Rutas")
  try {
    scan_(SpreadsheetApp.openById(SHEETS.iniciosNuevo).getSheetByName(INICIOS_NUEVO_TAB),
          { fecha: ['Fecha'], cliente: ['Cliente'], movil: ['Móvil', 'Movil'], conductor: ['Conductor', 'Nombre Conductor'] });
  } catch (e) { /* seguir con lo que haya */ }

  const hist = {};
  Object.keys(porMovil).forEach(function(key){
    hist[key] = Object.keys(porMovil[key])
      .map(function(fiso){ return { f: parseFlexibleDate(fiso), c: porMovil[key][fiso] }; })
      .sort(function(a, b){ return b.f - a.f; });
  });
  return hist;
}

// Dado el historial de inicios de un móvil y su titular, calcula la "racha" de
// reemplazo: inicios consecutivos (desde el más reciente) de conductores != titular,
// cortando en cuanto reaparece el titular. Devuelve null si no hay racha.
function calcularRachaReemplazo_(evs, titular) {
  const titN = normalize_(titular || '');
  if (!titN || !evs || evs.length === 0) return null;
  const racha = [];
  for (let x = 0; x < evs.length; x++) {
    if (normalize_(evs[x].c) === titN) break;   // titular manejó → corta (regla: 1 vez reinicia)
    racha.push(evs[x]);
  }
  if (racha.length === 0) return null;
  const porCond = {};
  racha.forEach(function(e){
    if (!esConductorValido_(e.c)) return;   // "Otro", "S/I", etc. no pueden ser titular
    const n = normalize_(e.c);
    if (!porCond[n]) porCond[n] = { nombre: e.c, k: 0 };
    porCond[n].k++;
  });
  let dom = null;
  Object.keys(porCond).forEach(function(n){ if (!dom || porCond[n].k > dom.k) dom = porCond[n]; });
  if (!dom) return null;   // la racha es solo de conductores sin identificar
  const dominante = dom.k >= racha.length * 0.8;
  return {
    conductor:  dom.nombre,
    rutas:      dom.k,
    rachaTotal: racha.length,
    desde:      formatDateISO(racha[racha.length - 1].f),
    dominante:  dominante,
    sugerido:   dominante && dom.k >= 22   // umbral: 22 rutas
  };
}

// ============================================================================
// LECTOR: GPS
// ============================================================================
// LECTOR: GPS — hoja Base de Informes GPS
// ============================================================================

// Fingerprint de palabras: normaliza, quita "movil", reemplaza separadores,
// ordena palabras → resultado comparable sin importar orden ni acentos.
// Ejemplos:
//   "Caja 18 Móvil Osorno"        → "18|caja|osorno"
//   "Caja 18 Osorno"              → "18|caja|osorno"   (mismo fp)
//   "Clínica Dental 1 - Lampa"    → "1|clinica|dental|lampa"
//   "Lampa Clínica Dental 1"      → "1|clinica|dental|lampa"   (mismo fp)
function fingerprintGPS_(s) {
  return normalize_(s)
    .replace(/\bmovil\b/g, '')
    .replace(/[\/\-]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .split(' ')
    .filter(function(w) { return w.length > 1; })
    .sort()
    .join('|');
}

// Lee de Supabase (tabla gps_estado_actual) en vez de las Sheets — todo el
// agrupado por Agrupación, el matching por fingerprint contra Flota y la
// fusión con las alertas de "Calendario diario" ya lo hace
// sincronizarGpsASupabase() (cada 5 min, ver esa función junto al resto de
// sincronizaciones), así que acá no queda casi lógica.
function readGPS() {
  const todayStr = formatDateISO(new Date());
  const rows = supabaseSelect_('gps_estado_actual', 'select=*&fecha=eq.' + todayStr);

  const rutas = rows.map(function(r) {
    return {
      nombre: r.nombre, cliente: r.cliente || '', movil: r.movil || '',
      jefeOperaciones: r.kam || '',
      posicionReal: (r.posicion_lat != null && r.posicion_lng != null) ? [r.posicion_lat, r.posicion_lng] : null,
      puntoPlanificado: (r.punto_lat != null && r.punto_lng != null) ? [r.punto_lat, r.punto_lng] : null,
      tipoAlerta: r.tipo_alerta || 'Sin datos',
      sinMovimiento: !!r.sin_movimiento,
      alejandose: !!r.alejandose,
      distanciaMetros: r.distancia_metros,
      atrasoMinutos: r.atraso_minutos,
      horaUltimo: r.hora_ultimo || '',
      posicionDescripcion: r.posicion_descripcion || '',
      tieneRutaCalendario: !!r.tiene_ruta_calendario
    };
  });

  return {
    rutas: rutas, fecha: todayStr,
    stats: {
      total:         rutas.length,
      conAtraso:     rutas.filter(function(r){ return r.tipoAlerta === 'Atraso'; }).length,
      enHorario:     rutas.filter(function(r){ return r.tipoAlerta === 'En horario'; }).length,
      sinMovimiento: rutas.filter(function(r){ return r.sinMovimiento; }).length,
      alejandose:    rutas.filter(function(r){ return r.alejandose; }).length
    }
  };
}

// Lee alertas del spreadsheet GPS Tiempo Real (Calendario diario)
function readGPSAlertas_() {
  const ss = SpreadsheetApp.openById(SHEETS.gpsRealTime);
  const sheet = ss.getSheetByName('Calendario diario') || ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};

  const values = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
  const headers = values[0].map(function(h){ return String(h||'').trim(); });

  const idx = {
    movil:      headers.indexOf('Movil'),
    fecha:      headers.indexOf('Fecha'),
    estadoRuta: headers.indexOf('Estado de Ruta'),
    punto1:     headers.indexOf('Punto de Atención'),
    sinMov:     headers.indexOf('Alerta no Movimiento'),
    dist1:      headers.indexOf('Distancia Punto de Atención 1'),
    alej1:      headers.indexOf('Alerta Alejándose punto 1'),
    dist2:      headers.indexOf('Distancia Punto de Atención 2'),
    alej2:      headers.indexOf('Alerta Alejándose Punto 2')
  };
  if (idx.movil === -1 || idx.fecha === -1) return {};

  const today = new Date(); today.setHours(0,0,0,0);
  const todayStr = formatDateISO(today);
  const alertMap = {};

  for (var i = 1; i < values.length; i++) {
    const row = values[i];
    const fechaRaw = row[idx.fecha];
    if (!fechaRaw) continue;
    const fecha = parseFlexibleDate(fechaRaw);
    if (!fecha || formatDateISO(fecha) !== todayStr) continue;

    const movilStr = String(row[idx.movil]||'').trim();
    if (!movilStr) continue;
    const fp = fingerprintGPS_(movilStr);
    if (alertMap[fp]) continue; // ya procesado

    const estado = idx.estadoRuta >= 0 ? String(row[idx.estadoRuta]||'').trim() : '';
    var tipoAlerta = 'Con GPS';
    if (estado.indexOf('Atraso')     >= 0) tipoAlerta = 'Atraso';
    else if (estado.indexOf('En horario') >= 0) tipoAlerta = 'En horario';

    const sinMov = idx.sinMov >= 0 && String(row[idx.sinMov]||'').indexOf('✓') >= 0;
    const alej1  = idx.alej1  >= 0 && String(row[idx.alej1] ||'').indexOf('✓') >= 0;
    const alej2  = idx.alej2  >= 0 && String(row[idx.alej2] ||'').indexOf('✓') >= 0;
    const dist1  = idx.dist1  >= 0 ? lastNumberGPS_(row[idx.dist1]) : null;
    const dist2  = idx.dist2  >= 0 ? lastNumberGPS_(row[idx.dist2]) : null;
    const punto  = idx.punto1 >= 0 ? parseLatLng(row[idx.punto1]) : null;
    const tGPS   = calcularTiempoGPS_(row, idx, estado, dist1, dist2, alej1, alej2);

    alertMap[fp] = {
      tipoAlerta:       tipoAlerta,
      sinMovimiento:    sinMov,
      alejandose:       alej1 || alej2,
      distanciaMetros:  dist1 !== null ? dist1 : dist2,
      puntoPlanificado: punto,
      atrasoMinutos:    tGPS.atrasoMinutos
    };
  }
  return alertMap;
}

function timeToMinutesGPS_(v) {
  const t = formatTime(v); if (!t) return null;
  const m = String(t).match(/^(\d{1,2}):(\d{2})/); if (!m) return null;
  return parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
}
function lastNumberGPS_(v) {
  if (v === null || v === undefined || v === '') return null;
  const nums = String(v).split(',').map(x => parseFloat(String(x).trim())).filter(n => !isNaN(n));
  return nums.length ? nums[nums.length - 1] : null;
}
function extractMinutesGPS_(texto) {
  if (!texto) return null;
  const s = String(texto);
  let m = s.match(/\((\d+)\s*min/i); if (m) return parseInt(m[1], 10);
  m = s.match(/(\d+)\s*minutos/i); if (m) return parseInt(m[1], 10);
  m = s.match(/(\d+)\s*min/i); if (m) return parseInt(m[1], 10);
  return null;
}
function extractPuntoGPS_(texto) {
  if (!texto) return null;
  const m = String(texto).match(/Punto\s*(1|2)/i);
  return m ? parseInt(m[1], 10) : null;
}
function calcularTiempoGPS_(row, idx, estado, dist1, dist2, alej1, alej2) {
  const ahora = new Date();
  const ahoraMin = ahora.getHours() * 60 + ahora.getMinutes();
  const ini1 = idx.horaInicio1 >= 0 ? timeToMinutesGPS_(row[idx.horaInicio1]) : null;
  const fin1 = idx.horaFin1 >= 0 ? timeToMinutesGPS_(row[idx.horaFin1]) : null;
  const ini2 = idx.horaInicio2 >= 0 ? timeToMinutesGPS_(row[idx.horaInicio2]) : null;
  const fin2 = idx.horaFin2 >= 0 ? timeToMinutesGPS_(row[idx.horaFin2]) : null;
  const estadoTxt = String(estado || '');
  const estadoLower = estadoTxt.toLowerCase();

  let puntoActivo = extractPuntoGPS_(estadoTxt) || 1;
  if (!extractPuntoGPS_(estadoTxt)) {
    if (ini2 !== null && (ahoraMin >= ini2 || (fin1 !== null && ahoraMin > fin1))) puntoActivo = 2;
  }
  const iniActivo = puntoActivo === 2 ? ini2 : ini1;
  const finActivo = puntoActivo === 2 ? fin2 : fin1;
  const distActivo = puntoActivo === 2 ? dist2 : dist1;
  const alejActivo = puntoActivo === 2 ? alej2 : alej1;

  let atrasoMinutos = null, salidaAnticipadaMinutos = null;
  if (estadoLower.indexOf('atraso') >= 0) {
    atrasoMinutos = extractMinutesGPS_(estadoTxt);
    if (atrasoMinutos === null && iniActivo !== null && ahoraMin > iniActivo) atrasoMinutos = ahoraMin - iniActivo;
  }
  if (estadoLower.indexOf('anticipado') >= 0 || estadoLower.indexOf('temprano') >= 0 || estadoLower.indexOf('salio antes') >= 0 || estadoLower.indexOf('salió antes') >= 0) {
    salidaAnticipadaMinutos = extractMinutesGPS_(estadoTxt);
  }
  if (salidaAnticipadaMinutos === null && alejActivo && finActivo !== null && ahoraMin < finActivo && distActivo !== null && distActivo > 200) {
    salidaAnticipadaMinutos = finActivo - ahoraMin;
  }
  return { puntoActivo: puntoActivo, atrasoMinutos: atrasoMinutos, salidaAnticipadaMinutos: salidaAnticipadaMinutos };
}

function parseLatLng(v) {
  if (!v) return null;
  const s = String(v).trim();
  const m = s.match(/^(-?\d+\.?\d*)\s*,\s*(-?\d+\.?\d*)/);
  if (!m) return null;
  const lat = parseFloat(m[1]); const lng = parseFloat(m[2]);
  if (isNaN(lat) || isNaN(lng)) return null;
  return [lat, lng];
}

function detectClienteFromMovil(nombreCompleto) {
  const clientes = ['Habitat Móvil', 'La Araucana Móvil', 'Caja 18', 'CGE Móvil',
    'Punto Caja Los Andes', 'Punto Caja los Andes', 'Fundación Acrux', 'Mutual',
    'Minera Los Pelambres', 'Los Pelambres', 'Centinela', 'Lampa', 'Naranjo y Asociados'];
  for (let i = 0; i < clientes.length; i++) {
    if (nombreCompleto.indexOf(clientes[i]) === 0) return clientes[i];
  }
  return nombreCompleto.split(' ')[0];
}

// ============================================================================
// LECTOR: FINALIZADOS
// ============================================================================

// Lectura puntual de "Finalizados" para una sola fecha (usada como respaldo de
// confirmación de término en readUnificador). Devuelve un mapa
// normalize_(cliente)+'|'+normalize_(movil) -> { cliente, movil, conductor, comuna, horaInicio, horaTermino }
function readFinalizadosPorDia_(targetDate) {
  const targetDay = formatDateISO(targetDate);
  const result = {};
  const filas = supabaseSelect_('rutas_finalizadas',
    'select=cliente,movil,conductor,comuna,hora_inicio,hora_termino&fecha=eq.' + targetDay);

  filas.forEach(function(r) {
    const cliente = r.cliente || '', movil = r.movil || '';
    if (!cliente || !movil) return;
    const key = normalize_(cliente) + '|' + normalize_(movil);
    result[key] = {
      cliente: cliente, movil: movil,
      conductor: r.conductor || '',
      comuna: r.comuna || '',
      horaInicio: r.hora_inicio || '',
      horaTermino: r.hora_termino || ''
    };
  });
  return result;
}

function readFinalizados(fechaFinParam) {
  const fechaFin = fechaFinParam ? parseFlexibleDate(fechaFinParam) : new Date();
  if (!fechaFin || isNaN(fechaFin.getTime())) throw new Error('Fecha inválida en readFinalizados: ' + fechaFinParam);
  fechaFin.setHours(23, 59, 59, 999);

  // Ventana principal (30 días): para listado de rutas, Histórico y Tendencias actuales.
  const cutoff30 = new Date(fechaFin);
  cutoff30.setDate(cutoff30.getDate() - FINALIZADOS_DAYS_BACK);
  cutoff30.setHours(0, 0, 0, 0);

  // Ventana extendida (60 días): solo para conteos diarios, habilita comparación mensual en Tendencias.
  const cutoff60 = new Date(fechaFin);
  cutoff60.setDate(cutoff60.getDate() - TENDENCIAS_DAYS_BACK);
  cutoff60.setHours(0, 0, 0, 0);

  // A diferencia de la planilla (que había que traer completa y filtrar acá),
  // Postgres filtra por fecha con índice — solo viajan las filas de la ventana.
  const filas = supabaseSelect_('rutas_finalizadas',
    'select=id_item,fecha,cliente,movil,conductor,region,comuna,lugar_atencion,hora_inicio,hora_termino' +
    '&fecha=gte.' + formatDateISO(cutoff60) + '&fecha=lte.' + formatDateISO(fechaFin) +
    '&order=fecha.desc&limit=5000');

  const cutoff30ISO = formatDateISO(cutoff30);
  const rutas = [];
  const conteoPorDia = {};
  const conteoPorCliente = {};
  const conteoPorDia60 = {};

  filas.forEach(function(r) {
    const fechaISO = r.fecha;
    conteoPorDia60[fechaISO] = (conteoPorDia60[fechaISO] || 0) + 1;

    if (fechaISO >= cutoff30ISO) {
      const cliente = r.cliente || '';
      rutas.push({
        id: (r.id_item || '').slice(0, 12),
        fecha: fechaISO, cliente: cliente, movil: r.movil || '',
        conductor: (r.conductor || '').slice(0, 60),
        region: r.region || '',
        comuna: r.comuna || '',
        lugar: (r.lugar_atencion || '').slice(0, 80),
        horaInicio: r.hora_inicio || '',
        horaTermino: r.hora_termino || ''
      });
      conteoPorDia[fechaISO] = (conteoPorDia[fechaISO] || 0) + 1;
      if (cliente) conteoPorCliente[cliente] = (conteoPorCliente[cliente] || 0) + 1;
    }
  });

  rutas.sort((a, b) => b.fecha.localeCompare(a.fecha));
  return {
    rutas: rutas.slice(0, 2000),
    conteoPorDia: conteoPorDia,
    conteoPorCliente: conteoPorCliente,
    conteoPorDia60: conteoPorDia60,
    totalRutas: rutas.length,
    ventanaDias: FINALIZADOS_DAYS_BACK,
    desde: formatDateISO(cutoff30),
    hasta: formatDateISO(fechaFin)
  };
}

// ============================================================================
// LECTOR: SEGUNDA RUTA
// ============================================================================
function readSegundaRuta(fechaParam) {
  const fechaTarget = fechaParam ? parseFlexibleDate(fechaParam) : new Date();
  if (!fechaTarget || isNaN(fechaTarget.getTime())) return { moviles: [], fecha: '' };
  const fechaISO = formatDateISO(fechaTarget);

  const calRows = supabaseSelect_('calendario_planificado',
    'select=movil,horario_inicio_1,horario_fin_1,horario_inicio_2,horario_fin_2&fecha=eq.' + fechaISO);

  const conSegundaRuta = [];
  calRows.forEach(function(row) {
    const horaInicio2 = row.horario_inicio_2 || '';
    if (!horaInicio2) return;
    const horaFin2 = row.horario_fin_2 || '';
    // Verificar si la 2ª ruta está dentro del horario de la 1ª → si es así, no es segunda ruta real
    const ini1 = parseHHMM(row.horario_inicio_1);
    const fin1 = parseHHMM(row.horario_fin_1);
    const ini2 = parseHHMM(horaInicio2);
    const fin2 = parseHHMM(horaFin2);
    // Si faltan horarios de la 1ª ruta → tratar como 1ª ruta solamente (no agregar)
    if (ini1 === null || fin1 === null) return;
    // Si la 2ª está completamente dentro de la 1ª → no es segunda ruta real
    if (ini2 !== null && fin2 !== null && ini2 >= ini1 && fin2 <= fin1) return;
    conSegundaRuta.push({
      nombre: row.movil || '',
      horaInicio2: horaInicio2,
      horaFin2: horaFin2
    });
  });

  if (conSegundaRuta.length === 0) return { moviles: [], fecha: fechaISO };

  // Contar eventos de inicio por móvil para detectar si la 2da ruta fue iniciada (≥2 inicos)
  const ssUni = SpreadsheetApp.openById(SHEETS.unificador);
  const iniEvents = readRouteEvents(ssUni, 'Inicio de Ruta', fechaTarget, {
    fecha: 'Fecha', cliente: 'Cliente', movil: 'Móvil'
  });

  const iniCount = {};
  iniEvents.forEach(function(ev) {
    const key = normalize_((ev.cliente || '') + ' ' + (ev.movil || ''));
    iniCount[key] = (iniCount[key] || 0) + 1;
  });

  const flotaInfo = getCached('flota', readFlota, CACHE_DURATION_SECONDS);
  const bajas = indexarBajasFlota_(flotaInfo.flota, fila => normalize_(fila.nombre));
  const moviles = conSegundaRuta.map(function(m) {
    return {
      nombre: m.nombre,
      horaInicio2: m.horaInicio2,
      horaFin2: m.horaFin2,
      iniciada: (iniCount[normalize_(m.nombre)] || 0) >= 2
    };
  }).filter(movil => movil.iniciada || movilVigente_(bajas.get(normalize_(movil.nombre)), fechaISO));

  return { moviles: moviles, fecha: fechaISO };
}

// ============================================================================
// LECTOR: SUPERVISIONES — v14
//   Match por columnas "Concat" y "Cliente" del Sheet (verdad explícita).
//   Fallback: estrategias antiguas (propagación de logos + normalización).
// ============================================================================
// Lee de Supabase (tabla supervisiones_resumen) en vez de la Sheet — todo el
// matching difuso contra Flota y el recálculo de meses desde "BBDD
// Supervisiones" ya lo hace sincronizarSupervisionesASupabase() (cada 15 min,
// ver esa función junto al resto de sincronizaciones), así que acá no queda
// casi lógica.
function readSupervisiones(flotaInfo) {
  flotaInfo = flotaInfo || readFlota();
  // Solo móviles vigentes hoy: los dados de baja no se listan ni cuentan,
  // aunque la tabla todavía los tenga (se resincroniza cada 15 min).
  const hoyISO = formatDateISO(new Date());
  const flota = flotaInfo.flota.filter(function(f) { return movilVigente_(f, hoyISO); });
  const vigentes = new Set(flota.map(function(f) { return claveFlota_(f.cliente, f.movil); }));

  const rows = supabaseSelect_('supervisiones_resumen',
    'select=nombre,cliente,movil,meta,meses,total,meses_sup,pct_movil');

  const moviles = rows.filter(function(r) {
    return vigentes.has(claveFlota_(r.cliente || '', r.movil || ''));
  }).map(function(r) {
    return {
      nombre: r.nombre, cliente: r.cliente, movil: r.movil,
      meses: r.meses || {}, total: r.total || 0, mesesSup: r.meses_sup || 0,
      meta: r.meta || 0, pctMovil: r.pct_movil || 0
    };
  });

  const anio = PropertiesService.getScriptProperties().getProperty('SUPERVISIONES_ANIO') ||
               String(new Date().getFullYear());

  return {
    moviles: moviles,
    anio: anio,
    stats: {
      flotaActiva: flota.length,
      enSupervisiones: moviles.length,
      cruzados: moviles.filter(function(m){ return m.total > 0 || m.meta > 0; }).length,
      sinCruce: moviles.filter(function(m){ return m.total === 0 && m.meta === 0; }).length
    }
  };
}

// ============================================================================
// LECTOR: BITÁCORA
// ============================================================================
function readBitacora(fechaFinParam) {
  const fechaFin = fechaFinParam ? parseFlexibleDate(fechaFinParam) : new Date();
  if (!fechaFin || isNaN(fechaFin.getTime())) throw new Error('Fecha inválida en readBitacora: ' + fechaFinParam);
  fechaFin.setHours(23, 59, 59, 999);
  const cutoff = new Date(2025, 0, 1);
  cutoff.setHours(0, 0, 0, 0);

  // Ventana ampliada para Contingencias: desde el 1 de enero del año pasado hasta fechaFin
  const cutoffConting = new Date(fechaFin.getFullYear() - 1, 0, 1);

  // Una sola consulta cubre ambas ventanas (eventos + contingenciasDetalle):
  // desde la más antigua de las dos hasta fechaFin. El conteo mensual de
  // Contingencia sobre TODO el histórico se resuelve aparte, vía RPC
  // (agregado en Postgres — instantáneo aunque el histórico crezca por años).
  const desdeAmplio = cutoff < cutoffConting ? cutoff : cutoffConting;
  const fechaFinISO = formatDateISO(fechaFin);
  const cutoffISO = formatDateISO(cutoff);
  const cutoffContingISO = formatDateISO(cutoffConting);

  const filas = supabaseSelect_('bitacora_eventos',
    'select=fecha,mes,anio,cliente,sucursal,conductor,responsable,tipo,detalle,kam' +
    '&fecha=gte.' + formatDateISO(desdeAmplio) + '&fecha=lte.' + fechaFinISO +
    '&order=fecha.desc&limit=5000');

  const eventos = [];
  const contingenciasDetalle = [];

  filas.forEach(function(r) {
    const fechaISO = r.fecha;
    const tipoRaw = r.tipo || '';
    // La columna "Tipo de Acontecimiento" puede traer varios tipos separados por coma
    // (ej. "Contingencia, Atraso") — se separan para que cada uno cuente donde corresponde.
    const tipos = tipoRaw.split(',').map(function(t){ return t.trim(); }).filter(Boolean);
    const esContingencia = tipos.indexOf('Contingencia') >= 0;

    if (esContingencia && fechaISO >= cutoffContingISO && fechaISO <= fechaFinISO) {
      contingenciasDetalle.push({
        fecha: fechaISO,
        cliente: r.cliente || '',
        sucursal: r.sucursal || '',
        responsable: r.responsable || '',
        detalle: (r.detalle || '').slice(0, 150),
        kam: r.kam || ''
      });
    }

    if (fechaISO < cutoffISO || fechaISO > fechaFinISO) return;

    eventos.push({
      fecha: fechaISO,
      mes: r.mes || parseInt(fechaISO.slice(5, 7), 10),
      anio: r.anio || parseInt(fechaISO.slice(0, 4), 10),
      cliente: r.cliente || '',
      sucursal: r.sucursal || '',
      conductor: (r.conductor || '').slice(0, 60),
      responsable: r.responsable || '',
      tipo: tipoRaw,
      tipos: tipos,
      detalle: (r.detalle || '').slice(0, 150),
      kam: r.kam || ''
    });
  });

  eventos.sort((a, b) => b.fecha.localeCompare(a.fecha));
  contingenciasDetalle.sort((a, b) => b.fecha.localeCompare(a.fecha));

  let contingenciasPorMes = [];
  try { contingenciasPorMes = supabaseRpc_('contingencias_por_mes', {}) || []; }
  catch (e) { Logger.log('contingencias_por_mes error: ' + e); }

  return {
    eventos: eventos.slice(0, 500),
    totalVentana: eventos.length,
    desde: formatDateISO(cutoff),
    hasta: fechaFinISO,
    ventanaMeses: BITACORA_MONTHS_BACK,
    contingenciasPorMes: contingenciasPorMes,
    contingenciasDetalle: contingenciasDetalle.slice(0, 500)
  };
}

// ============================================================================
// PLANIFICACIÓN DE SUPERVISIONES (hoja "Planificación" en el spreadsheet de Supervisiones)
// ============================================================================
var PLANIFICACION_SHEET_GID_ = 2070853659;

function getPlanificacionSheet_() {
  var ss = SpreadsheetApp.openById(SHEETS.supervisiones);
  var sheet = ss.getSheets().filter(function(s){ return s.getSheetId() === PLANIFICACION_SHEET_GID_; })[0];
  if (!sheet) throw new Error('Hoja de Planificación no encontrada (gid ' + PLANIFICACION_SHEET_GID_ + ')');
  return sheet;
}

function planifIdx_(headers) {
  var idx = {};
  headers.forEach(function(h, i) { var k = String(h).trim(); if (!(k in idx)) idx[k] = i; });
  return idx;
}

function readPlanificacionSupervisiones_() {
  var sheet = getPlanificacionSheet_();
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var idx = planifIdx_(values[0]);

  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var fechaRaw = row[idx['Fecha']];
    if (!fechaRaw) continue;
    var fecha = parseFlexibleDate(fechaRaw);
    if (!fecha || isNaN(fecha.getTime())) continue;

    var supervisores = [row[idx['Supervisor 1']], row[idx['Supervisor 2']], row[idx['Supervisor 3']]]
      .map(function(s) { return String(s || '').trim(); })
      .filter(Boolean);

    rows.push({
      rowIndex: i + 1,
      fecha: formatDateISO(fecha),
      movil: String(row[idx['Móvil']] || '').trim(),
      supervisores: supervisores,
      estado: String(row[idx['Estado']] || '').trim() || 'Programado'
    });
  }
  rows.sort(function(a, b) { return b.fecha.localeCompare(a.fecha); });
  return rows;
}

function getTabPlanificacion(params) {
  var token = (params && params.token) || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { authError: 'token_invalido' };
  function safeRead(fn) { try { return fn(); } catch (e) { return { error: e.toString() }; } }
  return {
    planificacion: safeRead(function() { return getCached('planificacion', readPlanificacionSupervisiones_, CACHE_DURATION_SECONDS); }),
    lastUpdated: new Date().toISOString()
  };
}

// Agrega una fila a la hoja Planificación. Las columnas H:K (Concatenar, Mes, Lista
// Supervisores, Última Supervisión) están protegidas como solo-lectura y tienen fórmulas
// que se autocompletan solas — el script no las toca en absoluto, solo escribe en las
// columnas editables (Fecha, Móvil, Supervisor 1-3, Estado).
function agregarPlanificacionSupervision(params) {
  var token = (params && params.token) || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };

  var fecha = String((params && params.fecha) || '').trim();
  var cliente = String((params && params.cliente) || '').trim();
  var movilNombre = String((params && params.movil) || '').trim();
  var estado = String((params && params.estado) || 'Programado').trim();
  var supervisores = [];
  try { supervisores = JSON.parse((params && params.supervisores) || '[]'); } catch (e) {}
  supervisores = supervisores.map(function(s) { return String(s || '').trim(); }).filter(Boolean).slice(0, 3);

  if (!fecha || !cliente || !movilNombre || !supervisores.length) return { error: 'faltan_datos' };

  var movil = (cliente + ' ' + movilNombre).trim();

  var sheet = getPlanificacionSheet_();
  var lastCol = sheet.getLastColumn();
  var idx = planifIdx_(sheet.getRange(1, 1, 1, lastCol).getValues()[0]);

  // Última fila con Fecha real (más confiable que getLastRow(), que puede quedar inflado
  // por fórmulas o validaciones de datos precargadas en filas vacías).
  var colFecha = sheet.getRange(1, idx['Fecha'] + 1, sheet.getMaxRows(), 1).getValues();
  var lastDataRow = 1;
  for (var r = colFecha.length - 1; r >= 1; r--) { if (colFecha[r][0]) { lastDataRow = r + 1; break; } }
  var newRow = lastDataRow + 1;

  function setCell(headerName, value) {
    if (idx[headerName] == null) return;
    sheet.getRange(newRow, idx[headerName] + 1).setValue(value);
  }
  setCell('Fecha', new Date(fecha + 'T00:00:00'));
  setCell('Móvil', movil);
  setCell('Supervisor 1', supervisores[0] || '');
  setCell('Supervisor 2', supervisores[1] || '');
  setCell('Supervisor 3', supervisores[2] || '');
  setCell('Estado', estado);

  CacheService.getScriptCache().remove('os_v20_planificacion');
  return { ok: true, rowIndex: newRow };
}

// Elimina una fila de Planificación. Antes de borrar, verifica que la fila todavía
// corresponda a lo que el cliente cree que está borrando (fecha + móvil), por si la
// hoja cambió entre que se cargó la tabla y que se apretó eliminar.
function eliminarPlanificacionSupervision(params) {
  var token = (params && params.token) || null;
  var usuario = verificarToken_(token);
  if (!usuario) return { error: 'token_invalido' };

  var rowIndex = parseInt((params && params.rowIndex) || '0', 10);
  if (!rowIndex || rowIndex < 2) return { error: 'rowIndex_invalido' };

  var fechaEsperada = String((params && params.fecha) || '').trim();
  var movilEsperado = String((params && params.movil) || '').trim();

  var sheet = getPlanificacionSheet_();
  var lastCol = sheet.getLastColumn();
  var idx = planifIdx_(sheet.getRange(1, 1, 1, lastCol).getValues()[0]);

  if (rowIndex > sheet.getMaxRows()) return { error: 'fila_no_existe' };

  var rowVals = sheet.getRange(rowIndex, 1, 1, lastCol).getValues()[0];
  var fechaCell = rowVals[idx['Fecha']];
  var movilCell = String(rowVals[idx['Móvil']] || '').trim();
  var fechaCellISO = '';
  if (fechaCell) { var fParsed = parseFlexibleDate(fechaCell); if (fParsed && !isNaN(fParsed.getTime())) fechaCellISO = formatDateISO(fParsed); }

  if (fechaEsperada && fechaCellISO !== fechaEsperada) return { error: 'fila_no_coincide' };
  if (movilEsperado && movilCell !== movilEsperado) return { error: 'fila_no_coincide' };

  sheet.deleteRow(rowIndex);
  CacheService.getScriptCache().remove('os_v20_planificacion');
  return { ok: true };
}

// ============================================================================
// ESCRITURA: INICIO DE RUTA / FLOTA
// ============================================================================

// Llamada desde el cliente con google.script.run — actualiza campos de un inicio de ruta
function updateInicioRuta(rowIdx, conductor, comuna, lugar) {
  if (!rowIdx || rowIdx < 2) throw new Error('rowIdx inválido: ' + rowIdx);
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  const sheet = ss.getSheetByName('Inicio de Ruta');
  if (!sheet) throw new Error('Hoja "Inicio de Ruta" no encontrada');
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h || '').trim(); });
  const updates = [];
  if (conductor != null) { const c = headers.indexOf('Nombre Conductor'); if (c >= 0) updates.push([c + 1, conductor]); }
  if (comuna   != null) { const c = headers.indexOf('Comuna');           if (c >= 0) updates.push([c + 1, comuna]); }
  if (lugar    != null) { const c = headers.indexOf('Lugar de Atención');if (c >= 0) updates.push([c + 1, lugar]); }
  updates.forEach(function(u){ sheet.getRange(rowIdx, u[0]).setValue(u[1]); });
  clearWriteCaches_();
  return { ok: true, rowIdx: rowIdx };
}

// Llamada desde el cliente — actualiza el conductor titular en la hoja Flota
function updateFlotaConductor(cliente, movil, newConductor) {
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  const sheet = ss.getSheetByName('Flota');
  if (!sheet) throw new Error('Hoja "Flota" no encontrada');
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function(h){ return String(h || '').trim(); });
  const headersN = headers.map(function(h){ return normalize_(h); });
  function colIdx(names) {
    for (var i = 0; i < names.length; i++) {
      var idx = headersN.indexOf(normalize_(names[i]));
      if (idx >= 0) return idx;
    }
    return -1;
  }
  const idxC = colIdx(['Cliente', 'CLIENTE']);
  const idxM = colIdx(['Móvil', 'MÓVIL', 'Movil', 'MOVIL']);
  const idxK = colIdx(['Conductor', 'CONDUCTOR', 'Nombre Conductor']);
  if (idxC < 0) throw new Error('Columna "Cliente" no encontrada en Flota');
  if (idxM < 0) throw new Error('Columna "Móvil" no encontrada en Flota');
  if (idxK < 0) throw new Error('Columna "Conductor" no encontrada en Flota. Headers: ' + headers.slice(0,10).join(', '));
  const nc = normalize_(cliente), nm = normalize_(movil);
  for (var i = 1; i < values.length; i++) {
    if (normalize_(String(values[i][idxC] || '')) === nc && normalize_(String(values[i][idxM] || '')) === nm) {
      sheet.getRange(i + 1, idxK + 1).setValue(newConductor);
      clearWriteCaches_();
      return { ok: true };
    }
  }
  throw new Error('Móvil no encontrado en Flota: ' + cliente + ' / ' + movil);
}

// Confirma a un conductor de reemplazo como titular: reescribe la hoja Flota y
// deja registro en la hoja de auditoría "Cambios de Titular".
function confirmarTitularDeHecho(cliente, movil, conductor, rutas, desde, usuario) {
  if (!cliente || !movil || !conductor) throw new Error('Faltan datos (cliente / móvil / conductor)');
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  const flotaSheet = ss.getSheetByName('Flota');
  if (!flotaSheet) throw new Error('Hoja "Flota" no encontrada');

  // Titular anterior (para el registro)
  const fv = flotaSheet.getDataRange().getValues();
  const fh = fv[0].map(function(h){ return normalize_(h); });
  const ci = fh.indexOf('cliente');
  const mi = fh.indexOf('movil');
  let ki = fh.indexOf('conductor');
  if (ki < 0) ki = fh.indexOf('nombre conductor');
  let anterior = '';
  if (ci >= 0 && mi >= 0 && ki >= 0) {
    for (var i = 1; i < fv.length; i++) {
      if (normalize_(String(fv[i][ci] || '')) === normalize_(cliente) &&
          normalize_(String(fv[i][mi] || '')) === normalize_(movil)) {
        anterior = String(fv[i][ki] || '').trim();
        break;
      }
    }
  }

  updateFlotaConductor(cliente, movil, conductor);
  registrarCambioTitular_(cliente, movil, anterior, conductor, rutas, desde, usuario);
  return { ok: true, anterior: anterior };
}

function registrarCambioTitular_(cliente, movil, anterior, nuevo, rutas, desde, usuario) {
  try {
    const ss = SpreadsheetApp.openById(SHEETS.unificador);
    let sh = ss.getSheetByName('Cambios de Titular');
    if (!sh) {
      sh = ss.insertSheet('Cambios de Titular');
      sh.appendRow(['Fecha', 'Cliente', 'Móvil', 'Titular anterior', 'Titular nuevo', 'Rutas racha', 'Desde', 'Confirmado por']);
      sh.getRange(1, 1, 1, 8).setFontWeight('bold');
    }
    sh.appendRow([new Date(), cliente, movil, anterior, nuevo, rutas || '', desde || '', usuario || '']);
  } catch (err) {
    // El registro de auditoría no debe romper la confirmación
    Logger.log('registrarCambioTitular_ error: ' + err);
  }
}

// ============================================================================
// SUPABASE — moviles / movil_periodos_operacion (migración de Flota + Base)
// ============================================================================

function supabaseConfig_() {
  const props = PropertiesService.getScriptProperties();
  const url = props.getProperty('SUPABASE_URL');
  const key = props.getProperty('SUPABASE_SERVICE_KEY');
  if (!url || !key) throw new Error('Faltan SUPABASE_URL / SUPABASE_SERVICE_KEY en Propiedades del script');
  return { url: url, key: key };
}

// Llama a una función Postgres expuesta como RPC (POST /rest/v1/rpc/<fn>).
// Usa la service key: se salta RLS a propósito, igual que hoy SpreadsheetApp
// tiene acceso total a las planillas — Apps Script es el backend de confianza.
function supabaseRpc_(fnName, args) {
  const cfg = supabaseConfig_();
  const resp = UrlFetchApp.fetch(cfg.url + '/rest/v1/rpc/' + fnName, {
    method: 'post',
    contentType: 'application/json',
    headers: { apikey: cfg.key, Authorization: 'Bearer ' + cfg.key },
    payload: JSON.stringify(args),
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  const body = resp.getContentText();
  let data = null;
  try { data = body ? JSON.parse(body) : null; } catch (e) { /* respuesta no-JSON */ }
  if (code >= 400) {
    const msg = (data && (data.message || data.hint)) || body || ('HTTP ' + code);
    throw new Error('Supabase (' + fnName + '): ' + msg);
  }
  return data;
}

// Lee de una tabla vía REST (GET /rest/v1/<tabla>?<query>). Misma service key.
//
// Pagina sola: Supabase corta cada respuesta en 1000 filas (max_rows) sin
// avisar, así que se piden páginas de 1000 con limit/offset hasta que llegue
// una incompleta. Un `limit=N` en la query se respeta como tope total (antes
// un limit=5000 igual devolvía solo 1000). Para que las páginas no se pisen
// se agrega `id` como último criterio de orden (todas las tablas tienen id).
//
// La primera página pide además el total de filas (Prefer: count=exact →
// header Content-Range "0-999/4523"); las páginas restantes se piden todas
// juntas con UrlFetchApp.fetchAll, así una consulta grande son 2 viajes a
// Supabase en vez de uno por cada 1000 filas.
function supabaseSelect_(table, query) {
  const cfg = supabaseConfig_();
  const PAGE = 1000;
  const headers = { apikey: cfg.key, Authorization: 'Bearer ' + cfg.key };

  let tope = Infinity;
  let q = String(query || '').replace(/(^|&)limit=(\d+)/, function(_, pre, n) { tope = parseInt(n, 10); return pre; });
  q = q.replace(/^&+|&+$/g, '').replace(/&&+/g, '&');
  if (/(^|&)order=/.test(q)) q = q.replace(/(^|&)order=([^&]*)/, '$1order=$2,id.asc');
  else q += (q ? '&' : '') + 'order=id.asc';

  function pageUrl(offset, n) {
    return cfg.url + '/rest/v1/' + table + '?' + q + '&limit=' + n + '&offset=' + offset;
  }
  function parse(resp) {
    const code = resp.getResponseCode();
    const body = resp.getContentText();
    let data = null;
    try { data = body ? JSON.parse(body) : null; } catch (e) { /* respuesta no-JSON */ }
    if (code >= 400) {
      const msg = (data && data.message) || body || ('HTTP ' + code);
      throw new Error('Supabase select (' + table + '): ' + msg);
    }
    return data || [];
  }

  const n0 = Math.min(PAGE, tope);
  const first = UrlFetchApp.fetch(pageUrl(0, n0), {
    method: 'get',
    headers: Object.assign({ Prefer: 'count=exact' }, headers),
    muteHttpExceptions: true
  });
  const out = parse(first);
  if (out.length < n0) return out;

  const respHeaders = first.getHeaders();
  const rango = String(respHeaders['Content-Range'] || respHeaders['content-range'] || '');
  const total = parseInt((rango.split('/')[1] || ''), 10);

  if (!isNaN(total)) {
    // Total conocido: el resto de las páginas en paralelo.
    const hasta = Math.min(total, tope);
    const requests = [];
    for (let offset = out.length; offset < hasta; offset += PAGE) {
      requests.push({ url: pageUrl(offset, Math.min(PAGE, hasta - offset)), method: 'get', headers: headers, muteHttpExceptions: true });
    }
    if (requests.length) {
      UrlFetchApp.fetchAll(requests).forEach(function(resp) {
        const page = parse(resp);
        for (let i = 0; i < page.length; i++) out.push(page[i]);
      });
    }
    return out;
  }

  // Sin total (no debería pasar): página por página hasta una incompleta.
  for (let offset = out.length; out.length < tope; offset += PAGE) {
    const n = Math.min(PAGE, tope - out.length);
    const page = parse(UrlFetchApp.fetch(pageUrl(offset, n), { method: 'get', headers: headers, muteHttpExceptions: true }));
    for (let i = 0; i < page.length; i++) out.push(page[i]);
    if (page.length < n) break;
  }
  return out;
}

// Actualiza las filas que cumplan `filtro` (PATCH /rest/v1/<tabla>?<filtro>).
function supabasePatch_(table, filtro, data) {
  const cfg = supabaseConfig_();
  const resp = UrlFetchApp.fetch(cfg.url + '/rest/v1/' + table + '?' + filtro, {
    method: 'patch',
    contentType: 'application/json',
    headers: { apikey: cfg.key, Authorization: 'Bearer ' + cfg.key, Prefer: 'return=minimal' },
    payload: JSON.stringify(data),
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  if (code >= 400) {
    throw new Error('Supabase patch (' + table + '): HTTP ' + code + ' — ' + resp.getContentText());
  }
}

// Inserta varias filas de una vez (POST /rest/v1/<tabla>). Misma service key.
function supabaseInsert_(table, rows) {
  if (!rows || !rows.length) return;
  const cfg = supabaseConfig_();
  const resp = UrlFetchApp.fetch(cfg.url + '/rest/v1/' + table, {
    method: 'post',
    contentType: 'application/json',
    headers: { apikey: cfg.key, Authorization: 'Bearer ' + cfg.key, Prefer: 'return=minimal' },
    payload: JSON.stringify(rows),
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  if (code >= 400) {
    throw new Error('Supabase insert (' + table + '): HTTP ' + code + ' — ' + resp.getContentText());
  }
}

// Inserta o actualiza (POST con on_conflict=merge-duplicates). Para sincronizar
// una hoja que un humano puede seguir editando (ej. Flota): cada fila que ya
// existe (mismo valor en `onConflictCols`) se actualiza con los campos nuevos
// en vez de duplicarse.
function supabaseUpsert_(table, rows, onConflictCols) {
  if (!rows || !rows.length) return;
  const cfg = supabaseConfig_();
  const url = cfg.url + '/rest/v1/' + table + '?on_conflict=' + onConflictCols.join(',');
  const resp = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { apikey: cfg.key, Authorization: 'Bearer ' + cfg.key, Prefer: 'resolution=merge-duplicates,return=minimal' },
    payload: JSON.stringify(rows),
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  if (code >= 400) {
    throw new Error('Supabase upsert (' + table + '): HTTP ' + code + ' — ' + resp.getContentText());
  }
}

// ============================================================================
// SINCRONIZACIÓN: Flota (Sheet) → Supabase (moviles)
// ============================================================================
// El staff sigue editando la pestaña "Flota" igual que siempre — este trigger
// solo copia lo que hay ahí hacia `moviles` (upsert por cliente+movil), para
// que readFlota() deje de abrir la Sheet en cada doGet. Ojo: NO manda `estado`
// en el upsert — esa columna la maneja Alta/Baja de Móvil (altaMovil/bajaMovil)
// directamente en Supabase, y si la pisáramos acá un móvil ya dado de baja
// volvería a aparecer "activo" con solo seguir listado en la Sheet.
//
// SETUP (una sola vez): correr "setupSincronizarFlotaTrigger" desde el editor.
function sincronizarFlotaASupabase() {
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  const sheet = ss.getSheetByName('Flota');
  if (!sheet) throw new Error('Pestaña "Flota" no encontrada');

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) { Logger.log('sincronizarFlotaASupabase: hoja vacía'); return; }

  const headers = values[0].map(function(h){ return String(h || '').trim(); });
  const headersN = headers.map(function(h){ return normalize_(h); });
  function col(names) {
    for (var i = 0; i < names.length; i++) {
      var idx = headersN.indexOf(normalize_(names[i]));
      if (idx >= 0) return idx;
    }
    return -1;
  }
  const fIdx = {
    cliente:   col(['Cliente', 'CLIENTE']),
    movil:     col(['Móvil', 'MÓVIL', 'Movil', 'MOVIL']),
    conductor: col(['Conductor', 'CONDUCTOR', 'Nombre Conductor']),
    kam:       col(['KAM', 'Kam', 'Jefe Operaciones']),
    sucursal:  col(['Sucursal', 'SUCURSAL'])
  };
  if (fIdx.cliente === -1 || fIdx.movil === -1) throw new Error('Columnas Cliente/Móvil no encontradas en Flota');

  var seen = {};
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var row = values[i];
    var cliente = String(row[fIdx.cliente] || '').trim();
    var movil = String(row[fIdx.movil] || '').trim();
    if (!cliente || !movil) continue;
    var key = (cliente + '|' + movil).toLowerCase();
    if (seen[key]) continue;
    seen[key] = true;
    rows.push({
      cliente: cliente,
      movil: movil,
      sucursal: fIdx.sucursal >= 0 ? String(row[fIdx.sucursal] || '').trim() : '',
      kam: fIdx.kam >= 0 ? String(row[fIdx.kam] || '').trim() : '',
      conductor_actual: fIdx.conductor >= 0 ? String(row[fIdx.conductor] || '').trim() : '',
      en_flota: true
    });
  }
  // Una hoja sin ninguna fila válida es casi seguro un error de lectura/edición
  // a medias — no se marca toda la flota como fuera de la Sheet por eso.
  if (!rows.length) { Logger.log('sincronizarFlotaASupabase: sin filas válidas, no se toca nada'); return; }

  var BATCH = 500;
  for (var b = 0; b < rows.length; b += BATCH) {
    supabaseUpsert_('moviles', rows.slice(b, b + BATCH), ['cliente', 'movil']);
  }

  // Móviles que se borraron de la Sheet: se marcan en_flota=false (no se
  // borran — tienen periodos de operación y estado asociados) para que
  // readFlota() deje de mostrarlos, igual que cuando se leía la Sheet directo.
  var enSheet = {};
  rows.forEach(function(r) { enSheet[r.cliente + '|' + r.movil] = true; });
  var sobrantes = supabaseSelect_('moviles', 'select=id,cliente,movil&en_flota=eq.true')
    .filter(function(m) { return !enSheet[m.cliente + '|' + m.movil]; })
    .map(function(m) { return m.id; });
  for (var s = 0; s < sobrantes.length; s += 100) {
    supabasePatch_('moviles', 'id=in.(' + sobrantes.slice(s, s + 100).join(',') + ')', { en_flota: false });
  }
  Logger.log('sincronizarFlotaASupabase: sincronizados ' + rows.length + ' móviles, ' + sobrantes.length + ' marcados fuera de la Sheet');
}

function setupSincronizarFlotaTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sincronizarFlotaASupabase') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sincronizarFlotaASupabase').timeBased().everyMinutes(5).create();
  Logger.log('Trigger instalado: sincronizarFlotaASupabase cada 5 min');
}

// Reemplaza TODO el contenido de una tabla por `rows` en una sola transacción
// (RPC reemplazar_tabla, ver supabase/schema_08_sync_atomico.sql). Mientras
// corre, los lectores siguen viendo los datos anteriores; si algo falla a
// mitad de camino no se borra nada. Antes era un DELETE + varios INSERT
// sueltos: entre uno y otro el dashboard veía la tabla vacía, y si un INSERT
// fallaba quedaba vacía hasta la corrida siguiente.
function supabaseReemplazarTabla_(table, rows) {
  supabaseRpc_('reemplazar_tabla', { p_tabla: table, p_filas: rows || [] });
}

// ============================================================================
// SINCRONIZACIÓN: CalendarioTransformado (Sheet) → Supabase (calendario_planificado)
// ============================================================================
// Alimenta readSegundaRuta() y la Fase 1 de readPerdidaRutaData(). El sheet no
// garantiza una sola fila por móvil+fecha, así que en vez de upsert se
// reemplaza la tabla entera en cada corrida (en una sola transacción, ver
// supabaseReemplazarTabla_) — barato, es un calendario de planificación, no
// un histórico que crece sin límite.
//
// SETUP (una sola vez): correr "setupSincronizarCalendarioTrigger" desde el editor.
function sincronizarCalendarioASupabase() {
  const ssGPS = SpreadsheetApp.openById(SHEETS.informesGPS);
  const calSheet = ssGPS.getSheetByName('CalendarioTransformado');
  if (!calSheet) { Logger.log('sincronizarCalendarioASupabase: hoja no encontrada'); return; }

  const calVals = calSheet.getDataRange().getValues();
  if (calVals.length < 2) { Logger.log('sincronizarCalendarioASupabase: hoja vacía'); return; }

  const calHeaders = calVals[0].map(function(h){ return String(h).trim(); });
  const calIdx = {};
  calHeaders.forEach(function(h, i){ calIdx[h] = i; });

  var rows = [];
  for (var i = 1; i < calVals.length; i++) {
    var row = calVals[i];
    var fechaRaw = row[calIdx['Fecha']];
    if (!fechaRaw) continue;
    var fecha = parseFlexibleDate(fechaRaw);
    if (!fecha || isNaN(fecha.getTime())) continue;
    var movil = String(row[calIdx['Móvil']] || '').trim();
    if (!movil) continue;
    rows.push({
      fecha: formatDateISO(fecha),
      movil: movil,
      horario_inicio_1: String(row[calIdx['Horario de Inicio 1']] || '').trim(),
      horario_fin_1: String(row[calIdx['Horario de Fin 1']] || '').trim(),
      horario_inicio_2: String(row[calIdx['Horario de Inicio 2']] || '').trim(),
      horario_fin_2: String(row[calIdx['Horario de Fin 2']] || '').trim()
    });
  }

  supabaseReemplazarTabla_('calendario_planificado', rows);
  Logger.log('sincronizarCalendarioASupabase: sincronizadas ' + rows.length + ' filas');
}

function setupSincronizarCalendarioTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sincronizarCalendarioASupabase') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sincronizarCalendarioASupabase').timeBased().everyMinutes(15).create();
  Logger.log('Trigger instalado: sincronizarCalendarioASupabase cada 15 min');
}

// ============================================================================
// SINCRONIZACIÓN: Supervisiones (Sheet) → Supabase (supervisiones_resumen)
// ============================================================================
// Hace acá, cada 15 min, todo lo que antes hacía readSupervisiones() en CADA
// doGet: el matching difuso contra Flota (Concat → nombre completo, Cliente+
// Móvil exacto/normalizado, subconjunto de palabras — mismas 4 estrategias
// de siempre) y el recálculo de meses desde "BBDD Supervisiones" (sus
// fórmulas =SUMAPRODUCTO no siempre están al día si nadie tiene el archivo
// abierto). readSupervisiones() queda como una simple lectura de esta tabla
// ya resuelta — se reemplaza entera en cada corrida, en una sola transacción
// (supabaseReemplazarTabla_), así que nunca queda a medio actualizar.
//
// SETUP (una sola vez): correr "setupSincronizarSupervisionesTrigger" desde el editor.
function sincronizarSupervisionesASupabase() {
  const flotaInfo = readFlota();
  // readFlota() también trae los móviles con "Baja desde" (para consultas
  // históricas); en Supervisiones solo deben quedar los vigentes hoy.
  const hoyISO = formatDateISO(new Date());
  const flota = flotaInfo.flota.filter(function(f) { return movilVigente_(f, hoyISO); });

  // ── Índices de match contra Flota (idéntico al que usaba readSupervisiones) ──
  const flotaPorClienteMovilExacto = {};
  const flotaPorClienteMovilNorm = {};
  const flotaPorNombre = {};
  const flotaPorNombreNorm = {};
  const flotaFPWords = [];
  // Los números sueltos se conservan: si no, "Agencia Temuco 2" (ya fuera de
  // Flota) calzaba con "Agencia Temuco 1" y podía quitarle su fila.
  function fpWords_(s) {
    return new Set(normalize_(s).replace(/\bmovil\b/g,'').replace(/[\/\-]/g,' ')
      .split(' ').filter(function(w){return w.length>1 || /\d/.test(w);}));
  }
  flota.forEach(function(f) {
    flotaPorClienteMovilExacto[(f.cliente + '|' + f.movil).toLowerCase()] = f;
    flotaPorClienteMovilNorm[normalize_(f.cliente + ' ' + f.movil)] = f;
    flotaFPWords.push({ words: fpWords_(f.cliente + ' ' + f.movil), f: f });
    if (f.nombre && normalize_(f.nombre) !== normalize_(f.cliente + ' ' + f.movil)) {
      flotaPorNombre[f.nombre.toLowerCase()] = f;
      flotaPorNombreNorm[normalize_(f.nombre)] = f;
      flotaFPWords.push({ words: fpWords_(f.nombre), f: f });
    } else if (f.nombre) {
      flotaPorNombre[f.nombre.toLowerCase()] = f;
      flotaPorNombreNorm[normalize_(f.nombre)] = f;
    }
  });
  function subsetMatch_(concatStr) {
    const cw = fpWords_(concatStr);
    if (cw.size === 0) return null;
    for (var i = 0; i < flotaFPWords.length; i++) {
      const fw = flotaFPWords[i].words;
      if (fw.size === 0) continue;
      var fwInCw = true;
      fw.forEach(function(w){ if (!cw.has(w)) fwInCw = false; });
      if (fwInCw) return flotaFPWords[i].f;
      var cwInFw = true;
      cw.forEach(function(w){ if (!fw.has(w)) cwInFw = false; });
      if (cwInFw) return flotaFPWords[i].f;
    }
    return null;
  }
  function esFilaTotal_(s) {
    const n = normalize_(s);
    return n === 'total' || n === 'totales' || n === 'suma' || n === 'suma total' ||
           n.indexOf('total general') >= 0 || n.indexOf('total flota') >= 0;
  }

  const ss = SpreadsheetApp.openById(SHEETS.supervisiones);
  const supTab = supervisionesTab_(ss);
  const sheet = ss.getSheetByName(supTab);
  if (!sheet) throw new Error('Pestaña "' + supTab + '" no encontrada');
  // El dashboard lee de Supabase y no abre la hoja: se guarda el año para mostrarlo.
  PropertiesService.getScriptProperties().setProperty('SUPERVISIONES_ANIO', supTab.match(/\d{4}/)[0]);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) { Logger.log('sincronizarSupervisionesASupabase: hoja vacía'); return; }

  const meses = ['enero','febrero','marzo','abril','mayo','junio','julio','agosto','septiembre','octubre','noviembre','diciembre'];
  const mesesNorm = meses.map(function(m){ return normalize_(m); });

  let headerRow = -1;
  let idx = { concat: -1, cliente: -1, movil: -1, total: -1, mesesSup: -1, meta: -1, pctMovil: -1, meses: [] };
  for (let r = 0; r < Math.min(values.length, 10); r++) {
    const row = values[r].map(function(c){ return normalize_(c); });
    const concatI = row.indexOf('concat');
    const clienteI = row.indexOf('cliente');
    let mesesFound = 0;
    mesesNorm.forEach(function(mn){ if (row.indexOf(mn) >= 0) mesesFound++; });
    if (concatI >= 0 && clienteI >= 0 && mesesFound >= 6) {
      headerRow = r;
      idx.concat = concatI;
      idx.cliente = clienteI;
      idx.movil = row.indexOf('movil');
      idx.meses = mesesNorm.map(function(mn){ return row.indexOf(mn); });
      const findSub_ = function(terms) {
        for (var t = 0; t < terms.length; t++) { var exact = row.indexOf(terms[t]); if (exact >= 0) return exact; }
        for (var t = 0; t < terms.length; t++) { for (var k = 0; k < row.length; k++) { if (row[k].indexOf(terms[t]) >= 0) return k; } }
        return -1;
      };
      idx.total    = findSub_(['total supervisiones', 'total']);
      idx.mesesSup = findSub_(['meses supervisados', 'meses sup']);
      idx.meta     = findSub_(['meta anual', 'meta']);
      idx.pctMovil = findSub_(['% cumplimiento visita anual movil', '% movil', 'cumplimiento', 'porcentaje']);
      break;
    }
  }
  // Esquema legacy sin headers: meses en col 5..16, total 17, meses sup 18,
  // meta 19, % móvil 20.
  if (headerRow < 0) {
    headerRow = 0;
    idx = { concat: 0, cliente: 1, movil: 3, total: 17, mesesSup: 18, meta: 19, pctMovil: 20,
            meses: [5,6,7,8,9,10,11,12,13,14,15,16] };
  }

  const filas = [];
  const seen = {};
  let lastCliente = '';
  let sinMatchCount = 0;

  for (let i = headerRow + 1; i < values.length; i++) {
    const row = values[i];
    const concat = idx.concat >= 0 ? String(row[idx.concat] || '').trim() : '';
    let cliente = idx.cliente >= 0 ? String(row[idx.cliente] || '').trim() : '';
    const movil = idx.movil >= 0 ? String(row[idx.movil] || '').trim() : '';

    if (!cliente && (concat || movil) && lastCliente) cliente = lastCliente;
    else if (cliente) lastCliente = cliente;

    if (!concat && !movil) continue;
    if (!cliente && !concat) continue;
    if (esFilaTotal_(concat) || esFilaTotal_(cliente) || esFilaTotal_(movil)) continue;

    // Valores de la hoja resumen: se usan tal cual cuando el móvil no tiene
    // eventos en "BBDD Supervisiones" (más abajo se pisan con el recálculo
    // cuando sí los tiene).
    const supMeses = {};
    for (let j = 0; j < 12; j++) {
      const c = idx.meses[j];
      const v = (c >= 0 && c < row.length) ? row[c] : '';
      supMeses[meses[j]] = (v === '' || v === null) ? 0 : (parseInt(v, 10) || 0);
    }
    const total    = idx.total    >= 0 ? (parseInt(row[idx.total], 10) || 0)    : 0;
    const mesesSup = idx.mesesSup >= 0 ? (parseInt(row[idx.mesesSup], 10) || 0) : 0;
    const meta     = idx.meta     >= 0 ? (parseFloat(row[idx.meta]) || 0)       : 0;
    const pctMovil = idx.pctMovil >= 0 ? (parseFloat(row[idx.pctMovil]) || 0)   : 0;

    let f = null;
    if (concat) f = flotaPorNombre[concat.toLowerCase()] || flotaPorNombreNorm[normalize_(concat)];
    if (!f && cliente && movil) {
      const k1 = (cliente + '|' + movil).toLowerCase();
      f = flotaPorClienteMovilExacto[k1] || flotaPorClienteMovilNorm[normalize_(cliente + ' ' + movil)];
    }
    if (!f && concat) f = subsetMatch_(concat);
    if (!f && cliente && movil) f = subsetMatch_(cliente + ' ' + movil);

    if (!f) { sinMatchCount++; continue; }

    const outKey = (f.cliente + '|' + f.movil).toLowerCase();
    if (seen[outKey]) continue;
    seen[outKey] = true;
    filas.push({ nombre: f.nombre, cliente: f.cliente, movil: f.movil, meta: meta,
                 meses: supMeses, total: total, meses_sup: mesesSup, pct_movil: pctMovil });
  }

  // ── Recalcular meses desde "BBDD Supervisiones" (eventos crudos) ──
  // Si la pestaña no está o falla la lectura, quedan los valores de la hoja
  // resumen (mismo comportamiento que tenía readSupervisiones).
  try {
    const bbdd = ss.getSheetByName('BBDD Supervisiones');
    if (bbdd) {
      const bv = bbdd.getDataRange().getValues();
      let bIdxConcat = 2, bIdxFecha = 3, bHeaderRow = 0;
      for (let r = 0; r < Math.min(bv.length, 8); r++) {
        const hr = bv[r].map(function(c){ return normalize_(c); });
        const ci = hr.indexOf('concat');
        let fi = hr.indexOf('fecha');
        if (fi < 0) fi = hr.indexOf('fecha supervision');
        if (fi < 0) fi = hr.indexOf('fecha de supervision');
        if (ci >= 0 && fi >= 0) { bHeaderRow = r; bIdxConcat = ci; bIdxFecha = fi; break; }
      }
      const anioNum = parseInt((supTab.match(/\d{4}/) || [])[0] || '0', 10);
      const countByKeyMonth = {};
      for (let i = bHeaderRow + 1; i < bv.length; i++) {
        const key = normalize_(bv[i][bIdxConcat]);
        if (!key) continue;
        const fecha = parseFlexibleDate(bv[i][bIdxFecha]);
        if (!fecha || isNaN(fecha.getTime())) continue;
        if (anioNum && fecha.getFullYear() !== anioNum) continue;
        if (!countByKeyMonth[key]) countByKeyMonth[key] = [0,0,0,0,0,0,0,0,0,0,0,0];
        countByKeyMonth[key][fecha.getMonth()]++;
      }
      filas.forEach(function(m) {
        const c = countByKeyMonth[normalize_(m.cliente + ' ' + m.movil)] || countByKeyMonth[normalize_(m.nombre)];
        if (!c) return;
        const mm = {};
        let tot = 0, nMeses = 0;
        for (let j = 0; j < 12; j++) { mm[meses[j]] = c[j]; tot += c[j]; if (c[j] > 0) nMeses++; }
        m.meses = mm;
        m.total = tot;
        m.meses_sup = nMeses;
        m.pct_movil = m.meta > 0 ? nMeses / m.meta : 0;
      });
    }
  } catch (e) {
    Logger.log('sincronizarSupervisionesASupabase: BBDD Supervisiones no disponible, se usan los valores de la hoja resumen: ' + e);
  }

  supabaseReemplazarTabla_('supervisiones_resumen', filas);
  Logger.log('sincronizarSupervisionesASupabase: ' + filas.length + ' móviles sincronizados, ' + sinMatchCount + ' filas sin match');
}

function setupSincronizarSupervisionesTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sincronizarSupervisionesASupabase') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sincronizarSupervisionesASupabase').timeBased().everyMinutes(15).create();
  Logger.log('Trigger instalado: sincronizarSupervisionesASupabase cada 15 min');
}

// ============================================================================
// SINCRONIZACIÓN: GPS (Sheets) → Supabase (gps_estado_actual)
// ============================================================================
// Hace acá, cada 5 min, todo lo que antes hacía readGPS() en CADA doGet:
// agrupar "Base" por Agrupación (quedándose con el viaje más reciente de
// hoy), matchear contra Flota por fingerprint (fingerprintGPS_), y fusionar
// las alertas de "Calendario diario" (GPS Tiempo Real) — mismo criterio de
// siempre. readGPS() queda como una simple lectura de esta tabla.
//
// Es estado de HOY, no histórico: se reemplaza entera en cada corrida, en
// una sola transacción (como calendario_planificado), así nunca queda una
// posición vieja mezclada con las nuevas.
//
// Arranca en 5 min (el mínimo intervalo de Apps Script después de 1 min) —
// si hace falta más frescura para las posiciones GPS, bajar a everyMinutes(1)
// en setupSincronizarGpsTrigger, sabiendo que un trigger cada 1 min compite
// más seguido por el mismo cupo de ejecución del proyecto.
//
// SETUP (una sola vez): correr "setupSincronizarGpsTrigger" desde el editor.
function sincronizarGpsASupabase() {
  const flotaInfo = readFlota();

  // Doble índice de Flota (idéntico al que usaba readGPS)
  const flotaByFP = {}, flotaByMovilFP = {};
  (flotaInfo.flota || []).forEach(function(f) {
    const fp  = fingerprintGPS_(f.cliente + ' ' + f.movil);
    const fpM = fingerprintGPS_(f.movil);
    if (!flotaByFP[fp])      flotaByFP[fp]      = f;
    if (!flotaByMovilFP[fpM]) flotaByMovilFP[fpM] = f;
  });

  const ss = SpreadsheetApp.openById(SHEETS.informesGPS);
  const sheet = ss.getSheetByName('Base');
  if (!sheet) { Logger.log('sincronizarGpsASupabase: hoja Base no encontrada'); return; }

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('sincronizarGpsASupabase: hoja Base vacía'); return; }

  const values = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
  const headers = values[0].map(function(h) { return String(h || '').trim(); });

  const idx = {
    agrupacion: headers.indexOf('Agrupación'),
    comienzo:   headers.indexOf('Comienzo'),
    fin:        headers.indexOf('Fin'),
    posFinal:   headers.indexOf('Posición final'),
    coordInic:  headers.indexOf('Coordenadas iniciales'),
    coordFin:   headers.indexOf('Coordenadas finales')
  };
  if (idx.agrupacion === -1) throw new Error('Falta columna "Agrupación" en hoja Base de Informes GPS');

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const todayStr = formatDateISO(today);

  const todasPorAgr = {};
  for (var i = lastRow - 1; i >= 1; i--) {
    const row = values[i];
    const agr = String(row[idx.agrupacion] || '').trim();
    if (!agr) continue;
    const fechaRef = row[idx.comienzo] || row[idx.fin];
    if (!fechaRef) continue;
    const fecha = parseFlexibleDate(fechaRef);
    if (!fecha || formatDateISO(fecha) !== todayStr) continue;
    if (!todasPorAgr[agr]) todasPorAgr[agr] = [];
    todasPorAgr[agr].push(row);
  }

  const rutas = [];
  for (var agr in todasPorAgr) {
    const entries = todasPorAgr[agr];
    const row = entries[0];

    const agrSinPatente = agr.replace(/\s*-\s*[A-Z]{2,4}[-]?\d{2,4}\s*$/, '');
    const fp = fingerprintGPS_(agrSinPatente);
    const flotaEntry = flotaByFP[fp] || flotaByMovilFP[fp];

    const cliente = flotaEntry ? flotaEntry.cliente : '';
    const movil   = flotaEntry ? flotaEntry.movil   : agrSinPatente.replace(/-/g, ' ').trim();
    const nombre  = (cliente + ' ' + movil).trim() || agr;
    const kam     = flotaEntry ? (flotaEntry.kam || '') : '';

    const coordFin  = idx.coordFin  >= 0 ? parseLatLng(row[idx.coordFin])  : null;
    const coordInic = idx.coordInic >= 0 ? parseLatLng(row[idx.coordInic]) : null;
    const posicion  = coordFin || coordInic;
    const horaFin   = idx.fin >= 0 ? formatTime(row[idx.fin]) : '';
    const posDesc   = idx.posFinal >= 0 ? String(row[idx.posFinal] || '').trim() : '';

    rutas.push({
      nombre: nombre, cliente: cliente, movil: movil, kam: kam,
      posicion: posicion, puntoPlanificado: null,
      tipoAlerta: posicion ? 'Con GPS' : 'Sin datos',
      sinMovimiento: false, alejandose: false,
      distanciaMetros: null, atrasoMinutos: null,
      horaUltimo: horaFin, posicionDescripcion: posDesc,
      tieneRutaCalendario: false
    });
  }

  try {
    const alertMap = readGPSAlertas_();
    rutas.forEach(function(r) {
      const fp = fingerprintGPS_(r.nombre);
      const a = alertMap[fp];
      if (a) {
        r.tipoAlerta          = a.tipoAlerta;
        r.sinMovimiento       = a.sinMovimiento;
        r.alejandose          = a.alejandose;
        r.distanciaMetros     = a.distanciaMetros;
        r.puntoPlanificado    = a.puntoPlanificado;
        r.atrasoMinutos       = a.atrasoMinutos;
        r.tieneRutaCalendario = true;
      }
    });
  } catch (e) { Logger.log('sincronizarGpsASupabase: alertas: ' + e); }

  const filas = rutas.map(function(r) {
    return {
      fecha: todayStr,
      nombre: r.nombre, cliente: r.cliente, movil: r.movil, kam: r.kam,
      posicion_lat: r.posicion ? r.posicion[0] : null,
      posicion_lng: r.posicion ? r.posicion[1] : null,
      tipo_alerta: r.tipoAlerta,
      sin_movimiento: r.sinMovimiento,
      alejandose: r.alejandose,
      distancia_metros: r.distanciaMetros,
      punto_lat: r.puntoPlanificado ? r.puntoPlanificado[0] : null,
      punto_lng: r.puntoPlanificado ? r.puntoPlanificado[1] : null,
      atraso_minutos: r.atrasoMinutos,
      hora_ultimo: r.horaUltimo,
      posicion_descripcion: r.posicionDescripcion,
      tiene_ruta_calendario: r.tieneRutaCalendario
    };
  });

  supabaseReemplazarTabla_('gps_estado_actual', filas);
  Logger.log('sincronizarGpsASupabase: ' + filas.length + ' móviles sincronizados');
}

function setupSincronizarGpsTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sincronizarGpsASupabase') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sincronizarGpsASupabase').timeBased().everyMinutes(5).create();
  Logger.log('Trigger instalado: sincronizarGpsASupabase cada 5 min');
}

// Callable desde google.script.run y desde doGet source=alta_movil
function altaMovil(params) {
  if (!params) throw new Error('Faltan datos');
  const cliente = String(params.cliente || '').trim();
  const movil = String(params.movil || '').trim();
  const fechaInicio = String(params.fechaInicio || '').trim(); // 'YYYY-MM-DD'
  if (!cliente || !movil) throw new Error('Faltan Cliente / Móvil');
  if (!fechaInicio) throw new Error('Falta la fecha de inicio de operación');

  const movilCreado = supabaseRpc_('alta_movil', {
    p_cliente: cliente,
    p_movil: movil,
    p_sucursal: String(params.sucursal || ''),
    p_kam: String(params.kam || ''),
    p_conductor: String(params.conductor || ''),
    p_fecha_inicio: fechaInicio
  });

  return { ok: true, movil: movilCreado };
}

// Callable desde google.script.run y desde doGet source=baja_movil
function bajaMovil(params) {
  if (!params) throw new Error('Faltan datos');
  const movilId = String(params.movilId || '').trim();
  const fechaTermino = String(params.fechaTermino || '').trim();
  if (!movilId) throw new Error('Falta el id del móvil');
  if (!fechaTermino) throw new Error('Falta la fecha de término');

  const movilActualizado = supabaseRpc_('baja_movil', {
    p_movil_id: movilId,
    p_fecha_termino: fechaTermino
  });

  return { ok: true, movil: movilActualizado };
}

// Callable desde google.script.run y desde doGet source=moviles_activos
// Lista los móviles activos en Supabase, para poblar el selector de "Dar de baja".
function listarMovilesActivos(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };
  const moviles = supabaseSelect_('moviles',
    'select=id,cliente,movil,sucursal,kam,conductor_actual&estado=eq.activo&order=cliente.asc');
  return { moviles: moviles };
}

// Corre esto UNA VEZ desde el editor de Apps Script (Ejecutar) para probar
// que Supabase está bien conectado, sin dejar datos de prueba en la tabla.
function testAltaBajaMovil() {
  const movil = 'TEST-' + new Date().getTime();

  Logger.log('--- Alta ---');
  const alta = altaMovil({
    cliente: 'PRUEBA', movil: movil,
    sucursal: 'Santiago', kam: 'Prueba QA', conductor: 'Conductor Prueba',
    fechaInicio: formatDateISO(new Date())
  });
  Logger.log(JSON.stringify(alta));

  const movilId = alta.movil && alta.movil.id;
  if (!movilId) { Logger.log('❌ No se obtuvo id del móvil, revisar el error de arriba.'); return; }

  Logger.log('--- Baja ---');
  const baja = bajaMovil({ movilId: movilId, fechaTermino: formatDateISO(new Date()) });
  Logger.log(JSON.stringify(baja));

  Logger.log('--- Limpieza (borrando la fila de prueba) ---');
  const cfg = supabaseConfig_();
  const del = UrlFetchApp.fetch(cfg.url + '/rest/v1/moviles?id=eq.' + movilId, {
    method: 'delete',
    headers: { apikey: cfg.key, Authorization: 'Bearer ' + cfg.key },
    muteHttpExceptions: true
  });
  Logger.log('Delete status: ' + del.getResponseCode());
  Logger.log('✅ Prueba terminada. Revisa arriba que "Alta" y "Baja" tengan ok:true.');
}

// Corre esto UNA VEZ desde el editor para copiar el histórico de la pestaña
// "Finalizados" a Supabase, antes de cortar la escritura/lectura hacia la
// planilla. Es seguro correrlo más de una vez: si la tabla ya tiene datos,
// no hace nada (para no duplicar).
function backfillFinalizadosASupabase() {
  const yaExiste = supabaseSelect_('rutas_finalizadas', 'select=id&limit=1');
  if (yaExiste.length) {
    Logger.log('⚠️ rutas_finalizadas ya tiene datos — no se vuelve a migrar (para no duplicar). Si quieres reiniciar, borra los datos de la tabla en Supabase primero.');
    return;
  }

  const ss = SpreadsheetApp.openById(SHEETS.finalizados);
  const sheet = ss.getSheetByName('Finalizados') || ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) { Logger.log('Nada que migrar: la pestaña Finalizados está vacía.'); return; }

  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(function(h){ return String(h || '').trim(); });
  const idx = {};
  headers.forEach(function(h, i){ idx[h] = i; });

  const BATCH = 500;
  let batch = [];
  let total = 0, omitidas = 0;

  function flush() {
    if (!batch.length) return;
    supabaseInsert_('rutas_finalizadas', batch);
    total += batch.length;
    Logger.log('Insertadas ' + total + ' filas...');
    batch = [];
  }

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const fechaRaw = row[idx['Fecha']];
    const fecha = fechaRaw ? parseFlexibleDate(fechaRaw) : null;
    if (!fecha || isNaN(fecha.getTime())) { omitidas++; continue; }

    batch.push({
      id_item: String(row[idx['ID']] || '').slice(0, 50),
      fecha: formatDateISO(fecha),
      cliente: String(row[idx['Cliente']] || '').trim(),
      movil: String(row[idx['Notacion']] || '').trim(),
      conductor: String(row[idx['Conductor']] || '').trim(),
      region: String(row[idx['Region']] || '').trim(),
      comuna: String(row[idx['Comuna']] || '').trim(),
      lugar_atencion: String(row[idx['Lugar de Atencion']] || '').trim(),
      hora_inicio: formatTime(row[idx['Hora Inicio']]),
      hora_termino: formatTime(row[idx['Hora Termino']])
    });

    if (batch.length >= BATCH) flush();
  }
  flush();

  Logger.log('✅ Backfill terminado: ' + total + ' filas migradas, ' + omitidas + ' omitidas (sin fecha válida).');
}

function clearWriteCaches_() {
  const cache = CacheService.getScriptCache();
  const keys = [];
  const today = formatDateISO(new Date());
  ['v17', 'v18'].forEach(function(v){
    ['flota', 'unificador', 'unificador_today', 'unificador_' + today].forEach(function(k){
      keys.push('os_' + v + '_' + k);
    });
  });
  cache.removeAll(keys);
}

// ============================================================================
// LECTOR: KILÓMETROS (Informes GPS)
// ============================================================================
function readKilometros(flotaInfo) {
  flotaInfo = flotaInfo || readFlota();
  const flota = flotaInfo.flota;
  // Se cruza contra toda la flota (así los km de un móvil dado de baja no
  // caen en "sin asignar"), pero solo se listan los vigentes hoy.
  const flotaVigente = flota.filter(function(f) { return movilVigente_(f, formatDateISO(new Date())); });

  const flotaPorNombre = {}, flotaPorNombreNorm = {};
  flota.forEach(function(f) {
    if (f.nombre) {
      flotaPorNombre[f.nombre.toLowerCase()] = f;
      flotaPorNombreNorm[normalize_(f.nombre)] = f;
    }
  });
  const flotaSubstr = flota
    .filter(function(f) { return f.cliente && f.movil; })
    .map(function(f) { return { normCliente: normalize_(f.cliente), normMovil: normalize_(f.movil), item: f }; })
    .filter(function(f) { return f.normCliente.length > 2 && f.normMovil.length > 2; });

  const aliasMap = {
    'habitat movil v cordillera':               'Habitat Móvil Quillota',
    'habitat movil v costa':                    'Habitat Móvil 5ta Costa',
    'cge movil rancagua':                       "CGE Móvil O'Higgins",
    'la araucana movil agencia talca - curico': 'La Araucana Móvil Agencia Curicó',
    'movil de reemplazo - jrwl-21':             'CGE Móvil RM',
    'movil de reemplazo - jypx-20':             'CGE Móvil RM',
  };

  // Cargar aliases extras desde hoja "Alias Kilómetros" del Unificador (opcional)
  try {
    const ssUni = SpreadsheetApp.openById(SHEETS.unificador);
    const aliasSheet = ssUni.getSheetByName('Alias Kilómetros');
    if (aliasSheet) {
      const aliasVals = aliasSheet.getDataRange().getValues();
      for (let i = 1; i < aliasVals.length; i++) {
        const gpsNom   = String(aliasVals[i][0] || '').trim();
        const flotaNom = String(aliasVals[i][1] || '').trim();
        if (gpsNom && flotaNom) aliasMap[normalize_(gpsNom)] = flotaNom;
      }
    }
  } catch(e) { /* hoja no existe */ }

  const ssGPS = SpreadsheetApp.openById(SHEETS.informesGPS);
  const kmSheetData = findKmSheet_(ssGPS);
  if (!kmSheetData) return buildEmptyKm_(flotaVigente);

  const rawHeaders = kmSheetData.values[0];
  let idxAgr = -1, idxCom = -1, idxKm = -1;
  rawHeaders.forEach(function(h, i) {
    const n = normalize_(String(h || ''));
    if (n.indexOf('agrupacion') >= 0) idxAgr = i;
    if (n === 'comienzo') idxCom = i;
    if (n.indexOf('kilometr') >= 0) idxKm = i;
  });
  if (idxAgr < 0 || idxCom < 0 || idxKm < 0) return buildEmptyKm_(flotaVigente);

  const now = new Date();
  const todayStart = new Date(now); todayStart.setHours(0, 0, 0, 0);
  const todayISO = formatDateISO(todayStart);
  const semStart = new Date(todayStart); semStart.setDate(semStart.getDate() - 6);
  const mesStart = new Date(todayStart); mesStart.setDate(mesStart.getDate() - KM_DAYS_BACK);

  const byKey = {}, sinMatch = {};
  let filasProcesadas = 0, filasIgnoradas = 0;

  for (let r = 1; r < kmSheetData.values.length; r++) {
    const row = kmSheetData.values[r];
    const agrupacion = String(row[idxAgr] || '').trim();
    const comienzoRaw = row[idxCom];
    const kmRaw = row[idxKm];

    if (!agrupacion || !comienzoRaw || kmRaw === '' || kmRaw == null) { filasIgnoradas++; continue; }

    const fecha = parseGPSDate_(comienzoRaw);
    if (!fecha || isNaN(fecha.getTime()) || fecha < mesStart) { filasIgnoradas++; continue; }

    const km = parseGPSKm_(kmRaw);
    if (km === null || km < 0) { filasIgnoradas++; continue; }

    filasProcesadas++;
    const fechaISO = formatDateISO(fecha);
    const esHoy = fechaISO === todayISO;
    const esSem = fecha >= semStart;

    const nombreSinPlaca = stripPlate_(agrupacion);
    const nombreSinNum   = nombreSinPlaca.replace(/^\d+\s+/, '').trim();
    const normAgr        = normalize_(nombreSinNum);

    const aliasNombre = aliasMap[normAgr] || aliasMap[normalize_(nombreSinPlaca)] || aliasMap[normalize_(agrupacion)];

    let flotaItem = (aliasNombre
        ? (flotaPorNombre[aliasNombre.toLowerCase()] || flotaPorNombreNorm[normalize_(aliasNombre)])
        : null)
      || flotaPorNombre[nombreSinPlaca.toLowerCase()]
      || flotaPorNombreNorm[normalize_(nombreSinPlaca)]
      || flotaPorNombre[nombreSinNum.toLowerCase()]
      || flotaPorNombreNorm[normAgr]
      || flotaPorNombre[agrupacion.toLowerCase()]
      || flotaPorNombreNorm[normalize_(agrupacion)];

    if (!flotaItem) {
      let match = null;
      for (let fi = 0; fi < flotaSubstr.length; fi++) {
        if (normAgr.indexOf(flotaSubstr[fi].normCliente) >= 0 && normAgr.indexOf(flotaSubstr[fi].normMovil) >= 0) {
          match = flotaSubstr[fi]; break;
        }
      }
      flotaItem = match ? match.item : null;
    }

    if (!flotaItem) {
      flotaItem = flotaPorNombreNorm[normAgr + ' movil'] || null;
    }

    if (!flotaItem) {
      const k = agrupacion.toLowerCase();
      if (!sinMatch[k]) sinMatch[k] = { agrupacion: agrupacion, kmHoy: 0, kmMes: 0 };
      sinMatch[k].kmMes += km;
      if (esHoy) sinMatch[k].kmHoy += km;
      continue;
    }

    const key = (flotaItem.cliente + '|' + flotaItem.movil).toLowerCase();
    if (!byKey[key]) byKey[key] = { kmHoy: 0, kmSem: 0, kmMes: 0, dias: {} };
    byKey[key].kmMes += km;
    byKey[key].dias[fechaISO] = true;
    if (esSem) byKey[key].kmSem += km;
    if (esHoy) byKey[key].kmHoy += km;
  }

  let totHoy = 0, totSem = 0, totMes = 0, movsConKmHoy = 0;
  const moviles = flotaVigente.map(function(f) {
    const key = (f.cliente + '|' + f.movil).toLowerCase();
    const d = byKey[key];
    const kmHoy = d ? Math.round(d.kmHoy * 10) / 10 : 0;
    const kmSem = d ? Math.round(d.kmSem * 10) / 10 : 0;
    const kmMes = d ? Math.round(d.kmMes * 10) / 10 : 0;
    const diasActivos = d ? Object.keys(d.dias).length : 0;
    const promedioDiario = diasActivos > 0 ? Math.round(kmMes / diasActivos * 10) / 10 : 0;
    totHoy += kmHoy; totSem += kmSem; totMes += kmMes;
    if (kmHoy > 0) movsConKmHoy++;
    return { nombre: f.nombre, movil: f.movil, cliente: f.cliente, kam: f.kam,
             kmHoy: kmHoy, kmSem: kmSem, kmMes: kmMes,
             diasActivos: diasActivos, promedioDiario: promedioDiario };
  });

  const sinArr = Object.values(sinMatch).sort(function(a, b) { return b.kmMes - a.kmMes; });

  return {
    totales: { hoy: Math.round(totHoy), semana: Math.round(totSem), mes: Math.round(totMes), movilesConKmHoy: movsConKmHoy },
    moviles: moviles,
    sinAsignar: {
      hoy:  Math.round(sinArr.reduce(function(s, x) { return s + x.kmHoy; }, 0)),
      mes:  Math.round(sinArr.reduce(function(s, x) { return s + x.kmMes; }, 0)),
      cantidadAgrupaciones: sinArr.length,
      topAgrupaciones: sinArr.slice(0, 20).map(function(x) { return { agrupacion: x.agrupacion, km: Math.round(x.kmMes) }; }),
    },
    stats: { filasProcesadas: filasProcesadas, filasIgnoradas: filasIgnoradas, cantSinMatch: sinArr.length },
  };
}

function buildEmptyKm_(flota) {
  return {
    totales: { hoy: 0, semana: 0, mes: 0, movilesConKmHoy: 0 },
    moviles: flota.map(function(f) {
      return { nombre: f.nombre, movil: f.movil, cliente: f.cliente, kam: f.kam,
               kmHoy: 0, kmSem: 0, kmMes: 0, diasActivos: 0, promedioDiario: 0 };
    }),
    sinAsignar: { hoy: 0, mes: 0, cantidadAgrupaciones: 0, topAgrupaciones: [] },
    stats: { filasProcesadas: 0, filasIgnoradas: 0, cantSinMatch: 0 },
  };
}

// Busca la hoja de km en el spreadsheet: tiene columnas 'Agrupación' y 'Kilometraje'
function findKmSheet_(ss) {
  // Intentar nombres conocidos primero (solo lee headers, más rápido)
  const knownNames = ['Informes GPS', 'Kilómetros', 'KM', 'Km', 'GPS', 'Informe GPS'];
  for (let i = 0; i < knownNames.length; i++) {
    const sh = ss.getSheetByName(knownNames[i]);
    if (!sh || sh.getLastColumn() < 2) continue;
    const norm = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
      .map(function(h) { return normalize_(String(h || '')); });
    if (norm.some(function(h) { return h.indexOf('agrupacion') >= 0; }) &&
        norm.some(function(h) { return h.indexOf('kilometr') >= 0; })) {
      return { name: knownNames[i], values: sh.getDataRange().getValues() };
    }
  }
  // Fallback: escanear todas las hojas revisando solo sus headers
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const sh = sheets[i];
    if (sh.getLastColumn() < 2 || sh.getLastRow() < 2) continue;
    const norm = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]
      .map(function(h) { return normalize_(String(h || '')); });
    if (norm.some(function(h) { return h.indexOf('agrupacion') >= 0; }) &&
        norm.some(function(h) { return h.indexOf('kilometr') >= 0; })) {
      return { name: sh.getName(), values: sh.getDataRange().getValues() };
    }
  }
  return null;
}

// Parsea fechas con formato "DD.MM.YYYY HH:MM:SS" (formato GPS) y también formatos flexibles
function parseGPSDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})/);
  if (m) return new Date(parseInt(m[3]), parseInt(m[2]) - 1, parseInt(m[1]),
                         parseInt(m[4]), parseInt(m[5]), parseInt(m[6]));
  return parseFlexibleDate(v);
}

// Parsea kilómetros: acepta "123.4 km", "123,4" o número directo
function parseGPSKm_(v) {
  if (v === null || v === undefined || v === '') return null;
  const s = String(v).trim();
  const m = s.match(/^([\d]+\.?[\d]*)\s*km/i);
  if (m) return parseFloat(m[1]);
  const n = parseFloat(s.replace(',', '.'));
  return isNaN(n) ? null : n;
}

// Elimina la placa patente del final del nombre GPS: "Habitat Móvil Quillota JTHB-59" → "Habitat Móvil Quillota"
function stripPlate_(agrupacion) {
  return String(agrupacion)
    .replace(/\s+-\s*[A-Z]{4}-\d{2,3}$/i, '')
    .replace(/\s+[A-Z]{4}-\d{2,3}$/i, '')
    .trim();
}

// ============================================================================
// HELPERS
// ============================================================================
function formatDateDDMMYYYY(d) {
  return String(d.getDate()).padStart(2, '0') + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + d.getFullYear();
}
// Convierte "HH:MM", "HH:MM:SS" o Date a minutos desde medianoche. null si no parseable.
function parseHHMM(v) {
  if (!v && v !== 0) return null;
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  var s = String(v).trim();
  var m = s.match(/^(\d{1,2}):(\d{2})/);
  if (!m) return null;
  return parseInt(m[1], 10) * 60 + parseInt(m[2], 10);
}
function formatDateISO(d) {
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}
function formatTime(v) {
  if (!v) return '';
  if (v instanceof Date) return String(v.getHours()).padStart(2, '0') + ':' + String(v.getMinutes()).padStart(2, '0');
  const s = String(v);
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (m) return m[1].padStart(2, '0') + ':' + m[2];
  return s.slice(0, 5);
}
function parseFlexibleDate(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  const s = String(v).trim();
  // DD.MM.YYYY HH:MM:SS  (formato GPS europeo)
  let m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (m) return new Date(parseInt(m[3],10), parseInt(m[2],10)-1, parseInt(m[1],10), parseInt(m[4]||0,10), parseInt(m[5]||0,10), parseInt(m[6]||0,10));
  m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (m) return new Date(parseInt(m[3], 10), parseInt(m[2], 10) - 1, parseInt(m[1], 10));
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return new Date(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

// ============================================================================
// FUNCIONES DE PRUEBA
// ============================================================================
function testAuthorization() {
  Object.keys(SHEETS).forEach(k => {
    const ss = SpreadsheetApp.openById(SHEETS[k]);
    Logger.log('OK [' + k + ']: ' + ss.getName());
  });
}

function clearCache() {
  const cache = CacheService.getScriptCache();
  const keys = [];

  // Generar sufijos de fecha para los últimos 3 días + 'today'
  const dateSuffixes = ['today'];
  for (let d = 0; d <= 3; d++) {
    const dt = new Date();
    dt.setDate(dt.getDate() - d);
    dateSuffixes.push(formatDateISO(dt));
  }

  const versions = ['v8','v9','v10','v11','v12','v13','v14','v15','v16','v17','v18','v19','v20'];
  const baseKeys = ['gps','supervisiones','flota','jefes'];
  const dateKeys = ['unificador','historico','bitacora'];

  versions.forEach(v => {
    baseKeys.forEach(k => { keys.push('os_' + v + '_' + k); });
    dateKeys.forEach(k => {
      keys.push('os_' + v + '_' + k); // sin sufijo (por si acaso)
      dateSuffixes.forEach(s => { keys.push('os_' + v + '_' + k + '_' + s); });
    });
  });

  keys.push(MONDAY_CACHE_KEY_, MONDAY_CONSOL_CACHE_KEY_, MONDAY_PLANES_CACHE_KEY_, MONDAY_RAPIDA_CACHE_KEY_, MONDAY_INTEGRAL_CACHE_KEY_);

  cache.removeAll(keys);
  Logger.log('Cache limpiado: ' + keys.length + ' keys');
}

function debugTerminoRuta() {
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  const sheet = ss.getSheetByName('Termino de Ruta');
  if (!sheet) { Logger.log('ERROR: hoja Termino de Ruta no encontrada'); return; }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  Logger.log('Headers Termino de Ruta: ' + JSON.stringify(headers));
  const sample = sheet.getRange(2, 1, Math.min(3, sheet.getLastRow()-1), sheet.getLastColumn()).getValues();
  sample.forEach(function(row, i){ Logger.log('Fila '+(i+2)+': '+JSON.stringify(row)); });
}

function debugCalendario() {
  const ss = SpreadsheetApp.openById(SHEETS.informesGPS);
  const sheet = ss.getSheetByName('CalendarioTransformado');
  if (!sheet) { Logger.log('ERROR: hoja CalendarioTransformado no encontrada en informesGPS'); return; }
  Logger.log('Hoja: ' + sheet.getName() + ' | Filas: ' + sheet.getLastRow() + ' | Cols: ' + sheet.getLastColumn());
  const vals = sheet.getRange(1, 1, Math.min(sheet.getLastRow(), 4), sheet.getLastColumn()).getValues();
  Logger.log('Headers: ' + JSON.stringify(vals[0]));
  if (vals.length > 1) Logger.log('Fila 2: ' + JSON.stringify(vals[1]));
  if (vals.length > 2) Logger.log('Fila 3: ' + JSON.stringify(vals[2]));
  if (vals.length > 3) Logger.log('Fila 4: ' + JSON.stringify(vals[3]));
}
function debugFinalizados() {
  const ss = SpreadsheetApp.openById(SHEETS.finalizados);
  const sheet = ss.getSheetByName('Finalizados') || ss.getSheets()[0];
  if (!sheet) { Logger.log('ERROR: no se encontró la hoja'); return; }
  Logger.log('Hoja encontrada: ' + sheet.getName());
  const lastRow = sheet.getLastRow();
  Logger.log('Filas totales: ' + lastRow);
  if (lastRow < 1) { Logger.log('Hoja vacía'); return; }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  Logger.log('Headers: ' + JSON.stringify(headers));
  if (lastRow >= 2) {
    const row2 = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
    Logger.log('Fila 2 (primer dato): ' + JSON.stringify(row2));
  }
  if (lastRow >= 3) {
    const rowLast = sheet.getRange(lastRow, 1, 1, sheet.getLastColumn()).getValues()[0];
    Logger.log('Última fila: ' + JSON.stringify(rowLast));
  }
}

// Diagnóstico de la nueva forma de inicio/término: qué lee de cada fuente para una
// fecha (cambiar `fecha` a mano; vacío = hoy) y cómo queda la fusión.
function debugRutasNuevoSistema() {
  const fecha = '';
  const dia = fecha ? parseFlexibleDate(fecha) : new Date();
  dia.setHours(0, 0, 0, 0);
  const ini = leerIniciosNuevo_(dia);
  const ter = leerTerminosFinalizados_(dia);
  Logger.log('Inicios nuevos (' + INICIOS_NUEVO_TAB + '): ' + ini.length);
  ini.forEach(function(e){ Logger.log('  ' + e.hora + ' | ' + e.cliente + ' / ' + e.movil + ' | ' + e.conductor); });
  Logger.log('Términos en Finalizados: ' + ter.length);
  ter.forEach(function(e){ Logger.log('  ' + e.hora + ' | ' + e.cliente + ' / ' + e.movil + ' | ' + e.conductor); });
  const u = readUnificador(null, formatDateISO(dia));
  Logger.log('Inicios por origen: ' + JSON.stringify(u.stats.iniciosPorOrigen));
  Logger.log('Términos por origen: ' + JSON.stringify(u.stats.terminosPorOrigen));
}

function debugSupervisiones() {
  const flotaInfo = readFlota();
  Logger.log('Flota: ' + flotaInfo.flota.length + ' móviles');

  const sup = readSupervisiones(flotaInfo);
  Logger.log('Stats: ' + JSON.stringify(sup.stats));

  const sinCruce = sup.moviles.filter(m => m.total === 0 && m.meta === 0);
  Logger.log('Sin cruce con Supervisiones (' + sinCruce.length + '):');
  sinCruce.forEach(m => Logger.log('  - ' + m.cliente + ' / ' + m.movil + '  (' + m.nombre + ')'));

  // Para diagnóstico: mostrar también filas del sheet que NO matchearon contra la flota
  // (esto vive dentro de readSupervisiones; lo replicamos aquí sin re-leer)
  const ss = SpreadsheetApp.openById(SHEETS.supervisiones);
  const sheet = ss.getSheetByName(supervisionesTab_(ss));
  const values = sheet.getDataRange().getValues();
  Logger.log('Filas totales del sheet: ' + values.length);
  Logger.log('Primera fila (headers): ' + JSON.stringify(values[0]));
  if (values.length > 1) Logger.log('Segunda fila (datos): ' + JSON.stringify(values[1]));
}

// ============================================================================
// ARCHIVO DIARIO DE FINALIZADOS
// Guarda los términos de ruta del día anterior en la hoja "Finalizados"
// para que el histórico de 30 días se mantenga actualizado.
//
// SETUP (una sola vez):
//   1. Abrí el editor de Apps Script
//   2. Seleccioná la función "crearTriggerArchivar"
//   3. Hacé click en ▶ Ejecutar
//   Eso activa el trigger diario automático a la 1 AM.
// ============================================================================

function archivarFinalizados() {
  const ss = SpreadsheetApp.openById(SHEETS.unificador);

  // Día a archivar: ayer
  const ayer = new Date();
  ayer.setDate(ayer.getDate() - 1);
  ayer.setHours(0, 0, 0, 0);
  const fechaISO = formatDateISO(ayer);

  // Evitar duplicados: salir si ya existe esa fecha en Supabase
  const yaExiste = supabaseSelect_('rutas_finalizadas', 'select=id&fecha=eq.' + fechaISO + '&limit=1');
  if (yaExiste.length) {
    Logger.log('archivarFinalizados: ' + fechaISO + ' ya existe, omitiendo.');
    return;
  }

  // Leer términos del día anterior
  const terminos = readRouteEvents(ss, 'Termino de Ruta', ayer, {
    fecha: 'Fecha', cliente: 'Cliente', movil: 'Móvil',
    conductor: 'Nombre Conductor', hora: 'Hora',
    comentario: 'Comentario', indicadores: 'Indicadores',
    comuna: 'Comuna', region: 'Región'
  });
  if (terminos.length === 0) {
    Logger.log('archivarFinalizados: sin términos para ' + fechaISO);
    return;
  }

  // Leer inicios del día anterior para hora inicio y lugar
  const inicios = readRouteEvents(ss, 'Inicio de Ruta', ayer, {
    fecha: 'Fecha', cliente: 'Cliente', movil: 'Móvil',
    conductor: 'Nombre Conductor', hora: 'Hora',
    comuna: 'Comuna', lugar: 'Lugar de Atención',
    idItem: 'Id Item', region: 'Región'
  });
  const iniMap = {};
  inicios.forEach(function(ini) {
    var k = normalize_(ini.cliente) + '|' + normalize_(ini.movil);
    if (!iniMap[k]) iniMap[k] = ini; // primer inicio del día
  });

  const newRows = terminos.map(function(ter) {
    var k = normalize_(ter.cliente) + '|' + normalize_(ter.movil);
    var ini = iniMap[k] || {};
    return {
      id_item: ini.idItem || '',
      fecha: fechaISO,
      cliente: ter.cliente || '',
      movil: ter.movil || '',
      conductor: ter.conductor || ini.conductor || '',
      region: ter.region || ini.region || '',
      comuna: ter.comuna || ini.comuna || '',
      lugar_atencion: ini.lugar || '',
      hora_inicio: ini.hora || '',
      hora_termino: ter.hora || ''
    };
  });

  supabaseInsert_('rutas_finalizadas', newRows);
  Logger.log('archivarFinalizados: guardadas ' + newRows.length + ' rutas para ' + fechaISO + ' en Supabase');
}

function crearTriggerArchivar() {
  // Eliminar triggers previos para evitar duplicados
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'archivarFinalizados') ScriptApp.deleteTrigger(t);
  });
  // Trigger diario a la 1 AM
  ScriptApp.newTrigger('archivarFinalizados')
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();
  Logger.log('Trigger creado: archivarFinalizados correrá cada día a la 1 AM.');
}

// ============================================================================
// SINCRONIZACIÓN: BBDD Bitácora (Zapier/Monday → Sheets) → Supabase
// ============================================================================
// La planilla "BBDD Bitácora" la llena Zapier, no Apps Script — así que en
// vez de generar los datos nosotros (como con Finalizados), este trigger
// copia a Supabase las filas nuevas que Zapier ya escribió. Es incremental:
// recuerda hasta qué fila llegó la última vez (Propiedades del script) y la
// próxima corrida solo copia lo nuevo. La primera corrida migra todo el
// histórico existente (en lotes, igual que backfillFinalizadosASupabase).
//
// SETUP (una sola vez): correr "setupSincronizarBitacoraTrigger" desde el
// editor. Eso instala el trigger cada 15 minutos.
function sincronizarBitacoraASupabase() {
  const props = PropertiesService.getScriptProperties();
  const KEY = 'BITACORA_ULTIMA_FILA_SYNC';
  const ultimaFilaSync = parseInt(props.getProperty(KEY) || '1', 10); // fila 1 = headers

  const ss = SpreadsheetApp.openById(SHEETS.bitacora);
  const sheet = ss.getSheetByName('BBDD Bitácora') || ss.getSheets()[0];
  const lastRow = sheet.getLastRow();
  if (lastRow <= ultimaFilaSync) {
    Logger.log('sincronizarBitacoraASupabase: nada nuevo (última fila ' + lastRow + ')');
    return;
  }

  const lastCol = sheet.getLastColumn();
  const headerRow = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(h){ return String(h || '').trim(); });
  const idx = {};
  headerRow.forEach(function(h, i){ idx[h] = i; });

  const numNuevas = lastRow - ultimaFilaSync;
  const values = sheet.getRange(ultimaFilaSync + 1, 1, numNuevas, lastCol).getValues();

  const BATCH = 500;
  let batch = [];
  let total = 0;

  function flush() {
    if (!batch.length) return;
    supabaseInsert_('bitacora_eventos', batch);
    total += batch.length;
    batch = [];
  }

  values.forEach(function(row) {
    const fechaRaw = row[idx['Fecha']];
    const fecha = fechaRaw ? parseFlexibleDate(fechaRaw) : null;
    if (!fecha || isNaN(fecha.getTime())) return;

    batch.push({
      fecha: formatDateISO(fecha),
      mes: row[idx['Mes']] || (fecha.getMonth() + 1),
      anio: row[idx['Año']] || fecha.getFullYear(),
      cliente: String(row[idx['Cliente']] || '').trim(),
      sucursal: String(row[idx['Sucursal']] || '').trim(),
      conductor: String(row[idx['Conductor']] || '').trim(),
      responsable: String(row[idx['Responsable']] || '').trim(),
      tipo: String(row[idx['Tipo de Acontecimiento']] || '').trim(),
      detalle: String(row[idx['Detalle Acontecimiento']] || '').trim(),
      kam: String(row[idx['KAM']] || '').trim()
    });

    if (batch.length >= BATCH) flush();
  });
  flush();

  props.setProperty(KEY, String(lastRow));
  Logger.log('sincronizarBitacoraASupabase: sincronizadas ' + total + ' filas nuevas (hasta fila ' + lastRow + ' de la planilla)');
}

function setupSincronizarBitacoraTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sincronizarBitacoraASupabase') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sincronizarBitacoraASupabase').timeBased().everyMinutes(15).create();
  Logger.log('Trigger instalado: sincronizarBitacoraASupabase cada 15 min');
}

// ============================================================
// AUTH — email + contraseña (SHA-256), tokens en CacheService
// ============================================================

function hashPassword_(password) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
  return bytes.map(function(b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function generarToken_() {
  var seed = Math.random().toString() + new Date().getTime().toString() + Math.random().toString();
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, seed);
  return bytes.map(function(b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function getUsuariosSheet_() {
  return SpreadsheetApp.openById(SHEETS.dashboardApi).getSheetByName('Usuarios');
}

// Callable desde google.script.run
function registrarUsuario(nombre, email, password) {
  var sheet = getUsuariosSheet_();
  if (!sheet) return { ok: false, error: 'Hoja Usuarios no encontrada' };
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (normalize_(String(data[i][0])) === normalize_(email)) {
      return { ok: false, error: 'Este email ya está registrado' };
    }
  }
  sheet.appendRow([email, nombre, 'viewer', hashPassword_(password), 'pendiente']);
  return { ok: true };
}

// Callable desde google.script.run
function iniciarSesion(email, password) {
  var sheet = getUsuariosSheet_();
  if (!sheet) return { ok: false, error: 'Hoja Usuarios no encontrada' };
  var data = sheet.getDataRange().getValues();
  var hash = hashPassword_(password);
  for (var i = 1; i < data.length; i++) {
    var rowEmail  = String(data[i][0]);
    var rowNombre = String(data[i][1]);
    var rowRol    = String(data[i][2]);
    var rowHash   = String(data[i][3]);
    var rowEstado = String(data[i][4]);
    if (normalize_(rowEmail) !== normalize_(email)) continue;
    if (rowHash !== hash) return { ok: false, error: 'Contraseña incorrecta' };
    if (rowEstado === 'pendiente') return { ok: false, pendiente: true };
    if (rowEstado !== 'activo') return { ok: false, error: 'Cuenta inactiva o rechazada' };
    var token = generarToken_();
    CacheService.getScriptCache().put(
      'tok_' + token,
      JSON.stringify({ email: rowEmail, nombre: rowNombre, rol: rowRol }),
      28800 // 8 horas
    );
    return { ok: true, token: token, nombre: rowNombre, rol: rowRol };
  }
  return { ok: false, error: 'Email no encontrado' };
}

function verificarToken_(token) {
  if (!token) return null;
  var val = CacheService.getScriptCache().get('tok_' + token);
  if (!val) return null;
  try { return JSON.parse(val); } catch(e) { return null; }
}

// Callable desde google.script.run
function cerrarSesion(token) {
  if (token) CacheService.getScriptCache().remove('tok_' + token);
  return { ok: true };
}

function solicitarReset(email) {
  if (!email) return { ok: false, error: 'Email requerido' };
  var sheet = getUsuariosSheet_();
  if (!sheet) return { ok: false, error: 'Servicio no disponible' };
  var data = sheet.getDataRange().getValues();
  var found = false;
  for (var i = 1; i < data.length; i++) {
    if (normalize_(String(data[i][0])) === normalize_(email)) { found = true; break; }
  }
  // Siempre responder ok para no revelar si el email existe
  if (!found) return { ok: true };
  var token = generarToken_();
  CacheService.getScriptCache().put('reset_' + token, normalize_(email), 900); // 15 minutos
  var resetUrl = 'https://dashboard-operaciones-on-street.vercel.app/?reset=' + token;
  try {
    MailApp.sendEmail({
      to: email,
      subject: 'Recuperar contraseña — Dashboard On Street',
      htmlBody:
        '<div style="font-family:Arial,sans-serif;max-width:520px;margin:0 auto;padding:24px">' +
        '<h2 style="color:#E84717;margin:0 0 16px">Dashboard On Street</h2>' +
        '<p style="color:#333">Recibimos una solicitud para restablecer la contraseña de tu cuenta.</p>' +
        '<p style="margin:24px 0">' +
        '<a href="' + resetUrl + '" style="background:#E84717;color:#fff;padding:12px 28px;border-radius:8px;text-decoration:none;font-weight:bold;display:inline-block">Restablecer contraseña</a>' +
        '</p>' +
        '<p style="font-size:13px;color:#666">Este enlace es válido por <strong>15 minutos</strong>.<br>Si no solicitaste esto, ignora este correo.</p>' +
        '<hr style="border:none;border-top:1px solid #eee;margin:24px 0">' +
        '<p style="font-size:12px;color:#aaa">On Street</p></div>',
      body: 'Para restablecer tu contraseña, copia este enlace en tu navegador:\n\n' + resetUrl + '\n\nVálido por 15 minutos. Si no solicitaste esto, ignora este correo.'
    });
  } catch(e) {
    Logger.log('Error al enviar email de reset: ' + e.toString());
  }
  return { ok: true };
}

function confirmarReset(token, newPassword) {
  if (!token || !newPassword) return { ok: false, error: 'Datos incompletos' };
  if (newPassword.length < 8) return { ok: false, error: 'La contraseña debe tener al menos 8 caracteres' };
  var cache = CacheService.getScriptCache();
  var email = cache.get('reset_' + token);
  if (!email) return { ok: false, error: 'El enlace expiró o ya fue utilizado' };
  var sheet = getUsuariosSheet_();
  if (!sheet) return { ok: false, error: 'Servicio no disponible' };
  var data = sheet.getDataRange().getValues();
  var newHash = hashPassword_(newPassword);
  for (var i = 1; i < data.length; i++) {
    if (normalize_(String(data[i][0])) === email) {
      sheet.getRange(i + 1, 4).setValue(newHash);
      cache.remove('reset_' + token);
      return { ok: true };
    }
  }
  return { ok: false, error: 'Usuario no encontrado' };
}

// Corre UNA VEZ desde el editor de Apps Script para crear la hoja Usuarios
function inicializarHojaUsuarios() {
  var ss = SpreadsheetApp.openById(SHEETS.dashboardApi);
  var sheet = ss.getSheetByName('Usuarios');
  if (!sheet) {
    sheet = ss.insertSheet('Usuarios');
    Logger.log('Hoja Usuarios creada.');
  } else {
    Logger.log('Hoja Usuarios ya existe.');
  }
  // Escribir cabeceras si la hoja está vacía
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Email', 'Nombre', 'Rol', 'PasswordHash', 'Estado']);
    sheet.getRange(1, 1, 1, 5).setFontWeight('bold');
    Logger.log('Cabeceras escritas.');
  }
  Logger.log('Listo. Agrega tu usuario admin directamente en la hoja con Estado = activo y Rol = admin.');
}

// ============================================================================
// EXCESOS DE VELOCIDAD — bandeja de revisión (Unificador › "Excesos de velocidad")
// ============================================================================
// La hoja la llena el script del Unificador (alertas Orvis en tiempo real +
// auditorías). Acá solo se LEE y se escribe la decisión del jefe:
// "Decisión", "Motivo / descargo", "Revisado por" y "Fecha revisión".
// Ninguna automatización del Unificador depende de editar "Decisión" (no hay
// onEdit; el correo de validados está desactivado), así que escribir desde el
// dashboard equivale a escribirlo a mano.
//
// Quién puede decidir: el jefe de operaciones del móvil (su correo coincide
// con "Correo KAM" o su nombre con "Jefe de operaciones") y los usuarios con
// rol admin, gerente o prevencionista.
//
// Se lee sin caché a propósito: es una bandeja de trabajo y tiene que reflejar
// al instante lo que otro jefe acaba de decidir.
const EXCESOS_TAB = 'Excesos de velocidad';
const EXCESOS_FILA_ENC = 8;
const EXCESOS_DECISIONES = ['Pendiente', 'En revisión', 'Validado', 'Desestimado'];
const EXCESOS_HDR = {
  id: 'ID evento', fecha: 'Fecha y hora GPS', patente: 'Patente', decision: 'Decisión',
  jefe: 'Jefe de operaciones', movil: 'Móvil · Flota', control: 'Control de registro',
  cliente: 'Cliente', condGps: 'Conductor GPS original', condVig: 'Conductor vigente',
  correoKam: 'Correo KAM', vel: 'Velocidad km/h', lim: 'Límite vía km/h', exc: 'Exceso km/h',
  ubic: 'Ubicación', evidencia: 'Evidencia GPS / alerta', motivo: 'Motivo / descargo',
  duracion: 'Duración GPS', velMax: 'Máxima GPS km/h', coord: 'Coordenadas GPS',
  senal: 'Señalética (≈350 m antes)',
  limSenal: 'Límite real según señalética (km/h)', tipo: 'Tipo de exceso',
  condInicio: 'Conductor según inicio de ruta', titular: '¿Titular o reemplazo?',
  validadosCond: 'Excesos validados del conductor', viaOsm: 'Vía OSM (tipo de camino)',
  limOsm: 'Límite OSM (km/h)', nombreViaOsm: 'Nombre de la vía (OSM)',
  coincide: '¿Coincide con Tipo de exceso?', iaVeredicto: 'Veredicto sugerido (IA, sin foto)',
  iaJust: 'Justificación IA', revisadoPor: 'Revisado por', fechaRevision: 'Fecha revisión',
  medida: 'Medida tomada',
  satGps: 'Satélites GPS (mín.)', calidadGps: 'Calidad GPS', durOrvis: 'Duración sobre el límite (Orvis)'
};
// Medidas posibles al validar un exceso, de menor a mayor gravedad. Se guarda
// el texto completo con su número en la columna "Medida tomada".
const EXCESOS_MEDIDAS = [
  '1. Retroalimentación / conversación preventiva',
  '2. Llamado de atención verbal',
  '3. Llamado de atención escrito por correo',
  '4. Carta de amonestación interna',
  '5. Carta de amonestación con copia a la inspección del trabajo'
];

function excesosHoja_() {
  const sh = SpreadsheetApp.openById(SHEETS.unificador).getSheetByName(EXCESOS_TAB);
  if (!sh) throw new Error('No se encontró la hoja "' + EXCESOS_TAB + '" en el Unificador');
  return sh;
}

// Índices 1-based de cada columna, buscando por el texto del encabezado (fila 8).
function excesosColumnas_(sh) {
  const enc = sh.getRange(EXCESOS_FILA_ENC, 1, 1, sh.getLastColumn()).getValues()[0]
    .map(function(h) { return String(h || '').trim(); });
  const col = {};
  Object.keys(EXCESOS_HDR).forEach(function(k) {
    const i = enc.indexOf(EXCESOS_HDR[k]);
    if (i >= 0) col[k] = i + 1;
  });
  ['id', 'decision', 'motivo'].forEach(function(k) {
    if (!col[k]) throw new Error('Falta la columna "' + EXCESOS_HDR[k] + '" en "' + EXCESOS_TAB + '"');
  });
  col._ultima = enc.reduce(function(u, h, i) { return h ? i + 1 : u; }, 0);
  return col;
}

// Crea "Revisado por", "Fecha revisión" y "Medida tomada" a la derecha de la
// última columna con encabezado, si todavía no existen. Solo se llama al
// guardar una decisión.
function excesosAsegurarColsRevision_(sh, col, claves) {
  let ultima = col._ultima;
  (claves || ['revisadoPor', 'fechaRevision', 'medida']).forEach(function(k) {
    if (col[k]) return;
    ultima += 1;
    if (ultima > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
    const enc = sh.getRange(EXCESOS_FILA_ENC, col.motivo);
    const dst = sh.getRange(EXCESOS_FILA_ENC, ultima);
    enc.copyTo(dst, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    dst.setValue(EXCESOS_HDR[k]);
    col[k] = ultima;
  });
  col._ultima = ultima;
  return col;
}

// Roles que pueden decidir y verificar excesos de TODOS los móviles
// (se busca el texto dentro del rol de la hoja Usuarios, sin tildes ni mayúsculas).
const EXCESOS_ROLES_GENERALES = ['admin', 'gerente', 'prevencionista'];
function excesosEsRevisorGeneral_(rolNormalizado) {
  return EXCESOS_ROLES_GENERALES.some(function(r) { return rolNormalizado.indexOf(r) >= 0; });
}

// Acceso total para decidir y verificar excesos de TODOS los móviles en la
// bandeja: gerencia / prevención (arriba) y cualquier jefe de operaciones, sea
// porque su rol en Usuarios dice "jefe" o porque figura como jefe / correo KAM
// de algún móvil de la hoja. "Mis móviles" y el contador siguen usando solo los
// móviles propios (excesosEsMio_).
function excesosTieneAccesoTotal_(usuario, sh, col) {
  if (!usuario) return false;
  const rol = normalize_(usuario.rol);
  if (excesosEsRevisorGeneral_(rol) || rol.indexOf('jefe') >= 0) return true;
  return excesosEsJefeDeAlgunMovil_(usuario, sh, col);
}

function excesosEsJefeDeAlgunMovil_(usuario, sh, col) {
  const email = normalize_(usuario.email);
  const nombre = normalize_(usuario.nombre);
  const n = sh.getLastRow() - EXCESOS_FILA_ENC;
  if (n <= 0) return false;
  return ['correoKam', 'jefe'].some(function(k) {
    const buscado = k === 'correoKam' ? email : nombre;
    if (!col[k] || !buscado) return false;
    return sh.getRange(EXCESOS_FILA_ENC + 1, col[k], n, 1).getDisplayValues()
      .some(function(r) { return normalize_(r[0]) === buscado; });
  });
}

// ¿Es un móvil a cargo de este usuario? (filtro "Mis móviles" y contador)
function excesosEsMio_(usuario, jefe, correoKam) {
  if (!usuario) return false;
  const email = normalize_(usuario.email);
  if (email && email === normalize_(correoKam)) return true;
  const nombre = normalize_(usuario.nombre);
  return !!nombre && nombre === normalize_(jefe);
}

// Pop-up de alertas: "es mío" para gerencia / prevención o el jefe del móvil
// (se usa para el filtro "Solo mis móviles" y la etiqueta TU MÓVIL).
function excesosPuedeDecidir_(usuario, jefe, correoKam) {
  if (!usuario) return false;
  const rol = normalize_(usuario.rol);
  if (excesosEsRevisorGeneral_(rol)) return true;
  const email = normalize_(usuario.email);
  if (email && email === normalize_(correoKam)) return true;
  const nombre = normalize_(usuario.nombre);
  return !!nombre && nombre === normalize_(jefe);
}

function excesosFecha_(v) {
  if (v instanceof Date && !isNaN(v)) {
    return Utilities.formatDate(v, 'America/Santiago', "yyyy-MM-dd'T'HH:mm:ss");
  }
  const s = String(v || '').trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (!m) return '';
  return m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0') + 'T' +
    (m[4] || '0').padStart(2, '0') + ':' + (m[5] || '00') + ':' + (m[6] || '00');
}

function excesosNum_(v) {
  if (v === '' || v == null) return null;
  const n = Number(String(v).replace(',', '.'));
  return isNaN(n) ? null : n;
}

// Patentes de reemplazo. Las fórmulas de "Excesos de velocidad" solo buscan la
// patente titular (Flota col. J), así que un auto de reemplazo queda "Sin
// asignación". Acá se arma patente → oficina para completarlo, desde:
//   1. "Inicio de Ruta": cada inicio trae la patente con que salió el móvil;
//      si no es la titular de esa oficina, es un reemplazo ese día. Se guarda
//      por patente+día (el exceso se asigna a la oficina que lo usó ese día)
//      y por patente sola (el uso más reciente, para días sin inicio).
//   2. La columna "Reemplazo" de Flota, si existe (asignación manual; pisa a
//      la patente sola, no a la del día).
const REEMPLAZOS_DIAS_INICIOS = 120;

function excesosPatenteNorm_(p) {
  return String(p || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function excesosVacio_(s) {
  const n = normalize_(s);
  return !n || n === 'sin asignacion';
}

// Oficina a la que corresponde una patente de reemplazo en una fecha
// (yyyy-MM-dd; vacía = la más reciente).
function excesosBuscarReemplazo_(mapa, patente, fechaISO) {
  const p = excesosPatenteNorm_(patente);
  if (!p) return null;
  return (fechaISO && mapa[p + '|' + String(fechaISO).slice(0, 10)]) || mapa[p] || null;
}

function excesosMapaReemplazos_(ss) {
  const mapa = {};
  ss = ss || SpreadsheetApp.openById(SHEETS.unificador);
  const sh = ss.getSheetByName('Flota');
  if (!sh || sh.getLastRow() < 2) return mapa;
  const valores = sh.getDataRange().getDisplayValues();
  const enc = valores[0].map(function(h) { return normalize_(h); });
  function c(nombre) { return enc.indexOf(normalize_(nombre)); } // primera coincidencia
  const iCli = c('Cliente'), iMov = c('Móvil'), iCond = c('Conductor'),
        iKam = c('KAM'), iCorreo = c('Correo KAM'), iRee = c('Reemplazo');
  const iPat = c('Patente') >= 0 ? c('Patente') : 9; // columna J si no hay encabezado

  const titulares = {};
  const oficinas = {};
  for (let r = 1; r < valores.length; r++) {
    const row = valores[r];
    const cliente = iCli >= 0 ? String(row[iCli]).trim() : '';
    const movil = iMov >= 0 ? String(row[iMov]).trim() : '';
    if (!cliente || !movil) continue;
    const info = {
      cliente: cliente,
      movil: (cliente + ' ' + movil).trim(),
      conductor: iCond >= 0 ? String(row[iCond]).trim() : '',
      jefe: iKam >= 0 ? String(row[iKam]).trim() : '',
      correoKam: iCorreo >= 0 ? String(row[iCorreo]).trim() : ''
    };
    const titular = excesosPatenteNorm_(row[iPat]);
    if (titular) titulares[titular] = true;
    oficinas[claveFlota_(cliente, movil)] = info;
  }

  reemplazosDesdeInicios_(ss, titulares, oficinas).forEach(function(u) {
    const info = Object.assign({}, u.oficina, { conductor: u.conductor || u.oficina.conductor });
    mapa[u.patente + '|' + u.fechaISO] = info;
    mapa[u.patente] = info; // vienen en orden cronológico: queda el uso más reciente
  });

  if (iRee >= 0) {
    for (let r = 1; r < valores.length; r++) {
      const pat = excesosPatenteNorm_(valores[r][iRee]);
      const info = oficinas[claveFlota_(String(valores[r][iCli] || '').trim(), String(valores[r][iMov] || '').trim())];
      if (pat && info) mapa[pat] = info;
    }
  }
  return mapa;
}

// Usos de patentes que no son titulares, según "Inicio de Ruta" (últimos
// REEMPLAZOS_DIAS_INICIOS días), en orden cronológico:
// [{ patente, fechaISO, conductor, oficina }].
function reemplazosDesdeInicios_(ss, titulares, oficinas) {
  const sh = ss.getSheetByName('Inicio de Ruta');
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getDataRange().getDisplayValues();
  const enc = vals[0].map(function(h) { return normalize_(h); });
  const iFecha = enc.indexOf('fecha'), iCli = enc.indexOf('cliente'), iMov = enc.indexOf('movil'),
        iPat = enc.indexOf('patente'), iCond = enc.indexOf('nombre conductor');
  if (iFecha < 0 || iCli < 0 || iMov < 0 || iPat < 0) return [];
  const desde = formatDateISO(new Date(Date.now() - REEMPLAZOS_DIAS_INICIOS * 86400000));
  const claves = Object.keys(oficinas);
  // El cliente del inicio puede venir abreviado ("Los Pelambres" por "Minera
  // Los Pelambres"): si no calza exacto, mismo móvil y un cliente contiene al otro.
  function oficinaDe_(cliente, movil) {
    const exacta = oficinas[claveFlota_(cliente, movil)];
    if (exacta) return exacta;
    const c = normalize_(cliente), m = normalize_(movil);
    if (!c || !m) return null;
    const k = claves.filter(function(k) {
      const p = k.split('|');
      return p[1] === m && (p[0].indexOf(c) >= 0 || c.indexOf(p[0]) >= 0);
    });
    return k.length === 1 ? oficinas[k[0]] : null;
  }
  const usos = [];
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const patente = excesosPatenteNorm_(String(row[iPat]).replace(/\botro\b/ig, ''));
    if (!patente || titulares[patente]) continue;
    const oficina = oficinaDe_(String(row[iCli]).trim(), String(row[iMov]).trim());
    const fecha = parseFlexibleDate(row[iFecha]);
    if (!oficina || !fecha || isNaN(fecha.getTime())) continue;
    const fechaISO = formatDateISO(fecha);
    if (fechaISO < desde) continue;
    const conductor = iCond >= 0 ? String(row[iCond]).trim() : '';
    usos.push({ patente: patente, fechaISO: fechaISO, conductor: normalize_(conductor) === 'otro' ? '' : conductor, oficina: oficina });
  }
  usos.sort(function(a, b) { return a.fechaISO < b.fechaISO ? -1 : a.fechaISO > b.fechaISO ? 1 : 0; });
  return usos;
}

// "Control de registro" recalculado igual que la fórmula de la hoja, para un
// exceso que la hoja marcó "Revisar asignación en Flota" pero que sí tiene
// oficina por reemplazo.
function excesosControlReemplazo_(control, decision, motivo) {
  if (control !== 'Revisar asignación en Flota') return control;
  if (!decision || decision === 'Pendiente' || decision === 'En revisión') return 'Pendiente de revisión';
  if (!motivo) return 'Falta motivo / descargo';
  return 'Revisión documentada';
}

function getExcesosVelocidad(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };

  const sh = excesosHoja_();
  const col = excesosColumnas_(sh);
  const accesoTotal = excesosTieneAccesoTotal_(usuario, sh, col);
  const ultimaFila = sh.getLastRow();
  const excesos = [];
  let reemplazos = null;

  if (ultimaFila > EXCESOS_FILA_ENC) {
    const rango = sh.getRange(EXCESOS_FILA_ENC + 1, 1, ultimaFila - EXCESOS_FILA_ENC, col._ultima);
    const valores = rango.getValues();
    const textos = rango.getDisplayValues();
    valores.forEach(function(row, i) {
      const id = String(row[col.id - 1] || '').trim();
      if (!id) return;
      function v(k) { return col[k] ? row[col[k] - 1] : ''; }
      function t(k) { return col[k] ? String(textos[i][col[k] - 1] || '').trim() : ''; }
      let jefe = t('jefe'), correoKam = t('correoKam');
      let movil = t('movil'), cliente = t('cliente'), condVig = t('condVig'), control = t('control');
      // Patente sin asignación: ¿es el auto de reemplazo de alguna oficina?
      if (excesosVacio_(jefe) && excesosVacio_(movil)) {
        if (!reemplazos) reemplazos = excesosMapaReemplazos_();
        const r = excesosBuscarReemplazo_(reemplazos, t('patente'), excesosFecha_(v('fecha')));
        if (r) {
          jefe = r.jefe; movil = r.movil; cliente = r.cliente;
          if (excesosVacio_(correoKam)) correoKam = r.correoKam;
          if (excesosVacio_(condVig)) condVig = r.conductor;
          control = excesosControlReemplazo_(control, t('decision'), t('motivo'));
        }
      }
      const evidencia = t('evidencia');
      excesos.push({
        fila: EXCESOS_FILA_ENC + 1 + i,
        id: id,
        fecha: excesosFecha_(v('fecha')),
        patente: t('patente'),
        decision: t('decision') || 'Pendiente',
        jefe: jefe, correoKam: correoKam,
        movil: movil, cliente: cliente, control: control,
        conductor: t('condInicio') && t('condInicio') !== 'Sin inicio de ruta' ? t('condInicio') : (t('condGps') || condVig),
        condGps: t('condGps'), condVig: condVig, condInicio: t('condInicio'),
        titular: t('titular'),
        validadosCond: excesosNum_(v('validadosCond')),
        vel: excesosNum_(v('vel')), lim: excesosNum_(v('lim')), exc: excesosNum_(v('exc')),
        velMax: excesosNum_(v('velMax')), duracion: t('duracion'),
        ubic: t('ubic'), coord: parseLatLng(t('coord')),
        tipo: t('tipo'), senal: t('senal'), limSenal: excesosNum_(v('limSenal')),
        viaOsm: t('viaOsm'), limOsm: excesosNum_(v('limOsm')), nombreViaOsm: t('nombreViaOsm'),
        coincide: t('coincide'),
        iaVeredicto: t('iaVeredicto'), iaJust: t('iaJust'),
        evidencia: evidencia.length > 600 ? evidencia.slice(0, 600) + '…' : evidencia,
        motivo: t('motivo'),
        revisadoPor: t('revisadoPor'), fechaRevision: t('fechaRevision'),
        medida: t('medida'),
        satGps: excesosNum_(v('satGps')), calidadGps: t('calidadGps'), durOrvis: t('durOrvis'),
        esMio: excesosEsMio_(usuario, jefe, correoKam),
        puedeDecidir: accesoTotal || excesosEsMio_(usuario, jefe, correoKam)
      });
    });
  }

  // Motivos sugeridos = la lista desplegable que ya tiene la columna en la hoja.
  let motivos = [];
  try {
    const dv = sh.getRange(EXCESOS_FILA_ENC + 1, col.motivo).getDataValidation();
    if (dv && dv.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      motivos = dv.getCriteriaValues()[0].map(String).filter(Boolean);
    }
  } catch (e) { /* sin lista: el usuario escribe el motivo */ }

  const rol = normalize_(usuario.rol);
  return {
    excesos: excesos,
    motivos: motivos,
    medidas: EXCESOS_MEDIDAS,
    verificados: leerLimitesVerificados_(),
    usuario: {
      nombre: usuario.nombre, email: usuario.email, rol: usuario.rol,
      esGerente: excesosEsRevisorGeneral_(rol)
    },
    lastUpdated: new Date().toISOString()
  };
}

function decidirExcesoVelocidad(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };

  const id = String((params && params.id) || '').trim();
  const decision = String((params && params.decision) || '').trim();
  const motivo = String((params && params.motivo) || '').trim().slice(0, 500);
  if (!id) return { error: 'Falta el ID del evento' };
  if (EXCESOS_DECISIONES.indexOf(decision) < 0) return { error: 'Decisión no válida' };
  if (decision === 'Desestimado' && !motivo) return { error: 'Para desestimar hay que indicar el motivo' };
  // Al validar es obligatorio indicar la medida tomada con el conductor.
  const medida = decision === 'Validado' ? String((params && params.medida) || '').trim() : '';
  if (decision === 'Validado' && EXCESOS_MEDIDAS.indexOf(medida) < 0) return { error: 'Para validar hay que indicar la medida tomada' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: 'La hoja está ocupada, intenta de nuevo en unos segundos' };
  try {
    const sh = excesosHoja_();
    const col = excesosColumnas_(sh);

    // Ubicar la fila por ID (la sugerida primero; si se movió, buscar).
    let fila = parseInt((params && params.fila) || '0', 10);
    if (!(fila > EXCESOS_FILA_ENC && String(sh.getRange(fila, col.id).getValue()).trim() === id)) {
      const n = sh.getLastRow() - EXCESOS_FILA_ENC;
      const ids = n > 0 ? sh.getRange(EXCESOS_FILA_ENC + 1, col.id, n, 1).getValues() : [];
      const i = ids.findIndex(function(r) { return String(r[0]).trim() === id; });
      if (i < 0) return { error: 'No se encontró el exceso ' + id + ' en la hoja' };
      fila = EXCESOS_FILA_ENC + 1 + i;
    }

    let jefe = col.jefe ? sh.getRange(fila, col.jefe).getDisplayValue() : '';
    let correoKam = col.correoKam ? sh.getRange(fila, col.correoKam).getDisplayValue() : '';
    const movilHoja = col.movil ? sh.getRange(fila, col.movil).getDisplayValue() : '';
    let reemplazo = null;
    if (excesosVacio_(jefe) && excesosVacio_(movilHoja) && col.patente) {
      reemplazo = excesosBuscarReemplazo_(excesosMapaReemplazos_(),
        sh.getRange(fila, col.patente).getDisplayValue(),
        col.fecha ? excesosFecha_(sh.getRange(fila, col.fecha).getValue()) : '');
      if (reemplazo) {
        jefe = reemplazo.jefe;
        if (excesosVacio_(correoKam)) correoKam = reemplazo.correoKam;
      }
    }
    if (!excesosEsMio_(usuario, jefe, correoKam) && !excesosTieneAccesoTotal_(usuario, sh, col)) {
      return { error: 'Solo los jefes de operaciones, gerencia o prevención de riesgos pueden decidir este exceso' };
    }

    excesosAsegurarColsRevision_(sh, col);
    const ahora = new Date();
    const quien = usuario.nombre || usuario.email || '';
    sh.getRange(fila, col.decision).setValue(decision);
    // Volver a "Pendiente" deshace la revisión: se borra el motivo para que
    // "Control de registro" no la cuente como documentada.
    sh.getRange(fila, col.motivo).setValue(decision === 'Pendiente' ? '' : motivo);
    sh.getRange(fila, col.revisadoPor).setValue(quien);
    sh.getRange(fila, col.fechaRevision).setNumberFormat('dd/MM/yyyy HH:mm').setValue(ahora);
    // La medida solo aplica a los validados: cualquier otra decisión la borra.
    sh.getRange(fila, col.medida).setValue(medida);
    SpreadsheetApp.flush();

    return {
      ok: true, id: id, fila: fila, decision: decision,
      motivo: decision === 'Pendiente' ? '' : motivo,
      medida: medida,
      revisadoPor: quien,
      fechaRevision: Utilities.formatDate(ahora, 'America/Santiago', 'dd/MM/yyyy HH:mm'),
      control: (function() {
        const c = col.control ? sh.getRange(fila, col.control).getDisplayValue() : '';
        return reemplazo ? excesosControlReemplazo_(c, decision, decision === 'Pendiente' ? '' : motivo) : c;
      })()
    };
  } finally {
    lock.releaseLock();
  }
}

// ----------------------------------------------------------------------------
// ALERTA DE EXCESOS NUEVOS — pop-up con sonido en el dashboard
// ----------------------------------------------------------------------------
// El dashboard consulta esto cada ~30 s (source=excesos_nuevos) y abre un
// pop-up cuando aparece un ID de evento que todavía no había visto. Para que
// sea liviano no se lee la hoja entera como en getExcesosVelocidad: se leen
// solo las columnas ID y fecha, se eligen los EXCESOS_ALERTA_MAX más recientes
// y se leen completas solo esas filas. El resultado se comparte entre todos los
// usuarios por EXCESOS_ALERTA_CACHE_SEG segundos (CacheService), así que con
// muchos dashboards abiertos la hoja se lee como mucho una vez por ventana.
const EXCESOS_ALERTA_CACHE_SEG = 20;
const EXCESOS_ALERTA_MAX = 40;
const EXCESOS_ALERTA_BLOQUE_MAX = 1500; // filas: más que esto se lee fila por fila

function excesosRecientes_() {
  const sh = excesosHoja_();
  const col = excesosColumnas_(sh);
  const n = sh.getLastRow() - EXCESOS_FILA_ENC;
  if (n <= 0) return [];

  const ids = sh.getRange(EXCESOS_FILA_ENC + 1, col.id, n, 1).getDisplayValues();
  const fechas = col.fecha ? sh.getRange(EXCESOS_FILA_ENC + 1, col.fecha, n, 1).getValues() : null;
  const cand = [];
  for (let i = 0; i < n; i++) {
    if (!String(ids[i][0] || '').trim()) continue;
    cand.push({ i: i, f: fechas ? excesosFecha_(fechas[i][0]) : '' });
  }
  if (!cand.length) return [];
  // Más recientes primero; a igual fecha (o sin fecha), la fila de más abajo.
  cand.sort(function(a, b) { return (b.f || '').localeCompare(a.f || '') || (b.i - a.i); });
  const elegidas = cand.slice(0, EXCESOS_ALERTA_MAX).map(function(c) { return c.i; });

  // Leer las filas elegidas: en un solo bloque si están cerca (lo normal, la
  // hoja crece hacia abajo); si están muy dispersas, una por una.
  const min = Math.min.apply(null, elegidas), max = Math.max.apply(null, elegidas);
  const filas = {}; // índice → { v: valores, t: textos }
  if (max - min + 1 <= EXCESOS_ALERTA_BLOQUE_MAX) {
    const rango = sh.getRange(EXCESOS_FILA_ENC + 1 + min, 1, max - min + 1, col._ultima);
    const v = rango.getValues(), t = rango.getDisplayValues();
    elegidas.forEach(function(i) { filas[i] = { v: v[i - min], t: t[i - min] }; });
  } else {
    elegidas.forEach(function(i) {
      const r = sh.getRange(EXCESOS_FILA_ENC + 1 + i, 1, 1, col._ultima);
      filas[i] = { v: r.getValues()[0], t: r.getDisplayValues()[0] };
    });
  }

  let reemplazos = null;
  return elegidas.map(function(i) {
    const row = filas[i].v, txt = filas[i].t;
    function v(k) { return col[k] ? row[col[k] - 1] : ''; }
    function t(k) { return col[k] ? String(txt[col[k] - 1] || '').trim() : ''; }
    let jefe = t('jefe'), correoKam = t('correoKam'), movil = t('movil'), cliente = t('cliente'), condVig = t('condVig');
    if (excesosVacio_(jefe) && excesosVacio_(movil)) {
      if (!reemplazos) reemplazos = excesosMapaReemplazos_();
      const r = excesosBuscarReemplazo_(reemplazos, t('patente'), excesosFecha_(v('fecha')));
      if (r) {
        jefe = r.jefe; movil = r.movil; cliente = r.cliente;
        if (excesosVacio_(correoKam)) correoKam = r.correoKam;
        if (excesosVacio_(condVig)) condVig = r.conductor;
      }
    }
    return {
      id: String(txt[col.id - 1] || '').trim(),
      fila: EXCESOS_FILA_ENC + 1 + i,
      fecha: excesosFecha_(v('fecha')),
      patente: t('patente'),
      movil: excesosVacio_(movil) ? '' : movil,
      cliente: excesosVacio_(cliente) ? '' : cliente,
      jefe: excesosVacio_(jefe) ? '' : jefe,
      correoKam: correoKam,
      conductor: t('condInicio') && t('condInicio') !== 'Sin inicio de ruta' ? t('condInicio') : (t('condGps') || condVig),
      vel: excesosNum_(v('vel')), lim: excesosNum_(v('lim')), exc: excesosNum_(v('exc')),
      velMax: excesosNum_(v('velMax')), duracion: t('duracion'),
      ubic: t('ubic'), tipo: t('tipo'),
      decision: t('decision') || 'Pendiente'
    };
  });
}

// ── Cola de alertas MLP en tiempo real ──
// En Minera Los Pelambres se circula 10 km/h bajo el límite de la geocerca
// (zona 50 → máximo 40) y no se admite ningún exceso: ver mlpMaxOperacion_.
// Las alertas MLP no esperan a la hoja "Excesos de velocidad": se agregan a
// esta cola (CacheService, sin leer la planilla) en el mismo momento en que
// llegan al doPost:
//   · alerta de Orvis por geocerca (recibirAlertaOrvisMLP_), y
//   · posición GPS AVL (recibirPosicionesGPS_ → exalMlpEvaluarPuntos_), medida
//     contra la geocerca más restrictiva que la contiene:
//       - PRE-ALERTA: desde MLP_PREALERTA_KMH bajo el máximo (zona 50 → 37 a 40),
//         para avisar antes de que se pase;
//       - EXCESO: sobre el máximo (zona 50 → más de 40). Puntos seguidos
//         (≤ MLP_CORTE_EVENTO_SEG) = un solo evento, con el mismo ID que usa
//         getExcesosMLP.
const EXAL_MLP_COLA_KEY = 'exal_mlp_cola_v1';
const EXAL_MLP_ESTADO_KEY = 'exal_mlp_estado_v1';
const EXAL_MLP_COLA_MAX = 40;
const EXAL_MLP_TTL_SEG = 21600; // 6 h (máximo de CacheService)

function exalMlpLeer_(key, def) {
  try { return JSON.parse(CacheService.getScriptCache().get(key) || 'null') || def; } catch (e) { return def; }
}

function exalMlpCola_() { return exalMlpLeer_(EXAL_MLP_COLA_KEY, []); }

// Llamar con el ScriptLock tomado (los dos receptores ya lo tienen).
function exalMlpEmpujar_(alertas) {
  if (!alertas || !alertas.length) return;
  let cola = exalMlpCola_();
  alertas.forEach(function(a) {
    const i = cola.findIndex(function(c) { return c.id === a.id; });
    if (i >= 0) cola[i] = a; else cola.push(a);
  });
  cola.sort(function(a, b) { return (b.fecha || '').localeCompare(a.fecha || ''); });
  cola = cola.slice(0, EXAL_MLP_COLA_MAX);
  CacheService.getScriptCache().put(EXAL_MLP_COLA_KEY, JSON.stringify(cola), EXAL_MLP_TTL_SEG);
}

// patente normalizada → { movil, conductor } de los móviles de MLP.
function exalMlpInfoPatentes_() {
  return getCached('mlp_info_patentes', function() {
    const set = mlpPatentes_(), m = {};
    Object.keys(set).forEach(function(p) {
      const s = set[p];
      m[p] = { movil: String(s.movil || '').trim(), conductor: String(s.conductor || '').trim() };
    });
    return m;
  }, 600) || {};
}

function exalMlpItem_(o, info) {
  const i = (info || {})[o.pat] || {};
  const vel = o.vel, lim = o.lim;
  const maxOp = mlpMaxOperacion_(lim);
  return {
    id: o.id, fecha: mlpFmt_(o.fecha), patente: o.pat,
    movil: i.movil ? 'MLP ' + i.movil : '', cliente: 'Minera Los Pelambres',
    jefe: '', conductor: o.conductor || i.conductor || '',
    vel: vel, lim: lim, maxOp: maxOp,
    exc: vel != null && maxOp != null ? Math.round((vel - maxOp) * 10) / 10 : null,
    velMax: o.velMax != null ? o.velMax : vel, duracion: o.duracion || '',
    ubic: o.lugar || '', tipo: 'MLP', decision: 'Pendiente',
    mlp: true, nivel: o.nivel || 'exceso', fuente: o.fuente
  };
}

// filas = las que recibirPosicionesGPS_ acaba de guardar:
// [fecha (Date), patente, conductor, lat, lng, velocidad].
// Estado por patente (CacheService, entre lotes): el "acercamiento" en curso
// dentro de una geocerca, con su pre-alerta y su exceso abiertos.
function exalMlpEvaluarPuntos_(filas) {
  const pts = filas.filter(function(r) { return r[0] instanceof Date && typeof r[5] === 'number'; })
    .map(function(r) { return { f: r[0], pat: excesosPatenteNorm_(r[1]), cond: r[2], lat: r[3], lng: r[4], vel: r[5] }; })
    .sort(function(a, b) { return a.pat < b.pat ? -1 : a.pat > b.pat ? 1 : a.f - b.f; });
  if (!pts.length) return;
  const geocercas = getCached('mlp_geocercas', leerGeocercasMLP_, 600) || [];
  if (!geocercas.length) return;

  const estado = exalMlpLeer_(EXAL_MLP_ESTADO_KEY, {});
  const porId = {};
  let info = null;
  function emitir(id, nivel, ev, p, g) {
    if (!info) info = exalMlpInfoPatentes_();
    const seg = Math.round((ev.fin - ev.ini) / 1000);
    porId[id] = exalMlpItem_({
      id: id, nivel: nivel, fecha: new Date(ev.ini), pat: p.pat, conductor: p.cond,
      vel: ev.velMax, lim: g.lim, velMax: ev.velMax,
      duracion: seg ? seg + ' s' : '', fuente: 'GPS',
      lugar: g.nombre + (g.sector ? ' · ' + g.sector : '')
    }, info);
  }
  pts.forEach(function(p) {
    let g = null;
    for (let i = 0; i < geocercas.length; i++) {
      const c = geocercas[i], b = c.bbox;
      if (p.lat < b[0] || p.lat > b[2] || p.lng < b[1] || p.lng > b[3]) continue;
      const ok = c.tipo === 'Tramo' ? mlpDistTramo_(p.lat, p.lng, c.pts) <= c.ancho / 2 : mlpEnPoligono_(p.lat, p.lng, c.pts);
      if (ok && (!g || c.lim < g.lim)) g = c;
    }
    const maxOp = g ? mlpMaxOperacion_(g.lim) : null;
    if (!g || p.vel < maxOp - MLP_PREALERTA_KMH) { delete estado[p.pat]; return; } // lejos del máximo
    const t = p.f.getTime();
    let st = estado[p.pat];
    if (!st || st.gid !== g.id || t < st.fin - 1000 || (t - st.fin) / 1000 > MLP_CORTE_EVENTO_SEG) {
      st = { gid: g.id, fin: t, pre: null, exc: null, excAbierto: false };
    }
    st.fin = Math.max(st.fin, t);
    if (p.vel > maxOp + MLP_TOLERANCIA_KMH) {
      if (!st.exc || !st.excAbierto) st.exc = { ini: t, fin: t, velMax: p.vel };
      st.exc.fin = Math.max(st.exc.fin, t);
      st.exc.velMax = Math.max(st.exc.velMax, p.vel);
      st.excAbierto = true;
      emitir('MLP-' + p.pat + '-' + st.exc.ini, 'exceso', st.exc, p, g);
    } else {
      st.excAbierto = false;
      if (!st.exc) { // si ya se pasó en este acercamiento, ya sonó la alarma de exceso
        if (!st.pre) st.pre = { ini: t, fin: t, velMax: p.vel };
        st.pre.fin = Math.max(st.pre.fin, t);
        st.pre.velMax = Math.max(st.pre.velMax, p.vel);
        emitir('MLPPRE-' + p.pat + '-' + st.pre.ini, 'prealerta', st.pre, p, g);
      }
    }
    estado[p.pat] = st;
  });
  CacheService.getScriptCache().put(EXAL_MLP_ESTADO_KEY, JSON.stringify(estado), EXAL_MLP_TTL_SEG);
  exalMlpEmpujar_(Object.keys(porId).map(function(k) { return porId[k]; }));
}

function exalEsMlp_(x) {
  return /^MLP\s*\d+/i.test(x.ubic || '') || normalize_(x.cliente).indexOf('pelambres') >= 0;
}

// ── Satélites GPS de cada exceso (detección de "saltos") ──
// Un exceso medido con pocos satélites suele ser un salto del GPS: la posición
// brinca y el equipo calcula una velocidad que no existió. Cada 5 minutos se
// toman los excesos sin revisar, se piden a Orvis (API Wialon) los mensajes de
// esa patente alrededor de la hora del exceso y se anota en el Unificador:
//   · "Satélites GPS (mín.)": el menor número de satélites en el tramo.
//   · "Calidad GPS": "OK", "Posible salto: …" o por qué no se pudo revisar.
// Además, al abrir en el dashboard un exceso sin revisar, se revisa en el
// momento (revisarGpsExceso). El token (solo lectura) va en Propiedades del
// script → ORVIS_TOKEN.
const ORVIS_API = 'https://hst-api.wialon.us/wialon/ajax.html';
const EXCESOS_SAT_MIN = 6;          // menos satélites que esto = posible salto
const EXCESOS_SALTO_KMH = 150;      // velocidad entre dos puntos seguidos que delata un salto
const EXCESOS_SAT_POR_VUELTA = 80;  // filas como máximo por ejecución
const EXCESOS_SAT_ESPERA_MIN = 3;   // no revisar excesos más nuevos (los mensajes aún llegan)
const EXCESOS_GPS_REGLA = 'mitad-puntos-v1'; // cambiarlo fuerza una nueva revisión de todas las filas
const EXCESOS_SAT_REINTENTO_H = 6;  // sin mensajes antes de esto: se reintenta en la próxima vuelta

function orvisLlamar_(svc, params, sid) {
  let payload = 'params=' + encodeURIComponent(JSON.stringify(params || {}));
  if (sid) payload += '&sid=' + encodeURIComponent(sid);
  const resp = UrlFetchApp.fetch(ORVIS_API + '?svc=' + svc, {
    method: 'post', payload: payload, muteHttpExceptions: true,
    contentType: 'application/x-www-form-urlencoded'
  });
  const r = JSON.parse(resp.getContentText() || '{}');
  if (r && typeof r === 'object' && !Array.isArray(r) && r.error) {
    throw new Error('Orvis ' + svc + ': error ' + r.error + (r.reason ? ' (' + r.reason + ')' : ''));
  }
  return r;
}

function orvisSesion_() {
  const token = PropertiesService.getScriptProperties().getProperty('ORVIS_TOKEN');
  if (!token) throw new Error('Falta el token de Orvis: agrégalo en Configuración del proyecto → Propiedades del script → ORVIS_TOKEN');
  return orvisLlamar_('token/login', { token: token.trim() }).eid;
}

// patente normalizada (sin guion) → id de unidad en Orvis, según el nombre de
// la unidad ("5 Habitat Móvil Talca LGYG-47"). Se guarda 6 h en caché.
function orvisMapaUnidades_(sid) {
  const cache = CacheService.getScriptCache();
  const enCache = cache.get('orvis_unidades');
  if (enCache) return JSON.parse(enCache);
  const r = orvisLlamar_('core/search_items', {
    spec: { itemsType: 'avl_unit', propName: 'sys_name', propValueMask: '*', sortType: 'sys_name' },
    force: 1, flags: 1, from: 0, to: 0
  }, sid);
  const mapa = {};
  (r.items || []).forEach(function(u) {
    const m = String(u.nm || '').toUpperCase().match(/\b([A-Z]{4}-?\d{2}|[A-Z]{2}-?\d{4})\b/);
    if (m) mapa[excesosPatenteNorm_(m[1])] = u.id;
  });
  try { cache.put('orvis_unidades', JSON.stringify(mapa), 21600); } catch (e) {}
  return mapa;
}

// "00:01:23", "1:23", "2 min 5 s", "45 s"… → segundos (null si no se entiende).
function excesosDuracionSeg_(txt) {
  const s = String(txt || '').trim().toLowerCase();
  if (!s) return null;
  let m = s.match(/^(\d+):(\d{2})(?::(\d{2}))?$/);
  if (m) return m[3] != null ? (+m[1]) * 3600 + (+m[2]) * 60 + (+m[3]) : (+m[1]) * 60 + (+m[2]);
  let seg = 0, hubo = false;
  [[/(\d+)\s*h/, 3600], [/(\d+)\s*m/, 60], [/(\d+)\s*s/, 1]].forEach(function(p) {
    const x = s.match(p[0]);
    if (x) { seg += (+x[1]) * p[1]; hubo = true; }
  });
  return hubo ? seg : null;
}

function excesosDistKm_(a, b) {
  const R = 6371, rad = Math.PI / 180;
  const dLat = (b.y - a.y) * rad, dLon = (b.x - a.x) * rad;
  const h = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(a.y * rad) * Math.cos(b.y * rad) * Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return 2 * R * Math.asin(Math.sqrt(h));
}

// "2 min 40 s", "45 s".
function excesosSegTexto_(seg) {
  seg = Math.round(seg);
  const m = Math.floor(seg / 60), r = seg % 60;
  return m ? m + ' min' + (r ? ' ' + r + ' s' : '') : r + ' s';
}

// Mensajes de Orvis → { sats, calidad, dur }.
//   · sats: el menor número de satélites en el tramo del exceso.
//   · dur: cuánto rato y en cuántos puntos seguidos la velocidad estuvo sobre
//     el límite (los puntos más cercanos a la hora de la alerta).
//   · calidad: "Posible salto" si la mitad o más de los puntos del exceso
//     tuvo menos de 6 satélites (un punto aislado con mala señal dentro de un
//     exceso largo no basta), si hay un brinco de posición
//     o una velocidad que no calza con la distancia recorrida entre puntos.
//     Un exceso breve (un punto o < 30 s) NO basta por sí solo: hay equipos
//     que reportan una vez por minuto; solo se agrega como detalle.
function excesosAnalizarGps_(mensajes, t0, durSeg, lim) {
  const pts = (mensajes || []).filter(function(m) { return m && m.pos && m.pos.y && m.pos.x; })
    .map(function(m) { return { t: m.t, y: m.pos.y, x: m.pos.x, sc: m.pos.sc, s: m.pos.s }; })
    .sort(function(a, b) { return a.t - b.t; });
  if (!pts.length) return null;

  // Tramo sobre el límite: la racha de puntos seguidos sobre el límite más
  // cercana a la hora de la alerta.
  let racha = null;
  if (lim > 0) {
    const rachas = [];
    pts.forEach(function(p, k) {
      if (!(p.s > lim)) return;
      const ult = rachas[rachas.length - 1];
      if (ult && ult.fin === k - 1) ult.fin = k; else rachas.push({ ini: k, fin: k });
    });
    const dist = function(r) {
      const a = pts[r.ini].t, b = pts[r.fin].t;
      return t0 < a ? a - t0 : t0 > b ? t0 - b : 0;
    };
    rachas.forEach(function(r) { if (dist(r) <= 180 && (!racha || dist(r) < dist(racha))) racha = r; });
  }

  // Tramo a revisar: la racha (o, sin racha, la hora de la alerta) con un minuto de margen.
  const desde = (racha ? pts[racha.ini].t : t0) - 60;
  const hasta = (racha ? pts[racha.fin].t : t0 + Math.max(durSeg || 0, 60)) + 60;
  let tramo = pts.filter(function(p) { return p.t >= desde && p.t <= hasta; });
  if (!tramo.length) { // equipo que reporta poco: el punto más cercano a la hora del exceso
    tramo = [pts.reduce(function(a, b) { return Math.abs(b.t - t0) < Math.abs(a.t - t0) ? b : a; })];
  }
  const sats = tramo.map(function(p) { return p.sc; }).filter(function(n) { return typeof n === 'number'; });
  const satMin = sats.length ? Math.min.apply(null, sats) : null;

  // Brinco de posición y velocidad que no calza: también cuentan el punto
  // anterior y el siguiente al tramo.
  const i0 = Math.max(0, pts.indexOf(tramo[0]) - 1);
  const i1 = Math.min(pts.length - 1, pts.indexOf(tramo[tramo.length - 1]) + 1);
  let salto = 0;
  for (let k = i0; k < i1; k++) {
    const dt = pts[k + 1].t - pts[k].t;
    if (dt < 1) continue;
    const kmh = excesosDistKm_(pts[k], pts[k + 1]) / dt * 3600;
    if (kmh > salto) salto = kmh;
  }
  // Velocidad que no calza: el punto más rápido de la racha contra la distancia
  // en línea recta entre sus vecinos (que subestima el recorrido real en curvas,
  // por eso el margen amplio).
  let noCalza = null;
  if (racha) {
    let kMax = racha.ini;
    for (let k = racha.ini; k <= racha.fin; k++) if (pts[k].s > pts[kMax].s) kMax = k;
    const a = pts[Math.max(0, kMax - 1)], b = pts[Math.min(pts.length - 1, kMax + 1)];
    const dt = b.t - a.t;
    if (a !== b && dt >= 20 && dt <= 600) {
      const recorrido = excesosDistKm_(a, b) / dt * 3600;
      if (pts[kMax].s > recorrido * 1.5 + 25) noCalza = { equipo: pts[kMax].s, recorrido: Math.round(recorrido) };
    }
  }

  // Duración sobre el límite.
  let dur, breve = false;
  const velMax = Math.max.apply(null, tramo.map(function(p) { return p.s || 0; }));
  if (!(lim > 0)) dur = '—';
  else if (!racha) dur = 'Ningún punto sobre el límite (máx. ' + velMax + ' km/h en los mensajes)';
  else {
    const n = racha.fin - racha.ini + 1;
    const seg = pts[racha.fin].t - pts[racha.ini].t;
    breve = n === 1 || seg < 30;
    dur = n === 1 ? 'Un solo punto sobre el límite'
      : excesosSegTexto_(seg) + ' sobre el límite (' + n + ' puntos)';
  }

  // Mala señal: puntos del exceso (la racha sobre el límite; sin racha, el
  // tramo revisado) con menos satélites que el mínimo.
  const ptsExceso = racha ? pts.slice(racha.ini, racha.fin + 1) : tramo;
  const conSat = ptsExceso.filter(function(p) { return typeof p.sc === 'number'; });
  const malos = conSat.filter(function(p) { return p.sc < EXCESOS_SAT_MIN; });
  const malaSenal = malos.length > 0 && malos.length * 2 >= conSat.length;
  const detalleSat = malos.length + ' de ' + conSat.length + ' punto' + (conSat.length === 1 ? '' : 's') +
    ' con menos de ' + EXCESOS_SAT_MIN + ' satélites';

  const motivos = [];
  if (malaSenal) {
    const minMalo = Math.min.apply(null, malos.map(function(p) { return p.sc; }));
    motivos.push(conSat.length === 1 ? minMalo + ' satélite' + (minMalo === 1 ? '' : 's')
      : 'mala señal en ' + detalleSat.replace(' con menos de ' + EXCESOS_SAT_MIN + ' satélites', '') + ' (mín. ' + minMalo + ' satélites)');
  }
  if (salto > EXCESOS_SALTO_KMH) motivos.push('brinco de posición (≈' + Math.round(salto) + ' km/h entre dos puntos)');
  if (noCalza) motivos.push('velocidad que no calza con el recorrido (equipo ' + noCalza.equipo + ' km/h, recorrido ≈' + noCalza.recorrido + ' km/h)');
  if (motivos.length && breve) motivos.push('exceso breve (' + (dur.indexOf('Un solo') === 0 ? 'un solo punto' : dur.split(' sobre')[0]) + ')');
  return {
    sats: satMin == null ? '' : satMin,
    calidad: motivos.length ? 'Posible salto: ' + motivos.join(', ') : 'OK' + (malos.length ? ' · ' + detalleSat : ''),
    dur: dur
  };
}

// Revisa un exceso en Orvis. Devuelve { sats, calidad, dur } o null si Orvis aún
// no tiene mensajes en ese horario (puede llegar tarde).
function excesosConsultarGps_(sid, unidades, patente, t, durSeg, lim) {
  const idUnidad = unidades[excesosPatenteNorm_(patente)];
  if (!idUnidad) return { sats: '', calidad: 'Sin datos: patente no encontrada en Orvis', dur: '—' };
  const dur = durSeg || 60;
  // Ventana amplia para medir la duración completa del exceso.
  const r = orvisLlamar_('messages/load_interval', {
    itemId: idUnidad, timeFrom: Math.floor(t - 300), timeTo: Math.ceil(t + dur + 600),
    flags: 0, flagsMask: 0xFF00, loadCount: 0xFFFFFFFF
  }, sid);
  return excesosAnalizarGps_(r.messages, t, dur, lim);
}

function excesosEscribirGps_(sh, col, fila, res) {
  sh.getRange(fila, col.satGps).setValue(res.sats);
  sh.getRange(fila, col.calidadGps).setValue(res.calidad);
  sh.getRange(fila, col.durOrvis).setValue(res.dur);
}

function excesosEpoch_(iso) {
  return Utilities.parseDate(iso, 'America/Santiago', "yyyy-MM-dd'T'HH:mm:ss").getTime() / 1000;
}

// Ejecutado por el activador cada 5 minutos (instalarRevisionSatelitesExcesos).
// No usa el candado del script (lo usan las decisiones de los jefes): marca en
// caché que hay una vuelta en curso para no correr dos a la vez.
function revisarSatelitesExcesos() {
  const cache = CacheService.getScriptCache();
  if (cache.get('sat_excesos_corriendo')) return; // otra vuelta en curso
  cache.put('sat_excesos_corriendo', '1', 360);
  const t0 = Date.now();
  let sid = null, hechos = 0;
  try {
    const sh = excesosHoja_();
    let col = excesosColumnas_(sh);
    const n = sh.getLastRow() - EXCESOS_FILA_ENC;
    if (n <= 0 || !col.fecha || !col.patente) return;

    const leer = function(k) { return col[k] ? sh.getRange(EXCESOS_FILA_ENC + 1, col[k], n, 1).getValues() : null; };
    const leerTxt = function(k) { return col[k] ? sh.getRange(EXCESOS_FILA_ENC + 1, col[k], n, 1).getDisplayValues() : null; };
    const ids = leerTxt('id'), fechas = leer('fecha'), patentes = leerTxt('patente');
    const duraciones = leerTxt('duracion'), calidades = leerTxt('calidadGps');
    // Cambio de regla (2026-12-18, "mitad de los puntos"): se vacía una vez la
    // columna de duración para que todas las filas se vuelvan a revisar.
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('EXCESOS_GPS_REGLA') !== EXCESOS_GPS_REGLA && col.durOrvis) {
      sh.getRange(EXCESOS_FILA_ENC + 1, col.durOrvis, n, 1).clearContent();
      props.setProperty('EXCESOS_GPS_REGLA', EXCESOS_GPS_REGLA);
    }
    const durOrvis = leerTxt('durOrvis'), limites = leer('lim');

    const ahora = Date.now() / 1000;
    const pendientes = [];
    for (let i = 0; i < n; i++) {
      if (!String(ids[i][0] || '').trim()) continue;
      // Listo = tiene calidad y duración (las filas revisadas antes de medir la
      // duración se vuelven a revisar una vez).
      if (calidades && String(calidades[i][0] || '').trim() && durOrvis && String(durOrvis[i][0] || '').trim()) continue;
      const iso = excesosFecha_(fechas[i][0]);
      if (!iso) continue;
      const t = excesosEpoch_(iso);
      if (ahora - t < EXCESOS_SAT_ESPERA_MIN * 60) continue;
      pendientes.push({ i: i, t: t, patente: patentes[i][0], dur: duraciones ? excesosDuracionSeg_(duraciones[i][0]) : null,
        lim: limites ? excesosNum_(limites[i][0]) : null });
    }
    if (!pendientes.length) return;
    pendientes.sort(function(a, b) { return b.t - a.t; }); // más recientes primero

    col = excesosAsegurarColsRevision_(sh, col, ['satGps', 'calidadGps', 'durOrvis']);
    sid = orvisSesion_();
    const unidades = orvisMapaUnidades_(sid);

    for (let k = 0; k < pendientes.length && k < EXCESOS_SAT_POR_VUELTA; k++) {
      if (Date.now() - t0 > 4.5 * 60 * 1000) break; // margen bajo el límite de 6 min
      const p = pendientes[k];
      const fila = EXCESOS_FILA_ENC + 1 + p.i;
      let res = excesosConsultarGps_(sid, unidades, p.patente, p.t, p.dur, p.lim);
      if (!res) {
        if (ahora - p.t < EXCESOS_SAT_REINTENTO_H * 3600) continue; // puede llegar tarde (caja negra)
        res = { sats: '', calidad: 'Sin datos: Orvis no tiene mensajes GPS en ese horario', dur: '—' };
      }
      excesosEscribirGps_(sh, col, fila, res);
      hechos++;
    }
  } finally {
    if (sid) { try { orvisLlamar_('core/logout', {}, sid); } catch (e) {} }
    cache.remove('sat_excesos_corriendo');
    console.log('revisarSatelitesExcesos: ' + hechos + ' filas en ' + Math.round((Date.now() - t0) / 1000) + ' s');
  }
}

// Dashboard: al abrir un exceso que aún no tiene "Calidad GPS", se revisa en el
// momento. Si es muy reciente (los mensajes aún llegan) o Orvis todavía no tiene
// datos, responde pendiente y lo completa el activador en su próxima vuelta.
function revisarGpsExceso(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };
  const id = String((params && params.id) || '').trim();
  if (!id) return { error: 'Falta el ID del evento' };

  const sh = excesosHoja_();
  let col = excesosColumnas_(sh);
  let fila = parseInt((params && params.fila) || '0', 10);
  if (!(fila > EXCESOS_FILA_ENC && String(sh.getRange(fila, col.id).getValue()).trim() === id)) {
    const n = sh.getLastRow() - EXCESOS_FILA_ENC;
    const ids = n > 0 ? sh.getRange(EXCESOS_FILA_ENC + 1, col.id, n, 1).getValues() : [];
    const i = ids.findIndex(function(r) { return String(r[0]).trim() === id; });
    if (i < 0) return { error: 'No se encontró el exceso ' + id + ' en la hoja' };
    fila = EXCESOS_FILA_ENC + 1 + i;
  }
  function celda(k) { return col[k] ? sh.getRange(fila, col[k]).getDisplayValue() : ''; }
  if (celda('calidadGps') && celda('durOrvis')) {
    return { satGps: excesosNum_(celda('satGps')), calidadGps: celda('calidadGps'), durOrvis: celda('durOrvis') };
  }

  const iso = col.fecha ? excesosFecha_(sh.getRange(fila, col.fecha).getValue()) : '';
  if (!iso) return { pendiente: true, motivo: 'El exceso no tiene fecha y hora GPS' };
  const t = excesosEpoch_(iso);
  if (Date.now() / 1000 - t < EXCESOS_SAT_ESPERA_MIN * 60) {
    return { pendiente: true, motivo: 'Exceso muy reciente: Orvis todavía está recibiendo sus mensajes GPS' };
  }

  const sid = orvisSesion_();
  try {
    const res = excesosConsultarGps_(sid, orvisMapaUnidades_(sid), celda('patente'), t,
      excesosDuracionSeg_(celda('duracion')), excesosNum_(celda('lim')));
    if (!res) return { pendiente: true, motivo: 'Orvis aún no tiene mensajes GPS de ese horario' };
    if (!col.satGps || !col.calidadGps || !col.durOrvis) col = excesosAsegurarColsRevision_(sh, col, ['satGps', 'calidadGps', 'durOrvis']);
    excesosEscribirGps_(sh, col, fila, res);
    return { satGps: res.sats === '' ? null : res.sats, calidadGps: res.calidad, durOrvis: res.dur };
  } finally {
    try { orvisLlamar_('core/logout', {}, sid); } catch (e) {}
  }
}

// Ejecutar UNA vez desde el editor para dejar la revisión automática cada 5 min.
function instalarRevisionSatelitesExcesos() {
  ScriptApp.getProjectTriggers().forEach(function(tr) {
    if (tr.getHandlerFunction() === 'revisarSatelitesExcesos') ScriptApp.deleteTrigger(tr);
  });
  ScriptApp.newTrigger('revisarSatelitesExcesos').timeBased().everyMinutes(5).create();
  Logger.log('Activador instalado: revisarSatelitesExcesos cada 5 minutos.');
}

// Prueba desde el editor: confirma que el token sirve y cuántas patentes reconoce.
function probarConexionOrvis() {
  const sid = orvisSesion_();
  try {
    CacheService.getScriptCache().remove('orvis_unidades');
    const mapa = orvisMapaUnidades_(sid);
    const pats = Object.keys(mapa);
    Logger.log('Token OK. Unidades con patente reconocida: ' + pats.length + ' (ej.: ' + pats.slice(0, 5).join(', ') + ')');
  } finally {
    try { orvisLlamar_('core/logout', {}, sid); } catch (e) {}
  }
}

function getExcesosNuevos(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };
  const generales = (getCached('excesos_recientes', excesosRecientes_, EXCESOS_ALERTA_CACHE_SEG) || [])
    .map(function(x) {
      const o = Object.assign({}, x, { mlp: exalEsMlp_(x) });
      const m = String(x.ubic || '').match(/^MLP\s*(\d+)/i);
      if (m) { // fila de alerta MLP en la hoja: medir contra el máximo de operación
        o.lim = Number(m[1]);
        o.maxOp = mlpMaxOperacion_(o.lim);
        if (o.vel != null) o.exc = Math.round((o.vel - o.maxOp) * 10) / 10;
      }
      return o;
    });
  let mlp = [];
  try { mlp = exalMlpCola_(); } catch (e) { mlp = []; }
  const lista = mlp.concat(generales);
  return {
    excesos: lista.map(function(x) {
      const o = Object.assign({}, x, { puedeDecidir: excesosPuedeDecidir_(usuario, x.jefe, x.correoKam) });
      delete o.correoKam;
      return o;
    }),
    esGerente: excesosEsRevisorGeneral_(normalize_(usuario.rol)),
    serverTime: new Date().toISOString()
  };
}

// ----------------------------------------------------------------------------
// LÍMITES VERIFICADOS — lo que cada jefe confirma mirando Street View
// ----------------------------------------------------------------------------
// Pestaña nueva en el Unificador (se crea sola la primera vez). Cada fila es
// un punto donde alguien miró la señalética: sirve para contrastar el límite
// que usó Orvis y para que los excesos futuros en el mismo tramo muestren lo
// ya verificado. Además se copia a las columnas "Señalética (≈350 m antes)" y
// "Límite real según señalética (km/h)" del exceso revisado.
const LIMITES_TAB = 'Límites verificados';
const LIMITES_ENC = ['Fecha verificación', 'Latitud', 'Longitud', 'Ubicación', 'Resultado',
  'Límite real (km/h)', 'Límite Orvis (km/h)', 'Límite OSM (km/h)', 'ID evento', 'Patente',
  'Verificado por', 'Comentario'];
const LIMITES_RESULTADOS = ['Letrero', 'Sin señalética', 'No se ve'];

function hojaLimitesVerificados_(crear) {
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  let sh = ss.getSheetByName(LIMITES_TAB);
  if (!sh && crear) {
    sh = ss.insertSheet(LIMITES_TAB);
    sh.getRange(1, 1, 1, LIMITES_ENC.length).setValues([LIMITES_ENC]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function leerLimitesVerificados_() {
  const sh = hojaLimitesVerificados_(false);
  if (!sh || sh.getLastRow() < 2) return [];
  const filas = sh.getRange(2, 1, sh.getLastRow() - 1, LIMITES_ENC.length).getValues();
  return filas.map(function(r) {
    const lat = excesosNum_(r[1]), lng = excesosNum_(r[2]);
    if (lat == null || lng == null) return null;
    return {
      fecha: r[0] instanceof Date ? Utilities.formatDate(r[0], 'America/Santiago', 'dd/MM/yyyy HH:mm') : String(r[0] || ''),
      lat: lat, lng: lng, ubic: String(r[3] || ''), resultado: String(r[4] || ''),
      limite: excesosNum_(r[5]), limOrvis: excesosNum_(r[6]), limOsm: excesosNum_(r[7]),
      id: String(r[8] || ''), patente: String(r[9] || ''), por: String(r[10] || ''), comentario: String(r[11] || '')
    };
  }).filter(Boolean);
}

function verificarLimiteExceso(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };

  const id = String((params && params.id) || '').trim();
  const resultado = String((params && params.resultado) || '').trim();
  const limite = resultado === 'Letrero' ? excesosNum_(params && params.limite) : null;
  const comentario = String((params && params.comentario) || '').trim().slice(0, 500);
  if (!id) return { error: 'Falta el ID del evento' };
  if (LIMITES_RESULTADOS.indexOf(resultado) < 0) return { error: 'Resultado no válido' };
  if (resultado === 'Letrero' && !(limite >= 10 && limite <= 130)) return { error: 'Indica el límite que muestra el letrero' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { error: 'La hoja está ocupada, intenta de nuevo en unos segundos' };
  try {
    const sh = excesosHoja_();
    const col = excesosColumnas_(sh);

    let fila = parseInt((params && params.fila) || '0', 10);
    if (!(fila > EXCESOS_FILA_ENC && String(sh.getRange(fila, col.id).getValue()).trim() === id)) {
      const n = sh.getLastRow() - EXCESOS_FILA_ENC;
      const ids = n > 0 ? sh.getRange(EXCESOS_FILA_ENC + 1, col.id, n, 1).getValues() : [];
      const i = ids.findIndex(function(r) { return String(r[0]).trim() === id; });
      if (i < 0) return { error: 'No se encontró el exceso ' + id + ' en la hoja' };
      fila = EXCESOS_FILA_ENC + 1 + i;
    }

    function celda(k) { return col[k] ? sh.getRange(fila, col[k]).getDisplayValue() : ''; }
    if (!excesosEsMio_(usuario, celda('jefe'), celda('correoKam')) && !excesosTieneAccesoTotal_(usuario, sh, col)) {
      return { error: 'Solo los jefes de operaciones, gerencia o prevención de riesgos pueden verificar este exceso' };
    }
    const coord = parseLatLng(celda('coord'));
    if (!coord) return { error: 'Este exceso no tiene coordenadas GPS: no se puede ubicar en el mapa' };

    const texto = resultado === 'Letrero' ? 'Letrero ' + limite + ' km/h' : resultado;
    if (col.senal) sh.getRange(fila, col.senal).setValue(texto);
    if (col.limSenal) sh.getRange(fila, col.limSenal).setValue(limite == null ? '' : limite);

    const ahora = new Date();
    const quien = usuario.nombre || usuario.email || '';
    const registro = [ahora, coord[0], coord[1], celda('ubic'), resultado, limite == null ? '' : limite,
      excesosNum_(celda('lim')), excesosNum_(celda('limOsm')), id, celda('patente'), quien, comentario];

    // Una verificación por exceso: si ya existía, se reemplaza.
    const hl = hojaLimitesVerificados_(true);
    let filaL = 0;
    if (hl.getLastRow() >= 2) {
      const idsL = hl.getRange(2, 9, hl.getLastRow() - 1, 1).getValues();
      const j = idsL.findIndex(function(r) { return String(r[0]).trim() === id; });
      if (j >= 0) filaL = j + 2;
    }
    if (filaL) hl.getRange(filaL, 1, 1, registro.length).setValues([registro]);
    else hl.appendRow(registro);
    hl.getRange(filaL || hl.getLastRow(), 1).setNumberFormat('dd/MM/yyyy HH:mm');
    SpreadsheetApp.flush();

    return {
      ok: true, id: id, fila: fila, senal: texto, limSenal: limite,
      verificado: {
        fecha: Utilities.formatDate(ahora, 'America/Santiago', 'dd/MM/yyyy HH:mm'),
        lat: coord[0], lng: coord[1], ubic: registro[3], resultado: resultado, limite: limite,
        limOrvis: registro[6], limOsm: registro[7], id: id, patente: registro[9], por: quien, comentario: comentario
      }
    };
  } finally {
    lock.releaseLock();
  }
}

// ============================================================================
// EXCESOS MLP — alertas Orvis por geocerca de Minera Los Pelambres (desde el Unificador)
// ============================================================================
// Los excesos MLP salen SOLO del Unificador: las alertas que Orvis manda por
// geocerca MLP (notificaciones MLP 20 a 120 km/h) y que el script del
// Unificador escribe en «Excesos de velocidad» (ubicación "MLP NN - …").
// El dashboard ya no calcula excesos por su cuenta desde el recorrido GPS;
// las geocercas se usan solo para el mapa y para ubicar cada alerta.
//
// Dos pestañas en el Unificador (se crean solas la primera vez):
//  · "Geocercas MLP": una fila por geocerca. Coordenadas como "lat,lng; lat,lng; …".
//    Tipo "Polígono" (zona) o "Tramo" (línea de ruta, con ancho en metros).
//    Se pueden cargar desde el KMZ/KML de Skynav con importarGeocercasMLPDesdeKml.
//  · "Recorrido MLP": puntos GPS (export de GPS Chile): fecha y hora, patente,
//    conductor, latitud, longitud, velocidad.
const MLP_GEOCERCAS_TAB = 'Geocercas MLP';
const MLP_RECORRIDO_TAB = 'Recorrido MLP';
const MLP_GEOCERCAS_ENC = ['Nombre', 'Zona', 'Sector', 'Límite km/h', 'Tipo', 'Ancho tramo (m)', 'Coordenadas', 'Activa'];
const MLP_RECORRIDO_ENC = ['Fecha y hora', 'Patente', 'Conductor', 'Latitud', 'Longitud', 'Velocidad km/h'];
const MLP_TOLERANCIA_KMH = 0;        // km/h sobre el máximo de operación antes de contar exceso
const MLP_MARGEN_OPERACION_KMH = 10; // en MLP se circula 10 km/h bajo el límite: zona 50 → máximo 40
const MLP_PREALERTA_KMH = 3;         // pre-alerta del dashboard desde 3 km/h bajo el máximo (zona 50 → 37)

// Velocidad máxima de operación en una geocerca MLP: límite − MLP_MARGEN_OPERACION_KMH.
function mlpMaxOperacion_(lim) {
  return lim == null ? null : lim - MLP_MARGEN_OPERACION_KMH;
}
const MLP_CORTE_EVENTO_SEG = 120;    // si pasan más de 2 min entre puntos, es otro evento
const MLP_ANCHO_TRAMO_DEF = 30;      // metros (15 a cada lado de la línea)
const MLP_DIAS_DEF = 31;

function mlpHoja_(nombre, enc) {
  const ss = SpreadsheetApp.openById(SHEETS.unificador);
  let sh = ss.getSheetByName(nombre);
  if (!sh) {
    sh = ss.insertSheet(nombre);
    sh.getRange(1, 1, 1, enc.length).setValues([enc]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function mlpIndices_(enc, mapa) {
  const n = enc.map(function(h) { return normalize_(h); });
  const idx = {};
  Object.keys(mapa).forEach(function(k) {
    idx[k] = -1;
    for (let i = 0; i < mapa[k].length && idx[k] < 0; i++) idx[k] = n.indexOf(normalize_(mapa[k][i]));
  });
  return idx;
}

function mlpNum_(v) {
  if (v === '' || v == null) return null;
  if (typeof v === 'number') return v;
  const n = Number(String(v).trim().replace(',', '.'));
  return isNaN(n) ? null : n;
}

// Fecha con hora: Date, "dd/mm/yyyy hh:mm[:ss]", "dd-mm-yyyy …", "yyyy-mm-dd hh:mm:ss".
function mlpFechaHora_(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  const s = String(v || '').trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1], +m[4], +m[5], +(m[6] || 0));
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0));
  const d = new Date(s);
  return isNaN(d) ? null : d;
}

function mlpFmt_(d) {
  return Utilities.formatDate(d, 'America/Santiago', "yyyy-MM-dd'T'HH:mm:ss");
}

// "lat,lng; lat,lng; …" (también acepta saltos de línea o "lng,lat,alt" de KML si se marca)
function mlpParseCoords_(s) {
  return String(s || '').split(/[;\n]+/).map(function(p) {
    const a = p.trim().split(/\s*,\s*/).map(Number);
    return (a.length >= 2 && !isNaN(a[0]) && !isNaN(a[1])) ? [a[0], a[1]] : null;
  }).filter(Boolean);
}

function mlpBbox_(pts, margenGrados) {
  const b = [Infinity, Infinity, -Infinity, -Infinity];
  pts.forEach(function(p) {
    b[0] = Math.min(b[0], p[0]); b[1] = Math.min(b[1], p[1]);
    b[2] = Math.max(b[2], p[0]); b[3] = Math.max(b[3], p[1]);
  });
  const m = margenGrados || 0;
  return [b[0] - m, b[1] - m, b[2] + m, b[3] + m];
}

function mlpEnPoligono_(lat, lng, pts) {
  let dentro = false;
  for (let i = 0, j = pts.length - 1; i < pts.length; j = i++) {
    const yi = pts[i][0], xi = pts[i][1], yj = pts[j][0], xj = pts[j][1];
    if (((yi > lat) !== (yj > lat)) && (lng < (xj - xi) * (lat - yi) / (yj - yi) + xi)) dentro = !dentro;
  }
  return dentro;
}

// Distancia en metros de un punto a una polilínea (proyección local equirectangular).
function mlpDistTramo_(lat, lng, pts) {
  const kLat = 111320, kLng = 111320 * Math.cos(lat * Math.PI / 180);
  let min = Infinity;
  for (let i = 0; i < pts.length - 1; i++) {
    const ax = (pts[i][1] - lng) * kLng, ay = (pts[i][0] - lat) * kLat;
    const bx = (pts[i + 1][1] - lng) * kLng, by = (pts[i + 1][0] - lat) * kLat;
    const dx = bx - ax, dy = by - ay, l2 = dx * dx + dy * dy;
    let t = l2 ? -(ax * dx + ay * dy) / l2 : 0;
    t = Math.max(0, Math.min(1, t));
    const px = ax + t * dx, py = ay + t * dy;
    min = Math.min(min, Math.sqrt(px * px + py * py));
  }
  return min;
}

function leerGeocercasMLP_() {
  const sh = mlpHoja_(MLP_GEOCERCAS_TAB, MLP_GEOCERCAS_ENC);
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
  const ix = mlpIndices_(vals[0], {
    nombre: ['Nombre'], zona: ['Zona'], sector: ['Sector'], lim: ['Límite km/h', 'Limite km/h', 'Límite', 'Velocidad'],
    tipo: ['Tipo'], ancho: ['Ancho tramo (m)', 'Ancho'], coords: ['Coordenadas'], activa: ['Activa'],
    fuente: ['Fuente']
  });
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    const lim = mlpNum_(row[ix.lim]);
    const pts = mlpParseCoords_(row[ix.coords]);
    const activa = ix.activa < 0 ? '' : normalize_(row[ix.activa]);
    if (lim == null || pts.length < 2 || activa === 'no') continue;
    const tramo = normalize_(row[ix.tipo]).indexOf('tramo') >= 0 || pts.length < 3;
    const ancho = (ix.ancho >= 0 && mlpNum_(row[ix.ancho])) || MLP_ANCHO_TRAMO_DEF;
    out.push({
      id: r + 1, nombre: String(row[ix.nombre] || 'Geocerca ' + (r + 1)).trim(),
      zona: String(row[ix.zona] || '').trim() || 'Sin zona',
      sector: String(row[ix.sector] || '').trim(),
      lim: lim, tipo: tramo ? 'Tramo' : 'Polígono', ancho: ancho, pts: pts,
      reconstruida: ix.fuente >= 0 && /reconstru/i.test(String(row[ix.fuente] || '')),
      bbox: mlpBbox_(pts, tramo ? ancho / 111000 : 0)
    });
  }
  return out;
}

// Patentes de los móviles de MLP según Flota (columna "Movil" combinada = patente en J).
function mlpPatentes_() {
  const sh = SpreadsheetApp.openById(SHEETS.unificador).getSheetByName('Flota');
  const set = {};
  if (!sh) return set;
  const vals = sh.getDataRange().getDisplayValues();
  const enc = vals[0].map(function(h) { return normalize_(h); });
  const iCli = enc.indexOf('cliente');
  const iCond = enc.indexOf('conductor');
  const iRee = enc.indexOf('reemplazo');
  const iPat = enc.indexOf('patente') >= 0 ? enc.indexOf('patente') : 9; // columna J si no hay encabezado
  for (let r = 1; r < vals.length; r++) {
    if (normalize_(vals[r][iCli]).indexOf('pelambres') < 0) continue;
    const info = { cliente: vals[r][iCli], movil: vals[r][1], conductor: iCond >= 0 ? vals[r][iCond] : '' };
    vals[r].forEach(function(v, c) {
      // Patente titular ("PATENTE") y la de reemplazo ("Reemplazo").
      if (c === iPat || c === iRee) {
        const p = excesosPatenteNorm_(v);
        if (p) set[p] = info;
      }
    });
  }
  // Autos de reemplazo con que MLP inició ruta (ver excesosMapaReemplazos_).
  const reemplazos = excesosMapaReemplazos_();
  Object.keys(reemplazos).forEach(function(k) {
    const r = reemplazos[k];
    if (k.indexOf('|') >= 0 || set[k] || normalize_(r.cliente).indexOf('pelambres') < 0) return;
    set[k] = { cliente: r.cliente, movil: r.movil.replace(r.cliente, '').trim(), conductor: r.conductor };
  });
  return set;
}

function getExcesosMLP(params) {
  const usuario = verificarToken_((params && params.token) || null);
  if (!usuario) return { error: 'token_invalido' };

  const dias = Math.max(1, Math.min(366, parseInt((params && params.dias) || MLP_DIAS_DEF, 10) || MLP_DIAS_DEF));
  const desde = new Date(Date.now() - dias * 86400000);
  const geocercas = leerGeocercasMLP_();
  const patentesMLP = mlpPatentes_();

  // Única fuente: las alertas Orvis MLP que llegan a «Excesos de velocidad» del Unificador.
  const salida = leerExcesosMLPUnificador_(desde, geocercas, patentesMLP);
  const porGeocerca = {};
  geocercas.forEach(function(g) { porGeocerca[g.id] = { excesos: 0, velMax: 0 }; });
  salida.forEach(function(a) {
    const pg = a.gid && porGeocerca[a.gid];
    if (!pg) return;
    pg.excesos++;
    pg.velMax = Math.max(pg.velMax, a.velMax);
  });
  salida.sort(function(a, b) { return a.inicio < b.inicio ? 1 : a.inicio > b.inicio ? -1 : 0; });

  return {
    excesos: salida,
    geocercas: geocercas.map(function(g) {
      return { id: g.id, nombre: g.nombre, zona: g.zona, sector: g.sector, lim: g.lim, tipo: g.tipo, ancho: g.ancho,
        pts: g.pts, excesos: porGeocerca[g.id].excesos, velMax: porGeocerca[g.id].velMax };
    }),
    resumen: {
      dias: dias, patentes: Object.keys(patentesMLP), margenOperacion: MLP_MARGEN_OPERACION_KMH,
      geocercasReconstruidas: geocercas.filter(function(g) { return g.reconstruida; }).length,
      alertasOrvis: salida.length
    },
    lastUpdated: new Date().toISOString()
  };
}

// Carga las geocercas desde el KMZ o KML de Skynav guardado en Drive.
// Uso (una vez, desde el editor): importarGeocercasMLPDesdeKml('ID_DEL_ARCHIVO_EN_DRIVE')
// El límite se toma del primer número del nombre o la descripción de cada
// geocerca (p. ej. "Los Vilos 50 km/h"); si no trae número queda vacío para
// completarlo a mano. Reemplaza el contenido de la pestaña "Geocercas MLP".
function importarGeocercasMLPDesdeKml(fileId) {
  const blob = DriveApp.getFileById(fileId).getBlob();
  let texto;
  try {
    const kml = Utilities.unzip(blob.setContentType('application/zip')).filter(function(b) { return /\.kml$/i.test(b.getName()); })[0];
    texto = kml ? kml.getDataAsString('UTF-8') : null;
  } catch (e) { texto = null; }
  if (!texto) texto = blob.getDataAsString('UTF-8');

  const raiz = XmlService.parse(texto).getRootElement();
  const filas = [];
  function hijos(el, nombre) { return el.getChildren().filter(function(c) { return c.getName() === nombre; }); }
  function buscar(el, nombre, acc) {
    el.getChildren().forEach(function(c) { if (c.getName() === nombre) acc.push(c); buscar(c, nombre, acc); });
    return acc;
  }
  function textoHijo(el, nombre) { const h = hijos(el, nombre)[0]; return h ? h.getText().trim() : ''; }
  function carpeta(el) {
    const nombres = [];
    let p = el.getParentElement();
    while (p) { if (p.getName() === 'Folder') nombres.unshift(textoHijo(p, 'name')); p = p.getParentElement(); }
    return nombres.filter(Boolean).join(' / ');
  }
  function aCoords(t) {
    return t.trim().split(/\s+/).map(function(c) { const a = c.split(','); return Number(a[1]).toFixed(6) + ',' + Number(a[0]).toFixed(6); }).join('; ');
  }

  buscar(raiz, 'Placemark', []).forEach(function(pm) {
    const nombre = textoHijo(pm, 'name');
    const desc = textoHijo(pm, 'description');
    const ext = {};
    buscar(pm, 'SimpleData', []).concat(buscar(pm, 'Data', [])).forEach(function(d) {
      const a = d.getAttribute('name');
      const v = d.getName() === 'Data' ? textoHijo(d, 'value') : d.getText();
      if (a) ext[a.getValue()] = String(v || '').trim();
    });
    const num = ext.velocidad_kmh ? [null, ext.velocidad_kmh] : (nombre + ' ' + desc).match(/(\d{2,3})\s*(km|$|\b)/i);
    const ruta = ext.sector || carpeta(pm);
    const zonaTxt = (ext.zona || '') + ' ' + carpeta(pm) + ' ' + nombre;
    const zona = /interior/i.test(zonaTxt) ? 'Interior' : (/exterior/i.test(zonaTxt) ? 'Exterior' : '');
    buscar(pm, 'Polygon', []).forEach(function(pol) {
      const outer = buscar(pol, 'outerBoundaryIs', [])[0];
      const c = outer && buscar(outer, 'coordinates', [])[0];
      if (c) filas.push([nombre, zona, ruta, num ? Number(num[1]) : '', 'Polígono', '', aCoords(c.getText()), 'Sí']);
    });
    buscar(pm, 'LineString', []).forEach(function(ls) {
      const c = buscar(ls, 'coordinates', [])[0];
      if (c) filas.push([nombre, zona, ruta, num ? Number(num[1]) : '', 'Tramo', MLP_ANCHO_TRAMO_DEF, aCoords(c.getText()), 'Sí']);
    });
  });

  const sh = mlpHoja_(MLP_GEOCERCAS_TAB, MLP_GEOCERCAS_ENC);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  if (filas.length) sh.getRange(2, 1, filas.length, MLP_GEOCERCAS_ENC.length).setValues(filas);
  Logger.log('Geocercas MLP importadas: ' + filas.length + ' (sin límite: ' +
    filas.filter(function(f) { return f[3] === ''; }).length + ')');
}

// Carga en "Geocercas MLP" las 124 geocercas reconstruidas desde el PDF de
// Skynav (archivo GeocercasMLPDatos.js). Ejecutar UNA vez desde el editor.
// Reemplaza el contenido de la pestaña.
function cargarGeocercasMLPReconstruidas() {
  const datos = GEOCERCAS_MLP_RECONSTRUIDAS;
  const sh = mlpHoja_(MLP_GEOCERCAS_TAB, MLP_GEOCERCAS_ENC);
  if (sh.getLastRow() > 0) sh.getRange(1, 1, sh.getLastRow(), Math.max(sh.getLastColumn(), datos[0].length)).clearContent();
  sh.getRange(1, 1, datos.length, datos[0].length).setValues(datos);
  sh.getRange(1, 1, 1, datos[0].length).setFontWeight('bold');
  sh.setFrozenRows(1);
  SpreadsheetApp.flush();
  Logger.log('Geocercas MLP cargadas: ' + (datos.length - 1));
}


// ═══════════════════════════════════════════════════════════════════════════
// RECEPTOR GPS EN TIEMPO REAL (GPS Chile → Vercel → Apps Script → "Recorrido MLP")
// ═══════════════════════════════════════════════════════════════════════════
// GPS Chile envía posiciones a la función de Vercel /api/gpschile/gps/avl con el
// formato de su API (imei, plate, date UTC-0, lat, lon, speed…). Vercel valida el
// token y reenvía el lote aquí por POST con un secreto compartido.
// Solo se guardan patentes de Minera Los Pelambres según Flota (titular o reemplazo).
const GPS_SECRETO_PROP = 'GPS_INGEST_SECRET';
const GPS_ULTIMA_PROP = 'GPS_ULTIMA_RECEPCION';
const GPS_DEDUP_FILAS = 5000;

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { body = {}; }
  let out;
  const prm = (e && e.parameter) || {};
  const textoMLP = orvisTextoLegibleMLP_((e && e.postData && e.postData.contents) || '');
  if (prm.tipo === 'mlp') out = recibirAlertaOrvisMLP_(prm);
  else if (textoMLP) out = recibirAlertaOrvisMLP_(Object.assign(textoMLP, { k: prm.k }));
  else if (body.source === 'gps_avl') out = recibirPosicionesGPS_(body);
  else out = { ok: false, error: 'source_desconocido' };
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Ejecutar UNA vez en el editor: crea el secreto y lo muestra en el registro para
// copiarlo a la variable GAS_INGEST_SECRET de Vercel. Si ya existe, muestra el actual.
function generarSecretoReceptorGPS() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty(GPS_SECRETO_PROP);
  if (!s) {
    s = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty(GPS_SECRETO_PROP, s);
  }
  Logger.log('GAS_INGEST_SECRET = ' + s);
  Logger.log('GAS_INGEST_URL = ' + ScriptApp.getService().getUrl());
}

// "2019-01-01 15:21:00" en UTC-0 (también acepta ISO con zona).
function gpsFechaUTC_(v) {
  const s = String(v || '').trim();
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?$/);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)));
  const d = new Date(s);
  return isNaN(d) ? null : d;
}

function gpsPatentesMLPCache_() {
  const cache = CacheService.getScriptCache();
  const c = cache.get('gps_patentes_mlp');
  if (c) return JSON.parse(c);
  const set = mlpPatentes_();
  const m = {};
  Object.keys(set).forEach(function(p) { m[p] = set[p].conductor || ''; });
  cache.put('gps_patentes_mlp', JSON.stringify(m), 600);
  return m;
}

function recibirPosicionesGPS_(body) {
  const secreto = PropertiesService.getScriptProperties().getProperty(GPS_SECRETO_PROP);
  if (!secreto || body.secret !== secreto) return { ok: false, error: 'no_autorizado' };
  const data = Array.isArray(body.data) ? body.data : [];
  const patentes = gpsPatentesMLPCache_();
  const hayFlota = Object.keys(patentes).length > 0;

  const filas = [];
  let invalidos = 0, ignorados = 0;
  data.forEach(function(p) {
    const pat = excesosPatenteNorm_(p && p.plate);
    const f = gpsFechaUTC_(p && p.date);
    const lat = mlpNum_(p && p.lat), lng = mlpNum_(p && p.lon);
    if (!pat || !f || lat == null || lng == null) { invalidos++; return; }
    if (hayFlota && !(pat in patentes)) { ignorados++; return; }
    const vel = mlpNum_(p.speed);
    filas.push([f, String(p.plate).trim().toUpperCase(), patentes[pat] || '', lat, lng, vel == null ? '' : vel]);
  });

  let guardados = 0, duplicados = 0;
  if (filas.length) {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const sh = mlpHoja_(MLP_RECORRIDO_TAB, MLP_RECORRIDO_ENC);
      const last = sh.getLastRow();
      const vistos = {};
      if (last >= 2) {
        const n = Math.min(GPS_DEDUP_FILAS, last - 1);
        sh.getRange(last - n + 1, 1, n, 2).getValues().forEach(function(r) {
          if (r[0] instanceof Date) vistos[excesosPatenteNorm_(r[1]) + '|' + r[0].getTime()] = true;
        });
      }
      const nuevas = [];
      filas.forEach(function(r) {
        const k = excesosPatenteNorm_(r[1]) + '|' + r[0].getTime();
        if (vistos[k]) { duplicados++; return; }
        vistos[k] = true;
        nuevas.push(r);
      });
      if (nuevas.length) {
        sh.getRange(last + 1, 1, nuevas.length, nuevas[0].length).setValues(nuevas);
        sh.getRange(last + 1, 1, nuevas.length, 1).setNumberFormat('dd/MM/yyyy HH:mm:ss');
        guardados = nuevas.length;
        // Pop-up del dashboard: medir estas posiciones contra las geocercas ya.
        try { exalMlpEvaluarPuntos_(nuevas); } catch (err) { console.log('Alerta MLP GPS (pop-up): ' + err); }
      }
    } finally {
      lock.releaseLock();
    }
  }

  const res = { ok: true, recibidos: data.length, guardados: guardados, duplicados: duplicados,
    ignorados: ignorados, invalidos: invalidos };
  PropertiesService.getScriptProperties().setProperty(GPS_ULTIMA_PROP,
    JSON.stringify({ en: mlpFmt_(new Date()), r: res }));
  return res;
}


// ═══════════════════════════════════════════════════════════════════════════
// ALERTAS MLP DESDE ORVIS (GPS Chile) — notificaciones por geocerca, en tiempo real
// ═══════════════════════════════════════════════════════════════════════════
// En Orvis cada límite tiene su notificación (solo TXYY-53): velocidad fuera de 0–límite
// AND dentro de las geocercas MLP de ese límite. Acción "Send a request" (POST) a
//   <URL del web app>?k=<clave>
// con el texto:
//   tipo=mlp&lim=30&unidad=%UNIT%&fecha=%POS_TIME%&vel=%SPEED%&geocerca=%ZONE_MIN%&lat=%LATD%&lon=%LOND%
const ORVIS_MLP_TAB = 'Alertas MLP Orvis';
const ORVIS_MLP_ENC = ['Recibida', 'Fecha y hora', 'Patente', 'Unidad', 'Velocidad km/h', 'Límite km/h', 'Geocerca', 'Latitud', 'Longitud'];
const ORVIS_MLP_CLAVE_PROP = 'ORVIS_MLP_KEY';

// Ejecutar UNA vez en el editor: crea la clave y muestra la URL para pegar en Orvis (Actions → Server).
function generarClaveAlertasOrvisMLP() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty(ORVIS_MLP_CLAVE_PROP);
  if (!k) {
    k = 'mlp-' + Utilities.getUuid().replace(/-/g, '').slice(0, 20);
    props.setProperty(ORVIS_MLP_CLAVE_PROP, k);
  }
  Logger.log('Server para Orvis: ' + ScriptApp.getService().getUrl() + '?k=' + k);
}

// Texto legible de la notificación (el mismo que va en el correo de Orvis):
//   EXCESO MLP | Límite: 30 km/h | Unidad: %UNIT% | Velocidad: %SPEED% |
//   Zona: %ZONE_MIN% | Hora: %POS_TIME% | Coordenadas: %LATD%,%LOND%
// Orvis lo manda como cuerpo del POST, con los valores reemplazados codificados
// (%20, %2E…). Devuelve los mismos campos que el formato tipo=mlp&…, o null si
// el texto no es una alerta MLP.
function orvisTextoLegibleMLP_(raw) {
  let s = String(raw || '');
  try { s = decodeURIComponent(s.replace(/\+/g, ' ')); } catch (err) {
    s = s.replace(/%([0-9A-F]{2})/gi, function(m, h) { return String.fromCharCode(parseInt(h, 16)); });
  }
  s = s.trim();
  if (!/^EXCESO\s+MLP\b/i.test(s)) return null;
  const campos = {};
  s.split('|').forEach(function(parte) {
    const i = parte.indexOf(':');
    if (i > 0) campos[normalize_(parte.slice(0, i))] = parte.slice(i + 1).trim();
  });
  const coords = String(campos['coordenadas'] || '').split(',');
  return {
    tipo: 'mlp',
    lim: campos['limite'] || '',
    unidad: campos['unidad'] || '',
    vel: campos['velocidad'] || '',
    geocerca: campos['zona'] || '',
    fecha: campos['hora'] || '',
    lat: (coords[0] || '').trim(),
    lon: (coords[1] || '').trim()
  };
}

function orvisNum_(v) {
  const m = String(v == null ? '' : v).replace(',', '.').match(/-?\d+(?:\.\d+)?/);
  return m ? Number(m[0]) : null;
}

function orvisPatente_(unidad, patentesMLP) {
  const u = excesosPatenteNorm_(unidad);
  const conocidas = Object.keys(patentesMLP || {});
  for (let i = 0; i < conocidas.length; i++) if (conocidas[i] && u.indexOf(conocidas[i]) >= 0) return conocidas[i];
  const m = String(unidad || '').toUpperCase().match(/([A-Z]{2,4})[\s-]?(\d{2,4})\s*$/);
  return m ? m[1] + m[2] : u;
}

function recibirAlertaOrvisMLP_(p) {
  const clave = PropertiesService.getScriptProperties().getProperty(ORVIS_MLP_CLAVE_PROP);
  if (!clave || p.k !== clave) return { ok: false, error: 'no_autorizado' };
  const fecha = mlpFechaHora_(p.fecha) || new Date();
  const geocerca = String(p.geocerca || '').trim();
  const lim = orvisNum_(p.lim) != null ? orvisNum_(p.lim) : orvisNum_((geocerca.match(/(\d+)\s*km\/h/i) || [])[1]);
  const vel = orvisNum_(p.vel);
  const lat = orvisNum_(p.lat), lng = orvisNum_(p.lon);
  const pat = orvisPatente_(p.unidad, gpsPatentesMLPCache_());
  const fila = [new Date(), fecha, pat, String(p.unidad || '').trim(), vel == null ? '' : vel, lim == null ? '' : lim,
    geocerca, lat == null ? '' : lat, lng == null ? '' : lng];

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = mlpHoja_(ORVIS_MLP_TAB, ORVIS_MLP_ENC);
    const last = sh.getLastRow();
    if (last >= 2) {
      const n = Math.min(500, last - 1);
      const k = pat + '|' + fecha.getTime() + '|' + geocerca;
      const dup = sh.getRange(last - n + 1, 2, n, 6).getValues().some(function(r) {
        return r[0] instanceof Date && r[1] + '|' + r[0].getTime() + '|' + r[5] === k;
      });
      if (dup) return { ok: true, duplicado: true };
    }
    sh.getRange(last + 1, 1, 1, fila.length).setValues([fila]);
    sh.getRange(last + 1, 1, 1, 2).setNumberFormat('dd/MM/yyyy HH:mm:ss');
    // Pop-up del dashboard: la alerta entra a la cola MLP de inmediato.
    try {
      exalMlpEmpujar_([exalMlpItem_({
        id: 'ORV-' + pat + '-' + fecha.getTime(), fecha: fecha, pat: pat,
        vel: vel, lim: lim, fuente: 'Orvis', lugar: geocerca || ('MLP ' + (lim == null ? '' : lim))
      }, exalMlpInfoPatentes_())]);
    } catch (err) { console.log('Alerta MLP (pop-up): ' + err); }
  } finally {
    lock.releaseLock();
  }
  return { ok: true, guardada: true };
}

// Alertas de Orvis en el mismo formato que los eventos medidos de getExcesosMLP.
// Alertas MLP que Orvis manda al Unificador ("Excesos de velocidad"): son las
// filas cuya Ubicación empieza con "MLP <límite> - …" (texto de las
// notificaciones por geocerca MLP 20…120).
function leerExcesosMLPUnificador_(desde, geocercas, patentesMLP) {
  const sh = excesosHoja_();
  const ultima = sh.getLastRow();
  if (ultima <= EXCESOS_FILA_ENC) return [];
  const col = excesosColumnas_(sh);
  if (!col.ubic) return [];
  const vals = sh.getRange(EXCESOS_FILA_ENC + 1, 1, ultima - EXCESOS_FILA_ENC, col._ultima).getValues();
  const v = function(row, k) { return col[k] ? row[col[k] - 1] : ''; };
  const out = [];
  vals.forEach(function(row) {
    const m = String(v(row, 'ubic') || '').trim().match(/^MLP\s*(\d+)\s*-\s*(.*)$/i);
    if (!m) return;
    const f = mlpFechaHora_(v(row, 'fecha'));
    if (!f || f < desde) return;
    const lim = excesosNum_(v(row, 'lim')) || Number(m[1]);
    const vel = excesosNum_(v(row, 'vel'));
    if (vel == null) return;
    let coord = parseLatLng(v(row, 'coord'));
    if (!coord) {
      const c = String(v(row, 'evidencia') || '').match(/Coordenadas:\s*(-?\d+(?:\.\d+)?)\s*,\s*(-?\d+(?:\.\d+)?)/);
      if (c) coord = [Number(c[1]), Number(c[2])];
    }
    // Geocerca: la que contiene el punto (prefiriendo la del mismo límite).
    let g = null;
    if (coord) {
      geocercas.forEach(function(c) {
        const b = c.bbox;
        if (coord[0] < b[0] || coord[0] > b[2] || coord[1] < b[1] || coord[1] > b[3]) return;
        const ok = c.tipo === 'Tramo' ? mlpDistTramo_(coord[0], coord[1], c.pts) <= c.ancho / 2 : mlpEnPoligono_(coord[0], coord[1], c.pts);
        if (ok && (!g || (c.lim === lim && g.lim !== lim) || (c.lim < g.lim && g.lim !== lim))) g = c;
      });
    }
    const pat = excesosPatenteNorm_(v(row, 'patente'));
    const info = (patentesMLP || {})[pat] || {};
    out.push({
      id: String(v(row, 'id') || ('UNI-' + pat + '-' + f.getTime())), fuente: 'Orvis', gid: g ? g.id : null,
      inicio: mlpFmt_(f), fin: mlpFmt_(f), duracionSeg: 0, puntos: 1,
      patente: pat, conductor: String(v(row, 'condVig') || '').trim() || info.conductor || '',
      geocerca: g ? g.nombre : (m[2].trim() || 'MLP ' + m[1]),
      zona: g ? g.zona : 'Sin zona', sector: g ? g.sector : '', lim: lim, maxOp: mlpMaxOperacion_(lim),
      velMax: vel, exc: Math.round((vel - mlpMaxOperacion_(lim)) * 10) / 10,
      decision: String(v(row, 'decision') || '').trim(),
      coord: coord || (g ? g.pts[0] : null)
    });
  });
  return out;
}
