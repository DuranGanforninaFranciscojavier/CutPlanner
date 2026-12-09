/**
 * ==============================================================================
 * ARCHIVO: Main.gs
 * Orquestación Headless para AppSheet Bots + Envoltorio manual opcional
 * ==============================================================================
 * Puntos de entrada principales para AppSheet Automation ("Call a script"):
 *  - compilarTrabajo(idTrabajo)               <-- Bot principal unificado
 *  - recalcularVentana(idVentana)             <-- Bot opcional por ventana
 *  - recalcularProyecto(nombreProyecto)       <-- Recálculo por lote
 *  - optimizarProyecto(nombreProyecto, modo)  <-- Optimización directa sin cabecera
 *
 * Ninguna función del core usa SpreadsheetApp.getUi().
 */

// ==============================================================================
// SECCIÓN 1: API HEADLESS PARA APPSHEET BOTS
// ==============================================================================

/**
 * PUNTO DE ENTRADA UNIFICADO PARA APPSHEET:
 * Ejecuta el pipeline completo de un Trabajo (disparado cuando Accion_Bot = "COMPILAR"):
 *  1. Lee cabecera en 'Trabajos' por ID_Trabajo.
 *  2. Recalcula despieces faltantes en 'Corredera_GP-60'.
 *  3. Optimiza cortes (MODO_SOLO o PRODUCCION) y escribe Plan_Barras + Plan_Cortes_Detalle.
 *  4. Actualiza Inventario (en PRODUCCION) y comprueba stocks mínimos.
 *  5. Compila Bloques_Taller (OPERATIVO + CONTROL_CALIDAD) y Tareas_Taller.
 *  6. Marca ventanas como 'Planificada' y actualiza Trabajos a 'En_Taller' limpiando Accion_Bot.
 *
 * @param {string} idTrabajo - Clave primaria en la pestaña 'Trabajos'.
 * @returns {Object} Resumen estructurado JSON-serializable.
 */
function compilarTrabajo(idTrabajo) {
  const horaInicio = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const regTrabajo = leerTrabajoPorId(ss, idTrabajo);

    if (!regTrabajo.trabajo) {
      return {
        ok: false,
        idTrabajo: limpiarTexto(idTrabajo),
        error: `No se encuentra el trabajo "${idTrabajo}" en '${HOJAS.TRABAJOS}'.`
      };
    }

    const trabajo = regTrabajo.trabajo;
    const idTrabajoLimpio = limpiarTexto(trabajo[COLS_TRABAJOS.ID_TRABAJO]);
    const nombreProyecto = limpiarTexto(trabajo[COLS_TRABAJOS.NOMBRE_PROYECTO]) || idTrabajoLimpio;
    const modo =
      limpiarTexto(trabajo[COLS_TRABAJOS.MODO_EJECUCION]).toUpperCase() === MODOS_EJECUCION.PRODUCCION
        ? MODOS_EJECUCION.PRODUCCION
        : MODOS_EJECUCION.MODO_SOLO;

    const resultado = _ejecutarPipelineCore(ss, {
      idTrabajo: idTrabajoLimpio,
      nombreProyecto: nombreProyecto,
      modo: modo,
      compilarTareas: true,
      horaInicio: horaInicio
    });

    // Actualizar cabecera de Trabajo (limpiar trigger Accion_Bot siempre)
    const patchTrabajo = {};
    patchTrabajo[COLS_TRABAJOS.ACCION_BOT] = '';
    if (resultado.ok && resultado.ventanasProcesadas > 0) {
      patchTrabajo[COLS_TRABAJOS.ESTADO_TRABAJO] = ESTADOS_TRABAJO.EN_TALLER;
      patchTrabajo[COLS_TRABAJOS.FECHA_COMPILACION] = new Date();
    }
    updateRowByRowNum(regTrabajo.hoja, trabajo._row, patchTrabajo, regTrabajo.headerMap);
    SpreadsheetApp.flush();

    return resultado;
  } catch (e) {
    console.error('[compilarTrabajo] Error crítico:', e);
    return {
      ok: false,
      idTrabajo: limpiarTexto(idTrabajo),
      error: e.message,
      tiempoSeg: Number(((new Date() - horaInicio) / 1000).toFixed(1))
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Recalcula el despiece completo (perfiles, cristales, MHL) de una ventana.
 */
function recalcularVentana(idVentana) {
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const res = recalcularVentanaEnHoja(ss, idVentana);
    SpreadsheetApp.flush();
    return res;
  } catch (e) {
    console.error('[recalcularVentana] Error:', e);
    return { ok: false, idVentana: idVentana, error: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Recalcula todas las ventanas de un proyecto (o todas las pendientes si se omite).
 */
function recalcularProyecto(nombreProyecto, soloPendientes) {
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const filtroSoloPend =
      soloPendientes !== undefined ? Boolean(soloPendientes) : limpiarTexto(nombreProyecto) === '';
    const res = recalcularVentanasEnHoja(ss, nombreProyecto || '', filtroSoloPend);
    SpreadsheetApp.flush();
    return res;
  } catch (e) {
    console.error('[recalcularProyecto] Error:', e);
    return { ok: false, actualizadas: 0, errores: [e.message] };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Optimiza ventanas pendientes filtrando por Nombre_Proyecto (sin requerir fila en Trabajos).
 * Si `generarTareas` es true, también compila Bloques_Taller y Tareas_Taller.
 */
function optimizarProyecto(nombreProyecto, modo, generarTareas) {
  const horaInicio = new Date();
  const modoNorm =
    limpiarTexto(modo).toUpperCase() === MODOS_EJECUCION.PRODUCCION
      ? MODOS_EJECUCION.PRODUCCION
      : MODOS_EJECUCION.MODO_SOLO;

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const res = _ejecutarPipelineCore(ss, {
      idTrabajo: '',
      nombreProyecto: limpiarTexto(nombreProyecto),
      modo: modoNorm,
      compilarTareas: Boolean(generarTareas),
      horaInicio: horaInicio
    });
    SpreadsheetApp.flush();
    return res;
  } catch (e) {
    console.error('[optimizarProyecto] Error crítico:', e);
    return {
      ok: false,
      proyecto: limpiarTexto(nombreProyecto) || 'TODOS',
      modo: modoNorm,
      error: e.message,
      tiempoSeg: Number(((new Date() - horaInicio) / 1000).toFixed(1))
    };
  } finally {
    lock.releaseLock();
  }
}

// ==============================================================================
// SECCIÓN 2: PIPELINE CORE COMPARTIDO (SIN LOCK NI UI)
// ==============================================================================

function _ejecutarPipelineCore(ss, opts) {
  const horaInicio = opts.horaInicio || new Date();
  const modoNorm = opts.modo;
  const config = leerConfiguracion(ss);
  const fechaPlan = new Date();
  const idLote = `LOTE-${Utilities.formatDate(fechaPlan, Session.getScriptTimeZone(), 'yyMMdd-HHmmss')}`;

  // 1. Leer ventanas pendientes (por ID_Trabajo y/o Nombre_Proyecto)
  const lectura = leerVentanasPendientes(ss, {
    idTrabajo: opts.idTrabajo,
    nombreProyecto: opts.nombreProyecto
  });

  if (lectura.ventanas.length === 0) {
    return {
      ok: true,
      idLote: idLote,
      idTrabajo: opts.idTrabajo || '',
      proyecto: opts.nombreProyecto || 'TODOS',
      modo: modoNorm,
      ventanasProcesadas: 0,
      perfilesProcesados: 0,
      barrasGeneradas: 0,
      cortesGenerados: 0,
      bloquesGenerados: 0,
      tareasGeneradas: 0,
      controlesCalidad: 0,
      resumenCompra: {},
      alertas: ['No se encontraron ventanas pendientes para procesar.'],
      tiempoSeg: Number(((new Date() - horaInicio) / 1000).toFixed(1))
    };
  }

  // 2. Autocalcular despieces pendientes (Opción B)
  let huboRecalculos = false;
  const alertas = [];
  const ventanasValidas = [];

  lectura.ventanas.forEach(v => {
    if (!ventanaTieneDespieceCalculado(v)) {
      const calc = calcularDespieceVentana(v, config);
      if (calc.ok) {
        const patch = Object.assign({}, calc.valores);
        if (limpiarTexto(v[COLS_VENTANAS.SERIE]) === '') {
          patch[COLS_VENTANAS.SERIE] = SERIE_GP60;
        }
        if (opts.idTrabajo && limpiarTexto(v[COLS_VENTANAS.ID_TRABAJO]) === '') {
          patch[COLS_VENTANAS.ID_TRABAJO] = opts.idTrabajo;
        }
        updateRowByRowNum(lectura.hoja, v._row, patch, lectura.headerMap);
        Object.assign(v, patch);
        huboRecalculos = true;
        ventanasValidas.push(v);
      } else {
        alertas.push(`Ventana ${v[COLS_VENTANAS.ID_VENTANA]} omitida: ${calc.error}`);
      }
    } else {
      ventanasValidas.push(v);
    }
  });

  if (huboRecalculos) {
    SpreadsheetApp.flush();
  }

  const proyectoEfectivo =
    opts.nombreProyecto ||
    limpiarTexto(lectura.ventanas[0][COLS_VENTANAS.NOMBRE_PROYECTO]) ||
    'SIN_PROYECTO';

  // 3. Extraer cortes por perfil
  const tareas = [];
  TODOS_PERFILES.forEach(configPerfil => {
    const trabajo = extraerCortesPorPerfil(ventanasValidas, configPerfil);
    if (trabajo.cortes.length > 0) {
      const longitudTotal = trabajo.cortes.reduce((sum, c) => sum + c.medida, 0);
      tareas.push({
        configPerfil: configPerfil,
        cortes: trabajo.cortes,
        huella: trabajo.huella,
        longitudTotal: longitudTotal
      });
    }
  });

  if (tareas.length === 0) {
    return {
      ok: true,
      idLote: idLote,
      idTrabajo: opts.idTrabajo || '',
      proyecto: proyectoEfectivo,
      modo: modoNorm,
      ventanasProcesadas: 0,
      perfilesProcesados: 0,
      barrasGeneradas: 0,
      cortesGenerados: 0,
      bloquesGenerados: 0,
      tareasGeneradas: 0,
      controlesCalidad: 0,
      resumenCompra: {},
      alertas: alertas.length > 0 ? alertas : ['Las ventanas pendientes no generaron cortes válidos.'],
      tiempoSeg: Number(((new Date() - horaInicio) / 1000).toFixed(1))
    };
  }

  tareas.sort((a, b) => a.cortes.length - b.cortes.length);
  if (modoNorm === MODOS_EJECUCION.MODO_SOLO) {
    let pesoTotal = 0;
    tareas.forEach(t => {
      t.peso = t.cortes.length * t.cortes.length;
      pesoTotal += t.peso;
    });
    tareas.forEach(t => {
      t.tiempoAsignado = Math.max(8, Math.round((t.peso / pesoTotal) * TIEMPO_TOTAL_MODO_SOLO_SEG));
    });
  }

  // 4. Cargar inventario si estamos en modo PRODUCCION
  const inventarioCompleto = modoNorm === MODOS_EJECUCION.PRODUCCION ? leerInventario(ss) : [];

  // 5. Optimizar y escribir Plan_Barras + Plan_Cortes_Detalle
  let perfilesProcesados = 0;
  let barrasGeneradas = 0;
  let cortesGenerados = 0;
  const resumenCompra = {};
  const idsVentanasProcesadas = new Set();
  const materialUsadoTotal = [];
  const nuevosRestosTotal = [];
  const barrasRegistradasTotal = [];
  const cortesRegistradosTotal = [];

  for (let i = 0; i < tareas.length; i++) {
    const tarea = tareas[i];
    const configPerfil = tarea.configPerfil;
    let solucionFinal = null;
    let barrasVirtualesNecesarias = 0;

    if (modoNorm === MODOS_EJECUCION.MODO_SOLO) {
      const barrasMinimas = Math.ceil(tarea.longitudTotal / config.Longitud_Util);
      const barrasAIntentar = Math.max(2, barrasMinimas * 2);
      const stockVirtual = [];
      for (let b = 1; b <= barrasAIntentar; b++) {
        stockVirtual.push(crearBarraVirtual(configPerfil, b, config));
      }
      solucionFinal = findSolution_v31(
        tarea.cortes,
        stockVirtual,
        tarea.tiempoAsignado,
        config,
        configPerfil
      );
      if (solucionFinal) {
        barrasVirtualesNecesarias = solucionFinal.filter(b => b.esVirtual).length;
      }
    } else {
      const stockPerfil = sortStock(
        inventarioCompleto.filter(item => item.perfil === configPerfil.nombre)
      );
      const stockIntento = [...stockPerfil];
      const limiteVirtuales = tarea.cortes.length + 2;

      while (solucionFinal === null && barrasVirtualesNecesarias <= limiteVirtuales) {
        const intento = findSolution_v31(
          tarea.cortes,
          stockIntento,
          TIEMPO_LIMITE_POR_INTENTO_PRODUCCION_SEG,
          config,
          configPerfil
        );
        if (intento) {
          solucionFinal = intento;
        } else {
          barrasVirtualesNecesarias++;
          if (barrasVirtualesNecesarias > limiteVirtuales) break;
          stockIntento.push(crearBarraVirtual(configPerfil, barrasVirtualesNecesarias, config));
        }
      }
    }

    if (!solucionFinal) {
      alertas.push(`Sin solución para ${configPerfil.nombre} (${tarea.cortes.length} cortes).`);
      continue;
    }

    if (barrasVirtualesNecesarias > 0) {
      resumenCompra[configPerfil.nombre] = barrasVirtualesNecesarias;
      if (modoNorm === MODOS_EJECUCION.PRODUCCION) {
        alertas.push(
          `${configPerfil.nombre}: faltaron ${barrasVirtualesNecesarias} barra(s) nueva(s) en stock.`
        );
      }
    }

    const resPlan = escribirPlanRelacional(ss, {
      solucion: solucionFinal,
      configPerfil: configPerfil,
      idLote: idLote,
      idTrabajo: opts.idTrabajo || '',
      nombreProyecto: proyectoEfectivo,
      modoEjecucion: modoNorm,
      config: config,
      fechaPlan: fechaPlan
    });

    barrasGeneradas += resPlan.barrasCreadas;
    cortesGenerados += resPlan.cortesCreados;
    materialUsadoTotal.push(...resPlan.materialUsado);
    nuevosRestosTotal.push(...resPlan.nuevosRestos);
    barrasRegistradasTotal.push(...resPlan.barrasRegistradas);
    cortesRegistradosTotal.push(...resPlan.cortesRegistrados);
    tarea.cortes.forEach(c => idsVentanasProcesadas.add(c.idVentana));
    perfilesProcesados++;
  }

  // 6. Actualizar inventario en PRODUCCION y recopilar etiquetas reales de nuevos retales
  let restosCreados = [];
  if (modoNorm === MODOS_EJECUCION.PRODUCCION && perfilesProcesados > 0) {
    restosCreados = actualizarInventario(ss, materialUsadoTotal, nuevosRestosTotal);
    tareas.forEach(t => {
      const avisoStock = comprobarStockMinimo(ss, t.configPerfil, config);
      if (avisoStock) alertas.push(avisoStock);
    });
  }

  // 7. Compilar cola ejecutable de taller (Bloques_Taller + Tareas_Taller)
  let bloquesGenerados = 0;
  let tareasGeneradas = 0;
  let controlesCalidad = 0;
  if (opts.compilarTareas && perfilesProcesados > 0) {
    const ventanasProcesadasObjs = ventanasValidas.filter(v =>
      idsVentanasProcesadas.has(limpiarTexto(v[COLS_VENTANAS.ID_VENTANA]))
    );
    const resComp = compilarTareasTrabajo(ss, {
      idTrabajo: opts.idTrabajo || idLote,
      idLote: idLote,
      nombreProyecto: proyectoEfectivo,
      serie: SERIE_GP60,
      modoEjecucion: modoNorm,
      ventanas: ventanasProcesadasObjs,
      barrasRegistradas: barrasRegistradasTotal,
      cortesRegistrados: cortesRegistradosTotal,
      restosCreados: restosCreados
    });
    bloquesGenerados = resComp.bloquesCreados;
    tareasGeneradas = resComp.tareasCreadas;
    controlesCalidad = resComp.controlesCalidad;
  }

  // 8. Marcar ventanas procesadas como 'Planificada'
  const ventanasMarcadas = actualizarEstadoVentanas(
    ss,
    Array.from(idsVentanasProcesadas),
    ESTADOS_VENTANA.PLANIFICADA
  );

  return {
    ok: perfilesProcesados > 0,
    idLote: idLote,
    idTrabajo: opts.idTrabajo || '',
    proyecto: proyectoEfectivo,
    modo: modoNorm,
    ventanasProcesadas: ventanasMarcadas,
    perfilesProcesados: perfilesProcesados,
    barrasGeneradas: barrasGeneradas,
    cortesGenerados: cortesGenerados,
    bloquesGenerados: bloquesGenerados,
    tareasGeneradas: tareasGeneradas,
    controlesCalidad: controlesCalidad,
    resumenCompra: resumenCompra,
    alertas: alertas,
    tiempoSeg: Number(((new Date() - horaInicio) / 1000).toFixed(1))
  };
}

// ==============================================================================
// SECCIÓN 3: MENÚ MANUAL OPCIONAL EN GOOGLE SHEETS (SOLO USO EN ESCRITORIO)
// ==============================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('CutPlanner Backend')
    .addItem('Optimizar y Compilar Tareas (Modo Producción)', 'ejecutarProduccionManual')
    .addItem('Optimizar y Compilar Tareas (Modo Solo)', 'ejecutarModoSoloManual')
    .addSeparator()
    .addItem('Recalcular Ventanas Pendientes', 'recalcularPendientesManual')
    .addToUi();
}

function ejecutarProduccionManual() {
  const res = optimizarProyecto('', MODOS_EJECUCION.PRODUCCION, true);
  _mostrarResumenManual(res);
}

function ejecutarModoSoloManual() {
  const res = optimizarProyecto('', MODOS_EJECUCION.MODO_SOLO, true);
  _mostrarResumenManual(res);
}

function recalcularPendientesManual() {
  const res = recalcularProyecto('', true);
  const ui = SpreadsheetApp.getUi();
  if (res.ok) {
    ui.alert(`Recálculo completado: ${res.actualizadas} ventana(s) actualizadas.`);
  } else {
    ui.alert(`Recálculo con errores (${res.actualizadas} OK):\n` + res.errores.join('\n'));
  }
}

function _mostrarResumenManual(res) {
  const ui = SpreadsheetApp.getUi();
  if (!res.ok && res.error) {
    ui.alert(`Error en ${res.modo}:\n${res.error}`);
    return;
  }
  const lineas = [
    `Modo: ${res.modo} (${res.tiempoSeg}s)`,
    `Lote: ${res.idLote || '-'}`,
    `Proyecto: ${res.proyecto}`,
    `Ventanas planificadas: ${res.ventanasProcesadas}`,
    `Perfiles: ${res.perfilesProcesados} | Barras: ${res.barrasGeneradas} | Cortes: ${res.cortesGenerados}`,
    `Taller: ${res.bloquesGenerados} bloques (${res.controlesCalidad} controles de calidad) | ${res.tareasGeneradas} tareas`
  ];
  const compraKeys = Object.keys(res.resumenCompra || {});
  if (compraKeys.length > 0) {
    lineas.push('', 'Barras nuevas necesarias:');
    compraKeys.forEach(k => lineas.push(`- ${k}: ${res.resumenCompra[k]}`));
  }
  if (res.alertas && res.alertas.length > 0) {
    lineas.push('', 'Avisos:', ...res.alertas);
  }
  ui.alert(lineas.join('\n'));
}