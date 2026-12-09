/**
 * ==============================================================================
 * ARCHIVO: Main.gs
 * Orquestación Headless para AppSheet Bots + Envoltorio manual opcional
 * ==============================================================================
 * Puntos de entrada principales para AppSheet Automation ("Call a script"):
 *  - recalcularVentana(idVentana)
 *  - recalcularProyecto(nombreProyecto)
 *  - optimizarProyecto(nombreProyecto, modo)  // modo: 'PRODUCCION' | 'MODO_SOLO'
 *
 * Ninguna función del core usa SpreadsheetApp.getUi(), garantizando compatibilidad
 * total con ejecuciones en segundo plano desde AppSheet.
 */

// ==============================================================================
// SECCIÓN 1: API HEADLESS PARA APPSHEET BOTS
// ==============================================================================

/**
 * Recalcula el despiece completo (perfiles, cristales, MHL) de una ventana.
 * Ideal para Bot de AppSheet al añadir o editar una fila en Corredera_GP-60.
 *
 * @param {string} idVentana - Clave primaria Id_Ventana.
 * @returns {Object} Resultado JSON-serializable.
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
 *
 * @param {string=} nombreProyecto
 * @param {boolean=} soloPendientes - Por defecto false si se indica proyecto, true si se omite.
 * @returns {Object}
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
 * Optimiza los cortes de todas las ventanas pendientes de un proyecto (o de todos
 * los pendientes si nombreProyecto está vacío), escribe Plan_Barras y
 * Plan_Cortes_Detalle, actualiza Inventario en modo PRODUCCION y marca las
 * ventanas procesadas como 'Planificada'.
 *
 * @param {string=} nombreProyecto - Nombre del proyecto a optimizar (opcional).
 * @param {string=} modo           - 'PRODUCCION' o 'MODO_SOLO' (por defecto 'MODO_SOLO').
 * @returns {Object} Resumen estructurado del lote ejecutado.
 */
function optimizarProyecto(nombreProyecto, modo) {
  const horaInicio = new Date();
  const modoNorm =
    limpiarTexto(modo).toUpperCase() === MODOS_EJECUCION.PRODUCCION
      ? MODOS_EJECUCION.PRODUCCION
      : MODOS_EJECUCION.MODO_SOLO;

  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT_MS);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const config = leerConfiguracion(ss);
    const fechaPlan = new Date();
    const idLote = `LOTE-${Utilities.formatDate(fechaPlan, Session.getScriptTimeZone(), 'yyMMdd-HHmmss')}`;

    // 1. Leer ventanas pendientes
    let lectura = leerVentanasPendientes(ss, nombreProyecto);
    if (lectura.ventanas.length === 0) {
      return {
        ok: true,
        idLote: idLote,
        proyecto: limpiarTexto(nombreProyecto) || 'TODOS',
        modo: modoNorm,
        ventanasProcesadas: 0,
        perfilesProcesados: 0,
        barrasGeneradas: 0,
        cortesGenerados: 0,
        resumenCompra: {},
        alertas: ['No se encontraron ventanas pendientes para optimizar.'],
        tiempoSeg: Number(((new Date() - horaInicio) / 1000).toFixed(1))
      };
    }

    // 2. Asegurar que todas las ventanas pendientes tienen el despiece calculado (Opción B)
    let huboRecalculos = false;
    const alertas = [];
    lectura.ventanas.forEach(v => {
      if (!ventanaTieneDespieceCalculado(v)) {
        const calc = calcularDespieceVentana(v, config);
        if (calc.ok) {
          const patch = Object.assign({}, calc.valores);
          if (limpiarTexto(v[COLS_VENTANAS.SERIE]) === '') {
            patch[COLS_VENTANAS.SERIE] = SERIE_GP60;
          }
          updateRowByRowNum(lectura.hoja, v._row, patch, lectura.headerMap);
          Object.assign(v, patch);
          huboRecalculos = true;
        } else {
          alertas.push(`Ventana ${v[COLS_VENTANAS.ID_VENTANA]} omitida: ${calc.error}`);
        }
      }
    });
    if (huboRecalculos) {
      SpreadsheetApp.flush();
    }

    // Nombre efectivo de proyecto para el lote
    const proyectoEfectivo =
      limpiarTexto(nombreProyecto) ||
      limpiarTexto(lectura.ventanas[0][COLS_VENTANAS.NOMBRE_PROYECTO]) ||
      'SIN_PROYECTO';

    // 3. Preparar tareas por perfil (una sola lectura de ventanas)
    const tareas = [];
    TODOS_PERFILES.forEach(configPerfil => {
      const trabajo = extraerCortesPorPerfil(lectura.ventanas, configPerfil);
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
        proyecto: proyectoEfectivo,
        modo: modoNorm,
        ventanasProcesadas: 0,
        perfilesProcesados: 0,
        barrasGeneradas: 0,
        cortesGenerados: 0,
        resumenCompra: {},
        alertas: alertas.length > 0 ? alertas : ['Las ventanas pendientes no generaron cortes válidos.'],
        tiempoSeg: Number(((new Date() - horaInicio) / 1000).toFixed(1))
      };
    }

    // Ordenar de menor a mayor complejidad y repartir presupuesto de tiempo en MODO_SOLO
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

    // 5. Ejecutar optimización por perfil
    let perfilesProcesados = 0;
    let barrasGeneradas = 0;
    let cortesGenerados = 0;
    const resumenCompra = {};
    const idsVentanasProcesadas = new Set();
    const materialUsadoTotal = [];
    const nuevosRestosTotal = [];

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

      const resultadoEscritura = escribirPlanRelacional(ss, {
        solucion: solucionFinal,
        configPerfil: configPerfil,
        idLote: idLote,
        nombreProyecto: proyectoEfectivo,
        modoEjecucion: modoNorm,
        config: config,
        fechaPlan: fechaPlan
      });

      barrasGeneradas += resultadoEscritura.barrasCreadas;
      cortesGenerados += resultadoEscritura.cortesCreados;
      materialUsadoTotal.push(...resultadoEscritura.materialUsado);
      nuevosRestosTotal.push(...resultadoEscritura.nuevosRestos);
      tarea.cortes.forEach(c => idsVentanasProcesadas.add(c.idVentana));
      perfilesProcesados++;
    }

    // 6. Actualizar inventario en bloque (solo en PRODUCCION) y revisar stock mínimo
    if (modoNorm === MODOS_EJECUCION.PRODUCCION && perfilesProcesados > 0) {
      actualizarInventario(ss, materialUsadoTotal, nuevosRestosTotal);
      tareas.forEach(t => {
        const avisoStock = comprobarStockMinimo(ss, t.configPerfil, config);
        if (avisoStock) alertas.push(avisoStock);
      });
    }

    // 7. Marcar ventanas procesadas como 'Planificada'
    const ventanasMarcadas = actualizarEstadoVentanas(
      ss,
      Array.from(idsVentanasProcesadas),
      ESTADOS_VENTANA.PLANIFICADA
    );

    SpreadsheetApp.flush();

    const tiempoSeg = Number(((new Date() - horaInicio) / 1000).toFixed(1));
    return {
      ok: perfilesProcesados > 0,
      idLote: idLote,
      proyecto: proyectoEfectivo,
      modo: modoNorm,
      ventanasProcesadas: ventanasMarcadas,
      perfilesProcesados: perfilesProcesados,
      barrasGeneradas: barrasGeneradas,
      cortesGenerados: cortesGenerados,
      resumenCompra: resumenCompra,
      alertas: alertas,
      tiempoSeg: tiempoSeg
    };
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
// SECCIÓN 2: MENÚ MANUAL OPCIONAL EN GOOGLE SHEETS (SOLO USO EN ESCRITORIO)
// ==============================================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('CutPlanner Backend')
    .addItem('Optimizar Pendientes (Modo Producción)', 'ejecutarProduccionManual')
    .addItem('Optimizar Pendientes (Modo Solo)', 'ejecutarModoSoloManual')
    .addSeparator()
    .addItem('Recalcular Ventanas Pendientes', 'recalcularPendientesManual')
    .addToUi();
}

function ejecutarProduccionManual() {
  const res = optimizarProyecto('', MODOS_EJECUCION.PRODUCCION);
  _mostrarResumenManual(res);
}

function ejecutarModoSoloManual() {
  const res = optimizarProyecto('', MODOS_EJECUCION.MODO_SOLO);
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
    `Perfiles: ${res.perfilesProcesados} | Barras: ${res.barrasGeneradas} | Cortes: ${res.cortesGenerados}`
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