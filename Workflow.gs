/**
 * ==============================================================================
 * ARCHIVO: Workflow.gs
 * Gestión de transiciones de estado de ventanas (por cabeceras)
 * ==============================================================================
 */

/**
 * Actualiza Estado_Ventana para el conjunto de Id_Ventana indicado.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Array<string>} idsVentana
 * @param {string} nuevoEstado - Valor de ESTADOS_VENTANA (ej. 'Planificada').
 * @returns {number} Cantidad de ventanas actualizadas.
 */
function actualizarEstadoVentanas(ss, idsVentana, nuevoEstado) {
  if (!idsVentana || idsVentana.length === 0) return 0;

  const idsSet = new Set(idsVentana.map(id => limpiarTexto(id)).filter(Boolean));
  if (idsSet.size === 0) return 0;

  const hojaDatos = getSheetOrThrow(ss, HOJAS.VENTANAS_GP60);
  const tabla = readTable(hojaDatos, [
    COLS_VENTANAS.ID_VENTANA,
    COLS_VENTANAS.ESTADO_VENTANA
  ]);

  let actualizadas = 0;
  tabla.rows.forEach(fila => {
    const idFila = limpiarTexto(fila[COLS_VENTANAS.ID_VENTANA]);
    if (!idsSet.has(idFila)) return;

    const estadoActual = limpiarTexto(fila[COLS_VENTANAS.ESTADO_VENTANA]);
    if (estadoActual !== nuevoEstado) {
      const patch = {};
      patch[COLS_VENTANAS.ESTADO_VENTANA] = nuevoEstado;
      updateRowByRowNum(hojaDatos, fila._row, patch, tabla.headerMap);
      actualizadas++;
    }
  });

  console.log(`[Workflow] ${actualizadas} ventanas actualizadas a "${nuevoEstado}".`);
  return actualizadas;
}