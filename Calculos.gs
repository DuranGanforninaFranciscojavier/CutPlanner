/**
 * ==============================================================================
 * ARCHIVO: Calculos.gs
 * Motor puro de despiece y descuentos para Corredera GP-60 (Opción B)
 * ==============================================================================
 * Todas las fórmulas de fila viven aquí y se escriben como valores puros en
 * Google Sheets (cero fórmulas arrastradas en celdas).
 */

/**
 * Fórmulas de perfiles para Corredera 2 Hojas.
 * L = Ancho_Corte, H = Alto_Corte (NO hueco luz).
 */
function formulas2Hojas(L, H) {
  return {
    Marco_Superior: redondear1(L - 37),
    Marco_Inferior: redondear1(L - 37),
    Marco_Lateral: redondear1(H),
    Hoja_Lateral: redondear1(H - 55),
    Hoja_Central: redondear1(H - 55),
    Hoja_Ruedas: redondear1(L / 2 - 14.5)
  };
}

/**
 * Fórmulas de perfiles para Corredera Compacto (con persiana).
 * L = Ancho_Corte, H = Alto_Corte, T = Altura_Testero.
 */
function formulasCompacto(L, H, T) {
  return {
    Marco_Superior: redondear1(L - 90),
    Marco_Inferior: redondear1(L - 90),
    Marco_Lateral: redondear1(H - T),
    Hoja_Lateral: redondear1(H - T - 55),
    Hoja_Central: redondear1(H - T - 55),
    Hoja_Ruedas: redondear1(L / 2 - 40)
  };
}

/**
 * Calcula el despiece completo de una ventana GP-60 a partir de sus medidas
 * de hueco luz, tipo de perfil, altura de testero y parámetros de Configuración.
 *
 * @param {Object} ventana - Objeto leído desde Corredera_GP-60 por cabeceras.
 * @param {Object} config  - Configuración cargada por leerConfiguracion(ss).
 * @returns {{ok: boolean, valores: Object|null, error: string|null}}
 */
function calcularDespieceVentana(ventana, config) {
  const anchoLuz = parseNumero(ventana[COLS_VENTANAS.ANCHO_LUZ]);
  const altoLuz = parseNumero(ventana[COLS_VENTANAS.ALTO_LUZ]);
  const tipo = limpiarTexto(ventana[COLS_VENTANAS.TIPO_PERFIL]);
  const testero = parseNumero(ventana[COLS_VENTANAS.ALTURA_TESTERO]);

  if (isNaN(anchoLuz) || anchoLuz <= 0 || isNaN(altoLuz) || altoLuz <= 0) {
    return { ok: false, valores: null, error: 'Ancho_Luz y Alto_Luz deben ser mayores que 0.' };
  }

  const descuentoVentana = config.Descuento_Ventana;
  const descuentoCristal = config.Descuento_Cristal;

  const anchoCorte = redondear1(anchoLuz - descuentoVentana);
  const altoCorte = redondear1(altoLuz - descuentoVentana);

  if (anchoCorte <= 0 || altoCorte <= 0) {
    return { ok: false, valores: null, error: 'Las medidas de corte resultantes deben ser positivas.' };
  }

  let perfiles = null;
  const tipoNorm = tipo.toUpperCase();

  if (tipoNorm === '2 HOJAS') {
    perfiles = formulas2Hojas(anchoCorte, altoCorte);
  } else if (tipoNorm === 'COMPACTO') {
    if (isNaN(testero) || testero <= 0) {
      return { ok: false, valores: null, error: 'Altura_Testero es obligatoria para tipo Compacto.' };
    }
    perfiles = formulasCompacto(anchoCorte, altoCorte, testero);
  } else {
    return { ok: false, valores: null, error: `Tipo_Perfil no soportado: "${tipo}".` };
  }

  // Cristales y atajo MHL (fórmulas unificadas con Descuento_Cristal de Configuración)
  const anchoCristal = redondear1(perfiles.Hoja_Ruedas - 56 - descuentoCristal);
  const altoCristal = redondear1(perfiles.Hoja_Central - 104 + 28 - descuentoCristal);
  const medioHojaLateral = redondear1(perfiles.Hoja_Lateral / 2);

  const valores = {};
  valores[COLS_VENTANAS.ANCHO_CORTE] = anchoCorte;
  valores[COLS_VENTANAS.ALTO_CORTE] = altoCorte;
  valores[COLS_VENTANAS.MARCO_SUPERIOR] = perfiles.Marco_Superior;
  valores[COLS_VENTANAS.MARCO_INFERIOR] = perfiles.Marco_Inferior;
  valores[COLS_VENTANAS.MARCO_LATERAL] = perfiles.Marco_Lateral;
  valores[COLS_VENTANAS.HOJA_LATERAL] = perfiles.Hoja_Lateral;
  valores[COLS_VENTANAS.HOJA_CENTRAL] = perfiles.Hoja_Central;
  valores[COLS_VENTANAS.HOJA_RUEDAS] = perfiles.Hoja_Ruedas;
  valores[COLS_VENTANAS.ANCHO_CRISTAL] = anchoCristal > 0 ? anchoCristal : '';
  valores[COLS_VENTANAS.ALTO_CRISTAL] = altoCristal > 0 ? altoCristal : '';
  valores[COLS_VENTANAS.MEDIO_HOJA_LATERAL] = medioHojaLateral > 0 ? medioHojaLateral : '';

  return { ok: true, valores: valores, error: null };
}

/**
 * Comprueba si una ventana ya tiene todas sus medidas de perfiles calculadas.
 */
function ventanaTieneDespieceCalculado(ventana) {
  const camposPerfil = [
    COLS_VENTANAS.MARCO_SUPERIOR,
    COLS_VENTANAS.MARCO_INFERIOR,
    COLS_VENTANAS.MARCO_LATERAL,
    COLS_VENTANAS.HOJA_LATERAL,
    COLS_VENTANAS.HOJA_CENTRAL,
    COLS_VENTANAS.HOJA_RUEDAS
  ];
  return camposPerfil.every(c => {
    const v = parseNumero(ventana[c]);
    return !isNaN(v) && v > 0;
  });
}

/**
 * Recalcula y persiste el despiece de una ventana concreta por Id_Ventana.
 */
function recalcularVentanaEnHoja(ss, idVentana, configOpcional) {
  const config = configOpcional || leerConfiguracion(ss);
  const hoja = getSheetOrThrow(ss, HOJAS.VENTANAS_GP60);
  const tabla = readTable(hoja, [
    COLS_VENTANAS.ID_VENTANA,
    COLS_VENTANAS.ANCHO_LUZ,
    COLS_VENTANAS.ALTO_LUZ,
    COLS_VENTANAS.TIPO_PERFIL
  ]);

  const idBuscado = limpiarTexto(idVentana);
  const fila = tabla.rows.find(r => limpiarTexto(r[COLS_VENTANAS.ID_VENTANA]) === idBuscado);
  if (!fila) {
    return { ok: false, idVentana: idBuscado, error: `No existe la ventana "${idBuscado}".` };
  }

  const calculo = calcularDespieceVentana(fila, config);
  if (!calculo.ok) {
    return { ok: false, idVentana: idBuscado, error: calculo.error };
  }

  const patch = Object.assign({}, calculo.valores);
  if (limpiarTexto(fila[COLS_VENTANAS.SERIE]) === '') {
    patch[COLS_VENTANAS.SERIE] = SERIE_GP60;
  }
  if (limpiarTexto(fila[COLS_VENTANAS.ESTADO_VENTANA]) === '') {
    patch[COLS_VENTANAS.ESTADO_VENTANA] = ESTADOS_VENTANA.PENDIENTE;
  }

  updateRowByRowNum(hoja, fila._row, patch, tabla.headerMap);
  return { ok: true, idVentana: idBuscado, valores: patch, error: null };
}

/**
 * Recalcula en bloque ventanas de un proyecto (o todas las pendientes si nombreProyecto es vacío).
 */
function recalcularVentanasEnHoja(ss, nombreProyecto, soloPendientes, configOpcional) {
  const config = configOpcional || leerConfiguracion(ss);
  const hoja = getSheetOrThrow(ss, HOJAS.VENTANAS_GP60);
  const tabla = readTable(hoja, [
    COLS_VENTANAS.ID_VENTANA,
    COLS_VENTANAS.NOMBRE_PROYECTO,
    COLS_VENTANAS.ANCHO_LUZ,
    COLS_VENTANAS.ALTO_LUZ,
    COLS_VENTANAS.TIPO_PERFIL,
    COLS_VENTANAS.ESTADO_VENTANA
  ]);

  const proyectoFiltro = limpiarTexto(nombreProyecto).toUpperCase();
  let actualizadas = 0;
  const errores = [];

  tabla.rows.forEach(fila => {
    const id = limpiarTexto(fila[COLS_VENTANAS.ID_VENTANA]);
    if (!id) return;

    if (proyectoFiltro !== '') {
      const proyFila = limpiarTexto(fila[COLS_VENTANAS.NOMBRE_PROYECTO]).toUpperCase();
      if (proyFila !== proyectoFiltro) return;
    }

    if (soloPendientes && !esVentanaPendiente(fila)) return;

    const calculo = calcularDespieceVentana(fila, config);
    if (!calculo.ok) {
      errores.push(`${id}: ${calculo.error}`);
      return;
    }

    const patch = Object.assign({}, calculo.valores);
    if (limpiarTexto(fila[COLS_VENTANAS.SERIE]) === '') {
      patch[COLS_VENTANAS.SERIE] = SERIE_GP60;
    }
    if (limpiarTexto(fila[COLS_VENTANAS.ESTADO_VENTANA]) === '') {
      patch[COLS_VENTANAS.ESTADO_VENTANA] = ESTADOS_VENTANA.PENDIENTE;
    }

    updateRowByRowNum(hoja, fila._row, patch, tabla.headerMap);
    actualizadas++;
  });

  return { ok: errores.length === 0, actualizadas: actualizadas, errores: errores };
}
