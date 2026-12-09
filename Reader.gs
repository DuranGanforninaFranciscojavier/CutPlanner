/**
 * ==============================================================================
 * ARCHIVO: Reader.gs
 * Lectura de Configuración, Trabajos, Inventario, Plantillas, Guías y Ventanas
 * ==============================================================================
 */

/**
 * Lee la hoja 'Configuración' por cabeceras (Clave, Valor) y valida parámetros críticos.
 * Longitud_Util = Longitud_Barra_Nueva - Saneo (el disco se suma en cada corte).
 */
function leerConfiguracion(ss) {
  console.log('[Reader] Leyendo Configuración...');
  const hojaConfig = getSheetOrThrow(ss, HOJAS.CONFIG);
  const tabla = readTable(hojaConfig, [COLS_CONFIG.CLAVE, COLS_CONFIG.VALOR]);
  const configObj = {};

  tabla.rows.forEach(fila => {
    const key = limpiarTexto(fila[COLS_CONFIG.CLAVE]);
    const rawVal = fila[COLS_CONFIG.VALOR];
    if (key === '' || rawVal === '' || rawVal === null || rawVal === undefined) return;

    const cleanKey = key.replace(/\s+/g, '_');
    const num = parseNumero(rawVal);
    configObj[cleanKey] = !isNaN(num) ? num : limpiarTexto(rawVal);
  });

  const parametrosRequeridos = [
    'Longitud_Barra_Nueva',
    'Saneo',
    'Desperdicio_por_Corte',
    'Descuento_Ventana',
    'Descuento_Cristal',
    'Limite_Desechable',
    'Limite_Retal',
    'Limite_Almacenable'
  ];

  const faltantes = parametrosRequeridos.filter(param => configObj[param] === undefined);
  if (faltantes.length > 0) {
    throw new Error(`Faltan valores clave en '${HOJAS.CONFIG}': ${faltantes.join(', ')}`);
  }

  configObj.Longitud_Util = configObj.Longitud_Barra_Nueva - configObj.Saneo;
  console.log(
    `[Reader] Config cargada: Barra=${configObj.Longitud_Barra_Nueva}mm, Saneo=${configObj.Saneo}mm, ` +
    `Disco=${configObj.Desperdicio_por_Corte}mm -> Longitud Útil=${configObj.Longitud_Util}mm`
  );
  return configObj;
}

/**
 * Busca una cabecera de trabajo en la tabla 'Trabajos' por ID_Trabajo.
 */
function leerTrabajoPorId(ss, idTrabajo) {
  const hoja = getSheetOrThrow(ss, HOJAS.TRABAJOS);
  const tabla = readTable(hoja, [
    COLS_TRABAJOS.ID_TRABAJO,
    COLS_TRABAJOS.NOMBRE_PROYECTO,
    COLS_TRABAJOS.MODO_EJECUCION,
    COLS_TRABAJOS.ESTADO_TRABAJO
  ]);

  const idBuscado = limpiarTexto(idTrabajo);
  const trabajo = tabla.rows.find(
    r => limpiarTexto(r[COLS_TRABAJOS.ID_TRABAJO]) === idBuscado
  );
  return { hoja: hoja, headerMap: tabla.headerMap, trabajo: trabajo || null };
}

/**
 * Lee las plantillas de tareas activas para una serie, ordenadas por Orden_Base ASC.
 */
function leerPlantillaTareas(ss, serie) {
  const hoja = getSheetOrThrow(ss, HOJAS.PLANTILLA_TAREAS);
  const tabla = readTable(hoja, [
    COLS_PLANTILLA.ID_PLANTILLA,
    COLS_PLANTILLA.SERIE,
    COLS_PLANTILLA.ORDEN_BASE,
    COLS_PLANTILLA.FASE,
    COLS_PLANTILLA.ESTACION,
    COLS_PLANTILLA.ALCANCE,
    COLS_PLANTILLA.TIPO_BLOQUE,
    COLS_PLANTILLA.TIPO_PASO,
    COLS_PLANTILLA.CONDICION,
    COLS_PLANTILLA.TITULO_PLANTILLA,
    COLS_PLANTILLA.ACTIVO
  ]);

  const serieFiltro = limpiarTexto(serie).toUpperCase();
  const activas = tabla.rows.filter(r => {
    const activo = limpiarTexto(r[COLS_PLANTILLA.ACTIVO]).toUpperCase();
    if (activo !== 'SI' && activo !== 'TRUE' && activo !== '1') return false;
    if (serieFiltro !== '') {
      const sFila = limpiarTexto(r[COLS_PLANTILLA.SERIE]).toUpperCase();
      if (sFila !== serieFiltro && sFila !== 'TODAS') return false;
    }
    return true;
  });

  activas.sort((a, b) => {
    const oa = parseNumero(a[COLS_PLANTILLA.ORDEN_BASE]) || 0;
    const ob = parseNumero(b[COLS_PLANTILLA.ORDEN_BASE]) || 0;
    return oa - ob;
  });

  return activas;
}

/**
 * Lee el catálogo de guías técnicas como Map(ID_Guia -> objeto).
 */
function leerGuiasTecnicas(ss) {
  const mapa = new Map();
  const hoja = ss.getSheetByName(HOJAS.GUIAS);
  if (!hoja) return mapa;

  const tabla = readTable(hoja, [COLS_GUIAS.ID_GUIA, COLS_GUIAS.TITULO]);
  tabla.rows.forEach(r => {
    const id = limpiarTexto(r[COLS_GUIAS.ID_GUIA]);
    if (id) mapa.set(id, r);
  });
  return mapa;
}

/**
 * Lee la hoja 'Inventario' por cabeceras y expande cada registro según su Cantidad.
 */
function leerInventario(ss) {
  console.log('[Reader] Leyendo Inventario...');
  const hojaInv = getSheetOrThrow(ss, HOJAS.INVENTARIO);
  const tabla = readTable(hojaInv, [
    COLS_INVENTARIO.ID_MATERIAL,
    COLS_INVENTARIO.SERIE,
    COLS_INVENTARIO.PERFIL,
    COLS_INVENTARIO.TIPO,
    COLS_INVENTARIO.LONGITUD,
    COLS_INVENTARIO.CANTIDAD,
    COLS_INVENTARIO.ETIQUETA
  ]);

  const inventario = [];
  tabla.rows.forEach(fila => {
    const cantidad = parseInt(parseNumero(fila[COLS_INVENTARIO.CANTIDAD]), 10);
    const longitud = parseNumero(fila[COLS_INVENTARIO.LONGITUD]);
    if (isNaN(cantidad) || cantidad <= 0 || isNaN(longitud) || longitud <= 0) return;

    const idMaterial = limpiarTexto(fila[COLS_INVENTARIO.ID_MATERIAL]);
    const serie = limpiarTexto(fila[COLS_INVENTARIO.SERIE]) || SERIE_GP60;
    const perfil = limpiarTexto(fila[COLS_INVENTARIO.PERFIL]);
    const tipo = limpiarTexto(fila[COLS_INVENTARIO.TIPO]);
    const etiqueta = limpiarTexto(fila[COLS_INVENTARIO.ETIQUETA]) || idMaterial;

    for (let j = 0; j < cantidad; j++) {
      inventario.push({
        filaInventario: fila._row,
        idMaterial: idMaterial,
        etiquetaMaterial: etiqueta,
        serie: serie,
        perfil: perfil,
        longitud: longitud,
        tipo: tipo,
        esVirtual: false
      });
    }
  });

  console.log(`[Reader] Inventario cargado: ${inventario.length} barras disponibles.`);
  return inventario;
}

/**
 * Determina si una ventana está pendiente de planificar.
 */
function esVentanaPendiente(ventana) {
  const estado = ventana[COLS_VENTANAS.ESTADO_VENTANA];
  if (estado === false || estado === 0 || estado === null || estado === undefined) return true;
  if (estado === true || estado === 1) return false;
  const texto = limpiarTexto(estado).toUpperCase();
  return texto === '' || texto === 'FALSE' || texto === ESTADOS_VENTANA.PENDIENTE.toUpperCase();
}

/**
 * Lee ventanas pendientes de 'Corredera_GP-60' en una sola lectura.
 * Acepta un string (nombreProyecto) o un objeto { idTrabajo, nombreProyecto }.
 */
function leerVentanasPendientes(ss, filtro) {
  const hojaDatos = getSheetOrThrow(ss, HOJAS.VENTANAS_GP60);
  const tabla = readTable(hojaDatos, [
    COLS_VENTANAS.ID_VENTANA,
    COLS_VENTANAS.NOMBRE_PROYECTO,
    COLS_VENTANAS.ETIQUETA,
    COLS_VENTANAS.HUECO_CRISTAL,
    COLS_VENTANAS.TIPO_PERFIL,
    COLS_VENTANAS.ANCHO_LUZ,
    COLS_VENTANAS.ALTO_LUZ,
    COLS_VENTANAS.ESTADO_VENTANA
  ]);

  let filtroIdTrabajo = '';
  let filtroProyecto = '';

  if (typeof filtro === 'string') {
    filtroProyecto = limpiarTexto(filtro).toUpperCase();
  } else if (filtro && typeof filtro === 'object') {
    filtroIdTrabajo = limpiarTexto(filtro.idTrabajo).toUpperCase();
    filtroProyecto = limpiarTexto(filtro.nombreProyecto).toUpperCase();
  }

  const pendientes = [];
  tabla.rows.forEach(fila => {
    if (!esVentanaPendiente(fila)) return;

    const id = limpiarTexto(fila[COLS_VENTANAS.ID_VENTANA]);
    const ancho = parseNumero(fila[COLS_VENTANAS.ANCHO_LUZ]);
    const alto = parseNumero(fila[COLS_VENTANAS.ALTO_LUZ]);
    if (!id || isNaN(ancho) || ancho <= 0 || isNaN(alto) || alto <= 0) return;

    if (filtroIdTrabajo !== '') {
      const idTrbFila = limpiarTexto(fila[COLS_VENTANAS.ID_TRABAJO]).toUpperCase();
      if (idTrbFila !== '') {
        if (idTrbFila !== filtroIdTrabajo) return;
      } else if (filtroProyecto !== '') {
        const proyFila = limpiarTexto(fila[COLS_VENTANAS.NOMBRE_PROYECTO]).toUpperCase();
        if (proyFila !== filtroProyecto) return;
      } else {
        return;
      }
    } else if (filtroProyecto !== '') {
      const proyFila = limpiarTexto(fila[COLS_VENTANAS.NOMBRE_PROYECTO]).toUpperCase();
      if (proyFila !== filtroProyecto) return;
    }

    pendientes.push(fila);
  });

  return { hoja: hojaDatos, headerMap: tabla.headerMap, ventanas: pendientes };
}

/**
 * Extrae y multiplica los cortes pendientes para un perfil dado a partir de
 * la lista en memoria de ventanas pendientes.
 */
function extraerCortesPorPerfil(ventanas, configPerfil) {
  const cortes = [];
  const cortesParaHuella = [];

  let tiposValidos = null;
  if (configPerfil.tipoRequerido && configPerfil.tipoRequerido.length > 0) {
    tiposValidos = configPerfil.tipoRequerido.map(t => limpiarTexto(t).toUpperCase());
  }

  const huecoRequerido = configPerfil.huecoRequerido
    ? limpiarTexto(configPerfil.huecoRequerido).toUpperCase()
    : null;

  ventanas.forEach(ventana => {
    if (tiposValidos) {
      const tipoFila = limpiarTexto(ventana[COLS_VENTANAS.TIPO_PERFIL]).toUpperCase();
      if (!tiposValidos.includes(tipoFila)) return;
    }

    if (huecoRequerido) {
      const huecoFila = limpiarTexto(ventana[COLS_VENTANAS.HUECO_CRISTAL]).toUpperCase();
      if (huecoFila !== huecoRequerido) return;
    }

    const medida = parseNumero(ventana[configPerfil.headerCorte]);
    const idVentana = limpiarTexto(ventana[COLS_VENTANAS.ID_VENTANA]);
    const etiqueta = limpiarTexto(ventana[COLS_VENTANAS.ETIQUETA]) || idVentana;
    const proyecto = limpiarTexto(ventana[COLS_VENTANAS.NOMBRE_PROYECTO]) || 'SIN_PROYECTO';
    const serie = limpiarTexto(ventana[COLS_VENTANAS.SERIE]) || configPerfil.serie;

    if (!isNaN(medida) && medida > 0 && idVentana) {
      for (let j = 0; j < configPerfil.multiplicador; j++) {
        cortes.push({
          idVentana: idVentana,
          etiqueta: etiqueta,
          proyecto: proyecto,
          serie: serie,
          medida: medida,
          perfil: configPerfil.nombre
        });
        cortesParaHuella.push(medida);
      }
    }
  });

  cortes.sort((a, b) => b.medida - a.medida);
  cortesParaHuella.sort((a, b) => a - b);

  return {
    cortes: cortes,
    huella: cortesParaHuella.join(',')
  };
}
