/**
 * ==============================================================================
 * ARCHIVO: InventoryManager.gs
 * Gestión transaccional del inventario y generación de retales (por cabeceras)
 * ==============================================================================
 */

/**
 * Encuentra el entero positivo más bajo que no esté presente en el conjunto.
 */
function encontrarNumeroMasBajo(numerosUsados) {
  let numeroNuevo = 1;
  while (numerosUsados.has(numeroNuevo)) {
    numeroNuevo++;
  }
  return numeroNuevo;
}

/**
 * Construye el mapa de números de etiqueta ya ocupados por cada `codigoEtiqueta`.
 */
function cargarEtiquetasUsadasDesdeFilas(filasInventario) {
  const etiquetasPorCodigo = new Map();
  const codigoPorNombre = new Map();
  TODOS_PERFILES.forEach(p => {
    codigoPorNombre.set(p.nombre, p.codigoEtiqueta);
  });

  filasInventario.forEach(fila => {
    const nombrePerfil = limpiarTexto(fila[COLS_INVENTARIO.PERFIL]);
    const etiqueta = limpiarTexto(fila[COLS_INVENTARIO.ETIQUETA]);
    if (!nombrePerfil || !etiqueta) return;

    const codigo = codigoPorNombre.get(nombrePerfil);
    if (!codigo) return;

    const regex = new RegExp(`^${codigo}(\\d+)$`);
    const match = etiqueta.match(regex);
    if (match) {
      const numero = parseInt(match[1], 10);
      if (!etiquetasPorCodigo.has(codigo)) {
        etiquetasPorCodigo.set(codigo, new Set());
      }
      etiquetasPorCodigo.get(codigo).add(numero);
    }
  });

  return etiquetasPorCodigo;
}

/**
 * Actualiza 'Inventario' de forma atómica y por cabeceras:
 * 1. Descuenta por ID_Material las barras reales consumidas.
 * 2. Elimina retales/almacenables con cantidad <= 0 (conserva siempre Barras Nuevas).
 * 3. Inserta los nuevos retales/almacenables con longitud numérica pura y etiqueta única
 *    usando `codigoEtiqueta` (evita la colisión MLG-IZQ / MLG-DER).
 */
function actualizarInventario(ss, materialUsado, nuevosRestos) {
  console.log('[InventoryManager] Actualizando Inventario...');
  const hojaInv = getSheetOrThrow(ss, HOJAS.INVENTARIO);
  const colsRequeridas = [
    COLS_INVENTARIO.ID_MATERIAL,
    COLS_INVENTARIO.SERIE,
    COLS_INVENTARIO.PERFIL,
    COLS_INVENTARIO.TIPO,
    COLS_INVENTARIO.LONGITUD,
    COLS_INVENTARIO.CANTIDAD,
    COLS_INVENTARIO.ETIQUETA,
    COLS_INVENTARIO.FECHA_CREACION
  ];

  const tabla = readTable(hojaInv, colsRequeridas);

  // 1. Contabilizar consumo real por ID_Material
  const consumoPorId = new Map();
  (materialUsado || []).forEach(barra => {
    if (barra.esVirtual || !barra.idMaterial) return;
    consumoPorId.set(barra.idMaterial, (consumoPorId.get(barra.idMaterial) || 0) + 1);
  });

  // 2. Descontar y compactar filas (eliminar restos agotados, conservar Barras Nuevas)
  const filasResultantes = [];
  tabla.rows.forEach(fila => {
    const idMat = limpiarTexto(fila[COLS_INVENTARIO.ID_MATERIAL]);
    const tipo = limpiarTexto(fila[COLS_INVENTARIO.TIPO]);
    let cantidad = parseInt(parseNumero(fila[COLS_INVENTARIO.CANTIDAD]), 10);
    if (isNaN(cantidad)) cantidad = 0;

    if (consumoPorId.has(idMat)) {
      const aDescontar = consumoPorId.get(idMat);
      const consumido = Math.min(cantidad, aDescontar);
      cantidad -= consumido;
      const pendiente = aDescontar - consumido;
      if (pendiente > 0) {
        consumoPorId.set(idMat, pendiente);
      } else {
        consumoPorId.delete(idMat);
      }
    }

    if (cantidad > 0 || tipo === TIPOS_MATERIAL.BARRA_NUEVA) {
      const limpia = Object.assign({}, fila);
      delete limpia._row;
      limpia[COLS_INVENTARIO.CANTIDAD] = Math.max(0, cantidad);
      const longNum = parseNumero(fila[COLS_INVENTARIO.LONGITUD]);
      if (!isNaN(longNum)) {
        limpia[COLS_INVENTARIO.LONGITUD] = redondear1(longNum);
      }
      filasResultantes.push(limpia);
    }
  });

  // 3. Dar de alta nuevos retales / almacenables con etiquetas únicas
  const etiquetasUsadas = cargarEtiquetasUsadasDesdeFilas(filasResultantes);
  const fechaHoy = new Date();
  const restosCreados = [];

  (nuevosRestos || []).forEach(resto => {
    const perfilInfo = obtenerPerfilPorNombre(resto.perfil);
    if (!perfilInfo) return;

    const prefijoTipo = resto.tipo === TIPOS_MATERIAL.RETAL ? 'R' : 'A';
    const codigo = perfilInfo.codigoEtiqueta;
    const serie = perfilInfo.serie || SERIE_GP60;

    if (!etiquetasUsadas.has(codigo)) {
      etiquetasUsadas.set(codigo, new Set());
    }
    const numerosUsados = etiquetasUsadas.get(codigo);
    const numeroNuevo = encontrarNumeroMasBajo(numerosUsados);
    numerosUsados.add(numeroNuevo);

    const nuevaEtiqueta = `${codigo}${numeroNuevo}`;
    const nuevoId = `${prefijoTipo}_${serie}-${nuevaEtiqueta}`;

    const nuevaFila = {};
    nuevaFila[COLS_INVENTARIO.ID_MATERIAL] = nuevoId;
    nuevaFila[COLS_INVENTARIO.SERIE] = serie;
    nuevaFila[COLS_INVENTARIO.PERFIL] = resto.perfil;
    nuevaFila[COLS_INVENTARIO.TIPO] = resto.tipo;
    nuevaFila[COLS_INVENTARIO.LONGITUD] = redondear1(resto.longitud);
    nuevaFila[COLS_INVENTARIO.CANTIDAD] = 1;
    nuevaFila[COLS_INVENTARIO.ETIQUETA] = nuevaEtiqueta;
    nuevaFila[COLS_INVENTARIO.FECHA_CREACION] = fechaHoy;

    filasResultantes.push(nuevaFila);
    restosCreados.push(Object.assign({ _idBarraPlan: resto.idBarraPlan || '' }, nuevaFila));
  });

  // 4. Persistencia atómica en bloque
  replaceTableRows(hojaInv, filasResultantes, colsRequeridas);
  console.log(
    `[InventoryManager] Inventario actualizado (${filasResultantes.length} filas totales, ` +
    `${restosCreados.length} nuevos restos creados).`
  );
  return restosCreados;
}

/**
 * Comprueba si el stock de Barras Nuevas de un perfil está por debajo del mínimo configurado.
 */
function comprobarStockMinimo(ss, configPerfil, config) {
  const claveConfig = configPerfil.claveStockMin;
  const stockMinimo = config[claveConfig];
  if (stockMinimo === undefined || stockMinimo === null) return null;

  const hojaInv = getSheetOrThrow(ss, HOJAS.INVENTARIO);
  const tabla = readTable(hojaInv, [
    COLS_INVENTARIO.ID_MATERIAL,
    COLS_INVENTARIO.CANTIDAD
  ]);

  let stockRestante = 0;
  for (let i = 0; i < tabla.rows.length; i++) {
    const idFila = limpiarTexto(tabla.rows[i][COLS_INVENTARIO.ID_MATERIAL]);
    if (idFila === configPerfil.id) {
      const val = parseNumero(tabla.rows[i][COLS_INVENTARIO.CANTIDAD]);
      stockRestante = isNaN(val) ? 0 : val;
      break;
    }
  }

  if (stockRestante < stockMinimo) {
    const faltan = stockMinimo - stockRestante;
    return `STOCK BAJO (${configPerfil.nombre}): quedan ${stockRestante} barras (mínimo ${stockMinimo}, pedir ${faltan}).`;
  }
  return null;
}