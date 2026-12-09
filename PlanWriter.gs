/**
 * ==============================================================================
 * ARCHIVO: PlanWriter.gs
 * Escritura relacional del plan de corte en Plan_Barras y Plan_Cortes_Detalle
 * ==============================================================================
 * - Plan_Barras: 1 fila por barra asignada (PK única ID_Barra_Plan + ID_Trabajo).
 * - Plan_Cortes_Detalle: 1 fila por pieza/corte individual (PK única ID_Corte).
 */

/**
 * Clasifica un resto en Desechable, Retal o Almacenable según los límites efectivos.
 */
function clasificarResto(restoMm, limites) {
  if (restoMm < limites.limiteDesechable) {
    return CLASIFICACIONES_RESTO.DESECHABLE;
  }
  if (restoMm >= limites.limiteAlmacenable) {
    return CLASIFICACIONES_RESTO.ALMACENABLE;
  }
  if (restoMm >= limites.limiteRetal) {
    return CLASIFICACIONES_RESTO.RETAL;
  }
  return CLASIFICACIONES_RESTO.DESECHABLE;
}

/**
 * Calcula el resto real final de una barra de forma coherente con Optimizer.gs.
 */
function calcularRestoRealBarra(barra, config) {
  const sumaCortes = barra.cortes.reduce((sum, c) => sum + c.medida, 0);
  const desperdicioCortes = barra.cortes.length * config.Desperdicio_por_Corte;
  const esBarraNueva = barra.esVirtual || barra.tipo === TIPOS_MATERIAL.BARRA_NUEVA;
  const saneoAplicado = esBarraNueva ? config.Saneo : 0;
  const resto = barra.longitud - saneoAplicado - sumaCortes - desperdicioCortes;
  return redondear1(Math.max(0, resto));
}

/**
 * Escribe las barras y los cortes individuales de un perfil en sus tablas relacionales.
 * Devuelve también las filas registradas en memoria para alimentar a TaskCompiler.gs.
 */
function escribirPlanRelacional(ss, params) {
  const solucion = params.solucion;
  const configPerfil = params.configPerfil;
  const idLote = params.idLote;
  const idTrabajo = limpiarTexto(params.idTrabajo);
  const nombreProyecto = params.nombreProyecto;
  const modoEjecucion = params.modoEjecucion;
  const config = params.config;
  const fechaPlan = params.fechaPlan || new Date();

  const hojaBarras = getSheetOrThrow(ss, HOJAS.PLAN_BARRAS);
  const hojaDetalle = getSheetOrThrow(ss, HOJAS.PLAN_DETALLE);
  const limites = obtenerLimitesPerfil(config, configPerfil);

  const filasBarras = [];
  const filasCortes = [];
  const nuevosRestos = [];
  const materialUsado = [];

  const sufijoLote = idLote.replace(/^LOTE-/, '');
  const codigo = configPerfil.codigoEtiqueta;

  solucion.forEach((barra, idxBarra) => {
    const numBarraStr = String(idxBarra + 1).padStart(2, '0');
    const idBarraPlan = `PB-${sufijoLote}-${codigo}-${numBarraStr}`;
    const restoMm = calcularRestoRealBarra(barra, config);
    const clasificacion = clasificarResto(restoMm, limites);

    materialUsado.push(barra);

    if (
      clasificacion === CLASIFICACIONES_RESTO.RETAL ||
      clasificacion === CLASIFICACIONES_RESTO.ALMACENABLE
    ) {
      nuevosRestos.push({
        idBarraPlan: idBarraPlan,
        perfil: configPerfil.nombre,
        longitud: restoMm,
        tipo:
          clasificacion === CLASIFICACIONES_RESTO.RETAL
            ? TIPOS_MATERIAL.RETAL
            : TIPOS_MATERIAL.ALMACENABLE
      });
    }

    const filaBarra = {};
    filaBarra[COLS_PLAN_BARRAS.ID_BARRA_PLAN] = idBarraPlan;
    filaBarra[COLS_PLAN_BARRAS.ID_LOTE] = idLote;
    filaBarra[COLS_PLAN_BARRAS.ID_TRABAJO] = idTrabajo;
    filaBarra[COLS_PLAN_BARRAS.NOMBRE_PROYECTO] = nombreProyecto;
    filaBarra[COLS_PLAN_BARRAS.SERIE] = barra.serie || configPerfil.serie;
    filaBarra[COLS_PLAN_BARRAS.PERFIL] = configPerfil.nombre;
    filaBarra[COLS_PLAN_BARRAS.ID_MATERIAL] = barra.idMaterial || barra.etiquetaMaterial;
    filaBarra[COLS_PLAN_BARRAS.ETIQUETA_MATERIAL] = barra.etiquetaMaterial;
    filaBarra[COLS_PLAN_BARRAS.TIPO_MATERIAL] = barra.tipo;
    filaBarra[COLS_PLAN_BARRAS.LONG_INICIAL] = redondear1(barra.longitud);
    filaBarra[COLS_PLAN_BARRAS.RESTO_MM] = restoMm;
    filaBarra[COLS_PLAN_BARRAS.CLASIFICACION_RESTO] = clasificacion;
    filaBarra[COLS_PLAN_BARRAS.MODO_EJECUCION] = modoEjecucion;
    filaBarra[COLS_PLAN_BARRAS.ESTADO_BARRA] = ESTADOS_BARRA.PENDIENTE;
    filaBarra[COLS_PLAN_BARRAS.FECHA_PLAN] = fechaPlan;
    filaBarra[COLS_PLAN_BARRAS.ID_MATERIAL_REAL] = '';
    filaBarra[COLS_PLAN_BARRAS.NOTA_MATERIAL] = '';
    filasBarras.push(filaBarra);

    barra.cortes.forEach((corte, idxCorte) => {
      const numCorteStr = String(idxCorte + 1).padStart(2, '0');
      const idCorte = `CT-${sufijoLote}-${codigo}-${numBarraStr}-${numCorteStr}`;

      const filaCorte = {};
      filaCorte[COLS_PLAN_DETALLE.ID_CORTE] = idCorte;
      filaCorte[COLS_PLAN_DETALLE.ID_BARRA_PLAN] = idBarraPlan;
      filaCorte[COLS_PLAN_DETALLE.ID_TRABAJO] = idTrabajo;
      filaCorte[COLS_PLAN_DETALLE.ID_VENTANA] = corte.idVentana;
      filaCorte[COLS_PLAN_DETALLE.NOMBRE_PROYECTO] = corte.proyecto || nombreProyecto;
      filaCorte[COLS_PLAN_DETALLE.ETIQUETA_VENTANA] = corte.etiqueta;
      filaCorte[COLS_PLAN_DETALLE.SERIE] = corte.serie || configPerfil.serie;
      filaCorte[COLS_PLAN_DETALLE.PERFIL] = configPerfil.nombre;
      filaCorte[COLS_PLAN_DETALLE.MEDIDA_MM] = redondear1(corte.medida);
      filaCorte[COLS_PLAN_DETALLE.ESTADO_CORTE] = ESTADOS_CORTE.PENDIENTE;
      filaCorte[COLS_PLAN_DETALLE.FECHA_CORTE] = '';
      filasCortes.push(filaCorte);
    });
  });

  const barrasCreadas = appendObjects(hojaBarras, filasBarras, [
    COLS_PLAN_BARRAS.ID_BARRA_PLAN,
    COLS_PLAN_BARRAS.ID_LOTE,
    COLS_PLAN_BARRAS.NOMBRE_PROYECTO,
    COLS_PLAN_BARRAS.PERFIL,
    COLS_PLAN_BARRAS.RESTO_MM
  ]);

  const cortesCreados = appendObjects(hojaDetalle, filasCortes, [
    COLS_PLAN_DETALLE.ID_CORTE,
    COLS_PLAN_DETALLE.ID_BARRA_PLAN,
    COLS_PLAN_DETALLE.ID_VENTANA,
    COLS_PLAN_DETALLE.PERFIL,
    COLS_PLAN_DETALLE.MEDIDA_MM,
    COLS_PLAN_DETALLE.ESTADO_CORTE
  ]);

  console.log(
    `[PlanWriter] ${configPerfil.nombre}: ${barrasCreadas} barras y ${cortesCreados} cortes registrados.`
  );

  return {
    nuevosRestos: nuevosRestos,
    materialUsado: materialUsado,
    barrasRegistradas: filasBarras,
    cortesRegistrados: filasCortes,
    barrasCreadas: barrasCreadas,
    cortesCreados: cortesCreados
  };
}
