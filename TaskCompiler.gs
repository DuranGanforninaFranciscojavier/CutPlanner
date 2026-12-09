/**
 * ==============================================================================
 * ARCHIVO: TaskCompiler.gs
 * Compilador de Órdenes de Trabajo (Bloques_Taller + Tareas_Taller)
 * ==============================================================================
 * Convierte Trabajos + Ventanas + Plan_Barras/Detalle + Plantilla_Tareas + Guías
 * en una cola ejecutable, pre-ordenada y sin lógica condicional para AppSheet:
 *  - Bloques_Taller: agrupadores ejecutables (OPERATIVO) y paradas de revisión
 *    obligatorias (CONTROL_CALIDAD).
 *  - Tareas_Taller: pasos atómicos con medidas resueltas, resumen breve y enlace
 *    opcional a Guias_Tecnicas (con 1 o N fotos en Guias_Imagenes).
 */

/**
 * Formatea un número con coma decimal para lectura natural en taller (es_ES).
 */
function formatearMm(valor) {
  const num = parseNumero(valor);
  if (isNaN(num)) return '';
  return String(redondear1(num)).replace('.', ',');
}

/**
 * Reemplaza variables {{CLAVE}} en una plantilla y limpia separadores vacíos.
 */
function renderizarPlantilla(texto, vars) {
  if (!texto) return '';
  let resultado = String(texto).replace(/\{\{([A-Z0-9_]+)\}\}/g, function (_, clave) {
    return vars[clave] !== undefined && vars[clave] !== null ? String(vars[clave]) : '';
  });
  // Limpiar separadores sobrantes si alguna variable (ej. NOTA) vino vacía
  resultado = resultado
    .replace(/\s*·\s*$/g, '')
    .replace(/^\s*·\s*/g, '')
    .replace(/\s*·\s*·\s*/g, ' · ')
    .replace(/\s{2,}/g, ' ')
    .trim();
  return resultado;
}

/**
 * Evalúa si una condición de Plantilla_Tareas aplica a un conjunto de ventanas.
 */
function cumpleCondicionLote(condicion, resumenLote) {
  const c = limpiarTexto(condicion).toUpperCase();
  if (c === '' || c === CONDICIONES_PLANTILLA.SIEMPRE) return true;
  if (c === CONDICIONES_PLANTILLA.SOLO_COMPACTO) return resumenLote.ventanasCompacto.length > 0;
  if (c === CONDICIONES_PLANTILLA.SOLO_2_HOJAS) return resumenLote.ventanas2Hojas.length > 0;
  if (c === CONDICIONES_PLANTILLA.SI_SOLAPE) return false; // Pendiente activar cuando se añada columna Solape
  return true;
}

/**
 * Evalúa si una condición de Plantilla_Tareas aplica a una ventana concreta.
 */
function cumpleCondicionVentana(condicion, ventana) {
  const c = limpiarTexto(condicion).toUpperCase();
  const tipo = limpiarTexto(ventana[COLS_VENTANAS.TIPO_PERFIL]).toUpperCase();
  if (c === '' || c === CONDICIONES_PLANTILLA.SIEMPRE) return true;
  if (c === CONDICIONES_PLANTILLA.SOLO_COMPACTO) return tipo === 'COMPACTO';
  if (c === CONDICIONES_PLANTILLA.SOLO_2_HOJAS) return tipo === '2 HOJAS';
  if (c === CONDICIONES_PLANTILLA.SI_SOLAPE) return false;
  return true;
}

/**
 * Construye el contexto agregado de variables del lote completo de ventanas.
 */
function construirContextoLote(ventanas) {
  const ventanasCompacto = [];
  const ventanas2Hojas = [];
  const etiquetasTodas = [];
  const listaCristales = [];
  const listaMhl = [];
  const notasCompacto = [];

  ventanas.forEach(w => {
    const etq = limpiarTexto(w[COLS_VENTANAS.ETIQUETA]) || limpiarTexto(w[COLS_VENTANAS.ID_VENTANA]);
    const tipo = limpiarTexto(w[COLS_VENTANAS.TIPO_PERFIL]).toUpperCase();
    const nota = limpiarTexto(w[COLS_VENTANAS.NOTA]);
    const cAncho = formatearMm(w[COLS_VENTANAS.ANCHO_CRISTAL]);
    const cAlto = formatearMm(w[COLS_VENTANAS.ALTO_CRISTAL]);
    const mhl = formatearMm(w[COLS_VENTANAS.MEDIO_HOJA_LATERAL]);

    etiquetasTodas.push(etq);
    if (cAncho && cAlto) {
      listaCristales.push(`${etq}: ${cAncho}×${cAlto}`);
    }
    if (mhl) {
      listaMhl.push(`${etq}: ${mhl}`);
    }
    if (tipo === 'COMPACTO') {
      ventanasCompacto.push(etq);
      if (nota) notasCompacto.push(`${etq} (${nota})`);
    } else if (tipo === '2 HOJAS') {
      ventanas2Hojas.push(etq);
    }
  });

  const totalVentanas = ventanas.length;
  const vars = {
    TOTAL_VENTANAS: totalVentanas,
    TOTAL_HOJAS_LC: totalVentanas * 4, // 2 laterales + 2 centrales por ventana
    TOTAL_ML_2H: ventanas2Hojas.length * 2,
    TOTAL_ML_COMP: ventanasCompacto.length * 2,
    ETIQUETAS_TODAS: etiquetasTodas.join(', '),
    VENTANAS_COMPACTO: ventanasCompacto.join(', '),
    VENTANAS_2H: ventanas2Hojas.join(', '),
    LISTA_CRISTALES: listaCristales.join(' | '),
    LISTA_MHL: listaMhl.join(' | '),
    NOTAS_COMPACTO: notasCompacto.length > 0 ? `· Notas: ${notasCompacto.join(', ')}` : ''
  };

  return {
    ventanasCompacto: ventanasCompacto,
    ventanas2Hojas: ventanas2Hojas,
    vars: vars
  };
}

/**
 * Construye las variables de plantilla para una ventana individual.
 */
function construirVarsVentana(ventana) {
  const etq = limpiarTexto(ventana[COLS_VENTANAS.ETIQUETA]) || limpiarTexto(ventana[COLS_VENTANAS.ID_VENTANA]);
  const tipo = limpiarTexto(ventana[COLS_VENTANAS.TIPO_PERFIL]);
  const hueco = limpiarTexto(ventana[COLS_VENTANAS.HUECO_CRISTAL]);
  const testero = formatearMm(ventana[COLS_VENTANAS.ALTURA_TESTERO]);
  const cAncho = formatearMm(ventana[COLS_VENTANAS.ANCHO_CRISTAL]);
  const cAlto = formatearMm(ventana[COLS_VENTANAS.ALTO_CRISTAL]);
  const lCorte = formatearMm(ventana[COLS_VENTANAS.ANCHO_CORTE]);
  const hCorte = formatearMm(ventana[COLS_VENTANAS.ALTO_CORTE]);
  const mhl = formatearMm(ventana[COLS_VENTANAS.MEDIO_HOJA_LATERAL]);
  const nota = limpiarTexto(ventana[COLS_VENTANAS.NOTA]);

  return {
    ETIQUETA: etq,
    TIPO: tipo,
    HUECO: hueco,
    TESTERO: testero,
    CRISTAL: cAncho && cAlto ? `${cAncho}×${cAlto}` : '-',
    MEDIDA_CORTE: lCorte && hCorte ? `${lCorte}×${hCorte}` : '-',
    MHL: mhl,
    NOTA: nota ? `⚠️ ${nota}` : ''
  };
}

/**
 * Determina el texto destacado (Medida_Clave) para pasos no-corte cuando procede.
 */
function inferirMedidaClavePaso(plantilla, vars) {
  const idPl = limpiarTexto(plantilla[COLS_PLANTILLA.ID_PLANTILLA]).toUpperCase();
  if (idPl.includes('ENS-05')) return vars.CRISTAL ? `${vars.CRISTAL} mm` : '';
  if (idPl.includes('ENS-09')) return vars.MEDIDA_CORTE ? `${vars.MEDIDA_CORTE} mm` : '';
  if (idPl.includes('ENS-06') && vars.TESTERO) return `T ${vars.TESTERO} mm`;
  if (idPl.includes('FRE-02') && vars.LISTA_MHL) return 'MHL';
  if (idPl.includes('MAT-01') && vars.TOTAL_HOJAS_LC) return `${vars.TOTAL_HOJAS_LC} pzs`;
  if (idPl.includes('MAT-02') && vars.TOTAL_VENTANAS) return `${vars.TOTAL_VENTANAS} pzs`;
  if (idPl.includes('MAT-03') && vars.TOTAL_ML_2H) return `${vars.TOTAL_ML_2H} pzs`;
  if (idPl.includes('MAT-04') && vars.TOTAL_ML_COMP) return `${vars.TOTAL_ML_COMP} pzs`;
  return '';
}

/**
 * Compila y escribe Bloques_Taller y Tareas_Taller para un trabajo completo.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Object} params
 *   - idTrabajo, idLote, nombreProyecto, serie, modoEjecucion
 *   - ventanas (Array<Object>)
 *   - barrasRegistradas (Array<Object> de Plan_Barras)
 *   - cortesRegistrados (Array<Object> de Plan_Cortes_Detalle)
 *   - restosCreados (Array<Object> devueltos por InventoryManager con _idBarraPlan)
 * @returns {{bloquesCreados: number, tareasCreadas: number, controlesCalidad: number}}
 */
function compilarTareasTrabajo(ss, params) {
  const idTrabajo = limpiarTexto(params.idTrabajo);
  const idLote = limpiarTexto(params.idLote);
  const serie = limpiarTexto(params.serie) || SERIE_GP60;
  const ventanas = params.ventanas || [];
  const barrasRegistradas = params.barrasRegistradas || [];
  const cortesRegistrados = params.cortesRegistrados || [];
  const restosCreados = params.restosCreados || [];

  const plantillas = leerPlantillaTareas(ss, serie);
  const guiasMap = leerGuiasTecnicas(ss);
  const contextoLote = construirContextoLote(ventanas);

  // Indexar cortes por ID_Barra_Plan
  const cortesPorBarra = new Map();
  cortesRegistrados.forEach(c => {
    const idB = c[COLS_PLAN_DETALLE.ID_BARRA_PLAN];
    if (!cortesPorBarra.has(idB)) cortesPorBarra.set(idB, []);
    cortesPorBarra.get(idB).push(c);
  });

  // Indexar nuevos retales de inventario por ID_Barra_Plan
  const restoInvPorBarra = new Map();
  restosCreados.forEach(r => {
    if (r._idBarraPlan) {
      restoInvPorBarra.set(r._idBarraPlan, r);
    }
  });

  // Ordenar barras siguiendo el orden lógico del catálogo TODOS_PERFILES
  const ordenPerfilMap = new Map();
  TODOS_PERFILES.forEach((p, idx) => ordenPerfilMap.set(p.nombre, idx));
  const barrasOrdenadas = [...barrasRegistradas].sort((a, b) => {
    const oa = ordenPerfilMap.has(a[COLS_PLAN_BARRAS.PERFIL])
      ? ordenPerfilMap.get(a[COLS_PLAN_BARRAS.PERFIL])
      : 999;
    const ob = ordenPerfilMap.has(b[COLS_PLAN_BARRAS.PERFIL])
      ? ordenPerfilMap.get(b[COLS_PLAN_BARRAS.PERFIL])
      : 999;
    if (oa !== ob) return oa - ob;
    return String(a[COLS_PLAN_BARRAS.ID_BARRA_PLAN]).localeCompare(
      String(b[COLS_PLAN_BARRAS.ID_BARRA_PLAN])
    );
  });

  const sufijoId = (idLote || idTrabajo || 'JOB').replace(/^(LOTE-|TRB-)/, '');
  const bloquesOut = [];
  const tareasOut = [];
  let ordenBloque = 0;
  let ordenGlobal = 0;
  let controlesCalidad = 0;

  function crearBloque(cfg) {
    ordenBloque++;
    const idBloque = `BLQ-${sufijoId}-${String(ordenBloque).padStart(3, '0')}`;
    const b = {};
    b[COLS_BLOQUES.ID_BLOQUE] = idBloque;
    b[COLS_BLOQUES.ID_TRABAJO] = idTrabajo;
    b[COLS_BLOQUES.ORDEN_BLOQUE] = ordenBloque;
    b[COLS_BLOQUES.FASE] = cfg.fase;
    b[COLS_BLOQUES.ESTACION] = cfg.estacion;
    b[COLS_BLOQUES.TIPO_BLOQUE] = cfg.tipoBloque;
    b[COLS_BLOQUES.TITULO] = cfg.titulo;
    b[COLS_BLOQUES.SUBTITULO] = cfg.subtitulo || '';
    b[COLS_BLOQUES.REF_TIPO] = cfg.refTipo || '';
    b[COLS_BLOQUES.REF_ID] = cfg.refId || '';
    b[COLS_BLOQUES.ESTADO] = ESTADOS_BLOQUE.PENDIENTE;
    b[COLS_BLOQUES.FECHA_COMPLETADO] = '';
    b[COLS_BLOQUES.NOTA_BLOQUE] = '';
    bloquesOut.push(b);
    if (cfg.tipoBloque === TIPOS_BLOQUE.CONTROL_CALIDAD) {
      controlesCalidad++;
    }
    return idBloque;
  }

  function crearTarea(cfg) {
    ordenGlobal++;
    const idTarea = `TAR-${sufijoId}-${String(ordenGlobal).padStart(4, '0')}`;
    let resumen = cfg.resumenCorto || '';
    if (!resumen && cfg.idGuia && guiasMap.has(cfg.idGuia)) {
      resumen = limpiarTexto(guiasMap.get(cfg.idGuia)[COLS_GUIAS.RESUMEN_CORTO]);
    }

    const t = {};
    t[COLS_TAREAS.ID_TAREA] = idTarea;
    t[COLS_TAREAS.ID_BLOQUE] = cfg.idBloque;
    t[COLS_TAREAS.ID_TRABAJO] = idTrabajo;
    t[COLS_TAREAS.ORDEN_GLOBAL] = ordenGlobal;
    t[COLS_TAREAS.ORDEN_PASO] = cfg.ordenPaso;
    t[COLS_TAREAS.FASE] = cfg.fase;
    t[COLS_TAREAS.TITULO] = cfg.titulo;
    t[COLS_TAREAS.MEDIDA_CLAVE] = cfg.medidaClave || '';
    t[COLS_TAREAS.RESUMEN_CORTO] = resumen;
    t[COLS_TAREAS.ID_GUIA] = cfg.idGuia || '';
    t[COLS_TAREAS.TIPO_PASO] = cfg.tipoPaso || TIPOS_PASO.OPERATIVO;
    t[COLS_TAREAS.ORIGEN] = ORIGENES_TAREA.PLANIFICADA;
    t[COLS_TAREAS.REF_TIPO] = cfg.refTipo || '';
    t[COLS_TAREAS.REF_ID] = cfg.refId || '';
    t[COLS_TAREAS.ESTADO] = ESTADOS_TAREA.PENDIENTE;
    t[COLS_TAREAS.NOTA_INCIDENCIA] = '';
    t[COLS_TAREAS.FECHA_COMPLETADA] = '';
    tareasOut.push(t);
  }

  // Agrupar plantillas respetando el orden secuencial de fases
  const fasesOrdenadas = [];
  const plantillasPorFase = new Map();
  plantillas.forEach(p => {
    const fase = limpiarTexto(p[COLS_PLANTILLA.FASE]);
    if (!plantillasPorFase.has(fase)) {
      plantillasPorFase.set(fase, []);
      fasesOrdenadas.push(fase);
    }
    plantillasPorFase.get(fase).push(p);
  });

  fasesOrdenadas.forEach(fase => {
    const itemsFase = plantillasPorFase.get(fase);

    // 1. Pasos de alcance TRABAJO o LOTE_MAQUINA (1 bloque OPERATIVO por fase)
    const pasosLote = itemsFase.filter(p => {
      const alc = limpiarTexto(p[COLS_PLANTILLA.ALCANCE]).toUpperCase();
      return (
        (alc === ALCANCES_PLANTILLA.TRABAJO || alc === ALCANCES_PLANTILLA.LOTE_MAQUINA) &&
        cumpleCondicionLote(p[COLS_PLANTILLA.CONDICION], contextoLote)
      );
    });

    if (pasosLote.length > 0) {
      const estacion = limpiarTexto(pasosLote[0][COLS_PLANTILLA.ESTACION]);
      const esTrabajo =
        limpiarTexto(pasosLote[0][COLS_PLANTILLA.ALCANCE]).toUpperCase() === ALCANCES_PLANTILLA.TRABAJO;
      const tituloBloque = esTrabajo
        ? `${fase} · Pedidos y Preparación`
        : `${fase} · En Serie (${estacion})`;
      const idBloque = crearBloque({
        fase: fase,
        estacion: estacion,
        tipoBloque: TIPOS_BLOQUE.OPERATIVO,
        titulo: tituloBloque,
        subtitulo: `${pasosLote.length} paso(s) · ${ventanas.length} ventana(s)`,
        refTipo: 'TRABAJO',
        refId: idTrabajo
      });

      pasosLote.forEach((pl, idx) => {
        crearTarea({
          idBloque: idBloque,
          ordenPaso: idx + 1,
          fase: fase,
          titulo: renderizarPlantilla(pl[COLS_PLANTILLA.TITULO_PLANTILLA], contextoLote.vars),
          medidaClave: inferirMedidaClavePaso(pl, contextoLote.vars),
          resumenCorto: renderizarPlantilla(pl[COLS_PLANTILLA.RESUMEN_PLANTILLA], contextoLote.vars),
          idGuia: limpiarTexto(pl[COLS_PLANTILLA.ID_GUIA]),
          tipoPaso: limpiarTexto(pl[COLS_PLANTILLA.TIPO_PASO]) || TIPOS_PASO.OPERATIVO,
          refTipo: 'TRABAJO',
          refId: idTrabajo
        });
      });
    }

    // 2. Pasos de alcance BARRA_CORTE (1 bloque OPERATIVO por barra + cortes atómicos + retal)
    const plantillaCorte = itemsFase.find(
      p => limpiarTexto(p[COLS_PLANTILLA.ALCANCE]).toUpperCase() === ALCANCES_PLANTILLA.BARRA_CORTE
    );

    if (plantillaCorte && barrasOrdenadas.length > 0) {
      const estacionCorte = limpiarTexto(plantillaCorte[COLS_PLANTILLA.ESTACION]) || 'Tronzadora';
      const idGuiaCorte = limpiarTexto(plantillaCorte[COLS_PLANTILLA.ID_GUIA]);

      barrasOrdenadas.forEach(barra => {
        const idBarraPlan = barra[COLS_PLAN_BARRAS.ID_BARRA_PLAN];
        const perfil = barra[COLS_PLAN_BARRAS.PERFIL];
        const tipoMat = barra[COLS_PLAN_BARRAS.TIPO_MATERIAL];
        const etqMat = barra[COLS_PLAN_BARRAS.ETIQUETA_MATERIAL];
        const longIni = formatearMm(barra[COLS_PLAN_BARRAS.LONG_INICIAL]);
        const restoNum = parseNumero(barra[COLS_PLAN_BARRAS.RESTO_MM]) || 0;
        const restoFmt = formatearMm(restoNum);
        const clasif = barra[COLS_PLAN_BARRAS.CLASIFICACION_RESTO];
        const cortesBarra = cortesPorBarra.get(idBarraPlan) || [];

        const idBloque = crearBloque({
          fase: fase,
          estacion: estacionCorte,
          tipoBloque: TIPOS_BLOQUE.OPERATIVO,
          titulo: `Corte · ${perfil}`,
          subtitulo: `${tipoMat} ${etqMat} (${longIni} mm) · ${cortesBarra.length} corte(s) · Resto ${restoFmt} mm (${clasif})`,
          refTipo: 'BARRA',
          refId: idBarraPlan
        });

        let pasoNum = 0;
        cortesBarra.forEach(corte => {
          pasoNum++;
          const medidaFmt = formatearMm(corte[COLS_PLAN_DETALLE.MEDIDA_MM]);
          const etqVentana = corte[COLS_PLAN_DETALLE.ETIQUETA_VENTANA];
          const varsCorte = {
            MEDIDA: medidaFmt,
            ETIQUETA: etqVentana,
            PERFIL: perfil,
            MATERIAL_ETIQUETA: `${tipoMat} ${etqMat}`
          };

          crearTarea({
            idBloque: idBloque,
            ordenPaso: pasoNum,
            fase: fase,
            titulo: renderizarPlantilla(plantillaCorte[COLS_PLANTILLA.TITULO_PLANTILLA], varsCorte),
            medidaClave: `${medidaFmt} mm`,
            resumenCorto: renderizarPlantilla(
              plantillaCorte[COLS_PLANTILLA.RESUMEN_PLANTILLA],
              varsCorte
            ),
            idGuia: idGuiaCorte,
            tipoPaso: TIPOS_PASO.OPERATIVO,
            refTipo: 'CORTE',
            refId: corte[COLS_PLAN_DETALLE.ID_CORTE]
          });
        });

        // Paso final de la barra: guardar y etiquetar retal / almacenable útil
        if (
          clasif === CLASIFICACIONES_RESTO.RETAL ||
          clasif === CLASIFICACIONES_RESTO.ALMACENABLE
        ) {
          pasoNum++;
          const restoInv = restoInvPorBarra.get(idBarraPlan);
          const resumenRetal = restoInv
            ? `Etiquetar como ${restoInv[COLS_INVENTARIO.ETIQUETA]} (${restoInv[COLS_INVENTARIO.ID_MATERIAL]})`
            : `Apartar sobrante ${clasif.toLowerCase()} de ${perfil}`;

          crearTarea({
            idBloque: idBloque,
            ordenPaso: pasoNum,
            fase: fase,
            titulo: `Guardar ${clasif} de ${perfil}`,
            medidaClave: `${restoFmt} mm`,
            resumenCorto: resumenRetal,
            idGuia: '',
            tipoPaso: TIPOS_PASO.RETAL,
            refTipo: 'BARRA',
            refId: idBarraPlan
          });
        }
      });
    }

    // 3. Pasos de alcance VENTANA (1 bloque OPERATIVO por cada ventana)
    const plantillasVentana = itemsFase.filter(
      p => limpiarTexto(p[COLS_PLANTILLA.ALCANCE]).toUpperCase() === ALCANCES_PLANTILLA.VENTANA
    );

    if (plantillasVentana.length > 0 && ventanas.length > 0) {
      const estacionVentana = limpiarTexto(plantillasVentana[0][COLS_PLANTILLA.ESTACION]) || 'Banco_Montaje';

      ventanas.forEach(ventana => {
        const pasosAplicables = plantillasVentana.filter(pl =>
          cumpleCondicionVentana(pl[COLS_PLANTILLA.CONDICION], ventana)
        );
        if (pasosAplicables.length === 0) return;

        const varsW = construirVarsVentana(ventana);
        const idVentana = limpiarTexto(ventana[COLS_VENTANAS.ID_VENTANA]);

        const idBloque = crearBloque({
          fase: fase,
          estacion: estacionVentana,
          tipoBloque: TIPOS_BLOQUE.OPERATIVO,
          titulo: `Ensamblaje · Ventana ${varsW.ETIQUETA}`,
          subtitulo: `${varsW.TIPO} · ${varsW.HUECO} · Corte ${varsW.MEDIDA_CORTE} mm`,
          refTipo: 'VENTANA',
          refId: idVentana
        });

        pasosAplicables.forEach((pl, idx) => {
          crearTarea({
            idBloque: idBloque,
            ordenPaso: idx + 1,
            fase: fase,
            titulo: renderizarPlantilla(pl[COLS_PLANTILLA.TITULO_PLANTILLA], varsW),
            medidaClave: inferirMedidaClavePaso(pl, varsW),
            resumenCorto: renderizarPlantilla(pl[COLS_PLANTILLA.RESUMEN_PLANTILLA], varsW),
            idGuia: limpiarTexto(pl[COLS_PLANTILLA.ID_GUIA]),
            tipoPaso: limpiarTexto(pl[COLS_PLANTILLA.TIPO_PASO]) || TIPOS_PASO.OPERATIVO,
            refTipo: 'VENTANA',
            refId: idVentana
          });
        });
      });
    }

    // 4. Pasos de alcance CIERRE_FASE -> 1 bloque CONTROL_CALIDAD separado (Quality Gate)
    const pasosQC = itemsFase.filter(p => {
      const alc = limpiarTexto(p[COLS_PLANTILLA.ALCANCE]).toUpperCase();
      return (
        alc === ALCANCES_PLANTILLA.CIERRE_FASE &&
        cumpleCondicionLote(p[COLS_PLANTILLA.CONDICION], contextoLote)
      );
    });

    if (pasosQC.length > 0) {
      const estacionQC = limpiarTexto(pasosQC[0][COLS_PLANTILLA.ESTACION]);
      const idBloqueQC = crearBloque({
        fase: fase,
        estacion: estacionQC,
        tipoBloque: TIPOS_BLOQUE.CONTROL_CALIDAD,
        titulo: `🛑 Revisión de Calidad · ${fase}`,
        subtitulo: 'Parar y confirmar ejecución antes de continuar',
        refTipo: 'FASE',
        refId: fase
      });

      pasosQC.forEach((pl, idx) => {
        crearTarea({
          idBloque: idBloqueQC,
          ordenPaso: idx + 1,
          fase: fase,
          titulo: renderizarPlantilla(pl[COLS_PLANTILLA.TITULO_PLANTILLA], contextoLote.vars),
          medidaClave: 'QC',
          resumenCorto: renderizarPlantilla(pl[COLS_PLANTILLA.RESUMEN_PLANTILLA], contextoLote.vars),
          idGuia: limpiarTexto(pl[COLS_PLANTILLA.ID_GUIA]),
          tipoPaso: TIPOS_PASO.VALIDACION,
          refTipo: 'FASE',
          refId: fase
        });
      });
    }
  });

  // Persistencia atómica en Bloques_Taller y Tareas_Taller
  const hojaBloques = getSheetOrThrow(ss, HOJAS.BLOQUES);
  const hojaTareas = getSheetOrThrow(ss, HOJAS.TAREAS);

  const bloquesCreados = appendObjects(hojaBloques, bloquesOut, [
    COLS_BLOQUES.ID_BLOQUE,
    COLS_BLOQUES.ID_TRABAJO,
    COLS_BLOQUES.ORDEN_BLOQUE,
    COLS_BLOQUES.TIPO_BLOQUE,
    COLS_BLOQUES.TITULO,
    COLS_BLOQUES.ESTADO
  ]);

  const tareasCreadas = appendObjects(hojaTareas, tareasOut, [
    COLS_TAREAS.ID_TAREA,
    COLS_TAREAS.ID_BLOQUE,
    COLS_TAREAS.ID_TRABAJO,
    COLS_TAREAS.ORDEN_GLOBAL,
    COLS_TAREAS.TITULO,
    COLS_TAREAS.ESTADO
  ]);

  console.log(
    `[TaskCompiler] Trabajo ${idTrabajo}: ${bloquesCreados} bloques ` +
    `(${controlesCalidad} controles de calidad) y ${tareasCreadas} tareas compiladas.`
  );

  return {
    bloquesCreados: bloquesCreados,
    tareasCreadas: tareasCreadas,
    controlesCalidad: controlesCalidad
  };
}
