/**
 * ==============================================================================
 * ARCHIVO: Config.gs
 * Catálogo de tablas, cabeceras, estados y perfiles (Backend AppSheet v4.1)
 * ==============================================================================
 * Sin colores ni referencias por letra/índice de columna: todo se resuelve por
 * nombre de cabecera de la fila 1 de "Trabajos e Inventario".
 */

// --- NOMBRES DE HOJAS (TABLAS DE BASE DE DATOS) ---
const HOJAS = {
  CONFIG: 'Configuración',
  TRABAJOS: 'Trabajos',
  VENTANAS_GP60: 'Corredera_GP-60',
  BLOQUES: 'Bloques_Taller',
  TAREAS: 'Tareas_Taller',
  PLAN_BARRAS: 'Plan_Barras',
  PLAN_DETALLE: 'Plan_Cortes_Detalle',
  PLANTILLA_TAREAS: 'Plantilla_Tareas',
  GUIAS: 'Guias_Tecnicas',
  GUIAS_IMAGENES: 'Guias_Imagenes',
  INVENTARIO: 'Inventario'
};

// --- CABECERAS ESPERADAS POR TABLA ---
const COLS_CONFIG = {
  CLAVE: 'Clave',
  VALOR: 'Valor',
  DESCRIPCION: 'Descripción'
};

const COLS_TRABAJOS = {
  ID_TRABAJO: 'ID_Trabajo',
  ID_AVISO: 'ID_Aviso',
  NOMBRE_PROYECTO: 'Nombre_Proyecto',
  CLIENTE: 'Cliente',
  MODO_EJECUCION: 'Modo_Ejecucion',
  ESTADO_TRABAJO: 'Estado_Trabajo',
  ACCION_BOT: 'Accion_Bot',
  FECHA_CREACION: 'Fecha_Creacion',
  FECHA_COMPILACION: 'Fecha_Compilacion',
  NOTAS: 'Notas'
};

const COLS_VENTANAS = {
  ID_VENTANA: 'Id_Ventana',
  ID_TRABAJO: 'ID_Trabajo',
  NOMBRE_PROYECTO: 'Nombre_Proyecto',
  ETIQUETA: 'Etiqueta',
  SERIE: 'Serie',
  HUECO_CRISTAL: 'Hueco_Cristal',
  TIPO_PERFIL: 'Tipo_Perfil',
  ALTURA_TESTERO: 'Altura_Testero',
  ANCHO_LUZ: 'Ancho_Luz',
  ALTO_LUZ: 'Alto_Luz',
  ANCHO_CORTE: 'Ancho_Corte',
  ALTO_CORTE: 'Alto_Corte',
  MARCO_SUPERIOR: 'Marco_Superior',
  MARCO_INFERIOR: 'Marco_Inferior',
  MARCO_LATERAL: 'Marco_Lateral',
  HOJA_LATERAL: 'Hoja_Lateral',
  HOJA_CENTRAL: 'Hoja_Central',
  HOJA_RUEDAS: 'Hoja_Ruedas',
  ANCHO_CRISTAL: 'Ancho_Cristal',
  ALTO_CRISTAL: 'Alto_Cristal',
  ESTADO_VENTANA: 'Estado_Ventana',
  NOTA: 'Nota',
  MEDIO_HOJA_LATERAL: 'Medio_Hoja_Lateral'
};

const COLS_INVENTARIO = {
  ID_MATERIAL: 'ID_Material',
  SERIE: 'Serie',
  PERFIL: 'Perfil',
  TIPO: 'Tipo',
  LONGITUD: 'Longitud',
  CANTIDAD: 'Cantidad',
  ETIQUETA: 'Etiqueta',
  FECHA_CREACION: 'Fecha_Creación'
};

const COLS_PLAN_BARRAS = {
  ID_BARRA_PLAN: 'ID_Barra_Plan',
  ID_LOTE: 'ID_Lote',
  ID_TRABAJO: 'ID_Trabajo',
  NOMBRE_PROYECTO: 'Nombre_Proyecto',
  SERIE: 'Serie',
  PERFIL: 'Perfil',
  ID_MATERIAL: 'ID_Material',
  ETIQUETA_MATERIAL: 'Etiqueta_Material',
  TIPO_MATERIAL: 'Tipo_Material',
  LONG_INICIAL: 'Long_Inicial',
  RESTO_MM: 'Resto_mm',
  CLASIFICACION_RESTO: 'Clasificacion_Resto',
  MODO_EJECUCION: 'Modo_Ejecucion',
  ESTADO_BARRA: 'Estado_Barra',
  FECHA_PLAN: 'Fecha_Plan',
  ID_MATERIAL_REAL: 'ID_Material_Real',
  NOTA_MATERIAL: 'Nota_Material'
};

const COLS_PLAN_DETALLE = {
  ID_CORTE: 'ID_Corte',
  ID_BARRA_PLAN: 'ID_Barra_Plan',
  ID_TRABAJO: 'ID_Trabajo',
  ID_VENTANA: 'Id_Ventana',
  NOMBRE_PROYECTO: 'Nombre_Proyecto',
  ETIQUETA_VENTANA: 'Etiqueta_Ventana',
  SERIE: 'Serie',
  PERFIL: 'Perfil',
  MEDIDA_MM: 'Medida_mm',
  ESTADO_CORTE: 'Estado_Corte',
  FECHA_CORTE: 'Fecha_Corte'
};

const COLS_BLOQUES = {
  ID_BLOQUE: 'ID_Bloque',
  ID_TRABAJO: 'ID_Trabajo',
  ORDEN_BLOQUE: 'Orden_Bloque',
  FASE: 'Fase',
  ESTACION: 'Estacion',
  TIPO_BLOQUE: 'Tipo_Bloque',
  TITULO: 'Titulo',
  SUBTITULO: 'Subtitulo',
  REF_TIPO: 'Ref_Tipo',
  REF_ID: 'Ref_ID',
  ESTADO: 'Estado',
  FECHA_COMPLETADO: 'Fecha_Completado',
  NOTA_BLOQUE: 'Nota_Bloque'
};

const COLS_TAREAS = {
  ID_TAREA: 'ID_Tarea',
  ID_BLOQUE: 'ID_Bloque',
  ID_TRABAJO: 'ID_Trabajo',
  ORDEN_GLOBAL: 'Orden_Global',
  ORDEN_PASO: 'Orden_Paso',
  FASE: 'Fase',
  TITULO: 'Titulo',
  MEDIDA_CLAVE: 'Medida_Clave',
  RESUMEN_CORTO: 'Resumen_Corto',
  ID_GUIA: 'ID_Guia',
  TIPO_PASO: 'Tipo_Paso',
  ORIGEN: 'Origen',
  REF_TIPO: 'Ref_Tipo',
  REF_ID: 'Ref_ID',
  ESTADO: 'Estado',
  NOTA_INCIDENCIA: 'Nota_Incidencia',
  FECHA_COMPLETADA: 'Fecha_Completada'
};

const COLS_PLANTILLA = {
  ID_PLANTILLA: 'ID_Plantilla',
  SERIE: 'Serie',
  ORDEN_BASE: 'Orden_Base',
  FASE: 'Fase',
  ESTACION: 'Estacion',
  ALCANCE: 'Alcance',
  TIPO_BLOQUE: 'Tipo_Bloque',
  TIPO_PASO: 'Tipo_Paso',
  CONDICION: 'Condicion',
  TITULO_PLANTILLA: 'Titulo_Plantilla',
  RESUMEN_PLANTILLA: 'Resumen_Plantilla',
  ID_GUIA: 'ID_Guia',
  ACTIVO: 'Activo'
};

const COLS_GUIAS = {
  ID_GUIA: 'ID_Guia',
  SERIE: 'Serie',
  TITULO: 'Titulo',
  RESUMEN_CORTO: 'Resumen_Corto',
  DETALLE_COMPLETO: 'Detalle_Completo'
};

// --- ENUMERACIONES DE DOMINIO ---
const ESTADOS_TRABAJO = {
  BORRADOR: 'Borrador',
  EN_TALLER: 'En_Taller',
  TERMINADO: 'Terminado',
  CANCELADO: 'Cancelado'
};

const ACCIONES_BOT = {
  COMPILAR: 'COMPILAR',
  RECALCULAR: 'RECALCULAR'
};

const ESTADOS_VENTANA = {
  PENDIENTE: 'Pendiente',
  PLANIFICADA: 'Planificada',
  CORTADA: 'Cortada',
  FINALIZADA: 'Finalizada'
};

const ESTADOS_BARRA = {
  PENDIENTE: 'Pendiente',
  EN_PROCESO: 'En Proceso',
  CORTADA: 'Cortada'
};

const ESTADOS_CORTE = {
  PENDIENTE: 'Pendiente',
  CORTADO: 'Cortado'
};

const TIPOS_BLOQUE = {
  OPERATIVO: 'OPERATIVO',
  CONTROL_CALIDAD: 'CONTROL_CALIDAD'
};

const ESTADOS_BLOQUE = {
  PENDIENTE: 'Pendiente',
  EN_PROCESO: 'En_Proceso',
  COMPLETADO: 'Completado',
  INCIDENCIA: 'Incidencia'
};

const TIPOS_PASO = {
  OPERATIVO: 'OPERATIVO',
  RETAL: 'RETAL',
  VALIDACION: 'VALIDACION'
};

const ESTADOS_TAREA = {
  PENDIENTE: 'Pendiente',
  HECHA: 'Hecha',
  INCIDENCIA: 'Incidencia',
  REABIERTA: 'Reabierta',
  OMITIDA: 'Omitida'
};

const ORIGENES_TAREA = {
  PLANIFICADA: 'Planificada',
  RETRABAJO: 'Retrabajo'
};

const ALCANCES_PLANTILLA = {
  TRABAJO: 'TRABAJO',
  BARRA_CORTE: 'BARRA_CORTE',
  LOTE_MAQUINA: 'LOTE_MAQUINA',
  VENTANA: 'VENTANA',
  CIERRE_FASE: 'CIERRE_FASE'
};

const CONDICIONES_PLANTILLA = {
  SIEMPRE: 'SIEMPRE',
  SOLO_COMPACTO: 'SOLO_COMPACTO',
  SOLO_2_HOJAS: 'SOLO_2_HOJAS',
  SI_SOLAPE: 'SI_SOLAPE'
};

const MODOS_EJECUCION = {
  PRODUCCION: 'PRODUCCION',
  MODO_SOLO: 'MODO_SOLO'
};

const TIPOS_MATERIAL = {
  BARRA_NUEVA: 'Barra Nueva',
  RETAL: 'Retal',
  ALMACENABLE: 'Almacenable'
};

const CLASIFICACIONES_RESTO = {
  DESECHABLE: 'Desechable',
  RETAL: 'Retal',
  ALMACENABLE: 'Almacenable'
};

const SERIE_GP60 = 'GP60';

// --- DEFINICIÓN DE PERFILES GP60 ---
// limiteDesechable y limiteRetal admiten overrides por perfil (null = usa Configuración global).
const TODOS_PERFILES = [
  // Marcos comunes
  {
    id: 'BN_GP60-MS',
    codigoEtiqueta: 'MS',
    serie: SERIE_GP60,
    nombre: 'Marco Superior',
    headerCorte: COLS_VENTANAS.MARCO_SUPERIOR,
    claveStockMin: 'Min_Stock_Marco_Superior',
    multiplicador: 1,
    tipoRequerido: null,
    huecoRequerido: null,
    limiteDesechable: null,
    limiteRetal: null
  },
  {
    id: 'BN_GP60-MI',
    codigoEtiqueta: 'MI',
    serie: SERIE_GP60,
    nombre: 'Marco Inferior',
    headerCorte: COLS_VENTANAS.MARCO_INFERIOR,
    claveStockMin: 'Min_Stock_Marco_Inferior',
    multiplicador: 1,
    tipoRequerido: null,
    huecoRequerido: null,
    limiteDesechable: null,
    limiteRetal: null
  },

  // Marco Lateral (solo 2 Hojas)
  {
    id: 'BN_GP60-ML',
    codigoEtiqueta: 'ML',
    serie: SERIE_GP60,
    nombre: 'Marco Lateral',
    headerCorte: COLS_VENTANAS.MARCO_LATERAL,
    claveStockMin: 'Min_Stock_Marco_Lateral',
    multiplicador: 2,
    tipoRequerido: ['2 Hojas'],
    huecoRequerido: null,
    limiteDesechable: null,
    limiteRetal: null
  },

  // Marco Lateral Guía Izquierdo / Derecho (solo Compacto, leen Marco_Lateral)
  {
    id: 'BN_GP60-MLG-IZQ',
    codigoEtiqueta: 'MLGI',
    serie: SERIE_GP60,
    nombre: 'Marco Lat. Compacto IZQ',
    headerCorte: COLS_VENTANAS.MARCO_LATERAL,
    claveStockMin: 'Min_Stock_Marco_Lat_Compacto_IZQ',
    multiplicador: 1,
    tipoRequerido: ['Compacto'],
    huecoRequerido: null,
    limiteDesechable: null,
    limiteRetal: null
  },
  {
    id: 'BN_GP60-MLG-DER',
    codigoEtiqueta: 'MLGD',
    serie: SERIE_GP60,
    nombre: 'Marco Lat. Compacto DER',
    headerCorte: COLS_VENTANAS.MARCO_LATERAL,
    claveStockMin: 'Min_Stock_Marco_Lat_Compacto_DER',
    multiplicador: 1,
    tipoRequerido: ['Compacto'],
    huecoRequerido: null,
    limiteDesechable: null,
    limiteRetal: null
  },

  // Hojas H10
  {
    id: 'BN_GP60-HL10',
    codigoEtiqueta: 'HL10',
    serie: SERIE_GP60,
    nombre: 'Hoja Lateral H10',
    headerCorte: COLS_VENTANAS.HOJA_LATERAL,
    claveStockMin: 'Min_Stock_Hoja_Lateral_H10',
    multiplicador: 2,
    tipoRequerido: null,
    huecoRequerido: 'H10',
    limiteDesechable: null,
    limiteRetal: null
  },
  {
    id: 'BN_GP60-HC10',
    codigoEtiqueta: 'HC10',
    serie: SERIE_GP60,
    nombre: 'Hoja Central H10',
    headerCorte: COLS_VENTANAS.HOJA_CENTRAL,
    claveStockMin: 'Min_Stock_Hoja_Central_H10',
    multiplicador: 2,
    tipoRequerido: null,
    huecoRequerido: 'H10',
    limiteDesechable: null,
    limiteRetal: null
  },
  {
    id: 'BN_GP60-HR10',
    codigoEtiqueta: 'HR10',
    serie: SERIE_GP60,
    nombre: 'Hoja Ruedas H10',
    headerCorte: COLS_VENTANAS.HOJA_RUEDAS,
    claveStockMin: 'Min_Stock_Hoja_Ruedas_H10',
    multiplicador: 4,
    tipoRequerido: null,
    huecoRequerido: 'H10',
    limiteDesechable: null,
    limiteRetal: null
  },

  // Hojas H18
  {
    id: 'BN_GP60-HL18',
    codigoEtiqueta: 'HL18',
    serie: SERIE_GP60,
    nombre: 'Hoja Lateral H18',
    headerCorte: COLS_VENTANAS.HOJA_LATERAL,
    claveStockMin: 'Min_Stock_Hoja_Lateral_H18',
    multiplicador: 2,
    tipoRequerido: null,
    huecoRequerido: 'H18',
    limiteDesechable: null,
    limiteRetal: null
  },
  {
    id: 'BN_GP60-HC18',
    codigoEtiqueta: 'HC18',
    serie: SERIE_GP60,
    nombre: 'Hoja Central H18',
    headerCorte: COLS_VENTANAS.HOJA_CENTRAL,
    claveStockMin: 'Min_Stock_Hoja_Central_H18',
    multiplicador: 2,
    tipoRequerido: null,
    huecoRequerido: 'H18',
    limiteDesechable: null,
    limiteRetal: null
  },
  {
    id: 'BN_GP60-HR18',
    codigoEtiqueta: 'HR18',
    serie: SERIE_GP60,
    nombre: 'Hoja Ruedas H18',
    headerCorte: COLS_VENTANAS.HOJA_RUEDAS,
    claveStockMin: 'Min_Stock_Hoja_Ruedas_H18',
    multiplicador: 4,
    tipoRequerido: null,
    huecoRequerido: 'H18',
    limiteDesechable: null,
    limiteRetal: null
  }
];

// --- PRESUPUESTOS DE TIEMPO (SEGUNDOS) ---
const TIEMPO_TOTAL_MODO_SOLO_SEG = 90;
const TIEMPO_LIMITE_POR_INTENTO_PRODUCCION_SEG = 45;
const LOCK_TIMEOUT_MS = 30000;

/**
 * Busca la definición de un perfil por nombre exacto.
 */
function obtenerPerfilPorNombre(nombrePerfil) {
  return TODOS_PERFILES.find(p => p.nombre === nombrePerfil) || null;
}