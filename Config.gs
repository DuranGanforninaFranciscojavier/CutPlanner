/**
 * ==============================================================================
 * ARCHIVO: Config.gs
 * Catálogo de tablas, cabeceras, estados y perfiles (Backend AppSheet v4)
 * ==============================================================================
 * Sin colores ni referencias por letra/índice de columna: todo se resuelve por
 * nombre de cabecera de la fila 1 de "Trabajos e Inventario".
 */

// --- NOMBRES DE HOJAS (TABLAS DE BASE DE DATOS) ---
const HOJAS = {
  CONFIG: 'Configuración',
  VENTANAS_GP60: 'Corredera_GP-60',
  INVENTARIO: 'Inventario',
  PLAN_BARRAS: 'Plan_Barras',
  PLAN_DETALLE: 'Plan_Cortes_Detalle'
};

// --- CABECERAS ESPERADAS POR TABLA ---
const COLS_CONFIG = {
  CLAVE: 'Clave',
  VALOR: 'Valor',
  DESCRIPCION: 'Descripción'
};

const COLS_VENTANAS = {
  ID_VENTANA: 'Id_Ventana',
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
  FECHA_PLAN: 'Fecha_Plan'
};

const COLS_PLAN_DETALLE = {
  ID_CORTE: 'ID_Corte',
  ID_BARRA_PLAN: 'ID_Barra_Plan',
  ID_VENTANA: 'Id_Ventana',
  NOMBRE_PROYECTO: 'Nombre_Proyecto',
  ETIQUETA_VENTANA: 'Etiqueta_Ventana',
  SERIE: 'Serie',
  PERFIL: 'Perfil',
  MEDIDA_MM: 'Medida_mm',
  ESTADO_CORTE: 'Estado_Corte',
  FECHA_CORTE: 'Fecha_Corte'
};

// --- ENUMERACIONES DE DOMINIO ---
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
// Pensados para mantenerse cómodamente por debajo del timeout de Bots de AppSheet.
const TIEMPO_TOTAL_MODO_SOLO_SEG = 90;
const TIEMPO_LIMITE_POR_INTENTO_PRODUCCION_SEG = 45;
const LOCK_TIMEOUT_MS = 30000;

/**
 * Busca la definición de un perfil por nombre exacto.
 */
function obtenerPerfilPorNombre(nombrePerfil) {
  return TODOS_PERFILES.find(p => p.nombre === nombrePerfil) || null;
}