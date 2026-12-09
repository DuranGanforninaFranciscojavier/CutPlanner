/**
 * ==============================================================================
 * ARCHIVO: Optimizer.gs
 * Motor de optimización 1D - Modelo "Menos es Más" Progresivo (Beam Search)
 * ==============================================================================
 * 1. COSTE PROGRESIVO: Usar una barra cuesta puntos proporcionalmente a su largo.
 * 2. VALOR INVERTIDO DEL RESTO: Cuanto más pequeño sea el retal válido, mejor.
 * 3. VETO ZONA MUERTA: Penalización masiva para restos entre desechable y retal.
 * 4. SOPORTE POR PERFIL: Permite límites de zona muerta específicos por perfil.
 */

// --- CONFIGURACIÓN DEL MOTOR ---
const TIEMPO_INICIO_DECAIMIENTO_SEG = 15;
const INTERVALO_SEGUNDOS_LOG = 5;
const HAZ_BASE = 2;
const HAZ_MAXIMO = 8;
const SENSIBILIDAD_DUDA_PUNTOS = 100;

// --- CONFIGURACIÓN DE PUNTUACIÓN (EL JUEZ) ---
const PUNTAJE_MAXIMO_PERFECCION = 1200; // Resto 0
const PUNTAJE_BASURA = 1000;            // Resto < limiteDesechable
const PUNTAJE_VETO = -20000;            // Resto en zona muerta
const PUNTAJE_RETAL_PEQUENO = 800;      // Resto = limiteRetal (mejor retal)
const PUNTAJE_RETAL_GRANDE = 100;       // Resto = Longitud_Barra_Nueva (peor retal)
const COSTE_BASE_BARRA_NUEVA = -1000;   // Coste base por usar una barra nueva completa

/**
 * Ordena stock disponible de menor a mayor longitud (Best Fit).
 */
function sortStock(stock) {
  return [...stock].sort((a, b) => a.longitud - b.longitud);
}

/**
 * Crea una barra nueva virtual para simulación o compra sugerida.
 */
function crearBarraVirtual(configPerfil, numeroVirtual, config) {
  const nombrePerfil = typeof configPerfil === 'string' ? configPerfil : configPerfil.nombre;
  const serie = typeof configPerfil === 'string' ? SERIE_GP60 : configPerfil.serie;
  return {
    filaInventario: null,
    idMaterial: `VIRTUAL-${numeroVirtual}`,
    etiquetaMaterial: `VIRTUAL-${numeroVirtual}`,
    serie: serie,
    perfil: nombrePerfil,
    longitud: config.Longitud_Barra_Nueva,
    tipo: TIPOS_MATERIAL.BARRA_NUEVA,
    esVirtual: true,
    espacioRestante: config.Longitud_Util,
    cortes: []
  };
}

/**
 * Resuelve los límites efectivos de clasificación para un perfil concreto.
 */
function obtenerLimitesPerfil(config, configPerfil) {
  const limiteDesechable =
    configPerfil && configPerfil.limiteDesechable !== null && configPerfil.limiteDesechable !== undefined
      ? configPerfil.limiteDesechable
      : config.Limite_Desechable;

  const limiteRetal =
    configPerfil && configPerfil.limiteRetal !== null && configPerfil.limiteRetal !== undefined
      ? configPerfil.limiteRetal
      : config.Limite_Retal;

  return {
    limiteDesechable: limiteDesechable,
    limiteRetal: limiteRetal,
    limiteAlmacenable: config.Limite_Almacenable,
    longitudBarraNueva: config.Longitud_Barra_Nueva
  };
}

/**
 * Evalúa una jugada combinando coste progresivo de la barra y calidad del resto.
 */
function calcularPuntuacion(barra, restoResultante, limites) {
  const factorUso = barra.longitud / limites.longitudBarraNueva;
  const pCosteMaterial = COSTE_BASE_BARRA_NUEVA * factorUso;

  let pCalidadResto = 0;
  const R = restoResultante;
  const L_BASURA = limites.limiteDesechable;
  const L_RETAL_MIN = limites.limiteRetal;
  const L_RETAL_MAX = limites.longitudBarraNueva;

  if (R <= 0.001) {
    pCalidadResto = PUNTAJE_MAXIMO_PERFECCION;
  } else if (R < L_BASURA) {
    const factor = R / L_BASURA;
    pCalidadResto = PUNTAJE_MAXIMO_PERFECCION - (PUNTAJE_MAXIMO_PERFECCION - PUNTAJE_BASURA) * factor;
  } else if (R < L_RETAL_MIN) {
    pCalidadResto = PUNTAJE_VETO;
  } else {
    const rangoRetal = Math.max(1, L_RETAL_MAX - L_RETAL_MIN);
    const posicionEnRango = Math.min(rangoRetal, R - L_RETAL_MIN);
    const factorDescuento = posicionEnRango / rangoRetal;
    const caidaTotalPuntos = PUNTAJE_RETAL_PEQUENO - PUNTAJE_RETAL_GRANDE;
    pCalidadResto = PUNTAJE_RETAL_PEQUENO - caidaTotalPuntos * factorDescuento;
  }

  return pCosteMaterial + pCalidadResto;
}

/**
 * Calcula techo y suelo dinámicos para el decaimiento de paciencia.
 */
function calcularRangoPaciencia(stock, limites) {
  const retalMasPequeno = stock.reduce(
    (min, b) => (b.longitud < min.longitud ? b : min),
    stock[0]
  );
  const mejorCoste = COSTE_BASE_BARRA_NUEVA * (retalMasPequeno.longitud / limites.longitudBarraNueva);
  const techo = mejorCoste + PUNTAJE_MAXIMO_PERFECCION;
  const suelo = COSTE_BASE_BARRA_NUEVA + PUNTAJE_RETAL_GRANDE;

  return { techo: techo, suelo: suelo, rango: techo - suelo };
}

/**
 * Motor principal de optimización 1D (Beam Search + Backtracking + Paciencia Dinámica).
 *
 * @param {Array<Object>} allCuts              - Cortes a colocar ({ medida, ... }).
 * @param {Array<Object>} stockDisponible      - Barras reales y/o virtuales disponibles.
 * @param {number}        tiempoLimiteSegundos - Presupuesto máximo en segundos.
 * @param {Object}        config               - Configuración cargada por leerConfiguracion.
 * @param {Object=}       configPerfil         - Definición del perfil (opcional, para límites propios).
 * @returns {Array<Object>|null} Lista de barras usadas o null si no hay solución.
 */
function findSolution_v31(allCuts, stockDisponible, tiempoLimiteSegundos, config, configPerfil) {
  if (!allCuts || allCuts.length === 0) return [];
  if (!stockDisponible || stockDisponible.length === 0) return null;

  const cortesOrdenados = [...allCuts].sort((a, b) => b.medida - a.medida);
  const limites = obtenerLimitesPerfil(config, configPerfil);
  const desperdicioCorte = config.Desperdicio_por_Corte;

  // Tanto las barras nuevas reales como las virtuales descuentan el saneo inicial (Longitud_Util).
  // Los retales y almacenables ya fueron saneados y parten de su longitud real.
  const barrasTrabajo = stockDisponible.map(s => {
    const esBarraNueva = s.esVirtual || s.tipo === TIPOS_MATERIAL.BARRA_NUEVA;
    const espacioInicial = esBarraNueva ? Math.max(0, s.longitud - config.Saneo) : s.longitud;
    return Object.assign({}, s, {
      espacioRestante: espacioInicial,
      cortes: []
    });
  });

  const { techo, suelo, rango } = calcularRangoPaciencia(stockDisponible, limites);
  const horaInicioGlobal = new Date();
  let nodosExploradosTotal = 0;
  let ultimoLogTiempoSeg = -INTERVALO_SEGUNDOS_LOG;

  console.log(
    `[Optimizer] Iniciando: ${cortesOrdenados.length} cortes en ${barrasTrabajo.length} barras ` +
    `(Techo=${techo.toFixed(0)}, Suelo=${suelo.toFixed(0)}, LimRetal=${limites.limiteRetal}mm).`
  );

  function explorar(cutIndex) {
    nodosExploradosTotal++;
    const tiempoPasado = (new Date() - horaInicioGlobal) / 1000;

    if (tiempoPasado > tiempoLimiteSegundos + 5) {
      throw new Error('TIMEOUT_GOOGLE_SAFETY');
    }

    if (cutIndex === cortesOrdenados.length) return true;

    let umbralActual = techo;
    if (tiempoPasado > TIEMPO_INICIO_DECAIMIENTO_SEG) {
      const tiempoEnDecaimiento = Math.min(tiempoPasado, tiempoLimiteSegundos) - TIEMPO_INICIO_DECAIMIENTO_SEG;
      const duracionTotal = tiempoLimiteSegundos - TIEMPO_INICIO_DECAIMIENTO_SEG;
      const factor = duracionTotal > 0 ? tiempoEnDecaimiento / duracionTotal : 1;
      umbralActual = techo - rango * factor;
    }

    if (tiempoPasado - ultimoLogTiempoSeg >= INTERVALO_SEGUNDOS_LOG) {
      console.log(
        `[Optimizer] T=${tiempoPasado.toFixed(1)}s/${tiempoLimiteSegundos}s | ` +
        `Nodos=${nodosExploradosTotal} | Paciencia=${umbralActual.toFixed(0)}`
      );
      ultimoLogTiempoSeg = tiempoPasado;
    }

    const corteActual = cortesOrdenados[cutIndex];
    const longitudOcupada = corteActual.medida + desperdicioCorte;
    const candidatos = [];

    for (let i = 0; i < barrasTrabajo.length; i++) {
      const restoPotencial = barrasTrabajo[i].espacioRestante - longitudOcupada;
      if (restoPotencial < -0.001) continue;

      const restoSeguro = restoPotencial < 0 ? 0 : restoPotencial;
      const score = calcularPuntuacion(barrasTrabajo[i], restoSeguro, limites);
      candidatos.push({ indexBarra: i, score: score, resto: restoSeguro });
    }

    if (candidatos.length === 0) return false;

    candidatos.sort((a, b) => b.score - a.score);

    // Veto rápido si incluso la mejor opción cae en zona muerta
    if (candidatos[0].score < PUNTAJE_VETO + 5000) return false;

    let hazAExplorar;
    if (candidatos[0].score >= umbralActual) {
      hazAExplorar = [candidatos[0]];
    } else {
      let anchoHaz = HAZ_BASE;
      for (let k = 1; k < Math.min(candidatos.length, HAZ_MAXIMO); k++) {
        if (candidatos[0].score - candidatos[k].score < SENSIBILIDAD_DUDA_PUNTOS) {
          anchoHaz = k + 1;
        } else {
          break;
        }
      }
      hazAExplorar = candidatos.slice(0, anchoHaz);
    }

    for (let m = 0; m < hazAExplorar.length; m++) {
      const mov = hazAExplorar[m];
      const barra = barrasTrabajo[mov.indexBarra];
      const espacioOriginal = barra.espacioRestante;

      barra.espacioRestante = mov.resto;
      barra.cortes.push(corteActual);

      if (explorar(cutIndex + 1)) return true;

      barra.cortes.pop();
      barra.espacioRestante = espacioOriginal;
    }

    return false;
  }

  try {
    if (explorar(0)) {
      const usadas = barrasTrabajo.filter(b => b.cortes.length > 0);
      let puntuacionTotal = 0;
      usadas.forEach(b => {
        puntuacionTotal += calcularPuntuacion(b, b.espacioRestante, limites);
      });
      const tiempoTotal = (new Date() - horaInicioGlobal) / 1000;
      console.log(
        `[Optimizer] Solución en ${tiempoTotal.toFixed(1)}s | Barras=${usadas.length} | ` +
        `Nodos=${nodosExploradosTotal} | Score=${puntuacionTotal.toFixed(0)}`
      );
      return usadas;
    }
    console.warn(`[Optimizer] Sin solución tras ${nodosExploradosTotal} nodos.`);
    return null;
  } catch (e) {
    if (e.message === 'TIMEOUT_GOOGLE_SAFETY') {
      console.error(`[Optimizer] Timeout alcanzado tras ${nodosExploradosTotal} nodos.`);
      return null;
    }
    throw e;
  }
}