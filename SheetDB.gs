/**
 * ==============================================================================
 * ARCHIVO: SheetDB.gs
 * Capa genérica de acceso a Google Sheets por nombre de cabecera (Fila 1)
 * ==============================================================================
 * Permite reordenar o añadir columnas en las hojas sin romper el backend.
 */

/**
 * Obtiene una hoja por nombre o lanza un error descriptivo si no existe.
 */
function getSheetOrThrow(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`No se encuentra la hoja requerida "${sheetName}".`);
  }
  return sheet;
}

/**
 * Lee la fila 1 de una hoja y construye un mapa { cabeceraLimpia: indiceBase0 }.
 */
function getHeaderMap(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 1) return {};

  const rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const headerMap = {};

  for (let colIdx = 0; colIdx < rawHeaders.length; colIdx++) {
    const clean = limpiarTexto(rawHeaders[colIdx]);
    if (clean !== '' && headerMap[clean] === undefined) {
      headerMap[clean] = colIdx;
    }
  }
  return headerMap;
}

/**
 * Verifica que todas las cabeceras obligatorias existan en la hoja.
 */
function assertRequiredHeaders(headerMap, requiredHeaders, sheetName) {
  if (!requiredHeaders || requiredHeaders.length === 0) return;
  const faltantes = requiredHeaders.filter(h => headerMap[h] === undefined);
  if (faltantes.length > 0) {
    throw new Error(
      `Faltan columnas obligatorias en "${sheetName}": ${faltantes.join(', ')}`
    );
  }
}

/**
 * Lee todos los registros de una tabla a partir de la fila 2.
 * Cada objeto devuelto incluye `_row` (número de fila base 1 en la hoja).
 * Se omiten filas completamente vacías.
 */
function readTable(sheet, requiredHeaders) {
  const headerMap = getHeaderMap(sheet);
  assertRequiredHeaders(headerMap, requiredHeaders, sheet.getName());

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) {
    return { headerMap: headerMap, rows: [] };
  }

  const headerNamesByIdx = [];
  Object.keys(headerMap).forEach(name => {
    headerNamesByIdx[headerMap[name]] = name;
  });

  const rawData = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const rows = [];

  for (let i = 0; i < rawData.length; i++) {
    const rawRow = rawData[i];
    let tieneContenido = false;
    const obj = { _row: i + 2 };

    for (let c = 0; c < rawRow.length; c++) {
      const hName = headerNamesByIdx[c];
      if (!hName) continue;
      const val = rawRow[c];
      obj[hName] = val;
      if (val !== '' && val !== null && val !== undefined) {
        if (typeof val !== 'string' || limpiarTexto(val) !== '') {
          tieneContenido = true;
        }
      }
    }

    if (tieneContenido) {
      rows.push(obj);
    }
  }

  return { headerMap: headerMap, rows: rows };
}

/**
 * Encuentra la última fila con datos reales en la hoja (1 si solo hay cabecera).
 */
function findLastNonEmptyRow(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return 1;

  const values = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    for (let c = 0; c < row.length; c++) {
      const v = row[c];
      if (v !== '' && v !== null && v !== undefined) {
        if (typeof v !== 'string' || limpiarTexto(v) !== '') {
          return i + 2;
        }
      }
    }
  }
  return 1;
}

/**
 * Añade un array de objetos al final de la hoja respetando el orden de sus cabeceras.
 */
function appendObjects(sheet, objects, requiredHeaders) {
  if (!objects || objects.length === 0) return 0;

  const headerMap = getHeaderMap(sheet);
  assertRequiredHeaders(headerMap, requiredHeaders, sheet.getName());

  const numCols = sheet.getLastColumn();
  const matrix = objects.map(obj => {
    const row = new Array(numCols).fill('');
    Object.keys(obj).forEach(key => {
      if (key === '_row') return;
      const colIdx = headerMap[key];
      if (colIdx !== undefined && obj[key] !== undefined && obj[key] !== null) {
        row[colIdx] = obj[key];
      }
    });
    return row;
  });

  const startRow = findLastNonEmptyRow(sheet) + 1;
  const maxRows = sheet.getMaxRows();
  const neededLastRow = startRow + matrix.length - 1;
  if (neededLastRow > maxRows) {
    sheet.insertRowsAfter(maxRows, neededLastRow - maxRows);
  }

  sheet.getRange(startRow, 1, matrix.length, numCols).setValues(matrix);
  return matrix.length;
}

/**
 * Actualiza únicamente las columnas indicadas en `patch` para una fila concreta (base 1).
 */
function updateRowByRowNum(sheet, rowNum, patch, headerMap) {
  const map = headerMap || getHeaderMap(sheet);
  const keys = Object.keys(patch);
  if (keys.length === 0) return;

  const numCols = sheet.getLastColumn();
  const rangoFila = sheet.getRange(rowNum, 1, 1, numCols);
  const filaActual = rangoFila.getValues()[0];
  let cambios = false;

  keys.forEach(key => {
    const colIdx = map[key];
    if (colIdx === undefined) return;
    const nuevoValor = patch[key] === null || patch[key] === undefined ? '' : patch[key];
    if (filaActual[colIdx] !== nuevoValor) {
      filaActual[colIdx] = nuevoValor;
      cambios = true;
    }
  });

  if (cambios) {
    rangoFila.setValues([filaActual]);
  }
}

/**
 * Sobrescribe todos los datos (desde fila 2) de una hoja manteniendo su fila 1 intacta.
 * Útil para operaciones de compactación como limpiar filas de inventario con cantidad 0.
 */
function replaceTableRows(sheet, objects, requiredHeaders) {
  const headerMap = getHeaderMap(sheet);
  assertRequiredHeaders(headerMap, requiredHeaders, sheet.getName());

  const numCols = sheet.getLastColumn();
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.getRange(2, 1, lastRow - 1, numCols).clearContent();
  }

  if (!objects || objects.length === 0) return 0;

  const matrix = objects.map(obj => {
    const row = new Array(numCols).fill('');
    Object.keys(obj).forEach(key => {
      if (key === '_row') return;
      const colIdx = headerMap[key];
      if (colIdx !== undefined && obj[key] !== undefined && obj[key] !== null) {
        row[colIdx] = obj[key];
      }
    });
    return row;
  });

  const maxRows = sheet.getMaxRows();
  const neededLastRow = 1 + matrix.length;
  if (neededLastRow > maxRows) {
    sheet.insertRowsAfter(maxRows, neededLastRow - maxRows);
  }

  sheet.getRange(2, 1, matrix.length, numCols).setValues(matrix);
  return matrix.length;
}

/**
 * Limpia cadenas de texto eliminando espacios sobrantes y comodines heredados ("_").
 */
function limpiarTexto(valor) {
  if (valor === null || valor === undefined) return '';
  const texto = String(valor).trim();
  if (texto === '_') return '';
  return texto;
}

/**
 * Convierte un valor numérico o cadena (con coma o punto decimal) a Number.
 * Devuelve NaN si está vacío o no es un número válido.
 */
function parseNumero(valor) {
  if (typeof valor === 'number') return valor;
  const texto = limpiarTexto(valor);
  if (texto === '') return NaN;
  const normalizado = texto.replace(',', '.');
  const num = Number(normalizado);
  return isNaN(num) ? NaN : num;
}

/**
 * Redondea a 1 decimal para evitar artefactos binarios de coma flotante.
 */
function redondear1(valor) {
  return Math.round(valor * 10) / 10;
}
