/**
 * @fileoverview Utilidades globales.
 */

/**
 * Caché en memoria para instancias de Spreadsheet (Singleton por ejecución).
 * @private
 */
const _SS_CACHE = {
  adquisiciones: null,
  config: null
};

/**
 * Obtiene la instancia del Spreadsheet de Adquisiciones de forma memoizada.
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getAdquisicionesSpreadsheet() {
  if (!_SS_CACHE.adquisiciones) {
    _SS_CACHE.adquisiciones = SpreadsheetApp.openById(SS_ADQUISICIONES_ID);
  }
  return _SS_CACHE.adquisiciones;
}

/**
 * Obtiene la instancia del Spreadsheet de Configuración de forma memoizada.
 * @returns {GoogleAppsScript.Spreadsheet.Spreadsheet}
 */
function getConfigSpreadsheet() {
  if (!_SS_CACHE.config) {
    _SS_CACHE.config = SpreadsheetApp.openById(SS_CONFIG_ID);
  }
  return _SS_CACHE.config;
}

/**
 * Genera un identificador único universal (UUID v4).
 * Usado para vinculación de base de datos en los expedientes digitales.
 * @returns {string} UUID
 */
function generateUUID() {
  return Utilities.getUuid();
}

/**
 * Sanitizador de montos monetarios.
 * Elimina comas (ej. 169,500.00) y símbolos de moneda antes de cálculos numéricos
 * para evitar NaN en el sistema.
 * @param {string|number} value 
 * @returns {number}
 */
function sanitizeAmount(value) {
  if (typeof value === 'number') return value;
  if (!value) return 0;
  
  // Limpia el string de símbolos de moneda y espacios
  let str = String(value).replace(/[\$\s]/g, '');
  // Elimina las comas de miles (suponiendo formato 1,000.50)
  str = str.replace(/,/g, '');
  
  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}
