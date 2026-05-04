/**
 * Servicio de integración con Supabase (PostgREST) para consultas
 * de historial de compras institucional.
 *
 * @fileoverview Puente HTTP hacia la Base de Datos Histórica alojada en Supabase.
 * Utiliza UrlFetchApp con autenticación Bearer + apikey header.
 * Los secretos se leen de PropertiesService vía CONFIG.
 *
 * CORRECCIONES v2:
 *  - BUG #3 FIX: Valores del filtro `in()` ahora van entre comillas dobles
 *    para columnas de tipo TEXT en PostgREST.
 *  - BUG #4 FIX: Agregado header 'Prefer: count=none' para evitar COUNT(*)
 *    implícito y reducir latencia.
 *  - MEJORA: Guard de trailing slash en SUPABASE_URL.
 */

const SupabaseService = (() => {
  /** Nombre de la tabla en Supabase (schema público) */
  const TABLE_NAME = 'Historico';

  /**
   * Valida que las credenciales de Supabase estén configuradas.
   * @returns {boolean} true si ambas credenciales existen.
   */
  function isConfigured() {
    return Boolean(CONFIG.SUPABASE_URL && CONFIG.SUPABASE_KEY);
  }

  /**
   * Construye los headers estándar de autenticación para PostgREST.
   * Incluye 'Prefer: count=none' para deshabilitar el COUNT(*) implícito
   * y reducir la latencia de cada petición.
   *
   * @returns {Object} Headers HTTP para UrlFetchApp.
   */
  function buildHeaders() {
    return {
      'apikey': CONFIG.SUPABASE_KEY,
      'Authorization': `Bearer ${CONFIG.SUPABASE_KEY}`,
      'Content-Type': 'application/json',
      // FIX BUG #4: Evita el COUNT(*) implícito de PostgREST en cada request.
      // Sin este header, Supabase ejecuta una query de conteo adicional que
      // incrementa la latencia y puede causar timeouts en Apps Script.
      'Prefer': 'count=none'
    };
  }

  /**
   * Devuelve la URL base de Supabase sin trailing slash.
   * Guard necesario porque si el usuario configura la URL con "/" al final,
   * la URL resultante quedaría como ".../rest/v1//Historico" (doble slash),
   * lo que genera un error 404 en PostgREST.
   *
   * @returns {string} URL base normalizada.
   */
  function getBaseUrl() {
    // FIX: Eliminar trailing slash para evitar doble slash en la URL final.
    return (CONFIG.SUPABASE_URL || '').replace(/\/$/, '');
  }

  /**
   * Consulta el historial de compras dado un array de códigos de artículos.
   * Utiliza el operador `in` de PostgREST para filtrar múltiples valores
   * en una sola petición HTTP, minimizando el consumo de cuotas.
   *
   * CORRECCIÓN CRÍTICA (BUG #3):
   * La columna `mov_art_codigo` es de tipo TEXT en Supabase. El operador
   * `in` de PostgREST requiere que los valores de texto estén entre comillas
   * dobles dentro del paréntesis para ser tratados correctamente como strings.
   *
   *   ❌ ANTES (incorrecto para TEXT): ?mov_art_codigo=in.(6010,6011)
   *   ✅ AHORA (correcto para TEXT):  ?mov_art_codigo=in.("6010","6011")
   *
   * Sin las comillas, PostgREST puede intentar castear los valores a un tipo
   * numérico o interpretarlos ambiguamente, devolviendo 0 resultados para
   * códigos que en la DB están almacenados como cadenas de texto.
   *
   * @param {Array<string>} codigos - Lista de mov_art_codigo (strings, tal como
   *   vienen del OCR, sin mutación de caracteres).
   * @returns {Array<Object>} Registros del historial de compras o array vacío.
   */
  function getHistorialPorCodigos(codigos) {
    if (!codigos || codigos.length === 0) return [];

    if (!isConfigured()) {
      console.warn('[Supabase] Credenciales no configuradas. Omitiendo consulta de historial.');
      return [];
    }

    // Dividimos los códigos en lotes (chunks) de 40 para evitar límites de longitud de URL
    // y hacemos requests paralelos con UrlFetchApp.fetchAll para reducir latencia (V8).
    const CHUNK_SIZE = 40;
    const requests = [];
    const headers = buildHeaders();
    const baseUrl = getBaseUrl();

    for (let i = 0; i < codigos.length; i += CHUNK_SIZE) {
      const chunk = codigos.slice(i, i + CHUNK_SIZE);

      // FIX BUG #3 y ERROR CRÍTICO:
      // - Encerrar en comillas dobles para que PostgREST lo tome como TEXT.
      // - Usar encodeURIComponent para que las comillas dobles no rompan la validación
      //   de URLs en UrlFetchApp de Google Apps Script.
      const codigosString = chunk.map(c => `"${c}"`).join(',');
      const filterStr = `in.(${codigosString})`;
      const encodedFilter = encodeURIComponent(filterStr);

      const url = `${baseUrl}/rest/v1/${TABLE_NAME}?select=*&mov_art_codigo=${encodedFilter}`;

      requests.push({
        url: url,
        method: 'get',
        headers: headers,
        muteHttpExceptions: true
      });
    }

    console.log(`[Supabase] Iniciando ${requests.length} peticiones HTTP en paralelo...`);

    try {
      // Uso de fetchAll para aprovechamiento V8 (peticiones asíncronas en paralelo)
      const responses = UrlFetchApp.fetchAll(requests);
      let allData = [];
      let successCount = 0;

      responses.forEach((response, index) => {
        const statusCode = response.getResponseCode();
        if (statusCode === 200) {
          try {
            const data = JSON.parse(response.getContentText());
            allData = allData.concat(data);
            successCount++;
          } catch (err) {
            console.error(`[Supabase] Error parseando JSON en lote ${index + 1}:`, err.message);
          }
        } else {
          console.error(`[Supabase] HTTP ${statusCode} en lote ${index + 1}:`, response.getContentText());
        }
      });

      console.log(`[Supabase] Consulta completada: ${allData.length} registros extraídos en ${successCount}/${requests.length} lotes exitosos.`);
      return allData;
    } catch (e) {
      console.error('[Supabase] Fallo de red HTTP al ejecutar fetchAll:', e.message);
      return [];
    }
  }

  return {
    isConfigured,
    getHistorialPorCodigos
  };
})();