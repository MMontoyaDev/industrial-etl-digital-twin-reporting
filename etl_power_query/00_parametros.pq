/*
 * ============================================================================
 * 00_parametros.pq — Parámetros Globales de Entorno (Capa Bronze / Silver)
 * ============================================================================
 * Propósito:
 *   Centraliza las rutas de ingesta de archivos locales y telemetría para
 *   desacoplar las consultas Power Query M de rutas de red o directorios
 *   productivos rígidos.
 *
 * Uso:
 *   Definir en Power Query como parámetros de texto independientes:
 *     - pRutaBase         -> Ruta raíz de los ficheros fuente (Bronze).
 *     - pFuenteTelemetria -> Ruta del CSV de telemetría dimensional.
 * ============================================================================
 */

// Parámetro 1: Directorio raíz de datos crudos (Bronze)
let
    pRutaBase = "./data/raw/" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
in
    pRutaBase

/*
// Parámetro 2: Fuente CSV de telemetría dimensional (definir como parámetro independiente en Power Query)
let
    pFuenteTelemetria = "./data/raw/telemetria_dimensiones.csv" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
in
    pFuenteTelemetria
*/
