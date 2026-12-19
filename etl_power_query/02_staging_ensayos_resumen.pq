/*
 * ============================================================================
 * 02_staging_ensayos_resumen.pq — Ensayos Zonales de Laboratorio (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   pRutaBase & "ENSAYOS/ENSAYOS.xlsx" (hoja "RESULTADOS").
 *
 * Transformaciones clave:
 *   - Parsea fechas en formato regional es-ES y filtra registros válidos.
 *   - Compone la clave de lote NºFab concatenando prefijo y secuencia.
 *   - Extrae métricas físico-mecánicas por estratos (BOT, MID, TOP) de
 *     densidad (RO_*), dureza (H_*), porosidad y resiliencia.
 *
 * Salida:
 *   Tabla de ensayos de laboratorio a nivel lote (1 fila por ensayo).
 * ============================================================================
 */
let
    Origen = Excel.Workbook(File.Contents(pRutaBase & "ENSAYOS/ENSAYOS.xlsx"), null, true),
    RESULTADOS_Sheet = Origen{[Item="RESULTADOS",Kind="Sheet"]}[Data],
    #"Filas filtradas" = Table.SelectRows(RESULTADOS_Sheet, each ([Column3] <> null)),
    #"Tipo cambiado con configuración regional" = Table.TransformColumnTypes(#"Filas filtradas", {{"Column2", type date}}, "es-ES"),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Tipo cambiado con configuración regional",{"Column2", "Column3", "Column4", "Column9", "Column10", "Column11", "Column17", "Column18", "Column19", "Column25", "Column26"}),
    #"Errores quitados" = Table.RemoveRowsWithErrors(#"Otras columnas quitadas", {"Column2", "Column3", "Column4", "Column9", "Column10", "Column11", "Column17", "Column18", "Column19", "Column25", "Column26"}),
    #"Columna combinada insertada" = Table.AddColumn(#"Errores quitados", "NºFab", each Text.Combine({Text.From([Column3], "es-ES"), Text.From([Column4], "es-ES")}), type text),
    #"Columnas quitadas" = Table.RemoveColumns(#"Columna combinada insertada",{"Column3", "Column4"}),
    #"Filas filtradas1" = Table.SelectRows(#"Columnas quitadas", each [Column2] >= #date(2025, 10, 10)),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Filas filtradas1",{"Column2", "NºFab", "Column9", "Column10", "Column11", "Column17", "Column18", "Column19", "Column25", "Column26"}),
    #"Tipo cambiado" = Table.TransformColumnTypes(#"Columnas reordenadas",{{"NºFab", Int64.Type}, {"Column9", type number}, {"Column10", type number}, {"Column11", type number}, {"Column17", type number}, {"Column18", type number}, {"Column19", type number}, {"Column25", type number}, {"Column26", type number}}),
    #"Errores reemplazados" = Table.ReplaceErrorValues(#"Tipo cambiado", {{"Column2", null}, {"NºFab", null}, {"Column9", null}, {"Column10", null}, {"Column11", null}, {"Column17", null}, {"Column18", null}, {"Column19", null}, {"Column25", null}, {"Column26", null}}),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Errores reemplazados",{{"Column2", "FECHA"}, {"Column9", "RO_BOT"}, {"Column10", "RO_MID"}, {"Column11", "RO_TOP"}, {"Column17", "H_BOT"}, {"Column18", "H_MID"}, {"Column19", "H_TOP"}, {"Column25", "POROSIDAD"}, {"Column26", "RESILIENCIA"}})
in
    #"Columnas con nombre cambiado"
