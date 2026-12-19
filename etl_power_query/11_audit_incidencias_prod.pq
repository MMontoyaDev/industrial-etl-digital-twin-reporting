/*
 * ============================================================================
 * 11_audit_incidencias_prod.pq — Auditoría de Incidencias en Producción (Reactor)
 * ============================================================================
 * Entrada:
 *   pRutaBase & "Incidencias.xlsx" (hoja "Hoja1", sección de registro en producción).
 *
 * Transformaciones clave:
 *   - Limpia espacios y estandariza en mayúsculas Tipo y Lado.
 *   - Agrupa por DNI (NºFab, Bloque) concatenando múltiples incidencias con "/".
 *
 * Salida:
 *   Tabla de contraste por DNI (NºFab, Bloque, Tipo, Lado, Longitud) para PROD!AG.
 * ============================================================================
 */
let
    Origen = Excel.Workbook(File.Contents(pRutaBase & "Incidencias.xlsx"), null, true),
    Hoja1_Sheet = Origen{[Item="Hoja1",Kind="Sheet"]}[Data],
    #"Encabezados promovidos" = Table.PromoteHeaders(Hoja1_Sheet, [PromoteAllScalars=true]),
    #"Tipo cambiado" = Table.TransformColumnTypes(#"Encabezados promovidos",{{"Fecha", type any}, {"NºFab", Int64.Type}, {"Bloque", Int64.Type}, {"Tipo", type text}, {"Lado", type text}, {"Longitud(m)", type text}, {"Column7", type any}, {"Column8", type any}, {"Fecha_1", type date}, {"NºFab_2", Int64.Type}, {"Bloque_3", Int64.Type}, {"Tipo_4", type text}, {"Lado_5", type text}, {"Longitud(m)_6", type text}, {"Column15", type text}, {"Column16", Int64.Type}, {"Column17", type text}, {"Corte varios dias", Int64.Type}}),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Tipo cambiado",{"NºFab", "Bloque", "Tipo", "Lado", "Longitud(m)"}),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Otras columnas quitadas",{{"Longitud(m)", "Longitud"}}),
    #"Texto recortado" = Table.TransformColumns(#"Columnas con nombre cambiado",{{"Tipo", Text.Trim, type text}, {"Lado", Text.Trim, type text}, {"Longitud", Text.Trim, type text}}),
    #"Texto en mayúsculas" = Table.TransformColumns(#"Texto recortado",{{"Tipo", Text.Upper, type text}, {"Lado", Text.Upper, type text}}),
    #"Filas agrupadas" = Table.Group(#"Texto en mayúsculas", {"NºFab", "Bloque"}, {{"Tipo_Concat", each Text.Combine([Tipo], "/"), type text}, {"Lado_Concat", each Text.Combine([Lado], "/"), type text}, {"Long_Concat", each Text.Combine([Longitud], "/"), type text}}),
    #"Columnas con nombre cambiado1" = Table.RenameColumns(#"Filas agrupadas",{{"Tipo_Concat", "Tipo"}, {"Lado_Concat", "Lado"}, {"Long_Concat", "Longitud"}})
in
    #"Columnas con nombre cambiado1"
