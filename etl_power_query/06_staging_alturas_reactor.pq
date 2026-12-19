/*
 * ============================================================================
 * 06_staging_alturas_reactor.pq — Alturas Iniciales de Reactor H0 (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   pRutaBase & "Excel_Ho.xlsx" (hoja "Hoja1", exportado desde sensores de REACTOR).
 *
 * Transformaciones clave:
 *   - Promueve cabeceras y filtra filas vacías fantasma sin clave DNI (Nº + bloque).
 *   - Ordena cronológicamente por Nº de fabricación y número de bloque.
 *   - Normaliza la altura inicial de salida de reactor H0 de cm a metros (/ 100).
 *
 * Salida:
 *   Tabla de alturas base H0 y orden cronológico real de espumación en REACTOR.
 * ============================================================================
 */
let
    Origen = Excel.Workbook(File.Contents(pRutaBase & "Excel_Ho.xlsx"), null, true),
    Hoja1_Sheet = Origen{[Item="Hoja1",Kind="Sheet"]}[Data],
    #"Encabezados promovidos" = Table.PromoteHeaders(Hoja1_Sheet, [PromoteAllScalars=true]),

    // Filtrado preventivo contra filas vacías fantasma del Excel
    #"Filas filtradas" = Table.SelectRows(#"Encabezados promovidos", each ([#"Nº"] <> null) and ([bloque] <> null)),

    #"Tipo cambiado" = Table.TransformColumnTypes(#"Filas filtradas",{{"Nº", Int64.Type}, {"bloque", Int64.Type}, {"Ho", type number}, {"Orden", type number}}),
    #"Filas ordenadas" = Table.Sort(#"Tipo cambiado",{{"Nº", Order.Ascending}, {"bloque", Order.Ascending}}),

    // Normalización dimensional (Conversión cm -> metros)
    #"Normalizado a Metros" = Table.TransformColumns(#"Filas ordenadas",{
        {"Ho", each if _ <> null then Number.Round(_ / 100, 4) else null, type number}
    }),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Normalizado a Metros",{"Nº", "bloque", "Ho", "Orden"})
in
    #"Otras columnas quitadas"
