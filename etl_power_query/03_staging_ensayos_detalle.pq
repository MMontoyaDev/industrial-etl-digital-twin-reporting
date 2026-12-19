/*
 * ============================================================================
 * 03_staging_ensayos_detalle.pq — Promedios de Densidad y Dureza (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   pRutaBase & "ENSAYOS/ENSAYOS.xlsx" (hoja "RESULTADOS").
 *
 * Transformaciones clave:
 *   - Filtra ventana operativa (Índice >= 1672) y descarta cabeceras/separadores.
 *   - Redondea y formatea en cultura es-ES las columnas de Densidad Prom. y Hardness Prom.
 *   - Genera la clave entera NºFabricación para el Left Join con 01_staging_fabricaciones.
 *
 * Salida:
 *   Tabla de consulta rápida (NºFabricación, Densidad Prom., Hardness Prom.).
 * ============================================================================
 */
let
    Origen = Excel.Workbook(File.Contents(pRutaBase & "ENSAYOS/ENSAYOS.xlsx"), null, true),
    RESULTADOS_Sheet = Origen{[Item="RESULTADOS",Kind="Sheet"]}[Data],
    Personalizado1 = Table.SelectRows(#"RESULTADOS_Sheet", each [Column3] <> null and [Column3] <> "" and [Column3] <> "--"),
    #"Tipo cambiado" = Table.TransformColumnTypes(Personalizado1,{{"Column1", type any}, {"Column2", type any}, {"Column3", type any}, {"Column4", type any}, {"Column5", type any}, {"Column6", type text}, {"Column7", type any}, {"Column8", type any}, {"Column9", type any}, {"Column10", type any}, {"Column11", type any}, {"Column12", type any}, {"Column13", type any}, {"Column14", type any}, {"Column15", type any}, {"Column16", type number}, {"Column17", type any}, {"Column18", type any}, {"Column19", type any}, {"Column20", type any}, {"Column21", type any}, {"Column22", type any}, {"Column23", type any}, {"Column24", type number}, {"Column25", type any}, {"Column26", type any}, {"Column27", type text}, {"Column28", type text}, {"Column29", type text}, {"Column30", type any}, {"Column31", type any}, {"Column32", type any}, {"Column33", type text}, {"Column34", type text}, {"Column35", type any}, {"Column36", type any}, {"Column37", type any}, {"Column38", type any}, {"Column39", type any}, {"Column40", type any}, {"Column41", type any}, {"Column42", type any}, {"Column43", type any}, {"Column44", type any}, {"Column45", type any}, {"Column46", type any}}),
    #"Índice agregado" = Table.AddIndexColumn(#"Tipo cambiado", "Índice", 1, 1, Int64.Type),
    #"Filas filtradas1" = Table.SelectRows(#"Índice agregado", each [Índice] >= 1672),
    #"Tipo cambiado1" = Table.TransformColumnTypes(#"Filas filtradas1",{{"Column12", type text}}),
    #"Personalizada agregada" = Table.AddColumn(#"Tipo cambiado1", "Densidad Prom.", each let
    valorNumerico = Number.FromText([Column12]),
    valorRedondeado = Number.Round(valorNumerico,1),
    textoFormateado = Number.ToText(valorRedondeado, "0.#", "es-ES")
in
    textoFormateado),
    #"Tipo cambiado2" = Table.TransformColumnTypes(#"Personalizada agregada",{{"Column20", type text}}),
    #"Personalizada agregada1" = Table.AddColumn(#"Tipo cambiado2", "Hardness Prom.", each let
    valorNumerico = Number.FromText([Column20]),
    valorRedondeado = Number.Round(valorNumerico,1),
    textoFormateado = Number.ToText(valorRedondeado, "0.#", "es-ES")
in
    textoFormateado),
    #"Columna combinada insertada" = Table.AddColumn(#"Personalizada agregada1", "NºFabricación", each Text.Combine({Text.From([Column3], "es-ES"), Text.From([Column4], "es-ES")}), type text),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Columna combinada insertada",{"Densidad Prom.", "Hardness Prom.", "NºFabricación"}),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Otras columnas quitadas",{"NºFabricación", "Densidad Prom.", "Hardness Prom."}),
    #"Tipo cambiado3" = Table.TransformColumnTypes(#"Columnas reordenadas",{{"NºFabricación", Int64.Type}}),
    #"Errores quitados" = Table.RemoveRowsWithErrors(#"Tipo cambiado3", {"NºFabricación"}),
    #"Filas ordenadas" = Table.Sort(#"Errores quitados",{{"NºFabricación", Order.Ascending}})
in
    #"Filas ordenadas"
