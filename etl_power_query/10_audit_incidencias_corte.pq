/*
 * ============================================================================
 * 10_audit_incidencias_corte.pq — Auditoría Bidireccional de Incidencias en Corte
 * ============================================================================
 * Entrada:
 *   pRutaBase & "Incidencias.xlsx" (hoja "Hoja1", sección de registro en corte).
 *
 * Transformaciones clave:
 *   - Normaliza cadenas (Trim + Upper) y descompone tuplas empaquetadas por "/"
 *     (Tipo, Lado, Longitud) en registros unitarios.
 *   - Aplica agregación Map-Reduce por (NºFab, Bloque, Tipo_Unitario, Lado_Unitario)
 *     sumando longitudes de bloques cortados en varios días.
 *   - Reensambla en formato canónico separado por " / " para cruce con PROD!AF.
 *
 * Salida:
 *   Tabla agregada por DNI (NºFab, Bloque, Tipo, Lado, Long, Fecha).
 * ============================================================================
 */
let
    Origen = Excel.Workbook(File.Contents(pRutaBase & "Incidencias.xlsx"), null, true),
    Hoja1_Sheet = Origen{[Item="Hoja1",Kind="Sheet"]}[Data],
    #"Encabezados promovidos" = Table.PromoteHeaders(Hoja1_Sheet, [PromoteAllScalars=true]),
    #"Tipo cambiado" = Table.TransformColumnTypes(#"Encabezados promovidos",{{"Fecha", type any}, {"NºFab", Int64.Type}, {"Bloque", Int64.Type}, {"Tipo", type text}, {"Lado", type text}, {"Longitud(m)", type text}, {"Column7", type any}, {"Column8", type any}, {"Fecha_1", type text}, {"NºFab_2", Int64.Type}, {"Bloque_3", Int64.Type}, {"Tipo_4", type text}, {"Lado_5", type text}, {"Longitud(m)_6", type text}, {"Column15", type text}, {"Column16", type any}, {"Column17", type any}, {"Corte varios dias", Int64.Type}}),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Tipo cambiado",{"Fecha_1", "NºFab_2", "Bloque_3", "Tipo_4", "Lado_5", "Longitud(m)_6"}),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Otras columnas quitadas",{{"NºFab_2", "NºFab"}, {"Bloque_3", "Bloque"}, {"Tipo_4", "Tipo"}, {"Lado_5", "Lado"}, {"Longitud(m)_6", "Longitud"}}),
    #"Texto recortado" = Table.TransformColumns(#"Columnas con nombre cambiado",{{"Tipo", Text.Trim, type text}, {"Lado", Text.Trim, type text}, {"Longitud", Text.Trim, type text}}),
    #"Texto en mayúsculas" = Table.TransformColumns(#"Texto recortado",{{"Tipo", Text.Upper, type text}, {"Lado", Text.Upper, type text}}),
    #"Personalizada agregada" = Table.AddColumn(#"Texto en mayúsculas", "Datos_Empaquetados", each let
        Tipos = Text.Split([Tipo], "/"),
        Lados = Text.Split([Lado], "/"),
        Longs = Text.Split(Text.From([Longitud]), "/")
    in
        Table.FromColumns({Tipos, Lados, Longs}, {"Tipo_Unitario", "Lado_Unitario", "Longitud_Unitaria"})),
    #"Errores quitados" = Table.RemoveRowsWithErrors(#"Personalizada agregada", {"Datos_Empaquetados"}),
    #"Se expandió Datos_Empaquetados" = Table.ExpandTableColumn(#"Errores quitados", "Datos_Empaquetados", {"Tipo_Unitario", "Lado_Unitario", "Longitud_Unitaria"}, {"Tipo_Unitario", "Lado_Unitario", "Longitud_Unitaria"}),
    #"Tipo cambiado1" = Table.TransformColumnTypes(#"Se expandió Datos_Empaquetados",{{"Fecha_1", type text}, {"Tipo_Unitario", type text}, {"Lado_Unitario", type text}, {"Longitud_Unitaria", type number}}),
    #"Filas agrupadas" = Table.Group(#"Tipo cambiado1", {"NºFab", "Bloque"}, {{"Fecha_1", each Text.Combine(List.Distinct(List.Transform([Fecha_1], Text.From)), " - "), type text}, {"SubTabla", each _, type table [NºFab=nullable number, Bloque=nullable number, Tipo=text, Lado=text, Longitud=text, Tipo_Unitario=nullable text, Lado_Unitario=nullable text, Longitud_Unitaria=nullable number]}}),
    #"Personalizada agregada1" = Table.AddColumn(#"Filas agrupadas", "Auditoria_Final", each let
        // Agrupa sumando los defectos idénticos dentro de la sub-tabla
        TablaAgrupada = Table.Group([SubTabla], {"Tipo_Unitario", "Lado_Unitario"}, {{"Suma_Long", each List.Sum([Longitud_Unitaria]), type number}}),

        // Concatena los resultados limpios
        T = Text.Combine(TablaAgrupada[Tipo_Unitario], " / "),
        L = Text.Combine(TablaAgrupada[Lado_Unitario], " / "),
        Long = Text.Combine(List.Transform(TablaAgrupada[Suma_Long], Text.From), " / ")
    in
        [Tipo_F = T, Lado_F = L, Long_F = Long]),
    #"Se expandió Auditoria_Final" = Table.ExpandRecordColumn(#"Personalizada agregada1", "Auditoria_Final", {"Tipo_F", "Lado_F", "Long_F"}, {"Tipo_F", "Lado_F", "Long_F"}),
    #"Tipo cambiado2" = Table.TransformColumnTypes(#"Se expandió Auditoria_Final",{{"Tipo_F", type text}, {"Lado_F", type text}, {"Long_F", type text}}),
    #"Columnas quitadas" = Table.RemoveColumns(#"Tipo cambiado2",{"SubTabla"}),
    #"Columnas con nombre cambiado1" = Table.RenameColumns(#"Columnas quitadas",{{"Tipo_F", "Tipo"}, {"Lado_F", "Lado"}, {"Long_F", "Long"}}),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Columnas con nombre cambiado1",{"NºFab", "Bloque", "Tipo", "Lado", "Long", "Fecha_1"}),
    #"Columnas con nombre cambiado2" = Table.RenameColumns(#"Columnas reordenadas",{{"Fecha_1", "Fecha"}})
in
    #"Columnas con nombre cambiado2"
