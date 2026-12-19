/*
 * ============================================================================
 * 01_staging_fabricaciones.pq — Ingesta de Planificación de Reactor (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   pRutaBase & "AGENDA.xlsx" (hoja "Fabricaciones") + Left Join con
 *   03_staging_ensayos_detalle (Ensayos_Source).
 *
 * Transformaciones clave:
 *   - Filtra filas de cabecera/histórico antiguo (Índice >= 507) y valores vacíos.
 *   - Desdobla cada lote continuo en registros unitarios por bloque (1..RoundUp(NºBloques)).
 *   - Construye la clave primaria de lote (NºFAB.) con zero-padding de 2 dígitos.
 *   - Normaliza anchos de cm a metros (/ 100) y enriquece con promedios de laboratorio.
 *
 * Salida:
 *   Tabla granular a nivel DNI (NºFAB. + Bloque) lista para carga en capa Gold (PROD).
 * ============================================================================
 */
let
    Origen = Excel.Workbook(File.Contents(pRutaBase & "AGENDA.xlsx"), null, true),
    Fabricaciones_Sheet = Origen{[Item="Fabricaciones",Kind="Sheet"]}[Data],
    Personalizado1 = Table.SelectRows(#"Fabricaciones_Sheet", each [Column4] <> null and [Column4] <> "" and [Column4] <> "--"),
    #"Tipo cambiado" = Table.TransformColumnTypes(Personalizado1,{{"Column1", type any}, {"Column2", Int64.Type}, {"Column3", Int64.Type}, {"Column4", type any}, {"Column5", type any}, {"Column6", type any}, {"Column7", type text}, {"Column8", type any}, {"Column9", type any}, {"Column10", Int64.Type}, {"Column11", type any}, {"Column12", type any}, {"Column13", type any}, {"Column14", type any}, {"Column15", type any}, {"Column16", type any}, {"Column17", type any}, {"Column18", type any}, {"Column19", type text}, {"Column20", type any}, {"Column21", type any}, {"Column22", type text}, {"Column23", type number}, {"Column24", type any}, {"Column25", type any}, {"Column26", type number}}),
    #"Índice agregado" = Table.AddIndexColumn(#"Tipo cambiado", "Índice", 1, 1, Int64.Type),
    #"Filas filtradas" = Table.SelectRows(#"Índice agregado", each [Índice] >= 507),
    #"Valor reemplazado" = Table.ReplaceValue(#"Filas filtradas","--","",Replacer.ReplaceValue,{"Column4"}),
    #"Tipo cambiado1" = Table.TransformColumnTypes(#"Valor reemplazado",{{"Column5", type text}}),
    #"Personalizada agregada" = Table.AddColumn(#"Tipo cambiado1", "Bloque", each if [Column5] = null or [Column5] = "" then {1}
else
let
    numBloques = try Number.FromText([Column5]) otherwise 1,
    numBloquesRedondeado = Number.RoundUp(numBloques),
    listaCompleta = {1..numBloquesRedondeado}
in
    listaCompleta),
    #"Se expandió Bloque1" = Table.ExpandListColumn(#"Personalizada agregada", "Bloque"),
    #"Tipo cambiado7" = Table.TransformColumnTypes(#"Se expandió Bloque1",{{"Bloque", Int64.Type}}),
    #"Errores reemplazados" = Table.ReplaceErrorValues(#"Tipo cambiado7", {{"Column10", null}}),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Errores reemplazados",{"Column1", "Column2", "Column3", "Column4", "Column5", "Bloque", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20", "Column21", "Column22", "Column23", "Column24", "Column25", "Column26", "Índice"}),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Columnas reordenadas",{{"Bloque", "Bloque1"}}),
    #"Personalizada agregada1" = Table.AddColumn(#"Columnas con nombre cambiado", "NºBloques", each let
    valorNumerico = Number.FromText([Column5]),
    valorRedondeado = Number.Round(valorNumerico,1),
    textoFormateado = Number.ToText(valorRedondeado, "0.#", "es-ES")
in
    textoFormateado),
    #"Columnas reordenadas1" = Table.ReorderColumns(#"Personalizada agregada1",{"Column1", "Column2", "Column3", "Column4", "Column5", "NºBloques", "Bloque1", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20", "Column21", "Column22", "Column23", "Column24", "Column25", "Column26", "Índice"}),
    #"Agregar columna personalizada" = Table.AddColumn(#"Columnas reordenadas1", "NºFab.", each Text.Combine({Text.From([Column9], "es-ES"), Text.PadStart(Text.From([Column10], "es-ES"), 2, "0")}), type text),
    #"Columnas reordenadas2" = Table.ReorderColumns(#"Agregar columna personalizada",{"Column1", "Column2", "Column3", "Column4", "NºFab.", "Column5", "NºBloques", "Bloque1", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20", "Column21", "Column22", "Column23", "Column24", "Column25", "Column26", "Índice"}),
    #"Columnas con nombre cambiado1" = Table.RenameColumns(#"Columnas reordenadas2",{{"Column4", "FECHA"}, {"NºFab.", "NºFAB."}, {"NºBloques", "NºBLOQUES"}, {"Bloque1", "Bloque"}, {"Column6", "DENSIDAD"}, {"Column7", "COLOR"}, {"Column8", "ANCHO"}, {"Column13", "VACIO"}, {"Column27", "ANCHO_MAQ"}}),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Columnas con nombre cambiado1",{"FECHA", "NºFAB.", "NºBLOQUES", "Bloque", "DENSIDAD", "COLOR", "ANCHO", "VACIO", "ANCHO_MAQ"}),
    #"Tipo cambiado2" = Table.TransformColumnTypes(#"Otras columnas quitadas",{{"FECHA", type date}, {"NºBLOQUES", type number}, {"NºFAB.", Int64.Type}, {"ANCHO", type number}, {"ANCHO_MAQ", type number}}),
    #"Errores reemplazados1" = Table.ReplaceErrorValues(#"Tipo cambiado2", {{"NºFAB.", null}, {"ANCHO", null}, {"ANCHO_MAQ", null}}),
    #"Tipo cambiado3" = Table.TransformColumnTypes(#"Errores reemplazados1",{{"VACIO", Int64.Type}}),
    #"Errores reemplazados2" = Table.ReplaceErrorValues(#"Tipo cambiado3", {{"VACIO", null}}),
    #"Filas filtradas1" = Table.SelectRows(#"Errores reemplazados2", each ([#"NºFAB."] <> null)),
    #"Filas ordenadas" = Table.Sort(#"Filas filtradas1",{{"NºFAB.", Order.Ascending}, {"Bloque", Order.Ascending}}),
    #"Consultas combinadas" = Table.NestedJoin(#"Filas ordenadas", {"NºFAB."}, Ensayos_Source, {"NºFabricación"}, "Ensayos_Source", JoinKind.LeftOuter),
    #"Se expandió Ensayos_Source" = Table.ExpandTableColumn(#"Consultas combinadas", "Ensayos_Source", {"Densidad Prom.", "Hardness Prom."}, {"Densidad Prom.", "Hardness Prom."}),
    #"Valor reemplazado1" = Table.ReplaceValue(#"Se expandió Ensayos_Source",null,"PENDIENTE",Replacer.ReplaceValue,{"Densidad Prom.", "Hardness Prom."}),
    #"Columna dividida" = Table.TransformColumns(#"Valor reemplazado1", {{"ANCHO", each _ / 100, type number}, {"ANCHO_MAQ", each _ / 100, type number}}),
    #"Columnas reordenadas3" = Table.ReorderColumns(#"Columna dividida",{"FECHA", "NºFAB.", "NºBLOQUES", "Bloque", "DENSIDAD", "COLOR", "ANCHO", "VACIO", "Densidad Prom.", "Hardness Prom.", "ANCHO_MAQ"})
in
    #"Columnas reordenadas3"
