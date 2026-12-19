/*
 * ============================================================================
 * 05_staging_erp_laminado.pq — Ingesta Batch de ERP Laminado (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   Carpeta pRutaBase & "ERP_LAMINADO" (exportaciones diarias de LINEA_LAMINADO_C).
 *
 * Transformaciones clave:
 *   - Extrae fecha de respaldo desde el nombre de fichero cuando la columna FECHA es nula.
 *   - Descompone la clave de lámina (NºFAB.BLOQUE.LÁMINA) y tipifica en cultura en-US.
 *   - Normaliza largos de lámina (corrección de escala x1000) y alturas de bloque (cm -> m).
 *   - Calcula volumen facturado por lámina (Vf_lámina = L * W * H).
 *
 * Salida:
 *   Tabla de producción en rollos/láminas lista para la hoja ERP_LAMINADO.
 * ============================================================================
 */
let
    Origen = Folder.Files(pRutaBase & "ERP_LAMINADO"),
    #"Otras columnas quitadas" = Table.SelectColumns(Origen, {"Content", "Name"}),
    #"Texto extraído antes del delimitador" = Table.TransformColumns(#"Otras columnas quitadas", {{"Name", each Text.BeforeDelimiter(_, "_"), type text}}),
    #"Columnas con nombre cambiado1" = Table.RenameColumns(#"Texto extraído antes del delimitador",{{"Name", "Fecha Archivo"}}),
    #"Tipo cambiado3" = Table.TransformColumnTypes(#"Columnas con nombre cambiado1",{{"Fecha Archivo", type date}}),
    #"Personalizada agregada" = Table.AddColumn(#"Tipo cambiado3", "Datos Excel", each Excel.Workbook([Content])),
    #"Se expandió Datos Excel" = Table.ExpandTableColumn(#"Personalizada agregada", "Datos Excel", {"Name", "Data", "Item", "Kind", "Hidden"}, {"Name", "Data", "Item", "Kind", "Hidden"}),
    #"Filas filtradas" = Table.SelectRows(#"Se expandió Datos Excel", each true),
    #"Columnas quitadas" = Table.RemoveColumns(#"Filas filtradas",{"Content", "Item", "Kind", "Hidden"}),
    #"Se expandió Data" = Table.ExpandTableColumn(#"Columnas quitadas", "Data", {"Column1", "Column2", "Column3", "Column4", "Column5", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20"}, {"Column1", "Column2", "Column3", "Column4", "Column5", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20"}),
    #"Columnas quitadas1" = Table.RemoveColumns(#"Se expandió Data",{"Name"}),
    #"Dividir columna por delimitador" = Table.SplitColumn(#"Columnas quitadas1", "Column9", Splitter.SplitTextByDelimiter(".", QuoteStyle.Csv), {"Column9.1", "Column9.2", "Column9.3"}),
    #"Tipo cambiado" = Table.TransformColumnTypes(#"Dividir columna por delimitador",{{"Column9.1", type text}, {"Column9.2", Int64.Type}, {"Column9.3", Int64.Type}}),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Tipo cambiado",{{"Column1", "FECHA"},{"Column3", "DENS.AUX"},{"Column4", "COLOR.AUX"},{"Column5", "LARGO_BLOQUE"},{"Column7", "ALTO_BLOQUE"}, {"Column9.1", "NºFAB."}, {"Column9.2", "BLOQUE"}, {"Column9.3", "SUB_BLOQUE"}, {"Column10", "DENSIDAD"}, {"Column11", "COLOR"}, {"Column12", "LARGO"}, {"Column13", "ANCHO"}, {"Column14", "ALTO"}, {"Column17", "CLIENTE"}, {"Column18", "DEFECTO"}}),
    #"Filas filtradas1" = Table.SelectRows(#"Columnas con nombre cambiado", each ([BLOQUE] <> null)),
    #"Columna condicional agregada" = Table.AddColumn(#"Filas filtradas1", "Fecha_def", each if [FECHA] = null then [Fecha Archivo] else [FECHA]),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Columna condicional agregada",{"Fecha_def", "Fecha Archivo", "FECHA", "Column2", "DENS.AUX", "COLOR.AUX", "LARGO_BLOQUE", "Column6", "ALTO_BLOQUE", "Column8", "NºFAB.", "BLOQUE", "SUB_BLOQUE", "DENSIDAD", "COLOR", "LARGO", "ANCHO", "ALTO", "Column15", "Column16", "CLIENTE", "DEFECTO", "Column19", "Column20"}),
    #"Otras columnas quitadas1" = Table.SelectColumns(#"Columnas reordenadas",{"NºFAB.", "BLOQUE", "SUB_BLOQUE", "DENSIDAD", "COLOR", "LARGO", "ANCHO", "ALTO", "CLIENTE", "DEFECTO", "Fecha_def", "DENS.AUX", "COLOR.AUX", "LARGO_BLOQUE", "ALTO_BLOQUE"}),
    #"Columnas reordenadas1" = Table.ReorderColumns(#"Otras columnas quitadas1",{"Fecha_def", "NºFAB.", "BLOQUE", "SUB_BLOQUE", "DENSIDAD", "COLOR", "LARGO", "ANCHO", "ALTO", "CLIENTE", "DEFECTO","DENS.AUX", "COLOR.AUX", "LARGO_BLOQUE", "ALTO_BLOQUE"}),
    #"Tipo cambiado con configuración regional" = Table.TransformColumnTypes(#"Columnas reordenadas1", {{"Fecha_def", type date}, {"LARGO", type number}, {"ANCHO", type number}, {"ALTO", type number}, {"LARGO_BLOQUE", type number}, {"ALTO_BLOQUE", type number}}, "en-US"),
    #"Tipo cambiado1" = Table.TransformColumnTypes(#"Tipo cambiado con configuración regional",{ {"NºFAB.", Int64.Type}, {"BLOQUE", Int64.Type}, {"SUB_BLOQUE", Int64.Type}, {"DENSIDAD", type text}, {"COLOR", type text}, {"CLIENTE", type text}, {"DEFECTO", type text}, {"DENS.AUX", type text}, {"COLOR.AUX", type text}}),
    #"Personalizada agregada2" = Table.AddColumn(#"Tipo cambiado1", "Largoaux", each let
        // Evaluación de largo [1,10) m
        L_m = if [LARGO] >= 10000 and [LARGO] < 100000 then [LARGO]/1000
              else if [LARGO] >= 100000 and [LARGO] < 1000000 then [LARGO]/1000
              else [LARGO]
    in
        Number.Round(L_m, 4)),
    #"Tipo cambiado5" = Table.TransformColumnTypes(#"Personalizada agregada2",{{"Largoaux", type number}}),
    #"Columnas quitadas2" = Table.RemoveColumns(#"Tipo cambiado5",{"LARGO"}),
    #"Columnas con nombre cambiado3" = Table.RenameColumns(#"Columnas quitadas2",{{"Largoaux", "LARGO"}}),
    #"Personalizada agregada1" = Table.AddColumn(#"Columnas con nombre cambiado3", "Vf_lámina", each let
        L_m = [LARGO],
        W_m = [ANCHO],
        H_m = [ALTO]
    in
        Number.Round(L_m * W_m * H_m, 4)),
    #"Tipo cambiado2" = Table.TransformColumnTypes(#"Personalizada agregada1",{{"Vf_lámina", type number}}),
    #"Columnas con nombre cambiado2" = Table.RenameColumns(#"Tipo cambiado2",{{"Fecha_def", "FECHA"}, {"SUB_BLOQUE", "LÁMINA"}}),
    #"Tipo cambiado4" = Table.TransformColumnTypes(#"Columnas con nombre cambiado2",{{"FECHA", type text}}),
    #"Columnas reordenadas2" = Table.ReorderColumns(#"Tipo cambiado4",{"FECHA", "NºFAB.", "BLOQUE", "LÁMINA", "DENSIDAD", "COLOR", "LARGO", "ANCHO", "ALTO", "CLIENTE", "DEFECTO", "Vf_lámina", "DENS.AUX", "COLOR.AUX", "LARGO_BLOQUE", "ALTO_BLOQUE"}),
    #"Columnas quitadas3" = Table.RemoveColumns(#"Columnas reordenadas2",{"DENSIDAD", "COLOR"}),
    #"Columnas con nombre cambiado4" = Table.RenameColumns(#"Columnas quitadas3",{{"DENS.AUX", "DENSIDAD"}, {"COLOR.AUX", "COLOR"}}),
    #"Columnas reordenadas3" = Table.ReorderColumns(#"Columnas con nombre cambiado4",{"FECHA", "NºFAB.", "BLOQUE", "LÁMINA", "DENSIDAD", "COLOR", "LARGO", "ANCHO", "ALTO", "CLIENTE", "DEFECTO", "Vf_lámina", "LARGO_BLOQUE", "ALTO_BLOQUE"}),
    #"Personalizada agregada3" = Table.AddColumn(#"Columnas reordenadas3", "ALTO_AUX", each let
        // Evaluación de ALTO [10,100) cm -> m
        A_m = if [ALTO_BLOQUE] >= 10 and [ALTO_BLOQUE] < 100
              then [ALTO_BLOQUE]/100
              else [ALTO_BLOQUE]
    in
        Number.Round(A_m, 4)),
    #"Columnas quitadas4" = Table.RemoveColumns(#"Personalizada agregada3",{"ALTO_BLOQUE"}),
    #"Tipo cambiado6" = Table.TransformColumnTypes(#"Columnas quitadas4",{{"ALTO_AUX", type number}}),
    #"Columnas con nombre cambiado5" = Table.RenameColumns(#"Tipo cambiado6",{{"ALTO_AUX", "ALTO_BLOQUE"}})
in
    #"Columnas con nombre cambiado5"
