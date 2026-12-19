/*
 * ============================================================================
 * 04_staging_erp_corte.pq — Ingesta Batch de ERP Corte (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   Carpeta pRutaBase & "ERP" (ficheros diarios exportados de LINEA_CORTE_A y LINEA_CORTE_B).
 *
 * Transformaciones clave:
 *   - Extrae el identificador de máquina del nombre de fichero (delimitadores "_" y ".").
 *   - Descompone el código DNI compuesto (NºFAB.BLOQUE.SUB_BLOQUE).
 *   - Aplica heurística de normalización dimensional a metros para Largo [1,10),
 *     Ancho [1.4,3] y Alto [0.2,2] corrigiendo errores de captura en mm/cm/dm.
 *   - Calcula el volumen facturado unitario (Vf = L_m * W_m * H_m) a 4 decimales.
 *
 * Salida:
 *   Tabla consolidada de sub-bloques cortados lista para triangulación en Gemelo 3D.
 * ============================================================================
 */
let
    Origen = Folder.Files(pRutaBase & "ERP"),
    #"Otras columnas quitadas" = Table.SelectColumns(Origen,{"Content", "Name"}),
    #"Texto insertado entre delimitadores" = Table.AddColumn(#"Otras columnas quitadas", "Texto entre delimitadores", each Text.BetweenDelimiters([Name], "_", "."), type text),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Texto insertado entre delimitadores",{{"Texto entre delimitadores", "Máquina"}}),
    #"Columnas quitadas" = Table.RemoveColumns(#"Columnas con nombre cambiado",{"Name"}),
    #"Personalizada agregada" = Table.AddColumn(#"Columnas quitadas", "Datos Excel", each Excel.Workbook([Content])),
    #"Se expandió Datos Excel" = Table.ExpandTableColumn(#"Personalizada agregada", "Datos Excel", {"Name", "Data", "Item", "Kind", "Hidden"}, {"Name", "Data", "Item", "Kind", "Hidden"}),
    #"Filas filtradas" = Table.SelectRows(#"Se expandió Datos Excel", each true),
    #"Se expandió Data" = Table.ExpandTableColumn(#"Filas filtradas", "Data", {"Column1", "Column2", "Column3", "Column4", "Column5", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20"}, {"Column1", "Column2", "Column3", "Column4", "Column5", "Column6", "Column7", "Column8", "Column9", "Column10", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20"}),
    #"Otras columnas quitadas1" = Table.SelectColumns(#"Se expandió Data",{"Máquina", "Column1", "Column9", "Column11", "Column12", "Column13", "Column14", "Column16", "Column17", "Column3"}),
    #"Columnas con nombre cambiado1" = Table.RenameColumns(#"Otras columnas quitadas1",{{"Column1", "Fecha_Corte"}, {"Column9", "DNI"}, {"Column11", "COLOR"}, {"Column12", "LARGO"}, {"Column13", "ANCHO"}, {"Column14", "ALTO"}, {"Column16", "OBV"}, {"Column17", "CLIENTE"}, {"Column3", "DENSIDAD"}}),
    #"Dividir columna por delimitador" = Table.SplitColumn(#"Columnas con nombre cambiado1", "DNI", Splitter.SplitTextByDelimiter(".", QuoteStyle.Csv), {"DNI.1", "DNI.2", "DNI.3"}),
    #"Tipo cambiado" = Table.TransformColumnTypes(#"Dividir columna por delimitador",{{"DNI.1", type text}, {"DNI.2", Int64.Type}, {"DNI.3", Int64.Type}}),
    #"Columnas con nombre cambiado2" = Table.RenameColumns(#"Tipo cambiado",{{"DNI.1", "NºFAB."}, {"DNI.2", "BLOQUE"}, {"DNI.3", "SUB_BLOQUE"}}),
    #"Filas filtradas1" = Table.SelectRows(#"Columnas con nombre cambiado2", each ([BLOQUE] <> null)),
    #"Tipo cambiado1" = Table.TransformColumnTypes(#"Filas filtradas1",{{"Fecha_Corte", type date}, {"NºFAB.", Int64.Type}, {"COLOR", type text}, {"LARGO", type text}, {"ANCHO", type text}, {"ALTO", type text}, {"OBV", type text}, {"CLIENTE", type text}, {"DENSIDAD", type text}}),
    #"Tipo cambiado con configuración regional" = Table.TransformColumnTypes(#"Tipo cambiado1", {{"LARGO", type number}, {"ANCHO", type number}, {"ALTO", type number}}, "en-US"),
    #"Personalizada agregada2" = Table.AddColumn(#"Tipo cambiado con configuración regional", "Largo_", each let
        // Evaluación de largo [1,10) m
        L_m = if [LARGO] >= 1000 then [LARGO]/1000
              else if [LARGO] >= 70 then [LARGO]/100
              else if [LARGO] >= 10 then [LARGO]/10
              else [LARGO]
    in
        Number.Round(L_m, 4)),
    #"Columnas quitadas1" = Table.RemoveColumns(#"Personalizada agregada2",{"LARGO"}),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Columnas quitadas1",{"Máquina", "Fecha_Corte", "NºFAB.", "BLOQUE", "SUB_BLOQUE", "COLOR", "Largo_", "ANCHO", "ALTO", "OBV", "CLIENTE", "DENSIDAD"}),
    #"Tipo cambiado3" = Table.TransformColumnTypes(#"Columnas reordenadas",{{"Largo_", type number}}),
    #"Columnas con nombre cambiado3" = Table.RenameColumns(#"Tipo cambiado3",{{"Largo_", "LARGO"}}),
    #"Personalizada agregada1" = Table.AddColumn(#"Columnas con nombre cambiado3", "Vf", each let
        // Evaluación de largo [1,10) m
        L_m = if [LARGO] >= 1000 then [LARGO]/1000
              else if [LARGO] >= 100 then [LARGO]/100
              else if [LARGO] >= 10 then [LARGO]/10
              else [LARGO],

        // Evaluación de ancho [1.4,3] m
        W_m = if [ANCHO] > 300 then [ANCHO]/1000
              else if [ANCHO] > 30 then [ANCHO]/100
              else if [ANCHO] > 3 then [ANCHO]/10
              else [ANCHO],

        // Evaluación de alto [0.2,2] m
        H_m = if [ALTO] > 200 then [ALTO]/1000
              else if [ALTO] > 20 then [ALTO]/100
              else if [ALTO] > 2 then [ALTO]/10
              else [ALTO]
    in
        // Cálculo del volumen redondeando a 4 decimales
        Number.Round(L_m * W_m * H_m, 4)),
    #"Tipo cambiado2" = Table.TransformColumnTypes(#"Personalizada agregada1",{{"Vf", type number}, {"Fecha_Corte", type text}}),
    #"Columnas reordenadas1" = Table.ReorderColumns(#"Tipo cambiado2",{"Máquina", "Fecha_Corte", "NºFAB.", "BLOQUE", "SUB_BLOQUE", "COLOR", "LARGO", "ANCHO", "ALTO", "OBV", "CLIENTE", "Vf", "DENSIDAD"})
in
    #"Columnas reordenadas1"
