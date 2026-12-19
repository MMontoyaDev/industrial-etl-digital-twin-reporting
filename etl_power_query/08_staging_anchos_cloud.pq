/*
 * ============================================================================
 * 08_staging_anchos_cloud.pq — Telemetría Dimensional y Calidad CSV (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   Parámetro pFuenteTelemetria ("./data/raw/telemetria_dimensiones.csv", UTF-8).
 *
 * Transformaciones clave:
 *   - Parsea CSV de 39 columnas capturado en planta (9 anchos, 3 alturas H1-H3,
 *     ancho objetivo, sección y pares de posición/gravedad X1/G1, X2/G2).
 *   - Descompone la clave DNI (NºFab_ancho.Bloque_ancho) y depura filas con error.
 *   - Normaliza los 9 anchos y Ancho_obj de cm a metros (/ 100).
 *
 * Salida:
 *   Tabla de telemetría dimensional enriquecida lista para fusión en capa Silver.
 * ============================================================================
 */
let
    Origen = Csv.Document(File.Contents(pFuenteTelemetria),[Delimiter=",", Columns=39, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Tipo cambiado" = Table.TransformColumnTypes(Origen,{{"Column1", type text}, {"Column2", type text}, {"Column3", type text}, {"Column4", type text}, {"Column5", type text}, {"Column6", type text}, {"Column7", type text}, {"Column8", type text}, {"Column9", type text}, {"Column10", type text}, {"Column11", type text}, {"Column12", type text}, {"Column13", type text}, {"Column14", type text}, {"Column15", type text}, {"Column16", type text}, {"Column17", type text}, {"Column18", type text}, {"Column19", type text}, {"Column20", type text}, {"Column21", type text}, {"Column22", type text}, {"Column23", type text}, {"Column24", type text}, {"Column25", type text}, {"Column26", type text}, {"Column27", type text}, {"Column28", type text}, {"Column29", type text}, {"Column30", type text}, {"Column31", type text}, {"Column32", type text}, {"Column33", type text}, {"Column34", type text}, {"Column35", type text}, {"Column36", type text}, {"Column37", type text}, {"Column38", type text}, {"Column39", type text}}),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Tipo cambiado",{"Column1", "Column2", "Column7", "Column11", "Column12", "Column13", "Column14", "Column15", "Column16", "Column17", "Column18", "Column19", "Column20", "Column21", "Column22", "Column9", "Column27", "Column29", "Column32", "Column34"}),
    #"Filas filtradas" = Table.SelectRows(#"Otras columnas quitadas", each ([Column1] <> "")),
    #"Dividir columna por delimitador" = Table.SplitColumn(#"Filas filtradas", "Column7", Splitter.SplitTextByDelimiter(".", QuoteStyle.Csv), {"Column7.1", "Column7.2"}),
    #"Tipo cambiado1" = Table.TransformColumnTypes(#"Dividir columna por delimitador",{{"Column7.1", type text}, {"Column7.2", Int64.Type}, {"Column1", type date}, {"Column11", type number}, {"Column12", type number}, {"Column13", type number}, {"Column15", type number}, {"Column16", type number}, {"Column17", type number}, {"Column19", type number}, {"Column20", type number}, {"Column21", type number}, {"Column27", type text}, {"Column29", type text}, {"Column32", type text}, {"Column34", type text}}),
    #"Errores quitados" = Table.RemoveRowsWithErrors(#"Tipo cambiado1", {"Column1", "Column7.1", "Column7.2", "Column11", "Column12", "Column13", "Column15", "Column16", "Column17", "Column19", "Column20", "Column21"}),
    #"Filas ordenadas" = Table.Sort(#"Errores quitados",{{"Column1", Order.Ascending}}),
    #"Columnas con nombre cambiado" = Table.RenameColumns(#"Filas ordenadas",{{"Column1", "Fecha_ancho"}, {"Column7.1", "NºFab_ancho"}, {"Column7.2", "Bloque_ancho"}, {"Column11", "Iniarr"}, {"Column12", "Inicentro"}, {"Column13", "Iniaba"}, {"Column15", "Mitarr"}, {"Column16", "Mitcentro"}, {"Column17", "Mitaba"}, {"Column19", "Finarr"}, {"Column20", "Fincentro"}, {"Column21", "Finaba"}, {"Column9", "Ancho_obj"}}),
    #"Columnas reordenadas" = Table.ReorderColumns(#"Columnas con nombre cambiado",{"Fecha_ancho", "NºFab_ancho", "Bloque_ancho", "Iniarr", "Inicentro", "Iniaba", "Mitarr", "Mitcentro", "Mitaba", "Finarr", "Fincentro", "Finaba", "Column14", "Column18", "Column22", "Ancho_obj", "Column2", "Column27", "Column29", "Column32", "Column34"}),
    #"Columnas con nombre cambiado1" = Table.RenameColumns(#"Columnas reordenadas",{{"Column14", "H1"}, {"Column18", "H2"}, {"Column22", "H3"}, {"Column2", "Sección"}, {"Column27", "X1"}, {"Column29", "Gravedad1"}, {"Column32", "X2"}, {"Column34", "Gravedad2"}}),
    #"Tipo cambiado2" = Table.TransformColumnTypes(#"Columnas con nombre cambiado1",{{"H1", type number}, {"H2", type number}, {"H3", type number}, {"Ancho_obj", type number}}),

    #"Normalizado a Metros (Div 100)" = Table.TransformColumns(#"Tipo cambiado2",{
        {"Iniarr", each if _ <> null then _ / 100 else null, type number},
        {"Mitarr", each if _ <> null then _ / 100 else null, type number},
        {"Finarr", each if _ <> null then _ / 100 else null, type number},
        {"Inicentro", each if _ <> null then _ / 100 else null, type number},
        {"Mitcentro", each if _ <> null then _ / 100 else null, type number},
        {"Fincentro", each if _ <> null then _ / 100 else null, type number},
        {"Iniaba", each if _ <> null then _ / 100 else null, type number},
        {"Mitaba", each if _ <> null then _ / 100 else null, type number},
        {"Finaba", each if _ <> null then _ / 100 else null, type number},
        {"Ancho_obj", each if _ <> null then _ / 100 else null, type number}
    })
in
    #"Normalizado a Metros (Div 100)"
