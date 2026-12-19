/*
 * ============================================================================
 * 07_staging_anchos_local.pq — Telemetría Dimensional Histórica Local (Bronze -> Silver)
 * ============================================================================
 * Entrada:
 *   pRutaBase & "Incidencias.xlsx" (hoja "Hoja1", registro local de anchos en mm).
 *
 * Transformaciones clave:
 *   - Selecciona la matriz espacial de 9 puntos de ancho (Inicio/Mitad/Fin x Arriba/Centro/Abajo).
 *   - Sustituye ceros espurios por null para evitar sesgos en la integración numérica.
 *   - Normaliza las 9 cotas de milímetros a metros (/ 1000).
 *
 * Salida:
 *   Tabla de anchos locales en metros lista para fusión en 09_silver_matriz_dimensiones.
 * ============================================================================
 */
let
    Origen = Excel.Workbook(File.Contents(pRutaBase & "Incidencias.xlsx"), null, true),
    Hoja1_Sheet = Origen{[Item="Hoja1",Kind="Sheet"]}[Data],
    #"Encabezados promovidos" = Table.PromoteHeaders(Hoja1_Sheet, [PromoteAllScalars=true]),
    #"Tipo cambiado" = Table.TransformColumnTypes(#"Encabezados promovidos",{{"Fecha", type any}, {"NºFab", Int64.Type}, {"Bloque", Int64.Type}, {"Tipo", type text}, {"Lado", type text}, {"Longitud(m)", type text}, {"Column7", type any}, {"Column8", type any}, {"Fecha_1", type date}, {"NºFab_2", Int64.Type}, {"Bloque_3", Int64.Type}, {"Tipo_4", type text}, {"Lado_5", type text}, {"Longitud(m)_6", type text}, {"Column15", type text}, {"Column16", Int64.Type}, {"Column17", type text}, {"Corte varios dias", Int64.Type}, {"Column19", type any}, {"Fecha_ancho", type date}, {"NºFab_ancho", Int64.Type}, {"Bloque_ancho", Int64.Type}, {"Iniarr", Int64.Type}, {"Inicentro", Int64.Type}, {"Iniaba", Int64.Type}, {"Mitarr", Int64.Type}, {"Mitcentro", Int64.Type}, {"Mitaba", Int64.Type}, {"Finarr", Int64.Type}, {"Fincentro", Int64.Type}, {"Finaba", Int64.Type}, {"Column32", Int64.Type}}),
    #"Otras columnas quitadas" = Table.SelectColumns(#"Tipo cambiado",{"Fecha_ancho", "NºFab_ancho", "Bloque_ancho", "Iniarr", "Inicentro", "Iniaba", "Mitarr", "Mitcentro", "Mitaba", "Finarr", "Fincentro", "Finaba"}),
    #"Tipo cambiado1" = Table.TransformColumnTypes(#"Otras columnas quitadas",{{"Fecha_ancho", type date}}),
    #"Filas filtradas" = Table.SelectRows(#"Tipo cambiado1", each ([NºFab_ancho] <> null)),
    #"Filas ordenadas" = Table.Sort(#"Filas filtradas",{{"Fecha_ancho", Order.Ascending}}),
    #"Valor reemplazado" = Table.ReplaceValue(#"Filas ordenadas",0,null,Replacer.ReplaceValue,{"Fecha_ancho", "Iniarr", "Inicentro", "Iniaba", "Mitarr", "Mitcentro", "Mitaba", "Finarr", "Fincentro", "Finaba"}),
    #"Tipo cambiado2" = Table.TransformColumnTypes(#"Valor reemplazado",{{"NºFab_ancho", type text}, {"Iniarr", type number}, {"Inicentro", type number}, {"Iniaba", type number}, {"Mitarr", type number}, {"Mitcentro", type number}, {"Mitaba", type number}, {"Finarr", type number}, {"Fincentro", type number}, {"Finaba", type number}}),

    #"Normalizado a Metros (Div 1000)" = Table.TransformColumns(#"Tipo cambiado2",{
        {"Iniarr", each if _ <> null then _ / 1000 else null, type number},
        {"Mitarr", each if _ <> null then _ / 1000 else null, type number},
        {"Finarr", each if _ <> null then _ / 1000 else null, type number},
        {"Inicentro", each if _ <> null then _ / 1000 else null, type number},
        {"Mitcentro", each if _ <> null then _ / 1000 else null, type number},
        {"Fincentro", each if _ <> null then _ / 1000 else null, type number},
        {"Iniaba", each if _ <> null then _ / 1000 else null, type number},
        {"Mitaba", each if _ <> null then _ / 1000 else null, type number},
        {"Finaba", each if _ <> null then _ / 1000 else null, type number}
    })
in
    #"Normalizado a Metros (Div 1000)"
