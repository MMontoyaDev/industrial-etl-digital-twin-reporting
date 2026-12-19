/*
 * ============================================================================
 * 09_silver_matriz_dimensiones.pq — Matriz Maestra Dimensional 9x3 (Capa Silver)
 * ============================================================================
 * Entrada:
 *   Unión (Table.Combine) de 07_staging_anchos_local (Anchos_Local) y
 *   08_staging_anchos_cloud (Anchos_Cloud), ya normalizados en metros.
 *
 * Transformaciones clave:
 *   - Agrupa por DNI (NºFab_ancho, Bloque_ancho) consolidando múltiples días de corte.
 *   - Preserva trazabilidad cronológica de fechas, secciones y defectos (X1/G1, X2/G2)
 *     con cortafuegos cronológico para datos históricos.
 *   - Aplica imputación transversal por comodines (Dia2) y saneamiento específico
 *     para bloques procesados en LINEA_LAMINADO_C.
 *   - Repara alturas faltantes (H1, H2, H3) mediante interpolación lineal/vecinal
 *     condicionada a la presencia de mediciones de ancho en cada estación.
 *
 * Salida:
 *   Tabla maestra Silver de 21 columnas con geometría 3D limpia y redondeada a 4 dec.
 * ============================================================================
 */
let
    // Unificamos los orígenes (ya normalizados en metros en sus respectivas consultas)
    Origen = Table.Combine({Anchos_Local, Anchos_Cloud}),

    // --- MOTOR DE REGLAS CON TRAZABILIDAD, ALTURAS Y REPARACIÓN MULTIDIMENSIONAL ---
    #"Matriz_Fusionada" = Table.Group(Origen, {"NºFab_ancho", "Bloque_ancho"}, {
        {"Registro_Maestro", each
            let
                // 1. Trazabilidad cronológica de fechas (saneamiento preventivo de nulos)
                ListaFechas = List.Distinct(List.Sort(List.RemoveNulls(_[Fecha_ancho]))),
                TrazabilidadFechas = if List.IsEmpty(ListaFechas) then null else Text.Combine(List.Transform(ListaFechas, each Date.ToText(_, "dd/MM/yyyy")), " / "),

                // 2. Cortafuegos cronológico seguro contra valores nulos
                MinFecha = List.Min(List.RemoveNulls(_[Fecha_ancho])),
                EsHistorico = if MinFecha = null then true else MinFecha < #date(2026, 3, 23),

                // 3. Trazabilidad cronológica de Secciones
                ListaSecciones = List.Select(List.Transform(_[Sección], (x) => if x = null then null else Text.Trim(Text.Upper(x))), (x) => x <> null),
                TrazabilidadSeccion = if EsHistorico then null else Text.Combine(ListaSecciones, "/"),

                // 4. Trazabilidad de incidencias con imputación explícita "S.I"
                ListaX1 = List.Transform(_[X1], (x) => if x = null or Text.Trim(x) = "" then "S.I" else Text.Trim(Text.Upper(x))),
                CronologiaX1 = if EsHistorico then null else Text.Combine(ListaX1, "/"),

                ListaG1 = List.Transform(_[Gravedad1], (x) => if x = null or Text.Trim(x) = "" then "S.I" else Text.Trim(Text.Upper(x))),
                CronologiaG1 = if EsHistorico then null else Text.Combine(ListaG1, "/"),

                ListaX2 = List.Transform(_[X2], (x) => if x = null or Text.Trim(x) = "" then "S.I" else Text.Trim(Text.Upper(x))),
                CronologiaX2 = if EsHistorico then null else Text.Combine(ListaX2, "/"),

                ListaG2 = List.Transform(_[Gravedad2], (x) => if x = null or Text.Trim(x) = "" then "S.I" else Text.Trim(Text.Upper(x))),
                CronologiaG2 = if EsHistorico then null else Text.Combine(ListaG2, "/"),

                // 5. Identificación de registros base y comodines de segundo día
                Base = _{0},
                Dia2 = if Table.RowCount(_) > 1 then _{1} else null,

                Comodin_Arr = if Dia2 <> null then List.Average(List.Select({Dia2[Iniarr], Dia2[Mitarr], Dia2[Finarr]}, each _ <> null)) else null,
                Comodin_Centro = if Dia2 <> null then List.Average(List.Select({Dia2[Inicentro], Dia2[Mitcentro], Dia2[Fincentro]}, each _ <> null)) else null,
                Comodin_Aba = if Dia2 <> null then List.Average(List.Select({Dia2[Iniaba], Dia2[Mitaba], Dia2[Finaba]}, each _ <> null)) else null,
                Comodin_H = if Dia2 <> null then List.Average(List.Select({Dia2[H1], Dia2[H2], Dia2[H3]}, each _ <> null)) else null,

                Consolidacion = [
                    Fecha_ancho = TrazabilidadFechas,
                    Sección = TrazabilidadSeccion,
                    Ancho_obj = Base[Ancho_obj],

                    X1 = CronologiaX1,
                    Gravedad1 = CronologiaG1,
                    X2 = CronologiaX2,
                    Gravedad2 = CronologiaG2,

                    Iniarr = if Base[Iniarr] <> null then Base[Iniarr] else Comodin_Arr,
                    Mitarr = if Base[Mitarr] <> null then Base[Mitarr] else Comodin_Arr,
                    Finarr = if Base[Finarr] <> null then Base[Finarr] else Comodin_Arr,

                    Inicentro = if Base[Inicentro] <> null then Base[Inicentro] else Comodin_Centro,
                    Mitcentro = if Base[Mitcentro] <> null then Base[Mitcentro] else Comodin_Centro,
                    Fincentro = if Base[Fincentro] <> null then Base[Fincentro] else Comodin_Centro,

                    Iniaba = if Base[Iniaba] <> null then Base[Iniaba] else Comodin_Aba,
                    Mitaba = if Base[Mitaba] <> null then Base[Mitaba] else Comodin_Aba,
                    Finaba = if Base[Finaba] <> null then Base[Finaba] else Comodin_Aba,

                    H1 = if Base[H1] <> null then Base[H1]
                         else if Dia2 <> null and Dia2[H1] <> null then Dia2[H1]
                         else Comodin_H,

                    H2 = if Base[H2] <> null then Base[H2]
                         else if Dia2 <> null and Dia2[H2] <> null then Dia2[H2]
                         else Comodin_H,

                    H3 = if Base[H3] <> null then Base[H3]
                         else if Dia2 <> null and Dia2[H3] <> null then Dia2[H3]
                         else Comodin_H
                ],

                // 5.1 Saneamiento para LINEA_LAMINADO_C (protección ?? contra nulos)
                List_Ini = List.RemoveNulls({Consolidacion[Iniarr], Consolidacion[Inicentro], Consolidacion[Iniaba]}),
                Avg_Ini = if List.Count(List_Ini) > 0 and List.Count(List_Ini) < 3 then List.Average(List_Ini) else null,

                List_Mit = List.RemoveNulls({Consolidacion[Mitarr], Consolidacion[Mitcentro], Consolidacion[Mitaba]}),
                Avg_Mit = if List.Count(List_Mit) > 0 and List.Count(List_Mit) < 3 then List.Average(List_Mit) else null,

                List_Fin = List.RemoveNulls({Consolidacion[Finarr], Consolidacion[Fincentro], Consolidacion[Finaba]}),
                Avg_Fin = if List.Count(List_Fin) > 0 and List.Count(List_Fin) < 3 then List.Average(List_Fin) else null,

                Saneamiento_Laminado = if Text.Contains(TrazabilidadSeccion ?? "", "LINEA_LAMINADO_C") then [
                    Iniarr = if Consolidacion[Iniarr] = null then Avg_Ini else Consolidacion[Iniarr],
                    Inicentro = if Consolidacion[Inicentro] = null then Avg_Ini else Consolidacion[Inicentro],
                    Iniaba = if Consolidacion[Iniaba] = null then Avg_Ini else Consolidacion[Iniaba],

                    Mitarr = if Consolidacion[Mitarr] = null then Avg_Mit else Consolidacion[Mitarr],
                    Mitcentro = if Consolidacion[Mitcentro] = null then Avg_Mit else Consolidacion[Mitcentro],
                    Mitaba = if Consolidacion[Mitaba] = null then Avg_Mit else Consolidacion[Mitaba],

                    Finarr = if Consolidacion[Finarr] = null then Avg_Fin else Consolidacion[Finarr],
                    Fincentro = if Consolidacion[Fincentro] = null then Avg_Fin else Consolidacion[Fincentro],
                    Finaba = if Consolidacion[Finaba] = null then Avg_Fin else Consolidacion[Finaba]
                ] else [
                    Iniarr = Consolidacion[Iniarr], Inicentro = Consolidacion[Inicentro], Iniaba = Consolidacion[Iniaba],
                    Mitarr = Consolidacion[Mitarr], Mitcentro = Consolidacion[Mitcentro], Mitaba = Consolidacion[Mitaba],
                    Finarr = Consolidacion[Finarr], Fincentro = Consolidacion[Fincentro], Finaba = Consolidacion[Finaba]
                ],

                Consolidacion_Reparada = Record.Combine({Consolidacion, Saneamiento_Laminado}),

                // 6. Interpolación condicional de alturas (H1, H2, H3)
                hasW1 = Consolidacion_Reparada[Iniarr] <> null or Consolidacion_Reparada[Inicentro] <> null or Consolidacion_Reparada[Iniaba] <> null,
                hasW2 = Consolidacion_Reparada[Mitarr] <> null or Consolidacion_Reparada[Mitcentro] <> null or Consolidacion_Reparada[Mitaba] <> null,
                hasW3 = Consolidacion_Reparada[Finarr] <> null or Consolidacion_Reparada[Fincentro] <> null or Consolidacion_Reparada[Finaba] <> null,

                preH1 = Consolidacion_Reparada[H1],
                preH2 = Consolidacion_Reparada[H2],
                preH3 = Consolidacion_Reparada[H3],

                numH = (if preH1 <> null then 1 else 0) + (if preH2 <> null then 1 else 0) + (if preH3 <> null then 1 else 0),

                finalH1 = if preH1 <> null then preH1
                          else if hasW1 and numH > 0 then (if preH2 <> null then preH2 else preH3)
                          else null,

                finalH3 = if preH3 <> null then preH3
                          else if hasW3 and numH > 0 then (if preH2 <> null then preH2 else preH1)
                          else null,

                finalH2 = if preH2 <> null then preH2
                          else if hasW2 and numH > 0 then
                              if preH1 <> null and preH3 <> null then (preH1 + preH3) / 2
                              else if preH1 <> null then preH1
                              else preH3
                          else null,

                Fusion = Record.Combine({
                    Record.RemoveFields(Consolidacion_Reparada, {"H1", "H2", "H3"}),
                    [H1 = finalH1, H2 = finalH2, H3 = finalH3]
                })
            in
                Fusion, type record
        }
    }),

    // --- EXPANSIÓN Y TIPADO DE LA MATRIZ ---
    #"Se expandió Registro_Maestro" = Table.ExpandRecordColumn(#"Matriz_Fusionada", "Registro_Maestro",
        {"Fecha_ancho", "Sección", "Ancho_obj", "Iniarr", "Mitarr", "Finarr", "Inicentro", "Mitcentro", "Fincentro", "Iniaba", "Mitaba", "Finaba", "H1", "H2", "H3", "X1", "Gravedad1", "X2", "Gravedad2"}
    ),

    #"Tipos de salida" = Table.TransformColumnTypes(#"Se expandió Registro_Maestro",{
        {"Fecha_ancho", type text},
        {"Sección", type text},
        {"Ancho_obj", type number},
        {"Iniarr", type number}, {"Mitarr", type number}, {"Finarr", type number},
        {"Inicentro", type number}, {"Mitcentro", type number}, {"Fincentro", type number},
        {"Iniaba", type number}, {"Mitaba", type number}, {"Finaba", type number},
        {"H1", type number}, {"H2", type number}, {"H3", type number},
        {"X1", type text}, {"Gravedad1", type text}, {"X2", type text}, {"Gravedad2", type text}
    }),

    // Redondeo de precisión a 4 decimales
    #"Redondeo Final" = Table.TransformColumns(#"Tipos de salida",{
        {"Ancho_obj", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Iniarr", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Mitarr", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Finarr", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Inicentro", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Mitcentro", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Fincentro", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Iniaba", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Mitaba", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"Finaba", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"H1", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"H2", each if _ <> null then Number.Round(_, 4) else null, type number},
        {"H3", each if _ <> null then Number.Round(_, 4) else null, type number}
    }),

    #"Columnas reordenadas" = Table.ReorderColumns(#"Redondeo Final",{"Fecha_ancho", "Sección", "NºFab_ancho", "Bloque_ancho", "Ancho_obj", "Iniarr", "Mitarr", "Finarr", "Inicentro", "Mitcentro", "Fincentro", "Iniaba", "Mitaba", "Finaba", "H1", "H2", "H3", "X1", "Gravedad1", "X2", "Gravedad2"}),
    #"Tipo cambiado" = Table.TransformColumnTypes(#"Columnas reordenadas",{{"NºFab_ancho", Int64.Type}}),

    // Topología exacta esperada por la capa Gold (PROD)
    #"Columnas reordenadas1" = Table.ReorderColumns(#"Tipo cambiado",{"Fecha_ancho", "NºFab_ancho", "Bloque_ancho", "Iniarr", "Mitarr", "Finarr", "Inicentro", "Mitcentro", "Fincentro", "Iniaba", "Mitaba", "Finaba", "H1", "H2", "H3", "Ancho_obj", "Sección", "X1", "Gravedad1", "X2", "Gravedad2"})
in
    #"Columnas reordenadas1"
