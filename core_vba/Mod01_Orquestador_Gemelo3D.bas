' ==============================================================================
' Mod01_Orquestador_Gemelo3D.bas — Orquestador Capa Silver -> Gold & Gemelo 3D
' Incluye: Integración Simpson 1/3, Imputación k-NN, FSM Derrames, Reconstrucción
' 3D (FIFO/LIFO), Auditoría de Curado y Catálogos MDM Anonimizados.
' ==============================================================================



' ==========================================
' MACRO MAESTRA DE SINCRONIZACIÓN (Optimizada V2.1)
' ==========================================
Sub SincronizarDatosMaestro()
    Dim wsOrigen As Worksheet, wsDestino As Worksheet
    
    On Error Resume Next
    Set wsOrigen = ThisWorkbook.Sheets("RAW_PQ")
    Set wsDestino = ThisWorkbook.Sheets("PROD")
    On Error GoTo 0
    
    If wsOrigen Is Nothing Then
        MsgBox "Falta la hoja 'RAW_PQ'. El código no puede sincronizar.", vbCritical
        Exit Sub
    End If
    
    ' 1. ACTUALIZAR CONSULTAS
    Debug.Print "Actualizando Power Query..."
    ActiveWorkbook.RefreshAll
    
    ' 2. DETECTAR TAMAÑO
    Dim ultFilaOrigen As Long
    ultFilaOrigen = wsOrigen.Cells(wsOrigen.Rows.count, 1).End(xlUp).Row
    If ultFilaOrigen < 2 Then Exit Sub
    
    Dim numFilasNuevas As Long
    numFilasNuevas = ultFilaOrigen - 1
    
  ' =========================================================
    ' 3. BLOQUE DE LIMPIEZA INTELIGENTE Y BLINDAJE DE TABLA
    ' =========================================================
    Dim filaCorte2025 As Long: filaCorte2025 = 1863
    Dim filaFinalNueva As Long: filaFinalNueva = filaCorte2025 + numFilasNuevas
    Dim ultFilaDestinoActual As Long
    ultFilaDestinoActual = wsDestino.Cells(wsDestino.Rows.count, 1).End(xlUp).Row
    
    ' CONTRACCIÓN FÍSICA SEGURA
    If ultFilaDestinoActual > filaFinalNueva Then
        On Error Resume Next
        If wsDestino.FilterMode Then wsDestino.ShowAllData
        On Error GoTo 0
        wsDestino.Rows((filaFinalNueva + 1) & ":" & ultFilaDestinoActual).Delete Shift:=xlUp
    End If
    
    ' 4. INYECCIÓN DE DATOS CRUDOS
    Dim filaDestinoInicio As Long: filaDestinoInicio = filaCorte2025 + 1
    
    ' Pegado directo en bloque (mucho más rápido)
    wsDestino.Cells(filaDestinoInicio, 1).Resize(numFilasNuevas, 8).Value = wsOrigen.Range("A2:H" & ultFilaOrigen).Value
    wsDestino.Cells(filaDestinoInicio, 29).Resize(numFilasNuevas, 2).Value = wsOrigen.Range("I2:J" & ultFilaOrigen).Value
    wsDestino.Cells(filaDestinoInicio, 83).Resize(numFilasNuevas, 1).Value = wsOrigen.Range("K2:K" & ultFilaOrigen).Value
        
    ' 5. EJECUTAR MOTORES DE CÁLCULO
    Dim filaFinalTotal As Long
    filaFinalTotal = wsDestino.Cells(wsDestino.Rows.count, 1).End(xlUp).Row
    
    ' --- FASE 5.1: DATA CLEANSING (Preprocesamiento de Nulos) ---
    On Error Resume Next
    Dim rngIncidencias As Range
    Set rngIncidencias = wsDestino.Range("M" & filaDestinoInicio & ":O" & filaFinalTotal)
    rngIncidencias.SpecialCells(xlCellTypeBlanks).Value = "NO"
    wsDestino.Range("P" & filaDestinoInicio & ":P" & filaFinalTotal).SpecialCells(xlCellTypeBlanks).Value = 0
    wsDestino.Range("X" & filaDestinoInicio & ":X" & filaFinalTotal).SpecialCells(xlCellTypeBlanks).Value = 0
    On Error GoTo 0
    
    Call SincronizarOrdenCronologico(wsDestino, filaFinalTotal)
    
    ' --- FASE 5.2: MOTORES CORE DE PLANTA ---
    Call CalcularDeltasOptimizado(wsDestino, filaFinalTotal)
    Call CalcularMetricasAcumuladas(wsDestino, filaFinalTotal)
    Call CalcularEcosistemaDesperdicios(wsDestino, filaFinalTotal)
    
    ' --- FASE 5.3: PARÁMETROS FÍSICOS E INYECCIÓN DE SENSORES CRUDOS ---
    Call AnalizarDesviacionDensidad
    Call AnalizarDesviacionDureza
    Call SincronizarDimensionesGemelo(wsDestino, filaDestinoInicio, filaFinalTotal) ' 1º Rellena AH:AS
    Call IntegrarAlturaInicial(wsDestino, filaFinalTotal)                           ' 2º Rellena AT (H0)
    
    ' --- FASE 5.4: INTEGRACIÓN EXTERNA (Data Lake ERP) ---
    Call IntegrarDatosERP(wsDestino, 5, filaFinalTotal)                             ' 3º Rellena AW:AZ
    Call TestMaquinaEstadosDerrame(wsDestino, filaFinalTotal)                       ' 4º Calcula AE (con AY listo)
    Call IntegrarDatosERPLaminado(wsDestino, 5, filaFinalTotal)                        ' 5º Rellena BD:BL (con AQ:AS, AE y AY listos)
    
    ' --- FASE 5.5: GEMELO GEOMÉTRICO Y SPC ---
    Call CalcularVolumenBruto(wsDestino, filaFinalTotal)                            ' 6º Calcula AU:AV (con AE, AY, BF, BG y AT listos)
    Call AuditarMatrizAnchos(wsDestino, 5, filaFinalTotal)
    
    ' --- FASE 5.6: CÁLCULOS CRUZADOS ---
    Call CalcularMetrosPendientes(wsDestino, filaFinalTotal)
    Call AuditarTiempoCurado(wsDestino, filaFinalTotal)
    
    Call EjecutarGemeloDigital(wsDestino, 5, filaFinalTotal)
    
    ' --- FASE 5.7: AUDITORIA DE CALIDAD ---
    Call IntegrarAnalisisLaboratorio(wsDestino, filaFinalTotal)
    Call InyectarMetadatosCalidad(wsDestino, filaFinalTotal)
    
    ' --- FASE 5.8: MOTOR DE MASAS Y LINAJE VISUAL ---
    Call CalcularMasasKG(wsDestino, 5, filaFinalTotal)
    
    ' 6. RENDERIZADO VISUAL
    Call ConfigurarEncabezados
    Call ConvertirEnTablasExcel
    Call AjustarRangoTablaExcel(wsDestino)
    
    ' 7. RENDERIZADO DE TELEMETRÍA
    Call AplicarSombreadoTelemetria(wsDestino, filaFinalTotal)
    
    Call EnfocarUltimoDiaProduccion(wsDestino)
    
    MsgBox "Sincronización completada. (Filas procesadas: " & numFilasNuevas & ")", vbInformation
End Sub

' ==============================================================================
' AUDITORÍA DE TIEMPOS DE CURADO V2.1 (DQ: Días | DR: Alerta | DS: Subs / COMPLETO)
' Evalúa exclusivamente el primer corte prematuro frente a la completitud física
' ==============================================================================
Sub AuditarTiempoCurado(wsProd As Worksheet, ultimaFilaProd As Long)
    If ultimaFilaProd < 5 Then Exit Sub
    
    Dim wsERP As Worksheet, wsLaminado As Worksheet
    On Error Resume Next
    Set wsERP = ThisWorkbook.Sheets("ERP")
    Set wsLaminado = ThisWorkbook.Sheets("ERP_LAMINADO")
    On Error GoTo 0
    
    ' --- DECLARACIÓN GLOBAL DE VARIABLES (Evita colisiones de ámbito en VBA) ---
    Dim i As Long, DNI As String
    Dim fProd As Date, esVisco As Boolean
    Dim fCorte As Date, subBloque As String, strSubs As String
    Dim largoSub As Double, mPrimerDia As Double
    Dim diasCorte As Long, limDias As Long
    Dim secM As String, fRegistrada As Date
    Dim arrOut() As Variant
    Dim dias As Long, esPrematuro As Boolean
    Dim valAY As Double, valBE As Double, valAE As Double
    Dim strV As String, esParadaCola As Boolean
    Dim blqCompletadoPrematuro As Boolean, mPrematuros As Double
    Dim colDQ As Integer
    
    ' 1. CARGA DE DATOS DE PRODUCCIÓN EN RAM (Col A hasta BE = 57 columnas)
    Dim arrProd As Variant: arrProd = wsProd.Range("A5:BE" & ultimaFilaProd).Value
    Dim numFilasProd As Long: numFilasProd = UBound(arrProd, 1)
    
    Dim dictMetaProd As Object: Set dictMetaProd = CreateObject("Scripting.Dictionary")
    dictMetaProd.CompareMode = vbTextCompare
    
    For i = 1 To numFilasProd
        DNI = Trim(CStr(arrProd(i, 2))) & "|" & Trim(CStr(arrProd(i, 4)))
        If DNI <> "|" And IsDate(arrProd(i, 1)) Then
            If Not dictMetaProd.Exists(DNI) Then
                fProd = DateValue(arrProd(i, 1))
                esVisco = EsViscoelasticaPorDensidad(CStr(arrProd(i, 5)))
                dictMetaProd.Add DNI, Array(fProd, esVisco)
            End If
        End If
    Next i
    
    ' 2. DICCIONARIOS DE RASTREO EN ERP Y LINEA_LAMINADO_C
    ' dictMinFecha(DNI) -> Fecha de corte más antigua
    ' dictPrimerCortePrematuro(DNI) -> Array(strSubsPrimerDia, metrosPrimerDia, fechaPrimerCorte)
    Dim dictMinFecha As Object: Set dictMinFecha = CreateObject("Scripting.Dictionary")
    Dim dictPrimerCortePrematuro As Object: Set dictPrimerCortePrematuro = CreateObject("Scripting.Dictionary")
    dictMinFecha.CompareMode = vbTextCompare
    dictPrimerCortePrematuro.CompareMode = vbTextCompare
    Dim dictMaxFecha As Object: Set dictMaxFecha = CreateObject("Scripting.Dictionary")
    dictMaxFecha.CompareMode = vbTextCompare
    
    ' A) Rastreo en ERP Principal
    If Not wsERP Is Nothing Then
        Dim uF_ERP As Long: uF_ERP = wsERP.Cells(wsERP.Rows.count, "C").End(xlUp).Row
        If uF_ERP >= 2 Then
            Dim arrERP As Variant: arrERP = wsERP.Range("A2:M" & uF_ERP).Value
            For i = 1 To UBound(arrERP, 1)
                secM = UCase(Trim(CStr(arrERP(i, 13) & "")))
                If InStr(secM, "AGLOMERADO") = 0 And InStr(secM, "AGL") = 0 And InStr(secM, "ALG") = 0 Then
                    If IsDate(arrERP(i, 2)) And Trim(CStr(arrERP(i, 3))) <> "" Then
                        DNI = Trim(CStr(arrERP(i, 3))) & "|" & Trim(CStr(arrERP(i, 4)))
                        fCorte = DateValue(arrERP(i, 2))
                        subBloque = Trim(CStr(arrERP(i, 5)))
                        largoSub = SafeDblCurado(arrERP(i, 7))
                        
                        ' 1. Guardar la fecha global más antigua del DNI
                        If Not dictMinFecha.Exists(DNI) Then
                            dictMinFecha.Add DNI, fCorte
                        ElseIf fCorte < dictMinFecha(DNI) Then
                            dictMinFecha(DNI) = fCorte ' FIX: Asignación directa en lugar de .Add
                            If Not dictMaxFecha.Exists(DNI) Then
                            dictMaxFecha.Add DNI, fCorte
                        ElseIf fCorte > dictMaxFecha(DNI) Then
                            dictMaxFecha(DNI) = fCorte
                        End If
                        End If
                        
                        ' 2. Capturar específicamente los sub-bloques y metros de ESE primer día de corte prematuro
                        If dictMetaProd.Exists(DNI) Then
                            fProd = dictMetaProd(DNI)(0)
                            esVisco = dictMetaProd(DNI)(1)
                            limDias = IIf(esVisco, 3, 2)
                            diasCorte = DateDiff("d", fProd, fCorte)
                            
                            If diasCorte < limDias Then
                                If Not dictPrimerCortePrematuro.Exists(DNI) Then
                                    ' Primera vez que vemos este corte prematuro
                                    dictPrimerCortePrematuro.Add DNI, Array(fCorte, subBloque, largoSub)
                                Else
                                    fRegistrada = CDate(dictPrimerCortePrematuro(DNI)(0))
                                    
                                    If fCorte < fRegistrada Then
                                        ' Encontramos un corte AÚN MÁS ANTIGUO: reiniciamos el acumulador de ese día
                                        dictPrimerCortePrematuro(DNI) = Array(fCorte, subBloque, largoSub)
                                    ElseIf fCorte = fRegistrada Then
                                        ' Mismo día prematuro: acumulamos metros y sub-bloques
                                        strSubs = CStr(dictPrimerCortePrematuro(DNI)(1))
                                        mPrimerDia = CDbl(dictPrimerCortePrematuro(DNI)(2)) + largoSub
                                        If subBloque <> "" Then
                                            If strSubs = "" Then
                                                strSubs = subBloque
                                            ElseIf InStr(1, "/" & strSubs & "/", "/" & subBloque & "/") = 0 Then
                                                strSubs = strSubs & "/" & subBloque
                                            End If
                                        End If
                                        dictPrimerCortePrematuro(DNI) = Array(fRegistrada, strSubs, mPrimerDia)
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If
    
    ' B) Rastreo en ERP LINEA_LAMINADO_C (Solo Fecha Mínima para DQ y DR)
    If Not wsLaminado Is Nothing Then
        Dim uF_Laminado As Long: uF_Laminado = wsLaminado.Cells(wsLaminado.Rows.count, "B").End(xlUp).Row
        If uF_Laminado >= 2 Then
            Dim arrLaminado As Variant: arrLaminado = wsLaminado.Range("A2:C" & uF_Laminado).Value
            For i = 1 To UBound(arrLaminado, 1)
                If IsDate(arrLaminado(i, 1)) And Trim(CStr(arrLaminado(i, 2))) <> "" Then
                    DNI = Trim(CStr(arrLaminado(i, 2))) & "|" & Trim(CStr(arrLaminado(i, 3)))
                    fCorte = DateValue(arrLaminado(i, 1))
                    
                    If Not dictMinFecha.Exists(DNI) Then
                        dictMinFecha.Add DNI, fCorte
                    ElseIf fCorte < dictMinFecha(DNI) Then
                        dictMinFecha(DNI) = fCorte ' FIX: Asignación directa
                        If Not dictMaxFecha.Exists(DNI) Then
                        dictMaxFecha.Add DNI, fCorte
                    ElseIf fCorte > dictMaxFecha(DNI) Then
                        dictMaxFecha(DNI) = fCorte
                    End If
                    End If
                End If
            Next i
        End If
    End If
    
    ' 3. EVALUACIÓN FINAL
    ReDim arrOut(1 To numFilasProd, 1 To 3)
    
    For i = 1 To numFilasProd
        DNI = Trim(CStr(arrProd(i, 2))) & "|" & Trim(CStr(arrProd(i, 4)))
        If DNI <> "|" And IsDate(arrProd(i, 1)) Then
            fProd = DateValue(arrProd(i, 1))
            esVisco = EsViscoelasticaPorDensidad(CStr(arrProd(i, 5)))
            
            If dictMinFecha.Exists(DNI) Then
                fCorte = dictMinFecha(DNI)
                dias = DateDiff("d", fProd, fCorte)
                
                arrOut(i, 1) = dias
                esPrematuro = False
                
                If esVisco Then
                    If dias < 3 Then arrOut(i, 2) = "NO OK (< 72H)": esPrematuro = True Else arrOut(i, 2) = "OK"
                Else
                    If dias < 2 Then arrOut(i, 2) = "NO OK (< 48H)": esPrematuro = True Else arrOut(i, 2) = "OK"
                End If
                
                ' Evaluar columna DS utilizando EXCLUSIVAMENTE los datos del primer corte prematuro
                If esPrematuro And dictPrimerCortePrematuro.Exists(DNI) Then
                    strSubs = CStr(dictPrimerCortePrematuro(DNI)(1))
                    mPrematuros = CDbl(dictPrimerCortePrematuro(DNI)(2))
                    
                    valAY = SafeDblCurado(arrProd(i, 51))
                    valBE = SafeDblCurado(arrProd(i, 57))
                    valAE = ParsearDerramesCurado(CStr(arrProd(i, 31) & ""))
                    strV = UCase(Trim(CStr(arrProd(i, 22) & "")))
                    esParadaCola = (InStr(strV, "PARADA") > 0 Or InStr(strV, "FIN") > 0)
                    
                    blqCompletadoPrematuro = False
                    
                    ' Verificamos si en ese primer día de corte se completó el bloque o cola
                    If mPrematuros >= 42 Then
                        blqCompletadoPrematuro = True
                    ElseIf valAE > 0 And mPrematuros >= (valAE * 0.85) Then
                        blqCompletadoPrematuro = True
                    ElseIf esParadaCola And valAY > 0 And Abs(mPrematuros - valAY) <= 0.15 Then
                        blqCompletadoPrematuro = True
                    End If
                    
                    Dim tieneCortePosterior As Boolean: tieneCortePosterior = False
                    If dictMaxFecha.Exists(DNI) Then
                        If dictMaxFecha(DNI) > fCorte Then tieneCortePosterior = True
                    End If
                    
                    If blqCompletadoPrematuro And Not tieneCortePosterior Then
                        arrOut(i, 3) = "COMPLETO"
                    Else
                        arrOut(i, 3) = strSubs
                    End If
                Else
                    arrOut(i, 3) = ""
                End If
            Else
                arrOut(i, 1) = ""
                arrOut(i, 2) = "EN STOCK"
                arrOut(i, 3) = ""
            End If
        Else
            arrOut(i, 1) = ""
            arrOut(i, 2) = ""
            arrOut(i, 3) = ""
        End If
    Next i
    
    ' 4. VOLCADO Y PINTADO BATCH (DQ = 121, DR = 122, DS = 123)
    Application.ScreenUpdating = False
    colDQ = 121
    
    With wsProd.Cells(5, colDQ).Resize(numFilasProd, 3)
        .Columns(1).NumberFormat = "0"
        .Columns(2).NumberFormat = "@"
        .Columns(3).NumberFormat = "@"
        .Value = arrOut
        .HorizontalAlignment = xlCenter
        .Font.Bold = True
        .Font.ColorIndex = xlAutomatic
    End With
    
    For i = 1 To numFilasProd
        If arrOut(i, 2) Like "NO OK*" Then
            wsProd.Cells(i + 4, colDQ + 1).Font.Color = RGB(255, 0, 0)
            wsProd.Cells(i + 4, colDQ + 2).Font.Color = RGB(255, 0, 0)
        ElseIf arrOut(i, 2) = "OK" Then
            wsProd.Cells(i + 4, colDQ + 1).Font.Color = RGB(0, 153, 0)
        ElseIf arrOut(i, 2) = "EN STOCK" Then
            wsProd.Cells(i + 4, colDQ + 1).Font.Color = RGB(128, 128, 128)
        End If
    Next i
    Application.ScreenUpdating = True
End Sub


' ==============================================================================
' FUNCIONES AUXILIARES PRIVADAS PARA AUDITORÍA DE CURADO
' ==============================================================================
Private Function SafeDblCurado(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        SafeDblCurado = val(Replace(CStr(v), ",", "."))
    Else
        SafeDblCurado = 0
    End If
End Function

Private Function ParsearDerramesCurado(ByVal strVal As String) As Double
    Dim sum As Double: sum = 0
    Dim arr() As String, idx As Integer
    If Trim(strVal) <> "" And Trim(strVal) <> "0" Then
        arr = Split(strVal, "/")
        For idx = LBound(arr) To UBound(arr)
            sum = sum + SafeDblCurado(arr(idx))
        Next idx
    End If
    ParsearDerramesCurado = sum
End Function




' ==============================================================================
' MOTOR VECTORIAL DE MASAS (KG) Y LINAJE VISUAL (COLUMNAS DF A DP)
' ==============================================================================
Public Sub CalcularMasasKG(ByVal ws As Worksheet, ByVal filaInicio As Long, ByVal filaFin As Long)
    If filaFin < filaInicio Then Exit Sub
    
    Dim prevUpdating As Boolean: prevUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    
    Dim datos As Variant
    datos = ws.Range("A1:DE" & filaFin).Value
    
    Dim numFilas As Long: numFilas = filaFin - filaInicio + 1
    Dim arrKG() As Variant
    ReDim arrKG(1 To numFilas, 1 To 11)
    
    Dim usaSalvavidasE() As Boolean
    Dim filaConDatos() As Boolean
    ReDim usaSalvavidasE(1 To numFilas)
    ReDim filaConDatos(1 To numFilas)
    
    Dim i As Long, rOut As Long, c As Integer
    Dim densAC As Double, densE As Double, densAplicable As Double
    Dim vAU As Double, vAV As Double, vAZ As Double, vBH As Double, vBI As Double, vBJ As Double
    Dim vCI As Double, vCK As Double, vCM As Double, vCQ As Double, vDB As Double, vDE As Double
    Dim vLaminadoRef As Double
    Dim vOrig(1 To 11) As Double
    
    For i = filaInicio To filaFin
        rOut = i - filaInicio + 1
        
        For c = 1 To 11
            arrKG(rOut, c) = ""
            vOrig(c) = 0
        Next c
        
        If Trim(CStr(datos(i, 2) & "")) <> "" Then
            densAC = ValSeguroKG(datos(i, 29)) ' AC
            
            If densAC > 0 Then
                densAplicable = densAC
                usaSalvavidasE(rOut) = False
            Else
                densE = ExtraerDensidadTeoricaE(CStr(datos(i, 5) & ""))
                If densE >= 26 Then
                    densAplicable = densE - 0.2
                ElseIf densE > 0 Then
                    densAplicable = densE - 0.4
                Else
                    densAplicable = 0
                End If
                If densAplicable < 0 Then densAplicable = 0
                usaSalvavidasE(rOut) = True
            End If
            
            If densAplicable > 0 Then
                vAU = ValSeguroKG(datos(i, 47))  ' AU: Vol Bruto Simpson
                vAV = ValSeguroKG(datos(i, 48))  ' AV: Vol Bruto Estimado
                vAZ = ValSeguroKG(datos(i, 52))  ' AZ: Vol Facturado ERP
                vBH = ValSeguroKG(datos(i, 60))  ' BH: Vol Bruto Laminado
                vBI = ValSeguroKG(datos(i, 61))  ' BI: Vol ERP LINEA_LAMINADO_C (Antes Laminar)
                vBJ = ValSeguroKG(datos(i, 62))  ' BJ: Vol Facturado Laminado
                vCI = ValSeguroKG(datos(i, 87))  ' CI: Vol Dto Altura
                vCK = ValSeguroKG(datos(i, 89))  ' CK: Vol Downgrades / CL
                vCM = ValSeguroKG(datos(i, 91))  ' CM: Vol Ancho Crítico
                vCQ = ValSeguroKG(datos(i, 95))  ' CQ: Vol Cambios
                vDB = ValSeguroKG(datos(i, 106)) ' DB: Vol Arranque
                vDE = ValSeguroKG(datos(i, 109)) ' DE: Vol Final / Cola
                
                ' Doble verificación BI -> BH en Laminado cuando BJ supera a BI
                If vBI > 0 Then
                    If vBJ > vBI And vBH >= vBJ Then
                        vLaminadoRef = vBH
                    Else
                        vLaminadoRef = vBI
                    End If
                Else
                    vLaminadoRef = vBH
                End If
                
                vOrig(1) = vAU                                              ' DF: KGb_ERP
                vOrig(2) = IIf(vAU = 0, vAV, 0)                             ' DG: KGbest_ERP
                vOrig(3) = vAZ                                              ' DH: KGf_ERP
                vOrig(4) = vLaminadoRef                                        ' DI: KGb_LAMINADO
                vOrig(5) = vBJ                                              ' DJ: KGf_LAMINADO
                vOrig(6) = vCI                                              ' DK: KG_H
                vOrig(7) = vCK                                              ' DL: KG_CL
                vOrig(8) = vCM                                              ' DM: KG_Critico
                vOrig(9) = vCQ                                              ' DN: KG_Cambios
                vOrig(10) = vDB                                             ' DO: KG_Arranque
                vOrig(11) = vDE                                             ' DP: KG_Final
                
                For c = 1 To 11
                    If vOrig(c) > 0 Then
                        arrKG(rOut, c) = Round(vOrig(c) * densAplicable, 2)
                        filaConDatos(rOut) = True
                    End If
                Next c
            End If
        End If
    Next i
    
    Dim rngDestino As Range
    Set rngDestino = ws.Range("DF" & filaInicio & ":DP" & filaFin)
    rngDestino.Value = arrKG
    rngDestino.NumberFormat = "#,##0.00"
    
    Dim colorAmarilloOscuro As Long: colorAmarilloOscuro = RGB(191, 144, 0)
    Dim rngFilaKG As Range, celdaAC As Range
    
    For i = filaInicio To filaFin
        rOut = i - filaInicio + 1
        If filaConDatos(rOut) Then
            Set rngFilaKG = ws.Range(ws.Cells(i, 110), ws.Cells(i, 120))
            If Not usaSalvavidasE(rOut) Then
                Set celdaAC = ws.Cells(i, 29)
                rngFilaKG.Font.Color = celdaAC.Font.Color
                rngFilaKG.Font.Italic = celdaAC.Font.Italic
            Else
                rngFilaKG.Font.Color = colorAmarilloOscuro
                rngFilaKG.Font.Italic = False
            End If
        End If
    Next i
    
    Application.ScreenUpdating = prevUpdating
End Sub

Private Function ValSeguroKG(ByVal v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        ValSeguroKG = val(Replace(CStr(v), ",", "."))
    Else
        ValSeguroKG = 0
    End If
End Function

Private Function ExtraerDensidadTeoricaE(ByVal txt As String) As Double
    Dim sLimpio As String: sLimpio = Trim(Replace(txt, ",", "."))
    If sLimpio = "" Then ExtraerDensidadTeoricaE = 0: Exit Function
    
    Dim k As Integer, ch As String, numStr As String
    Dim yaPunto As Boolean: yaPunto = False
    numStr = ""
    
    For k = 1 To Len(sLimpio)
        ch = Mid(sLimpio, k, 1)
        If ch >= "0" And ch <= "9" Then
            numStr = numStr & ch
        ElseIf ch = "." And Not yaPunto And numStr <> "" Then
            numStr = numStr & ch
            yaPunto = True
        ElseIf numStr <> "" Then
            Exit For
        End If
    Next k
    
    If numStr <> "" Then
        ExtraerDensidadTeoricaE = val(numStr)
    Else
        ExtraerDensidadTeoricaE = 0
    End If
End Function





' ==============================================================================
' MOTOR DE TELEMETRÍA VISUAL (POST-RENDERIZADO)
' Centraliza todo el diseño condicional para sobrevivir a las Tablas Oficiales
' ==============================================================================
Sub AplicarSombreadoTelemetria(ws As Worksheet, ultimaFila As Long)
    If ultimaFila < 5 Then Exit Sub
   
    Application.ScreenUpdating = False
   
    ' --- 1. LIMPIEZA GENERAL DE REGLAS ZOMBIS ---
    ' Borramos todas las reglas previas para que el Excel no se sature de memoria
    ws.Range("I5:L" & ultimaFila).FormatConditions.Delete
    ws.Range("U5:AB" & ultimaFila).FormatConditions.Delete
    ws.Range("AE5:AE" & ultimaFila).FormatConditions.Delete
   
    ' --- 2. ANTÍDOTO ACTIVECELL ---
    ' Obligamos al motor de Excel a centrarse en la fila 5 para que la fórmula
    ' =$BT5 no se desvíe por culpa de dónde se quedó el ratón.
    ws.Activate
    ws.Range("A5").Activate
   
    ' --- 3. REGLA SUPREMA: TELEMETRÍA DE DESPLAZAMIENTO (AMARILLO) ---
    Dim rngDesplazados As Range
    Set rngDesplazados = Union(ws.Range("I5:L" & ultimaFila), _
                               ws.Range("U5:X" & ultimaFila), _
                               ws.Range("AE5:AE" & ultimaFila))
                           
    With rngDesplazados.FormatConditions.Add(Type:=xlExpression, Formula1:="=$BT5<>""""")
        .Interior.Color = RGB(234, 246, 66)
        .StopIfTrue = False
    End With
   
    ' --- 4. REGLAS DE EVENTOS CRÍTICOS (LETRAS ROJAS EN COLUMNA V) ---
    Dim rngTextoV As Range
    Set rngTextoV = ws.Range("V5:V" & ultimaFila)
   
    With rngTextoV.FormatConditions.Add(Type:=xlTextString, String:="ARRANQUE", TextOperator:=xlContains)
        .Font.Color = RGB(255, 0, 0)
        .Font.Bold = True
    End With
    With rngTextoV.FormatConditions.Add(Type:=xlTextString, String:="PARADA", TextOperator:=xlContains)
        .Font.Color = RGB(255, 0, 0)
        .Font.Bold = True
    End With
    With rngTextoV.FormatConditions.Add(Type:=xlTextString, String:="FIN", TextOperator:=xlContains)
        .Font.Color = RGB(255, 0, 0)
        .Font.Bold = True
    End With
   
    ' --- 5. REGLAS DE ALERTAS NUMÉRICAS (LETRAS ROJAS EN Z Y AB) ---
    With ws.Range("Z5:Z" & ultimaFila).FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=0,05")
        .Font.Color = RGB(255, 0, 0)
        .Font.Bold = True
    End With
    With ws.Range("AB5:AB" & ultimaFila).FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=0,4")
        .Font.Color = RGB(255, 0, 0)
        .Font.Bold = True
    End With
   
    Application.ScreenUpdating = True
End Sub



Public Sub EjecutarGemeloDigital(wsProd As Worksheet, filaInicio As Long, ultimaFilaProd As Long)
    Dim dictERP As Object
    Dim dictEspacio3D As Object
    
    Dim hojaERP As Worksheet
    Set hojaERP = ThisWorkbook.Sheets("ERP")
    
    Dim ultimaFilaERP As Long
    ultimaFilaERP = hojaERP.Cells(hojaERP.Rows.count, "C").End(xlUp).Row
    
    If ultimaFilaERP < 2 Then Exit Sub
    If ultimaFilaProd < filaInicio Then Exit Sub
    
    ' ==============================================================================
    ' MAPEO DEL ESPACIO-TIEMPO (Permite desplazamientos fantasma)
    ' ==============================================================================
    Dim esSimulacion As Boolean
    Dim mapa() As Long
    mapa = ObtenerMapaPunteros(wsProd, ultimaFilaProd, esSimulacion)
    
    ' ==============================================================================
    ' EJECUCIÓN DE LA ARQUITECTURA
    ' ==============================================================================
    Call Fase1_MotorIngestaERP(hojaERP, ultimaFilaERP, dictERP)
    Call Fase2y3_MotorTriangulacion(wsProd, filaInicio, ultimaFilaProd, dictERP, dictEspacio3D, mapa)
    Call Fase4_AuditoriaDual(dictERP, dictEspacio3D, wsProd, filaInicio, ultimaFilaProd)
    
    Set dictERP = Nothing
    Set dictEspacio3D = Nothing
    Set hojaERP = Nothing
End Sub

' ==============================================================================
' FASE 1: MOTOR DE INGESTA Y MAPEO HASH (ERP CON FECHA DE CORTE EN ÍNDICE 7)
' ==============================================================================
Public Sub Fase1_MotorIngestaERP(wsERP As Worksheet, ultimaFilaERP As Long, ByRef dictERP As Object)
    Dim i As Long, claveDNI As String, nFab As String, bloq As String
    Dim arrSubBloque As Variant, colTemp As Collection
    
    Set dictERP = CreateObject("Scripting.Dictionary")
    dictERP.CompareMode = vbTextCompare
    
    Dim datosERP As Variant
    datosERP = wsERP.Range("A2:L" & ultimaFilaERP).Value
    
    Const COL_A_MAQ As Integer = 1: Const COL_B_FECHA As Integer = 2: Const COL_C_NFAB As Integer = 3
    Const COL_D_BLOQ As Integer = 4: Const COL_E_SUB As Integer = 5
    Const COL_G_LARGO As Integer = 7: Const COL_H_ANCHO As Integer = 8
    Const COL_I_ALTO As Integer = 9: Const COL_K_CLIENTE As Integer = 11
    Const COL_L_VOLUMEN As Integer = 12

    For i = 1 To UBound(datosERP, 1)
        nFab = Trim(CStr(datosERP(i, COL_C_NFAB) & ""))
        bloq = Trim(CStr(datosERP(i, COL_D_BLOQ) & ""))
        
        If nFab <> "" Then
            claveDNI = nFab & "|" & bloq
            arrSubBloque = Array(datosERP(i, COL_A_MAQ), datosERP(i, COL_E_SUB), datosERP(i, COL_G_LARGO), _
                                 datosERP(i, COL_H_ANCHO), datosERP(i, COL_I_ALTO), datosERP(i, COL_K_CLIENTE), _
                                 datosERP(i, COL_L_VOLUMEN), datosERP(i, COL_B_FECHA))
            
            If Not dictERP.Exists(claveDNI) Then
                Set colTemp = New Collection
                colTemp.Add arrSubBloque
                dictERP.Add claveDNI, colTemp
            Else
                dictERP(claveDNI).Add arrSubBloque
            End If
        End If
    Next i
    Set colTemp = Nothing
    Erase datosERP
End Sub

' ==============================================================================
' FASE 2 y 3: INGESTA UNIVERSAL, PILOTO LINEA_LAMINADO_C, ENVOLVENTE FÍSICA Y GEMELO 3D
' ==============================================================================
Public Sub Fase2y3_MotorTriangulacion(wsProd As Worksheet, filaInicio As Long, ultimaFila As Long, dictERP As Object, ByRef dictEspacio3D As Object, mapa() As Long)
    Dim k As Long, i As Long, prev_i As Long
    Dim valorM As String
    
    Set dictEspacio3D = CreateObject("Scripting.Dictionary")
    dictEspacio3D.CompareMode = vbTextCompare
    
    Dim datos As Variant
    datos = wsProd.Range("A" & filaInicio & ":CE" & ultimaFila).Value
    Dim numFilas As Long: numFilas = UBound(datos, 1)
    
    Const COL_E_DENSIDAD As Integer = 5: Const COL_G_ANCHO_OBJ As Integer = 7
    Const COL_M_GRIETAS As Integer = 13: Const COL_P_METROS As Integer = 16
    Const COL_V_EVENTOS As Integer = 22: Const COL_AE_DERRAME As Integer = 31
    Const COL_AH_W_I_ARR As Integer = 34: Const COL_AI_W_C_ARR As Integer = 35: Const COL_AJ_W_F_ARR As Integer = 36
    Const COL_AK_W_I_CEN As Integer = 37: Const COL_AL_W_C_CEN As Integer = 38: Const COL_AM_W_F_CEN As Integer = 39
    Const COL_AN_W_I_ABA As Integer = 40: Const COL_AO_W_C_ABA As Integer = 41: Const COL_AP_W_F_ABA As Integer = 42
    Const COL_AQ_H_I As Integer = 43: Const COL_AR_H_C As Integer = 44: Const COL_AS_H_F As Integer = 45
    Const COL_AT_H0 As Integer = 46: Const COL_AY_LARGO As Integer = 51
    Const COL_BD_W_LAMINADO As Integer = 56: Const COL_BE_L_LAMINADO As Integer = 57: Const COL_BF_H_LAMINADO As Integer = 58
    Const COL_BM_MAQUINA As Integer = 65: Const COL_CC_POSICION As Integer = 81
    Const COL_CD_GRAVEDAD As Integer = 82: Const COL_CE_W_REACTOR As Integer = 83

    ' ==========================================================================
    ' PRE-PASADA VECTORIAL EN RAM: MÁQUINA DE ESTADOS "PILOTO LINEA_LAMINADO_C" Y ESCUDOS
    ' ==========================================================================
    Dim arrEsLaminado() As Boolean: ReDim arrEsLaminado(1 To numFilas)
    Dim arrEscudoIni() As Double: ReDim arrEscudoIni(1 To numFilas)
    Dim arrEscudoFin() As Double: ReDim arrEscudoFin(1 To numFilas)
    
    Dim pilotoLaminado As Boolean: pilotoLaminado = False
    Dim fActual As Date, fAnterior As Date: fAnterior = 0
    Dim vAY As Double, vBE As Double, vAE As Double, lRef As Double
    Dim sBM As String, sV As String, sDens As String
    Dim esEvArranque As Boolean, esEvParada As Boolean, esBloqueLam160 As Boolean
     
    For k = 1 To numFilas
        i = mapa(k)
        If IsDate(datos(i, 1)) Then fActual = Int(CDate(datos(i, 1))) Else fActual = 0
        If k = 1 Or (fActual <> fAnterior) Then pilotoLaminado = False
        
        vAY = SafeDbl3D(datos(i, COL_AY_LARGO))
        vBE = SafeDbl3D(datos(i, COL_BE_L_LAMINADO))
        vAE = SumarDerramesAE(Trim(CStr(datos(i, COL_AE_DERRAME) & "")))
        sBM = UCase(Trim(CStr(datos(i, COL_BM_MAQUINA) & "")))
        sV = UCase(Trim(CStr(datos(i, COL_V_EVENTOS) & "")))
      esEvParada = (InStr(sV, "PARADA") > 0 Or InStr(sV, "FIN") > 0)
      sDens = UCase(Trim(CStr(datos(i, COL_E_DENSIDAD) & "")))
      esBloqueLam160 = (sDens = "LAM_160")

      If esBloqueLam160 Then
          ' Excepción LAM_160 (Laminado 1,60m): marca el bloque como Laminado pero NO enclava el piloto
          arrEsLaminado(i) = True
          pilotoLaminado = False
      Else
          If vBE > 0 Or InStr(sBM, "LINEA_LAMINADO_C") > 0 Then pilotoLaminado = True

          If pilotoLaminado Then
              If esEvParada Then
                  If vBE >= 42 Or (vAE > 0 And vBE >= (vAE * 0.85)) Then
                      arrEsLaminado(i) = True
                  ElseIf vAY >= 42 Or (vAE > 0 And vAY >= (vAE * 0.85)) Then
                      arrEsLaminado(i) = False
                  Else
                      lRef = IIf(vAE > 0, vAE, vAY)
                      If lRef > 0 And lRef < 15 Then arrEsLaminado(i) = False Else arrEsLaminado(i) = True
                  End If
                  pilotoLaminado = False
              Else
                  arrEsLaminado(i) = True
              End If
          Else
              arrEsLaminado(i) = False
          End If
      End If
        fAnterior = fActual
    Next k
    
    ' --------------------------------------------------------------------------
    ' CÁLCULO DE ESCUDOS POR ENVOLVENTE FÍSICA (COLOR vs VACÍO EN 4 ESCENARIOS)
    ' --------------------------------------------------------------------------
    Dim mColor As Double, mVacio As Double
    Dim wColSal As Double, wColEnt As Double
    Dim wVacSal As Double, wVacEnt As Double
    Dim escFinCol As Double, escFinVac As Double
    Dim escIniCol As Double, escIniVac As Double
    
    For k = 1 To numFilas
        i = mapa(k)
        sV = UCase(Trim(CStr(datos(i, COL_V_EVENTOS) & "")))
        esEvArranque = (InStr(sV, "ARRANQUE") > 0)
        
        If k > 1 And Not esEvArranque Then
            prev_i = mapa(k - 1)
            Call CalcularCastigosQuimicos(datos, i, mColor, mVacio)
            
            If mColor > 0 Or mVacio > 0 Then
                If Not arrEsLaminado(prev_i) And Not arrEsLaminado(i) Then
                    ' CORTE -> CORTE
                    wColSal = 0.85: wColEnt = 0.15
                    wVacSal = 0.5: wVacEnt = 0.5
                ElseIf arrEsLaminado(prev_i) And Not arrEsLaminado(i) Then
                    ' LINEA_LAMINADO_C -> CORTE (Espejo invertido: protege salida de Laminado)
                    wColSal = 0.1: wColEnt = 0.9
                    wVacSal = 0.25: wVacEnt = 0.75
                Else
                    ' CORTE -> LINEA_LAMINADO_C y LINEA_LAMINADO_C -> LINEA_LAMINADO_C (Protege entrada de Laminado)
                    wColSal = 0.9: wColEnt = 0.1
                    wVacSal = 0.75: wVacEnt = 0.25
                End If
                
                escFinCol = Round(mColor * wColSal, 2)
                escFinVac = Round(mVacio * wVacSal, 2)
                arrEscudoFin(prev_i) = IIf(escFinCol >= escFinVac, escFinCol, escFinVac)
                
                escIniCol = Round(mColor * wColEnt, 2)
                escIniVac = Round(mVacio * wVacEnt, 2)
                arrEscudoIni(i) = IIf(escIniCol >= escIniVac, escIniCol, escIniVac)
            End If
        End If
    Next k

    ' ==========================================================================
    ' CONSTRUCCIÓN DEL DICCIONARIO ESPACIAL 3D
    ' ==========================================================================
    Dim nFabProd As String, bloqProd As String

    For k = 1 To numFilas
        i = mapa(k)
        nFabProd = Trim(CStr(datos(i, 2)))
        bloqProd = Trim(CStr(datos(i, 4)))
        
        If nFabProd <> "" And bloqProd <> "" Then
            valorM = UCase(Trim(CStr(datos(i, COL_M_GRIETAS) & "")))
            Dim EsIncidenciaReportada As Boolean: EsIncidenciaReportada = False
            If valorM = "SI" Then
                Dim filaRealExcel As Long: filaRealExcel = i + filaInicio - 1
                If (wsProd.Cells(filaRealExcel, 13).Font.ColorIndex <> xlAutomatic And wsProd.Cells(filaRealExcel, 13).Font.Color <> 0) Or _
                   (wsProd.Cells(filaRealExcel, 14).Font.ColorIndex <> xlAutomatic And wsProd.Cells(filaRealExcel, 14).Font.Color <> 0) Or _
                   (wsProd.Cells(filaRealExcel, 16).Font.ColorIndex <> xlAutomatic And wsProd.Cells(filaRealExcel, 16).Font.Color <> 0) Then
                    EsIncidenciaReportada = True
                End If
            End If
            
            Dim claveDNI As String: claveDNI = nFabProd & "|" & bloqProd
            Dim strAE As String: strAE = Trim(CStr(datos(i, COL_AE_DERRAME) & ""))
            Dim valAY_Orig As Double: valAY_Orig = SafeDbl3D(datos(i, COL_AY_LARGO))
            Dim valBE_Orig As Double: valBE_Orig = SafeDbl3D(datos(i, COL_BE_L_LAMINADO))
            Dim valAE_Sum As Double: valAE_Sum = SumarDerramesAE(strAE)
            
            Dim valAY As Double: valAY = valAY_Orig
            If valAY = 0 Then valAY = valBE_Orig
            If valAY = 0 Then valAY = valAE_Sum
            If valAY = 0 Then GoTo SiguienteDNI
            
            Dim aptoSegmentacion As Boolean: aptoSegmentacion = False
            If arrEsLaminado(i) Or valAY_Orig = 0 Then
                aptoSegmentacion = True
            ElseIf valAY_Orig >= 42 Then
                aptoSegmentacion = True
            Else
                aptoSegmentacion = ValidarToleranciaDerrame(valAY_Orig, strAE, 15)
            End If
            
            Dim zInicio() As Variant: zInicio = Array(0, 0, "S.I")
            Dim zMitad() As Variant: zMitad = Array(0, 0, "S.I")
            Dim zFinal() As Variant: zFinal = Array(0, 0, "S.I")
            Dim bolsaMetros As Double: bolsaMetros = 0
            
            If EsIncidenciaReportada And Not arrEsLaminado(i) Then
                Dim strPosicion As String: strPosicion = Trim(CStr(datos(i, COL_CC_POSICION) & ""))
                Dim strGravedad As String: strGravedad = Trim(CStr(datos(i, COL_CD_GRAVEDAD) & ""))
                bolsaMetros = ParsearBolsaMetros(Trim(CStr(datos(i, COL_P_METROS) & "")))
                
                Dim arrCC() As String: arrCC = Split(strPosicion, " | ")
                Dim arrCD() As String: arrCD = Split(strGravedad, " | ")
                If UBound(arrCC) < 1 Then ReDim Preserve arrCC(0 To 1): arrCC(1) = "S.I"
                If UBound(arrCD) < 1 Then ReDim Preserve arrCD(0 To 1): arrCD(1) = "S.I"
                
                Dim cortesInc1_CC() As String: cortesInc1_CC = Split(arrCC(0), "/"): Dim cortesInc2_CC() As String: cortesInc2_CC = Split(arrCC(1), "/")
                Dim cortesInc1_CD() As String: cortesInc1_CD = Split(arrCD(0), "/"): Dim cortesInc2_CD() As String: cortesInc2_CD = Split(arrCD(1), "/")
                
                Dim maxCortes As Long: maxCortes = Application.WorksheetFunction.Max(UBound(cortesInc1_CC), UBound(cortesInc2_CC))
                Dim c As Long
                For c = 0 To maxCortes
                    Dim pos1 As String, pos2 As String, grav1 As String, grav2 As String
                    pos1 = SafeArrGet(cortesInc1_CC, c, "S.I"): pos2 = SafeArrGet(cortesInc2_CC, c, "S.I")
                    grav1 = SafeArrGet(cortesInc1_CD, c, "S.I"): grav2 = SafeArrGet(cortesInc2_CD, c, "S.I")
                    Call ProyectarGravedad(pos1, grav1, zInicio, zMitad, zFinal)
                    Call ProyectarGravedad(pos2, grav2, zInicio, zMitad, zFinal)
                Next c
            End If
            
            Dim strEvento As String: strEvento = Trim(CStr(datos(i, COL_V_EVENTOS) & ""))
            Dim strDensidad As String: strDensidad = Trim(CStr(datos(i, COL_E_DENSIDAD) & ""))
            
            Dim wObj As Double: wObj = SafeDbl3D(datos(i, COL_G_ANCHO_OBJ))
            If wObj <= 0 Then wObj = SafeDbl3D(datos(i, COL_BD_W_LAMINADO))
            If wObj <= 0 Then wObj = 2.03
            Dim hLaminadoCrudo As Double: hLaminadoCrudo = SafeDbl3D(datos(i, COL_BF_H_LAMINADO))
            
            If Not dictEspacio3D.Exists(claveDNI) Then
                dictEspacio3D.Add claveDNI, Array( _
                    zInicio, zMitad, zFinal, _
                    SafeDbl3D(datos(i, COL_AQ_H_I)), SafeDbl3D(datos(i, COL_AR_H_C)), SafeDbl3D(datos(i, COL_AS_H_F)), SafeDbl3D(datos(i, COL_AT_H0)), _
                    wObj, _
                    SafeDbl3D(datos(i, COL_AH_W_I_ARR)), SafeDbl3D(datos(i, COL_AI_W_C_ARR)), SafeDbl3D(datos(i, COL_AJ_W_F_ARR)), _
                    SafeDbl3D(datos(i, COL_AK_W_I_CEN)), SafeDbl3D(datos(i, COL_AL_W_C_CEN)), SafeDbl3D(datos(i, COL_AM_W_F_CEN)), _
                    SafeDbl3D(datos(i, COL_AN_W_I_ABA)), SafeDbl3D(datos(i, COL_AO_W_C_ABA)), SafeDbl3D(datos(i, COL_AP_W_F_ABA)), _
                    SafeDbl3D(datos(i, COL_CE_W_REACTOR)), bolsaMetros, _
                    arrEscudoIni(i), arrEscudoFin(i), EsIncidenciaReportada, _
                    strEvento, strDensidad, valAY, arrEsLaminado(i), hLaminadoCrudo, aptoSegmentacion _
                )
            End If
        End If
SiguienteDNI:
    Next k
End Sub

' ==============================================================================
' FASE 4: AUDITORÍA DUAL, CIRUGÍA TOPOLÓGICA LINEA_CORTE_A, TRANSICIONES, VIP Y ALERTA CR
' ==============================================================================
Public Sub Fase4_AuditoriaDual(dictERP As Object, dictEspacio3D As Object, wsProd As Worksheet, filaInicio As Long, ultimaFilaProd As Long)
    Dim claveDNI As Variant, colSubBloques As Collection, expediente As Variant
    Dim arrFisico() As Variant, arrEnriquecido() As Variant, arrJuzgadoZ() As Variant
    Dim i As Long, arrSub() As Variant
    Dim wObjetivo As Double, wFacturado As Double
    Dim dictResultados As Object: Set dictResultados = CreateObject("Scripting.Dictionary")
    Dim dictResultadosVIP As Object: Set dictResultadosVIP = CreateObject("Scripting.Dictionary")
    Dim dictAlertasCR As Object: Set dictAlertasCR = CreateObject("Scripting.Dictionary")
    dictResultados.CompareMode = vbTextCompare
    dictResultadosVIP.CompareMode = vbTextCompare
    dictAlertasCR.CompareMode = vbTextCompare
    
    For Each claveDNI In dictEspacio3D.keys
        Dim sCF_Afectados As String: sCF_Afectados = "": Dim dCG_Longitud As Double: dCG_Longitud = 0
        Dim sCH_SubsAltura As String: sCH_SubsAltura = "": Dim dCI_MermaAltura As Double: dCI_MermaAltura = 0
        Dim sCJ_SubsDiccionario As String: sCJ_SubsDiccionario = "": Dim dCK_VolDowngrade As Double: dCK_VolDowngrade = 0
        Dim sCL_SubsAnchoCritico As String: sCL_SubsAnchoCritico = "": Dim dCM_VolAnchoCritico As Double: dCM_VolAnchoCritico = 0: Dim sCN_Severidad As String: sCN_Severidad = ""
        Dim sCO_SubsTransicion As String: sCO_SubsTransicion = "": Dim dCP_LongitudTransicion As Double: dCP_LongitudTransicion = 0: Dim dCQ_VolumenTransicion As Double: dCQ_VolumenTransicion = 0
        Dim sCR_SubsDesvio As String: sCR_SubsDesvio = "": Dim dCS_LongitudDesvio As Double: dCS_LongitudDesvio = 0: Dim dCT_VolumenDesvio As Double: dCT_VolumenDesvio = 0
        Dim dCU_LongitudAltura As Double: dCU_LongitudAltura = 0: Dim dCV_LongitudDowngrade As Double: dCV_LongitudDowngrade = 0
        Dim dCW_LongitudCriticoSano As Double: dCW_LongitudCriticoSano = 0: Dim dCX_LongitudCriticoDegradado As Double: dCX_LongitudCriticoDegradado = 0
        
        Dim sCZ_SubsArranque As String: sCZ_SubsArranque = ""
        Dim dDA_LongArranque As Double: dDA_LongArranque = 0: Dim dDB_VolArranque As Double: dDB_VolArranque = 0
        Dim sDC_SubsFin As String: sDC_SubsFin = ""
        Dim dDD_LongFin As Double: dDD_LongFin = 0: Dim dDE_VolFin As Double: dDE_VolFin = 0
        Dim numSubsTotales As Integer: numSubsTotales = 0
        
        Dim sDT_SubsVIP As String: sDT_SubsVIP = ""
        Dim sDU_ClientesVIP As String: sDU_ClientesVIP = ""
        Dim sSubsAlertaCR As String: sSubsAlertaCR = ""

        expediente = dictEspacio3D(claveDNI)
        wObjetivo = CDbl(expediente(7))
        Dim bolsaMetros As Double: bolsaMetros = SafeDbl3D(expediente(18))
        Dim escudoInicio As Double: escudoInicio = SafeDbl3D(expediente(19))
        Dim escudoFinal As Double: escudoFinal = SafeDbl3D(expediente(20))
        Dim esReportada As Boolean: esReportada = CBool(expediente(21))
        Dim strEvento As String: strEvento = UCase(Trim(CStr(expediente(22))))
        Dim strDensidad As String: strDensidad = Trim(CStr(expediente(23)))
        Dim valAY As Double: valAY = SafeDbl3D(expediente(24))
        Dim esLaminado As Boolean: esLaminado = CBool(expediente(25))
        Dim hLaminadoCrudo As Double: hLaminadoCrudo = SafeDbl3D(expediente(26))
        Dim aptoSegERP As Boolean: aptoSegERP = CBool(expediente(27))
        
        Dim esVisco As Boolean: esVisco = EsViscoelasticaPorDensidad(strDensidad)
        Dim limArranque As Double: limArranque = IIf(esVisco, 3#, 5#)
        Dim esArranque As Boolean: esArranque = (InStr(strEvento, "ARRANQUE") > 0)
        Dim esParada As Boolean: esParada = (InStr(strEvento, "PARADA") > 0 Or InStr(strEvento, "FIN") > 0)
        
        If esArranque Then escudoInicio = 0
        If esParada Then escudoFinal = 0
        
        Dim hTarget As Double: hTarget = CDbl(expediente(4)) ' 1. AR
        If hTarget <= 0.5 Then hTarget = CDbl(expediente(3)) ' 2. AQ
        If hTarget <= 0.5 Then hTarget = CDbl(expediente(5)) ' 3. AS
        If hTarget <= 0.5 Then hTarget = hLaminadoCrudo         ' 4. BF
        If hTarget <= 0.5 Then hTarget = CDbl(expediente(6)) ' 5. AT
        If hTarget <= 0.5 Then hTarget = IIf(esVisco, 0.75, 1.2)
        
        ' ==============================================================
        ' RUTA 3: CARRIL EXCLUSIVO LINEA_LAMINADO_C (Bypass de Calidad y sin DT/DU)
        ' ==============================================================
        If esLaminado Then
            If (escudoInicio + escudoFinal) > 0 Then
                sCO_SubsTransicion = "LINEA_LAMINADO_C"
                dCP_LongitudTransicion = escudoInicio + escudoFinal
                dCQ_VolumenTransicion = dCP_LongitudTransicion * wObjetivo * hTarget
            End If
            
            If esArranque Then
                dDA_LongArranque = IIf(valAY > 0 And valAY < limArranque, valAY, limArranque)
                dDB_VolArranque = dDA_LongArranque * wObjetivo * hTarget * 0.9
            End If
            
            If esParada Then
                If dictERP.Exists(claveDNI) Then
                    Set colSubBloques = dictERP(claveDNI)
                    arrFisico = ReconstruirGeometriaSubBloques(colSubBloques)
                    numSubsTotales = UBound(arrFisico) - LBound(arrFisico) + 1
                    
                    Dim largoTotalMix As Double: largoTotalMix = 0
                    For i = LBound(arrFisico) To UBound(arrFisico): largoTotalMix = largoTotalMix + SafeDbl3D(arrFisico(i)(2)): Next i
                    
                    Dim limCaidaMix As Double: limCaidaMix = IIf(esVisco, 9#, 7#)
                    Dim fColaMix As Double: fColaMix = IIf(esVisco, 0.7, 0.8)
                    Dim L_Par_Mix As Double: L_Par_Mix = 0
                    Dim Vol_Riem_Mix As Double: Vol_Riem_Mix = 0
                    Dim H_crit_Mix As Double: H_crit_Mix = 0
                    Dim W_crit_Mix As Double: W_crit_Mix = wObjetivo
                    Dim jMix As Long, idM As String, lM As Double, wM As Double, hM As Double, vM As Double
                    
                    For jMix = UBound(arrFisico) To LBound(arrFisico) Step -1
                        idM = CStr(arrFisico(jMix)(1))
                        lM = SafeDbl3D(arrFisico(jMix)(2))
                        wM = SafeDbl3D(arrFisico(jMix)(3)): If wM <= 0 Then wM = wObjetivo
                        hM = SafeDbl3D(arrFisico(jMix)(4))
                        vM = SafeDbl3D(arrFisico(jMix)(6))
                        
                        If dDD_LongFin < limCaidaMix Then
                            If dDD_LongFin + lM > limCaidaMix Then
                                Dim lParM As Double: lParM = limCaidaMix - dDD_LongFin
                                Dim lRiemM As Double: lRiemM = lM - lParM
                                dDD_LongFin = dDD_LongFin + lM
                                L_Par_Mix = limCaidaMix
                                If hM > H_crit_Mix Then H_crit_Mix = hM: W_crit_Mix = wM
                                If lM > 0 Then Vol_Riem_Mix = Vol_Riem_Mix + (vM * (lRiemM / lM))
                                sDC_SubsFin = IIf(sDC_SubsFin = "", idM, idM & "/" & sDC_SubsFin)
                            Else
                                dDD_LongFin = dDD_LongFin + lM
                                L_Par_Mix = dDD_LongFin
                                If hM > H_crit_Mix Then H_crit_Mix = hM: W_crit_Mix = wM
                                sDC_SubsFin = IIf(sDC_SubsFin = "", idM, idM & "/" & sDC_SubsFin)
                            End If
                        Else
                            dDD_LongFin = dDD_LongFin + lM
                            Vol_Riem_Mix = Vol_Riem_Mix + vM
                            sDC_SubsFin = IIf(sDC_SubsFin = "", idM, idM & "/" & sDC_SubsFin)
                        End If
                    Next jMix
                    If H_crit_Mix = 0 Then H_crit_Mix = hTarget
                    dDE_VolFin = (L_Par_Mix * W_crit_Mix * H_crit_Mix * fColaMix) + Vol_Riem_Mix
                Else
                    Dim limitFBN As Double: limitFBN = IIf(esVisco, 9#, 7#)
                    Dim fColaFBN As Double: fColaFBN = IIf(esVisco, 0.7, 0.8)
                    dDD_LongFin = limitFBN
                    dDE_VolFin = limitFBN * wObjetivo * hTarget * fColaFBN
                End If
            End If
            
        ' ==============================================================
        ' RUTA 1: BLOQUE CORTE EN ERP (Cirugía Topológica, Calidad y DT/DU)
        ' ==============================================================
        ElseIf dictERP.Exists(claveDNI) And aptoSegERP Then
            Set colSubBloques = dictERP(claveDNI)
            arrFisico = ReconstruirGeometriaSubBloques(colSubBloques)
            numSubsTotales = UBound(arrFisico) - LBound(arrFisico) + 1
            
            ' --- CIRUGÍA TOPOLÓGICA (Saneado previo en LineaA y detección de alertas CR) ---
            Call CirugiaTopologicaTrimLineaA(arrFisico, escudoInicio, escudoFinal, esArranque, esParada, sSubsAlertaCR)
            If sSubsAlertaCR <> "" Then dictAlertasCR(claveDNI) = sSubsAlertaCR
            
            Dim largoTotalFisico As Double: largoTotalFisico = 0
            For i = LBound(arrFisico) To UBound(arrFisico): largoTotalFisico = largoTotalFisico + SafeDbl3D(arrFisico(i)(2)): Next i
            
            arrEnriquecido = EscanearYEtiquetar(arrFisico, largoTotalFisico, expediente)
            arrJuzgadoZ = Auditoria_Via1_JuezSupremo(arrEnriquecido, CDbl(expediente(3)), CDbl(expediente(4)), CDbl(expediente(5)), CDbl(expediente(6)))
            
            Dim Id_sub As String, L_sub As Double, Vol_sub As Double, H_curr As Double
            Dim jArr As Long
            
            ' --- 1. LÓGICA DE ARRANQUE TOPADA Y RAMPA DE ESTABILIZACIÓN ---
            Dim L_Estabilizacion As Double: L_Estabilizacion = 0
            
            If esArranque Then
                Dim hRampaRef As Double: hRampaRef = hTarget * 0.95
                Dim lAcumEst As Double: lAcumEst = 0
                Dim yaTengo5Metros As Boolean: yaTengo5Metros = False
                
                For jArr = LBound(arrFisico) To UBound(arrFisico)
                    Id_sub = CStr(arrFisico(jArr)(1))
                    L_sub = SafeDbl3D(arrFisico(jArr)(2))
                    H_curr = SafeDbl3D(arrFisico(jArr)(4))
                    Vol_sub = SafeDbl3D(arrFisico(jArr)(6))
                    
                    If Not yaTengo5Metros Then
                        If dDA_LongArranque + L_sub > limArranque And dDA_LongArranque > 0 Then
                            Dim remL_A As Double: remL_A = limArranque - dDA_LongArranque
                            dDA_LongArranque = limArranque
                            If L_sub > 0 Then dDB_VolArranque = dDB_VolArranque + (Vol_sub * (remL_A / L_sub))
                            sCZ_SubsArranque = IIf(sCZ_SubsArranque = "", Id_sub, sCZ_SubsArranque & "/" & Id_sub)
                            yaTengo5Metros = True
                        ElseIf dDA_LongArranque + L_sub = limArranque Then
                            dDA_LongArranque = limArranque
                            dDB_VolArranque = dDB_VolArranque + Vol_sub
                            sCZ_SubsArranque = IIf(sCZ_SubsArranque = "", Id_sub, sCZ_SubsArranque & "/" & Id_sub)
                            yaTengo5Metros = True
                        ElseIf dDA_LongArranque + L_sub > limArranque And dDA_LongArranque = 0 Then
                            dDA_LongArranque = L_sub
                            dDB_VolArranque = Vol_sub
                            sCZ_SubsArranque = Id_sub
                            yaTengo5Metros = True
                        Else
                            dDA_LongArranque = dDA_LongArranque + L_sub
                            dDB_VolArranque = dDB_VolArranque + Vol_sub
                            sCZ_SubsArranque = IIf(sCZ_SubsArranque = "", Id_sub, sCZ_SubsArranque & "/" & Id_sub)
                        End If
                    End If
                    
                    lAcumEst = lAcumEst + L_sub
                    If H_curr >= hRampaRef And hRampaRef > 0 Then
                        L_Estabilizacion = lAcumEst
                        Exit For
                    End If
                Next jArr
                
                If L_Estabilizacion = 0 Then L_Estabilizacion = 15
            End If
            
            ' --- 2. LÓGICA FINALIZACIÓN / COLA HÍBRIDA ---
            If esParada Then
                Dim limitCaida As Double: limitCaida = IIf(esVisco, 9#, 7#)
                Dim fCola As Double: fCola = IIf(esVisco, 0.7, 0.8)
                Dim L_Parabola_Acum As Double: L_Parabola_Acum = 0
                Dim Vol_Riemann_Acum As Double: Vol_Riemann_Acum = 0
                Dim H_critico As Double: H_critico = 0
                Dim W_critico As Double: W_critico = wObjetivo
                
                For jArr = UBound(arrFisico) To LBound(arrFisico) Step -1
                    Id_sub = CStr(arrFisico(jArr)(1))
                    L_sub = SafeDbl3D(arrFisico(jArr)(2))
                    Dim W_curr As Double: W_curr = SafeDbl3D(arrFisico(jArr)(3))
                    If W_curr <= 0 Then W_curr = wObjetivo
                    H_curr = SafeDbl3D(arrFisico(jArr)(4))
                    Vol_sub = SafeDbl3D(arrFisico(jArr)(6))

                    If largoTotalFisico > 15 Then
                        If H_curr >= (hTarget * 0.95) And dDD_LongFin >= 3 Then Exit For
                        If dDD_LongFin + L_sub > limitCaida Then
                            Dim remL_F As Double: remL_F = limitCaida - dDD_LongFin
                            If remL_F > 0 Then
                                dDD_LongFin = limitCaida
                                L_Parabola_Acum = limitCaida
                                If H_curr > H_critico Then H_critico = H_curr: W_critico = W_curr
                                sDC_SubsFin = IIf(sDC_SubsFin = "", Id_sub, Id_sub & "/" & sDC_SubsFin)
                            End If
                            Exit For
                        Else
                            dDD_LongFin = dDD_LongFin + L_sub
                            L_Parabola_Acum = dDD_LongFin
                            If H_curr > H_critico Then H_critico = H_curr: W_critico = W_curr
                            sDC_SubsFin = IIf(sDC_SubsFin = "", Id_sub, Id_sub & "/" & sDC_SubsFin)
                        End If
                    Else
                        If dDD_LongFin < limitCaida Then
                            If dDD_LongFin + L_sub > limitCaida Then
                                Dim L_par As Double: L_par = limitCaida - dDD_LongFin
                                Dim L_riem As Double: L_riem = L_sub - L_par
                                dDD_LongFin = dDD_LongFin + L_sub
                                L_Parabola_Acum = limitCaida
                                If H_curr > H_critico Then H_critico = H_curr: W_critico = W_curr
                                If L_sub > 0 Then Vol_Riemann_Acum = Vol_Riemann_Acum + (Vol_sub * (L_riem / L_sub))
                                sDC_SubsFin = IIf(sDC_SubsFin = "", Id_sub, Id_sub & "/" & sDC_SubsFin)
                            Else
                                dDD_LongFin = dDD_LongFin + L_sub
                                L_Parabola_Acum = dDD_LongFin
                                If H_curr > H_critico Then H_critico = H_curr: W_critico = W_curr
                                sDC_SubsFin = IIf(sDC_SubsFin = "", Id_sub, Id_sub & "/" & sDC_SubsFin)
                            End If
                        Else
                            dDD_LongFin = dDD_LongFin + L_sub
                            Vol_Riemann_Acum = Vol_Riemann_Acum + Vol_sub
                            sDC_SubsFin = IIf(sDC_SubsFin = "", Id_sub, Id_sub & "/" & sDC_SubsFin)
                        End If
                    End If
                Next jArr
                If H_critico = 0 Then H_critico = hTarget
                Dim Vol_Parabola_Final As Double
                Vol_Parabola_Final = L_Parabola_Acum * W_critico * H_critico * fCola
                dDE_VolFin = Vol_Parabola_Final + Vol_Riemann_Acum
            End If

            ' --- 3. ESCUDOS DE TRANSICIÓN QUÍMICA TOPADOS (CO, CP, CQ) [Excluye Tier 1] ---
            If escudoInicio > 0 Then
                Dim lAcumIni As Double: lAcumIni = 0
                Dim vAcumIni As Double: vAcumIni = 0
                For jArr = LBound(arrFisico) To UBound(arrFisico)
                    Id_sub = CStr(arrFisico(jArr)(1))
                    L_sub = SafeDbl3D(arrFisico(jArr)(2))
                    Vol_sub = SafeDbl3D(arrFisico(jArr)(6))
                    If L_sub > 0 And CInt(arrEnriquecido(jArr)(9)) <> 1 Then
                        If lAcumIni + L_sub >= escudoInicio Then
                            Dim remIni As Double: remIni = escudoInicio - lAcumIni
                            If remIni > 0 Then
                                lAcumIni = escudoInicio
                                vAcumIni = vAcumIni + (Vol_sub * (remIni / L_sub))
                                If InStr(1, "/" & sCO_SubsTransicion & "/", "/" & Id_sub & "/") = 0 Then
                                    sCO_SubsTransicion = IIf(sCO_SubsTransicion = "", Id_sub, sCO_SubsTransicion & "/" & Id_sub)
                                End If
                            End If
                            Exit For
                        Else
                            lAcumIni = lAcumIni + L_sub
                            vAcumIni = vAcumIni + Vol_sub
                            If InStr(1, "/" & sCO_SubsTransicion & "/", "/" & Id_sub & "/") = 0 Then
                                sCO_SubsTransicion = IIf(sCO_SubsTransicion = "", Id_sub, sCO_SubsTransicion & "/" & Id_sub)
                            End If
                        End If
                    End If
                Next jArr
                dCP_LongitudTransicion = dCP_LongitudTransicion + lAcumIni
                dCQ_VolumenTransicion = dCQ_VolumenTransicion + vAcumIni
            End If
            
            If escudoFinal > 0 Then
                Dim lAcumFin As Double: lAcumFin = 0
                Dim vAcumFin As Double: vAcumFin = 0
                Dim sSubsFinTrans As String: sSubsFinTrans = ""
                For jArr = UBound(arrFisico) To LBound(arrFisico) Step -1
                    Id_sub = CStr(arrFisico(jArr)(1))
                    L_sub = SafeDbl3D(arrFisico(jArr)(2))
                    Vol_sub = SafeDbl3D(arrFisico(jArr)(6))
                    If L_sub > 0 And CInt(arrEnriquecido(jArr)(9)) <> 1 Then
                        If lAcumFin + L_sub >= escudoFinal Then
                            Dim remFin As Double: remFin = escudoFinal - lAcumFin
                            If remFin > 0 Then
                                lAcumFin = escudoFinal
                                vAcumFin = vAcumFin + (Vol_sub * (remFin / L_sub))
                                sSubsFinTrans = IIf(sSubsFinTrans = "", Id_sub, Id_sub & "/" & sSubsFinTrans)
                            End If
                            Exit For
                        Else
                            lAcumFin = lAcumFin + L_sub
                            vAcumFin = vAcumFin + Vol_sub
                            sSubsFinTrans = IIf(sSubsFinTrans = "", Id_sub, Id_sub & "/" & sSubsFinTrans)
                        End If
                    End If
                Next jArr
                
                If sSubsFinTrans <> "" Then
                    Dim arrPartesFin() As String: arrPartesFin = Split(sSubsFinTrans, "/")
                    Dim idxP As Integer
                    For idxP = LBound(arrPartesFin) To UBound(arrPartesFin)
                        If InStr(1, "/" & sCO_SubsTransicion & "/", "/" & arrPartesFin(idxP) & "/") = 0 Then
                            sCO_SubsTransicion = IIf(sCO_SubsTransicion = "", arrPartesFin(idxP), sCO_SubsTransicion & "/" & arrPartesFin(idxP))
                        End If
                    Next idxP
                End If
                dCP_LongitudTransicion = dCP_LongitudTransicion + lAcumFin
                dCQ_VolumenTransicion = dCQ_VolumenTransicion + vAcumFin
            End If

            ' --- 3.5 TELEMETRÍA VIP DE CALIBRACIÓN DE TRANSICIONES (DT y DU) ---
            If sCO_SubsTransicion <> "" Then
                Dim dictVIPUnicos As Object: Set dictVIPUnicos = CreateObject("Scripting.Dictionary")
                dictVIPUnicos.CompareMode = vbTextCompare
                Dim cliNombre As String, cliKey As String
                
                For jArr = LBound(arrFisico) To UBound(arrFisico)
                    Id_sub = CStr(arrFisico(jArr)(1))
                    If InStr(1, "/" & sCO_SubsTransicion & "/", "/" & Id_sub & "/") > 0 Then
                        cliNombre = Trim(CStr(arrFisico(jArr)(5) & ""))
                        If EsClienteVIPComercial(cliNombre) Then
                            If InStr(1, "/" & sDT_SubsVIP & "/", "/" & Id_sub & "/") = 0 Then
                                sDT_SubsVIP = IIf(sDT_SubsVIP = "", Id_sub, sDT_SubsVIP & "/" & Id_sub)
                            End If
                            cliKey = LimpiarTexto(cliNombre)
                            If Not dictVIPUnicos.Exists(cliKey) Then
                                dictVIPUnicos.Add cliKey, True
                                sDU_ClientesVIP = IIf(sDU_ClientesVIP = "", UCase(cliNombre), sDU_ClientesVIP & " / " & UCase(cliNombre))
                            End If
                        End If
                    End If
                Next jArr
                Set dictVIPUnicos = Nothing
            End If

            ' --- 4. MOTOR CENTRAL GEMELO 3D (Calidad y Auditoría CR:CT con Blindaje de Estabilización) ---
            For i = LBound(arrJuzgadoZ) To UBound(arrJuzgadoZ)
                arrSub = arrJuzgadoZ(i)
                Dim idSubActual As String: idSubActual = CStr(arrSub(1))
                
                If Not esReportada Then
                    If InStr(1, "/" & sDC_SubsFin & "/", "/" & idSubActual & "/") > 0 Then
                        GoTo SiguienteSub3D
                    End If
                End If
                
                Dim largo As Double: largo = SafeDbl3D(arrSub(2))
                wFacturado = SafeDbl3D(arrSub(3))
                Dim hFacturado As Double: hFacturado = SafeDbl3D(arrSub(4))
                Dim volERP As Double: volERP = SafeDbl3D(arrSub(6))
                
                Dim zonaZ As String: zonaZ = CStr(arrSub(7))
                Dim tier As Integer: tier = CInt(arrSub(9))
                Dim centroMasa As Double: centroMasa = SafeDbl3D(arrSub(10))
                Dim fAltura As Boolean: fAltura = CBool(arrSub(11))
                Dim hReferencia As Double: hReferencia = SafeDbl3D(arrSub(12))
                
                Dim enRampaEstabilizacion As Boolean: enRampaEstabilizacion = False
                If esArranque And centroMasa <= L_Estabilizacion Then
                    enRampaEstabilizacion = True
                End If
                
                Dim gVal As Integer
                Select Case zonaZ
                    Case "INICIO": gVal = CInt(expediente(0)(0))
                    Case "CENTRO": gVal = CInt(expediente(1)(0))
                    Case "FINAL":  gVal = CInt(expediente(2)(0))
                End Select
                
                Dim estadoTensor As Integer
                If gVal > 0 Then estadoTensor = 1 Else estadoTensor = 0
                
                Dim esIncidencia As Boolean: esIncidencia = False
                Dim esTransicionQuimica As Boolean: esTransicionQuimica = False
                Dim esDesvioOperativo As Boolean: esDesvioOperativo = False
                Dim consumirBolsa As Boolean: consumirBolsa = False
                Dim fAlturaEvaluada As Boolean: fAlturaEvaluada = fAltura
                
                Dim esZonaEscudoActivo As Boolean
                esZonaEscudoActivo = (InStr(1, "/" & sCO_SubsTransicion & "/", "/" & idSubActual & "/") > 0)
                
                If tier = 2 Then esDesvioOperativo = True
                If esZonaEscudoActivo Then esTransicionQuimica = True: fAlturaEvaluada = False
                
                If enRampaEstabilizacion Then
                    fAlturaEvaluada = False
                End If
                
                If Not esTransicionQuimica And Not esDesvioOperativo And fAlturaEvaluada Then
                    If esReportada Then
                        If tier = 0 Then
                            esIncidencia = True: consumirBolsa = True
                            sCH_SubsAltura = IIf(sCH_SubsAltura = "", idSubActual, sCH_SubsAltura & "/" & idSubActual)
                            Dim difH As Double: difH = hReferencia - hFacturado
                            If difH > 0 Then
                                dCI_MermaAltura = dCI_MermaAltura + (largo * wFacturado * difH)
                                dCU_LongitudAltura = dCU_LongitudAltura + largo
                            End If
                        Else
                            fAlturaEvaluada = False
                        End If
                    Else
                        fAlturaEvaluada = False
                    End If
                End If
                
                If Not esTransicionQuimica And Not esIncidencia And Not esDesvioOperativo Then
                    If estadoTensor > 0 And (tier = 1 Or tier = 3) Then consumirBolsa = True
                End If
                
                Dim hayBolsa As Boolean: hayBolsa = (bolsaMetros > 0.001)
                If consumirBolsa And hayBolsa Then
                    bolsaMetros = bolsaMetros - largo: If bolsaMetros < 0 Then bolsaMetros = 0
                    If Not esTransicionQuimica And Not esIncidencia And Not esDesvioOperativo Then
                        If estadoTensor > 0 And (tier = 1 Or tier = 3) Then esIncidencia = True
                    End If
                End If
                
                If Not esIncidencia And tier = 1 Then esIncidencia = True
                
                If wFacturado < wObjetivo Then
                    sCL_SubsAnchoCritico = IIf(sCL_SubsAnchoCritico = "", idSubActual, sCL_SubsAnchoCritico & "/" & idSubActual)
                    dCM_VolAnchoCritico = dCM_VolAnchoCritico + (largo * (wObjetivo - wFacturado) * hFacturado)
                    Dim severidad As Integer: severidad = 0
                    If tier > 0 Then severidad = severidad + 1
                    If fAltura = True Then severidad = severidad + 2
                    sCN_Severidad = IIf(sCN_Severidad = "", CStr(severidad), sCN_Severidad & "/" & CStr(severidad))
                    If severidad = 0 Or severidad = 2 Then
                        dCW_LongitudCriticoSano = dCW_LongitudCriticoSano + largo
                    ElseIf severidad = 1 Or severidad = 3 Then
                        dCX_LongitudCriticoDegradado = dCX_LongitudCriticoDegradado + largo
                    End If
                End If
                
                If esIncidencia = True Then
                    sCF_Afectados = IIf(sCF_Afectados = "", idSubActual, sCF_Afectados & "/" & idSubActual): dCG_Longitud = dCG_Longitud + largo
                    If tier = 1 Or tier = 3 Then
                        sCJ_SubsDiccionario = IIf(sCJ_SubsDiccionario = "", idSubActual, sCJ_SubsDiccionario & "/" & idSubActual)
                        dCK_VolDowngrade = dCK_VolDowngrade + volERP: dCV_LongitudDowngrade = dCV_LongitudDowngrade + largo
                    End If
                End If
                
                If esDesvioOperativo = True Then
                    sCR_SubsDesvio = IIf(sCR_SubsDesvio = "", idSubActual, sCR_SubsDesvio & "/" & idSubActual)
                    dCS_LongitudDesvio = dCS_LongitudDesvio + largo: dCT_VolumenDesvio = dCT_VolumenDesvio + volERP
                End If
                
SiguienteSub3D:
            Next i
            
        ' ==============================================================
        ' RUTA 2: SALVAVIDAS (Stock Corte - sin DT/DU)
        ' ==============================================================
        Else
            If (escudoInicio + escudoFinal) > 0 Then
                sCO_SubsTransicion = "PENDIENTE"
                dCP_LongitudTransicion = escudoInicio + escudoFinal
                dCQ_VolumenTransicion = dCP_LongitudTransicion * wObjetivo * hTarget
            End If
            
            If esArranque Then
                dDA_LongArranque = IIf(valAY > 0 And valAY < limArranque, valAY, limArranque)
                dDB_VolArranque = dDA_LongArranque * wObjetivo * hTarget * 0.9
            End If
            
            If esParada Then
                Dim limitFB As Double: limitFB = IIf(esVisco, 9#, 7#)
                Dim fColaFB As Double: fColaFB = IIf(esVisco, 0.7, 0.8)
                If valAY > 0 And valAY <= 15 Then
                    dDD_LongFin = valAY
                    Dim L_par_FB As Double: L_par_FB = IIf(valAY > limitFB, limitFB, valAY)
                    Dim L_riem_FB As Double: L_riem_FB = valAY - L_par_FB
                    dDE_VolFin = (L_par_FB * wObjetivo * hTarget * fColaFB) + (L_riem_FB * wObjetivo * hTarget)
                Else
                    dDD_LongFin = limitFB
                    dDE_VolFin = limitFB * wObjetivo * hTarget * fColaFB
                End If
            End If
        End If

        ' GUARDADO FINAL
        dictResultados.Add claveDNI, Array( _
            sCF_Afectados, LimpiarCero(dCG_Longitud), sCH_SubsAltura, LimpiarCero(dCI_MermaAltura), _
            sCJ_SubsDiccionario, LimpiarCero(dCK_VolDowngrade), sCL_SubsAnchoCritico, LimpiarCero(dCM_VolAnchoCritico), _
            sCN_Severidad, sCO_SubsTransicion, LimpiarCero(dCP_LongitudTransicion), LimpiarCero(dCQ_VolumenTransicion), _
            sCR_SubsDesvio, LimpiarCero(dCS_LongitudDesvio), LimpiarCero(dCT_VolumenDesvio), LimpiarCero(dCU_LongitudAltura), _
            LimpiarCero(dCV_LongitudDowngrade), LimpiarCero(dCW_LongitudCriticoSano), LimpiarCero(dCX_LongitudCriticoDegradado), _
            numSubsTotales, _
            sCZ_SubsArranque, LimpiarCero(dDA_LongArranque), LimpiarCero(dDB_VolArranque), _
            sDC_SubsFin, LimpiarCero(dDD_LongFin), LimpiarCero(dDE_VolFin) _
        )
        dictResultadosVIP.Add claveDNI, Array(sDT_SubsVIP, sDU_ClientesVIP)
    Next claveDNI
    
    ' VOLCADO MASIVO (Bloque CF:DE, Semáforo CR y Bloque DT:DU independientes)
    Dim fila As Long, matrizPROD As Variant, arrOut As Variant
    Dim numColCF As Integer: numColCF = 84
    Dim numColCR As Integer: numColCR = 96
    Dim numColDT As Integer: numColDT = 124
    
    wsProd.Range("CF" & filaInicio & ":DE" & ultimaFilaProd).ClearContents
    wsProd.Range("CF" & filaInicio & ":DE" & ultimaFilaProd).NumberFormat = "@"
    With wsProd.Range("CR" & filaInicio & ":CR" & ultimaFilaProd).Font
        .ColorIndex = xlAutomatic
        .Bold = False
    End With
    wsProd.Range("DT" & filaInicio & ":DU" & ultimaFilaProd).ClearContents
    wsProd.Range("DT" & filaInicio & ":DU" & ultimaFilaProd).NumberFormat = "@"
    
    matrizPROD = wsProd.Range("B1:D" & ultimaFilaProd).Value
    
    For fila = filaInicio To ultimaFilaProd
        claveDNI = Trim(CStr(matrizPROD(fila, 1))) & "|" & Trim(CStr(matrizPROD(fila, 3)))
        If dictResultados.Exists(claveDNI) Then
            arrOut = dictResultados(claveDNI)
            wsProd.Cells(fila, numColCF).Resize(1, 26).Value = arrOut
        End If
        If dictAlertasCR.Exists(claveDNI) Then
            Dim sCRCell As String: sCRCell = CStr(wsProd.Cells(fila, numColCR).Value)
            Dim sAlertas As String: sAlertas = CStr(dictAlertasCR(claveDNI))
            If InStr(1, sCRCell, "/") = 0 Then
                With wsProd.Cells(fila, numColCR).Font
                    .Color = RGB(255, 0, 0)
                    .Bold = True
                End With
            Else
                Dim arrTokCR() As String: arrTokCR = Split(sCRCell, "/")
                Dim idxTok As Integer, posChar As Long: posChar = 1
                For idxTok = LBound(arrTokCR) To UBound(arrTokCR)
                    If InStr(1, "/" & sAlertas & "/", "/" & arrTokCR(idxTok) & "/") > 0 Then
                        With wsProd.Cells(fila, numColCR).Characters(Start:=posChar, Length:=Len(arrTokCR(idxTok))).Font
                            .Color = RGB(255, 0, 0)
                            .Bold = True
                        End With
                    End If
                    posChar = posChar + Len(arrTokCR(idxTok)) + 1
                Next idxTok
            End If
        End If
        If dictResultadosVIP.Exists(claveDNI) Then
            wsProd.Cells(fila, numColDT).Resize(1, 2).Value = dictResultadosVIP(claveDNI)
        End If
    Next fila
    
    Set dictResultados = Nothing
    Set dictResultadosVIP = Nothing
    Set dictAlertasCR = Nothing
End Sub

' ==============================================================================
' CIRUGÍA TOPOLÓGICA: SANEADO PREVIO EN LINEA_CORTE_A Y AUDITORÍA DE ALERTAS EN CR
' ==============================================================================
Private Sub CirugiaTopologicaTrimLineaA(ByRef arrFisico() As Variant, ByVal escudoInicio As Double, ByVal escudoFinal As Double, _
                                       ByVal esArranque As Boolean, ByVal esParada As Boolean, ByRef sSubsAlertaCR As String)
    sSubsAlertaCR = ""
    If (Not arrFisico) = -1 Then Exit Sub
    
    Dim n As Long: n = UBound(arrFisico) - LBound(arrFisico) + 1
    If n <= 1 Then Exit Sub
    
    Dim idx As Long
    Dim hayLineaA As Boolean: hayLineaA = False
    Dim hayLineaB As Boolean: hayLineaB = False
    Dim idxUltLineaA As Long: idxUltLineaA = -1
    
    Dim arrIsLineaB() As Boolean: ReDim arrIsLineaB(0 To n - 1)
    Dim arrTier() As Integer: ReDim arrTier(0 To n - 1)
    Dim arrFecha() As Date: ReDim arrFecha(0 To n - 1)
    
    For idx = 0 To n - 1
        If InStr(1, UCase(Trim(CStr(arrFisico(idx)(0)))), "LINEA_CORTE_B") > 0 Then
            arrIsLineaB(idx) = True: hayLineaB = True
        Else
            arrIsLineaB(idx) = False: hayLineaA = True: idxUltLineaA = idx
        End If
        arrTier(idx) = ClasificarCliente(CStr(arrFisico(idx)(5)))
        If UBound(arrFisico(idx)) >= 7 Then arrFecha(idx) = SafeDate3D(arrFisico(idx)(7)) Else arrFecha(idx) = 0
    Next idx
    
    Dim gIni() As Long, gFin() As Long
    Dim numGrupos As Long: numGrupos = 0
    Dim enGrupo As Boolean: enGrupo = False
    
    For idx = 0 To n - 1
        If arrTier(idx) = 2 Then
            If Not enGrupo Then
                numGrupos = numGrupos + 1
                ReDim Preserve gIni(1 To numGrupos): ReDim Preserve gFin(1 To numGrupos)
                gIni(numGrupos) = idx: gFin(numGrupos) = idx: enGrupo = True
            ElseIf arrIsLineaB(idx) <> arrIsLineaB(idx - 1) Then
                numGrupos = numGrupos + 1
                ReDim Preserve gIni(1 To numGrupos): ReDim Preserve gFin(1 To numGrupos)
                gIni(numGrupos) = idx: gFin(numGrupos) = idx
            Else
                gFin(numGrupos) = idx
            End If
        Else
            enGrupo = False
        End If
    Next idx
    
    If numGrupos = 0 Then Exit Sub
    
    Dim g As Long
    Dim debeMover As Boolean: debeMover = False
    Dim moveIni As Long: moveIni = -1: Dim moveFin As Long: moveFin = -1
    
    If hayLineaA And hayLineaB Then
        ' --- CASO 1: BLOQUE MIXTO (LINEA_CORTE_A + LINEA_CORTE_B) ---
        For g = 1 To numGrupos
            If Not arrIsLineaB(gIni(g)) Then
                If gIni(g) = 0 And gFin(g) < idxUltLineaA Then
                    If escudoInicio = 0 And Not esArranque Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
                ElseIf gIni(g) > 0 And gFin(g) = idxUltLineaA Then
                    If escudoFinal > 0 Then
                        debeMover = True: moveIni = gIni(g): moveFin = gFin(g)
                    Else
                        Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
                    End If
                Else
                    Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
                End If
            Else
                If gFin(g) = n - 1 And gIni(g) > idxUltLineaA Then
                    If escudoFinal = 0 And Not esParada Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
                Else
                    Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
                End If
            End If
        Next g
        
    ElseIf hayLineaA And Not hayLineaB Then
        ' --- CASO 2: BLOQUE 100% LINEA_CORTE_A ---
        Dim cntIntLineaA As Long: cntIntLineaA = 0: Dim idxIntLineaA As Long: idxIntLineaA = 0
        Dim arrEsInt() As Boolean: ReDim arrEsInt(1 To numGrupos)
        
        For g = 1 To numGrupos
            If gIni(g) = 0 And gFin(g) = n - 1 Then
                If escudoInicio = 0 And escudoFinal = 0 And Not esArranque And Not esParada Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            ElseIf gIni(g) = 0 Then
                If escudoInicio = 0 And Not esArranque Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            ElseIf gFin(g) = n - 1 Then
                If escudoFinal = 0 And Not esParada Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            Else
                cntIntLineaA = cntIntLineaA + 1: idxIntLineaA = g: arrEsInt(g) = True
            End If
        Next g
        
        If cntIntLineaA = 1 Then
            If escudoFinal > 0 Then
                Dim fGrupo As Date: fGrupo = arrFecha(gFin(idxIntLineaA))
                Dim fDespues As Date: fDespues = arrFecha(gFin(idxIntLineaA) + 1)
                If (fGrupo > 0 And fDespues > fGrupo) Or arrTier(n - 1) <> 2 Then
                    debeMover = True: moveIni = gIni(idxIntLineaA): moveFin = gFin(idxIntLineaA)
                Else
                    Call AgregarGrupoAlerta(arrFisico, gIni(idxIntLineaA), gFin(idxIntLineaA), sSubsAlertaCR)
                End If
            Else
                Call AgregarGrupoAlerta(arrFisico, gIni(idxIntLineaA), gFin(idxIntLineaA), sSubsAlertaCR)
            End If
        ElseIf cntIntLineaA > 1 Then
            For g = 1 To numGrupos
                If arrEsInt(g) Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            Next g
        End If
        
    Else
        ' --- CASO 3: BLOQUE 100% LINEA_CORTE_B ---
        For g = 1 To numGrupos
            If gIni(g) = 0 And gFin(g) = n - 1 Then
                If escudoInicio = 0 And escudoFinal = 0 And Not esArranque And Not esParada Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            ElseIf gIni(g) = 0 Then
                If escudoInicio = 0 And Not esArranque Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            ElseIf gFin(g) = n - 1 Then
                If escudoFinal = 0 And Not esParada Then Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            Else
                Call AgregarGrupoAlerta(arrFisico, gIni(g), gFin(g), sSubsAlertaCR)
            End If
        Next g
    End If
    
    If debeMover And moveIni > 0 And moveFin < n - 1 Then
        Dim arrNuevo() As Variant: ReDim arrNuevo(0 To n - 1)
        Dim ptr As Long: ptr = 0
        For idx = 0 To moveIni - 1: arrNuevo(ptr) = arrFisico(idx): ptr = ptr + 1: Next idx
        For idx = moveFin + 1 To n - 1: arrNuevo(ptr) = arrFisico(idx): ptr = ptr + 1: Next idx
        For idx = moveFin To moveIni Step -1: arrNuevo(ptr) = arrFisico(idx): ptr = ptr + 1: Next idx
        arrFisico = arrNuevo
    End If
End Sub

Private Sub AgregarGrupoAlerta(ByRef arrFisico() As Variant, ByVal idxIni As Long, ByVal idxFin As Long, ByRef sSubsAlertaCR As String)
    Dim k As Long, idS As String
    For k = idxIni To idxFin
        idS = CStr(arrFisico(k)(1))
        If InStr(1, "/" & sSubsAlertaCR & "/", "/" & idS & "/") = 0 Then
            sSubsAlertaCR = IIf(sSubsAlertaCR = "", idS, sSubsAlertaCR & "/" & idS)
        End If
    Next k
End Sub

' ==============================================================================
' FUNCIONES AUXILIARES (CASTIGOS DESACOPLADOS, LÓGICA ESPACIAL Y MATEMÁTICA)
' ==============================================================================
Private Sub CalcularCastigosQuimicos(datos As Variant, fila As Long, ByRef mColor As Double, ByRef mVacio As Double)
    mColor = 0#: mVacio = 0#
    If fila > UBound(datos, 1) Then Exit Sub
    
    Dim dDens As Double: dDens = Abs(SafeDbl3D(datos(fila, 9)))
    Dim dVacio As Double: dVacio = Abs(SafeDbl3D(datos(fila, 10)))
    Dim sColor As String: sColor = UCase(Trim(CStr(datos(fila, 11) & "")))
    
    If dVacio > 0 Then
        If dVacio <= 50 Then
            mVacio = 4#
        ElseIf dVacio <= 100 Then
            mVacio = 6#
        ElseIf dVacio <= 200 Then
            mVacio = 12#
        Else
            mVacio = 18#
        End If
    End If
    
    ' Reactivación de cambio de densidad sin vacío (4m con reparto 50/50 en Corte y 75/25 en Laminado)
    If dDens > 0 And mVacio = 0 Then mVacio = 4#
    
    If sColor = "SI" Then mColor = 4#
End Sub

Private Function SumarDerramesAE(ByVal strAE As String) As Double
    Dim suma As Double: suma = 0
    If strAE = "" Or strAE = "0" Then SumarDerramesAE = 0: Exit Function
    Dim arr() As String: arr = Split(strAE, "/")
    Dim idx As Integer
    For idx = LBound(arr) To UBound(arr)
        suma = suma + SafeDbl3D(arr(idx))
    Next idx
    SumarDerramesAE = suma
End Function

Private Function ReconstruirGeometriaSubBloques(colSubBloques As Collection) As Variant()
    Dim numSubBloques As Long: numSubBloques = colSubBloques.count
    If numSubBloques = 0 Then ReconstruirGeometriaSubBloques = Array(): Exit Function
    
    Dim arrFisico() As Variant: ReDim arrFisico(0 To numSubBloques - 1)
    Dim ptrLineaA As Long: ptrLineaA = 0
    Dim ptrLineaB As Long: ptrLineaB = numSubBloques - 1
    Dim i As Long, arrDatosSubBloque As Variant, nombreMaquina As String
    
    For i = 1 To numSubBloques
        arrDatosSubBloque = colSubBloques.Item(i)
        nombreMaquina = UCase(Trim(CStr(arrDatosSubBloque(0))))
        If InStr(1, nombreMaquina, "LINEA_CORTE_B") > 0 Then
            arrFisico(ptrLineaB) = arrDatosSubBloque: ptrLineaB = ptrLineaB - 1
        Else
            arrFisico(ptrLineaA) = arrDatosSubBloque: ptrLineaA = ptrLineaA + 1
        End If
    Next i
    ReconstruirGeometriaSubBloques = arrFisico
End Function

Private Function EscanearYEtiquetar(arrFisico() As Variant, largoTotalBloque As Double, tensor3D As Variant) As Variant()
    If (Not arrFisico) = -1 Then EscanearYEtiquetar = Array(): Exit Function
    Dim numSubBloques As Long: numSubBloques = UBound(arrFisico) - LBound(arrFisico) + 1
    Dim frontera1 As Double: frontera1 = largoTotalBloque / 3: Dim frontera2 As Double: frontera2 = (largoTotalBloque / 3) * 2
    
    Dim metrosAcumulados As Double: metrosAcumulados = 0
    Dim i As Long, arrSub() As Variant, largoSub As Double, centroMasaSub As Double, zonaZ As String, tierCliente As Integer
    Dim fechaCorteSub As Variant
    Dim arrEnriquecido() As Variant: ReDim arrEnriquecido(0 To numSubBloques - 1)
    
    For i = LBound(arrFisico) To UBound(arrFisico)
        arrSub = arrFisico(i)
        If UBound(arrSub) >= 7 Then fechaCorteSub = arrSub(7) Else fechaCorteSub = Empty
        largoSub = SafeDbl3D(arrSub(2)): centroMasaSub = metrosAcumulados + (largoSub / 2)
        If centroMasaSub <= frontera1 Then
            zonaZ = "INICIO"
        ElseIf centroMasaSub <= frontera2 Then
            zonaZ = "CENTRO"
        Else
            zonaZ = "FINAL"
        End If
        metrosAcumulados = metrosAcumulados + largoSub
        tierCliente = ClasificarCliente(CStr(arrSub(5)))
        ReDim Preserve arrSub(0 To 10)
        arrSub(7) = zonaZ: arrSub(8) = fechaCorteSub: arrSub(9) = tierCliente: arrSub(10) = centroMasaSub
        arrEnriquecido(i) = arrSub
    Next i
    EscanearYEtiquetar = arrEnriquecido
End Function

Private Function Auditoria_Via1_JuezSupremo(arrEnriquecido() As Variant, hCrudoInicio As Double, hCrudoCentro As Double, hCrudoFinal As Double, h0Reactor As Double) As Variant()
    If (Not arrEnriquecido) = -1 Then Auditoria_Via1_JuezSupremo = Array(): Exit Function
    Const TOL_CRUDO_FACTURADO As Double = 0.05: Const TOL_HMAX_FACTURADO As Double = 0.04
    Const ALTURA_MIN_CAMION As Double = 1.2: Const CAIDA_MAX_REACTOR As Double = 0.15
    
    Dim i As Long, arrSub() As Variant, zonaZ As String, hFacturado As Double, tierSub As Integer
    Dim hMaxInicio As Double: hMaxInicio = 0
    Dim hMaxCentro As Double: hMaxCentro = 0
    Dim hMaxFinal As Double: hMaxFinal = 0
    
    For i = LBound(arrEnriquecido) To UBound(arrEnriquecido)
        arrSub = arrEnriquecido(i)
        zonaZ = CStr(arrSub(7))
        hFacturado = SafeDbl3D(arrSub(4))
        tierSub = CInt(arrSub(9))
        
        If tierSub = 0 Or tierSub = 3 Then
            Select Case zonaZ
                Case "INICIO": If hFacturado > hMaxInicio Then hMaxInicio = hFacturado
                Case "CENTRO": If hFacturado > hMaxCentro Then hMaxCentro = hFacturado
                Case "FINAL":  If hFacturado > hMaxFinal Then hMaxFinal = hFacturado
            End Select
        End If
    Next i
    
    Dim hMaxGlobalSano As Double: hMaxGlobalSano = hMaxCentro
    If hMaxInicio > hMaxGlobalSano Then hMaxGlobalSano = hMaxInicio
    If hMaxFinal > hMaxGlobalSano Then hMaxGlobalSano = hMaxFinal
    
    If hMaxInicio = 0 Then hMaxInicio = IIf(hMaxCentro > 0, hMaxCentro, hMaxGlobalSano)
    If hMaxFinal = 0 Then hMaxFinal = IIf(hMaxCentro > 0, hMaxCentro, hMaxGlobalSano)
    If hMaxCentro = 0 Then hMaxCentro = hMaxGlobalSano
    
    Dim esCulpable As Boolean, hCrudoRegional As Double, hMaxRegional As Double
    Dim difCrudo As Double, difMax As Double, caidaReactor As Double, hReferencia As Double
    Dim arrJuzgado() As Variant: ReDim arrJuzgado(LBound(arrEnriquecido) To UBound(arrEnriquecido))
    
    For i = LBound(arrEnriquecido) To UBound(arrEnriquecido)
        arrSub = arrEnriquecido(i)
        zonaZ = CStr(arrSub(7))
        hFacturado = SafeDbl3D(arrSub(4))
        esCulpable = False
        hReferencia = hFacturado
        
        Select Case zonaZ
            Case "INICIO": hCrudoRegional = hCrudoInicio: hMaxRegional = hMaxInicio
            Case "CENTRO": hCrudoRegional = hCrudoCentro: hMaxRegional = hMaxCentro
            Case "FINAL":  hCrudoRegional = hCrudoFinal:  hMaxRegional = hMaxFinal
        End Select
        
        If hMaxRegional > 0 Then
            difMax = Round(hMaxRegional - hFacturado, 4)
            If hCrudoRegional > 0 Then
                difCrudo = Round(hCrudoRegional - hFacturado, 4)
                If difCrudo >= TOL_CRUDO_FACTURADO And difMax >= TOL_HMAX_FACTURADO Then
                    esCulpable = True: hReferencia = hCrudoRegional
                End If
            Else
                If difMax >= TOL_HMAX_FACTURADO Then
                    esCulpable = True: hReferencia = hMaxRegional
                End If
            End If
        ElseIf hCrudoRegional > 0 Then
            difCrudo = Round(hCrudoRegional - hFacturado, 4)
            If difCrudo >= TOL_CRUDO_FACTURADO Then
                esCulpable = True: hReferencia = hCrudoRegional
            End If
        End If
        
        If esCulpable = False And hFacturado < ALTURA_MIN_CAMION And h0Reactor > 0 Then
            caidaReactor = Round(h0Reactor - hFacturado, 4)
            If caidaReactor >= CAIDA_MAX_REACTOR Then
                esCulpable = True: hReferencia = h0Reactor
            End If
        End If
        
        ReDim Preserve arrSub(0 To 12)
        arrSub(11) = esCulpable
        arrSub(12) = hReferencia
        arrJuzgado(i) = arrSub
    Next i
    
    Auditoria_Via1_JuezSupremo = arrJuzgado
End Function

Private Function LimpiarCero(ByVal val As Double) As Variant
    If val > 0 Then LimpiarCero = Round(val, 2) Else LimpiarCero = ""
End Function

Private Function ValidarToleranciaDerrame(valFacturado As Double, strTeorico As String, tolerancia As Double) As Boolean
    If strTeorico = "" Then ValidarToleranciaDerrame = False: Exit Function
    Dim arrTeoricos() As String: arrTeoricos = Split(strTeorico, "/")
    Dim k As Integer, tVal As Double
    For k = LBound(arrTeoricos) To UBound(arrTeoricos)
        tVal = SafeDbl3D(arrTeoricos(k))
        If tVal > 0 Then If Abs(valFacturado - tVal) <= tolerancia Then ValidarToleranciaDerrame = True: Exit Function
    Next k
    ValidarToleranciaDerrame = False
End Function

Private Sub ProyectarGravedad(pos As String, grav As String, ByRef zI As Variant, ByRef zM As Variant, ByRef zF As Variant)
    If pos = "S.I" Or pos = "NO LOC." Or pos = "" Then Exit Sub
    Dim gVal As Integer
    Select Case UCase(Trim(grav))
        Case "LEVE": gVal = 1: Case "MEDIA": gVal = 2: Case "GRAVE": gVal = 3: Case Else: gVal = 0
    End Select
    Select Case pos
        Case "INICIO": Call ActualizarTensor(zI, gVal, grav)
        Case "CENTRO": Call ActualizarTensor(zM, gVal, grav)
        Case "FINAL": Call ActualizarTensor(zF, gVal, grav)
        Case "COMPLETO": Call ActualizarTensor(zI, gVal, grav): Call ActualizarTensor(zM, gVal, grav): Call ActualizarTensor(zF, gVal, grav)
        Case "I-C": Call ActualizarTensor(zI, gVal, grav): Call ActualizarTensor(zM, gVal, grav)
        Case "C-F": Call ActualizarTensor(zM, gVal, grav): Call ActualizarTensor(zF, gVal, grav)
        Case "I-F": Call ActualizarTensor(zI, gVal, grav): Call ActualizarTensor(zF, gVal, grav)
    End Select
End Sub

Private Sub ActualizarTensor(ByRef zonaZ As Variant, newVal As Integer, newGravStr As String)
    zonaZ(1) = zonaZ(1) + 1
    If newVal > zonaZ(0) Then zonaZ(0) = newVal: zonaZ(2) = newGravStr
End Sub

Private Function SafeDbl3D(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then SafeDbl3D = val(Replace(CStr(v), ",", ".")) Else SafeDbl3D = 0
End Function

Private Function SafeDate3D(v As Variant) As Date
    If IsDate(v) Then
        If VarType(v) = vbDate Then
            SafeDate3D = Int(CDate(v))
        Else
            Dim s As String: s = Trim(CStr(v))
            Dim p() As String: p = Split(s, "/")
            If UBound(p) = 2 Then
                SafeDate3D = DateSerial(CInt(val(p(2))), CInt(val(p(1))), CInt(val(p(0))))
            Else
                SafeDate3D = Int(DateValue(s))
            End If
        End If
    Else
        SafeDate3D = 0
    End If
End Function

Private Function SafeArrGet(arr() As String, idx As Long, defaultVal As String) As String
    If idx <= UBound(arr) Then
        SafeArrGet = UCase(Trim(arr(idx))): If SafeArrGet = "" Then SafeArrGet = defaultVal
    Else
        SafeArrGet = defaultVal
    End If
End Function

Private Function ParsearBolsaMetros(ByVal strP As String) As Double
    Dim maxVal As Double: maxVal = 0: Dim arr() As String: Dim i As Integer, tmp As Double
    If Trim(strP) = "" Or Trim(strP) = "0" Then ParsearBolsaMetros = 0: Exit Function
    arr = Split(strP, "/")
    For i = LBound(arr) To UBound(arr)
        tmp = SafeDbl3D(arr(i)): If tmp > maxVal Then maxVal = tmp
    Next i
    ParsearBolsaMetros = maxVal
End Function

Private Function LimpiarTexto(ByVal texto As String) As String
    Dim i As Integer, char As String, tLimpio As String
    texto = UCase(Trim(texto))
    texto = Replace(texto, "Ñ", "N")
    texto = Replace(texto, "Á", "A")
    texto = Replace(texto, "É", "E")
    texto = Replace(texto, "Í", "I")
    texto = Replace(texto, "Ó", "O")
    texto = Replace(texto, "Ú", "U")
    For i = 1 To Len(texto)
        char = Mid(texto, i, 1)
        If char Like "[A-Z0-9]" Then tLimpio = tLimpio & char
    Next i
    LimpiarTexto = tLimpio
End Function

' ==============================================================================
' FUENTE ÚNICA DE VERDAD WHITELIST VIP (CACHÉ HASH O(1) EN RAM)
' ==============================================================================
Private Function ObtenerDiccionarioVIP() As Object
    Static dictVIP As Object
    If dictVIP Is Nothing Then
        Set dictVIP = CreateObject("Scripting.Dictionary")
        dictVIP.CompareMode = vbTextCompare

        ' Whitelist sintética anonimizada (CLIENTE_VIP_001 a CLIENTE_VIP_020,
        ' almacenada en forma normalizada sin guiones bajos para LimpiarTexto)
        Dim strVIP As String
        strVIP = "CLIENTEVIP001,CLIENTEVIP002,CLIENTEVIP003,CLIENTEVIP004,CLIENTEVIP005,CLIENTEVIP006,CLIENTEVIP007,CLIENTEVIP008,CLIENTEVIP009,CLIENTEVIP010,CLIENTEVIP011,CLIENTEVIP012,CLIENTEVIP013,CLIENTEVIP014,CLIENTEVIP015,CLIENTEVIP016,CLIENTEVIP017,CLIENTEVIP018,CLIENTEVIP019,CLIENTEVIP020"

        Dim arrVIP() As String, i As Long
        arrVIP = Split(strVIP, ",")
        For i = LBound(arrVIP) To UBound(arrVIP)
            If arrVIP(i) <> "" Then dictVIP(arrVIP(i)) = True
        Next i
    End If
    Set ObtenerDiccionarioVIP = dictVIP
End Function

' ==============================================================================
' VALIDADOR ESTRICTO DE CLIENTE VIP COMERCIAL (EXCLUYE ETIQUETAS DE STOCK)
' ==============================================================================
Public Function EsClienteVIPComercial(ByVal nombreCliente As String) As Boolean
    Dim cLimpio As String
    cLimpio = LimpiarTexto(nombreCliente)

    If cLimpio = "" Then EsClienteVIPComercial = False: Exit Function

    Select Case cLimpio
        Case "STOCK", "STOK", "STOCKBLOQUES", "STOCKINT"
            EsClienteVIPComercial = False
            Exit Function
    End Select

    EsClienteVIPComercial = ObtenerDiccionarioVIP().Exists(cLimpio)
End Function

' ==============================================================================
' FILTRO COMERCIAL DE MÚLTIPLES NIVELES (WHITELIST + 3 TIERS)
' Retorna: 0 = Sano/VIP, 1 = Tier 1 (Incidencia), 2 = Tier 2 (Anomalía), 3 = Tier 3 (Secundario)
' ==============================================================================
Public Function ClasificarCliente(ByVal nombreCliente As String) As Integer
    Dim cLimpio As String
    cLimpio = LimpiarTexto(nombreCliente)

    If cLimpio = "" Then
        ClasificarCliente = 0
        Exit Function
    End If

    ' PASO 1: WHITELIST VIP (MATCH ESTRICTO EN O(1))
    If ObtenerDiccionarioVIP().Exists(cLimpio) Then
        ClasificarCliente = 0
        Exit Function
    End If

    ' PASO 2: TIER 1 (INCIDENCIAS ESTRICTAS) - MATCH POR RAÍZ
    Dim arrTier1 As Variant, i As Integer
    arrTier1 = Array("ALGRIE", "SLGRIE", "AGRIE", "ALGREI", "AAGIE", "COLAPSO", "COLPASO")
    For i = LBound(arrTier1) To UBound(arrTier1)
        If InStr(1, cLimpio, arrTier1(i)) > 0 Then
            ClasificarCliente = 1
            Exit Function
        End If
    Next i

    ' PASO 3: TIER 2 (ANOMALÍAS / CAMBIOS) - MATCH POR RAÍZ
    Dim arrTier2 As Variant
    arrTier2 = Array("CAMBIO", "CAMBIIO", "CAMIBIO", "TRANS", "TRANSICION", "COLOR", "ALCOLOR")
    For i = LBound(arrTier2) To UBound(arrTier2)
        If InStr(1, cLimpio, arrTier2(i)) > 0 Then
            ' Evitar falso positivo por razón social con raíz TRANSFORMAD
            If arrTier2(i) = "TRANS" And InStr(1, cLimpio, "TRANSFORMAD") > 0 Then
                ' Ignorar esta coincidencia
            Else
                ClasificarCliente = 2
                Exit Function
            End If
        End If
    Next i

    ' PASO 4: TIER 3 (MÁQUINAS INTERNAS / REPROCESO) - CÓDIGOS GENÉRICOS
    If cLimpio = "D" Or cLimpio = "DO" Then
        ClasificarCliente = 3
        Exit Function
    End If

    Dim arrTier3 As Variant
    arrTier3 = Array("ALMACENINT", "ALMACEN", "ALM", "MAQINTERNA01", "MAQINTERNA02", _
                     "REPROCESOA", "SEGUNDACAL", "LINEALAMINADOC", "VERTICAL")
    For i = LBound(arrTier3) To UBound(arrTier3)
        If InStr(1, cLimpio, arrTier3(i)) > 0 Then
            ClasificarCliente = 3
            Exit Function
        End If
    Next i

    ' PASO 5: NO CATALOGADO (SANO POR DEFECTO)
    ClasificarCliente = 0
End Function




' ==============================================================================
' MOTOR DE INYECCIÓN Y NORMALIZACIÓN CINEMÁTICA DE METADATOS (V3.4)
' Incluye Visual Logging Láser: Pinta de rojo EXCLUSIVAMENTE los substring traducidos
' ==============================================================================
Sub InyectarMetadatosCalidad(wsProd As Worksheet, ultimaFilaProd As Long)
    If ultimaFilaProd < 5 Then Exit Sub
    
    ' ==========================================================================
    ' 0. INICIALIZACIÓN DE DEPENDENCIAS
    ' ==========================================================================
    Dim wsDB As Worksheet
    Dim errorAsignacion As Boolean: errorAsignacion = False
    
    On Error Resume Next
    Set wsDB = ThisWorkbook.Sheets("DB_DIMENSIONES")
    If Err.Number <> 0 Then errorAsignacion = True: Err.Clear
    On Error GoTo 0
    
    If errorAsignacion Then Exit Sub
    
    Dim ultimaFilaDB As Long
    ultimaFilaDB = wsDB.Cells(wsDB.Rows.count, "B").End(xlUp).Row
    If ultimaFilaDB < 2 Then Exit Sub
    
    ' --------------------------------------------------------------------------
    ' 1. ESCÁNER DINÁMICO DE ENCABEZADOS EN DB_DIMENSIONES
    ' --------------------------------------------------------------------------
    Dim colX1 As Long, colG1 As Long, colX2 As Long, colG2 As Long
    Dim rngEncabezados As Range
    Set rngEncabezados = wsDB.Rows(1)
    
    On Error Resume Next
    colX1 = Application.WorksheetFunction.Match("X1", rngEncabezados, 0)
    colG1 = Application.WorksheetFunction.Match("Gravedad1", rngEncabezados, 0)
    colX2 = Application.WorksheetFunction.Match("X2", rngEncabezados, 0)
    colG2 = Application.WorksheetFunction.Match("Gravedad2", rngEncabezados, 0)
    On Error GoTo 0
    
    If colX1 = 0 Or colG1 = 0 Or colX2 = 0 Or colG2 = 0 Then Exit Sub
    
    ' --------------------------------------------------------------------------
    ' 2. EXTRACCIÓN Y MAPEO HASH (MEMORIA RAM)
    ' --------------------------------------------------------------------------
    Dim arrDB As Variant
    Dim maxCol As Long
    maxCol = Application.WorksheetFunction.Max(colX1, colG1, colX2, colG2, 3)
    arrDB = wsDB.Range(wsDB.Cells(2, 1), wsDB.Cells(ultimaFilaDB, maxCol)).Value
    
    Dim dictCalidad As Object
    Set dictCalidad = CreateObject("Scripting.Dictionary")
    dictCalidad.CompareMode = vbTextCompare
    
    Dim i As Long
    Dim claveDNI As String
    Dim valX1 As String, valG1 As String, valX2 As String, valG2 As String
    
    For i = 1 To UBound(arrDB, 1)
        If Trim(CStr(arrDB(i, 2))) <> "" And Trim(CStr(arrDB(i, 3))) <> "" Then
            claveDNI = Trim(CStr(arrDB(i, 2))) & "|" & Trim(CStr(arrDB(i, 3)))
            valX1 = Trim(CStr(arrDB(i, colX1) & ""))
            valG1 = Trim(CStr(arrDB(i, colG1) & ""))
            valX2 = Trim(CStr(arrDB(i, colX2) & ""))
            valG2 = Trim(CStr(arrDB(i, colG2) & ""))
            
            If valX1 <> "" Or valX2 <> "" Then
                dictCalidad(claveDNI) = Array(valX1, valX2, valG1, valG2)
            End If
        End If
    Next i
    
    ' --------------------------------------------------------------------------
    ' 3. BARRIDO DE PRODUCCIÓN Y TRADUCCIÓN CINEMÁTICA CON RASTREO
    ' --------------------------------------------------------------------------
    Dim arrProdB As Variant, arrProdD As Variant, arrProdBM As Variant
    arrProdB = wsProd.Range("B5:B" & ultimaFilaProd).Value
    arrProdD = wsProd.Range("D5:D" & ultimaFilaProd).Value
    arrProdBM = wsProd.Range("BM5:BM" & ultimaFilaProd).Value
    
    Dim numFilas As Long
    numFilas = UBound(arrProdB, 1)
    
    Dim arrSalida() As Variant
    ReDim arrSalida(1 To numFilas, 1 To 2)
    
    ' Array de texto para guardar las coordenadas de los substring traducidos ("Inicio,Longitud;")
    Dim arrFormatMap() As String
    ReDim arrFormatMap(1 To numFilas)
    
    Dim datosIncidencia As Variant
    Dim strMaquinas As String, arrMaquinas() As String
    Dim cortesX1() As String, cortesX2() As String
    Dim maxCortes As Long, c As Long
    Dim resX1 As String, resX2 As String, maqActual As String
    
    Dim p1 As String, p2 As String
    Dim p1_trad As String, p2_trad As String
    Dim isP1Red As Boolean, isP2Red As Boolean
    
    Dim redMap1 As String, redMap2 As String, s As Long
    
    For i = 1 To numFilas
        arrFormatMap(i) = ""
        
        If Trim(CStr(arrProdB(i, 1))) <> "" And Trim(CStr(arrProdD(i, 1))) <> "" Then
            claveDNI = Trim(CStr(arrProdB(i, 1))) & "|" & Trim(CStr(arrProdD(i, 1)))
            
            If dictCalidad.Exists(claveDNI) Then
                datosIncidencia = dictCalidad(claveDNI)
                strMaquinas = Trim(CStr(arrProdBM(i, 1) & ""))
                arrMaquinas = Split(strMaquinas, "/")
                
                cortesX1 = Split(datosIncidencia(0), "/")
                cortesX2 = Split(datosIncidencia(1), "/")
                
                maxCortes = Application.WorksheetFunction.Max(UBound(cortesX1), UBound(cortesX2))
                resX1 = "": resX2 = ""
                redMap1 = "": redMap2 = ""
                
                For c = 0 To maxCortes
                    If UBound(arrMaquinas) < 0 Then
                        maqActual = ""
                    ElseIf c <= UBound(arrMaquinas) Then
                        maqActual = UCase(Trim(arrMaquinas(c)))
                    Else
                        maqActual = UCase(Trim(arrMaquinas(UBound(arrMaquinas))))
                    End If
                    
                    p1 = SafeArrGet(cortesX1, c, "S.I")
                    p2 = SafeArrGet(cortesX2, c, "S.I")
                    
                    isP1Red = False: isP2Red = False
                    
                    If maqActual = "LINEA_CORTE_B" Then
                        p1_trad = AplicarDiccionarioLIFO(p1)
                        p2_trad = AplicarDiccionarioLIFO(p2)
                        
                        If p1 <> p1_trad Then isP1Red = True
                        If p2 <> p2_trad Then isP2Red = True
                        
                        p1 = p1_trad
                        p2 = p2_trad
                    End If
                    
                    ' Rastreo de coordenadas para Incidencia 1
                    If isP1Red Then
                        If c = 0 Then s = 1 Else s = Len(resX1) + 2 ' +2 por el caracter "/"
                        redMap1 = redMap1 & s & "," & Len(p1) & ";"
                    End If
                    
                    If c = 0 Then resX1 = p1 Else resX1 = resX1 & "/" & p1
                    
                    ' Rastreo de coordenadas para Incidencia 2
                    If isP2Red Then
                        If c = 0 Then s = 1 Else s = Len(resX2) + 2
                        redMap2 = redMap2 & s & "," & Len(p2) & ";"
                    End If
                    
                    If c = 0 Then resX2 = p2 Else resX2 = resX2 & "/" & p2
                Next c
                
                ' Ensamblaje de la cadena final para volcar a Excel
                arrSalida(i, 1) = resX1 & " | " & resX2
                
                ' Cálculo del Offset: sumamos la longitud de resX1 y " | " (3 chars) a las coordenadas de Inc2
                Dim offset2 As Long: offset2 = Len(resX1) + 3
                Dim mapFinal As String: mapFinal = redMap1
                
                If redMap2 <> "" Then
                    Dim pairs() As String, pItem As Variant, parts() As String
                    pairs = Split(redMap2, ";")
                    For Each pItem In pairs
                        If pItem <> "" Then
                            parts = Split(pItem, ",")
                            mapFinal = mapFinal & (CLng(parts(0)) + offset2) & "," & parts(1) & ";"
                        End If
                    Next pItem
                End If
                
                arrFormatMap(i) = mapFinal
                
                Dim strG1 As String, strG2 As String
                strG1 = datosIncidencia(2): If strG1 = "" Then strG1 = "S.I"
                strG2 = datosIncidencia(3): If strG2 = "" Then strG2 = "S.I"
                arrSalida(i, 2) = strG1 & " | " & strG2
                
            Else
                arrSalida(i, 1) = Empty: arrSalida(i, 2) = Empty
            End If
        Else
            arrSalida(i, 1) = Empty: arrSalida(i, 2) = Empty
        End If
    Next i
    
    ' --------------------------------------------------------------------------
    ' 4. VOLCADO BATCH Y RENDERIZADO VISUAL LÁSER
    ' --------------------------------------------------------------------------
    Application.ScreenUpdating = False
    
    Dim rngDestino As Range
    Set rngDestino = wsProd.Range("CC5").Resize(numFilas, 2)
    
    With rngDestino
        .Interior.ColorIndex = xlNone
        .Font.ColorIndex = xlAutomatic
        .Value = arrSalida
        .HorizontalAlignment = xlCenter
        .Font.Bold = False
    End With
    
    ' Barrido de inyección de color letra a letra
    Dim j As Long
    For j = 1 To numFilas
        If arrFormatMap(j) <> "" Then
            Dim arrP() As String, txtPart As Variant, coord() As String
            arrP = Split(arrFormatMap(j), ";")
            For Each txtPart In arrP
                If txtPart <> "" Then
                    coord = Split(txtPart, ",")
                    ' coord(0) = Inicio del Caracter, coord(1) = Longitud de la palabra
                    With rngDestino.Cells(j, 1).Characters(Start:=CLng(coord(0)), Length:=CLng(coord(1))).Font
                        .Color = RGB(255, 0, 0)
                        .Bold = True
                    End With
                End If
            Next txtPart
        End If
    Next j
    
    Application.ScreenUpdating = True
End Sub


Private Function AplicarDiccionarioLIFO(ByVal posicionOriginal As String) As String
    If posicionOriginal = "S.I" Or posicionOriginal = "NO LOC." Then
        AplicarDiccionarioLIFO = posicionOriginal
        Exit Function
    End If
    
    Select Case posicionOriginal
        Case "INICIO"
            AplicarDiccionarioLIFO = "FINAL"
        Case "FINAL"
            AplicarDiccionarioLIFO = "INICIO"
        Case "I-C"
            AplicarDiccionarioLIFO = "C-F"
        Case "C-F"
            AplicarDiccionarioLIFO = "I-C"
        Case Else
            AplicarDiccionarioLIFO = posicionOriginal
    End Select
End Function



' ==============================================================================
' MOTOR DE AUDITORÍA DE CALIDAD Y ENSAYOS V3.0 (KNN ARRAY 1x8)
' ==============================================================================
Sub IntegrarAnalisisLaboratorio(wsProd As Worksheet, ultimaFila As Long)
    If ultimaFila < 5 Then Exit Sub
    
    Dim wsEnsayos As Worksheet, wsStatic As Worksheet
    Dim errorAsignacion As Boolean: errorAsignacion = False
    
    On Error Resume Next
    Set wsEnsayos = ThisWorkbook.Sheets("ENSAYOS")
    If Err.Number <> 0 Then errorAsignacion = True: Err.Clear
    Set wsStatic = ThisWorkbook.Sheets("STATIC")
    If Err.Number <> 0 Then errorAsignacion = True: Err.Clear
    On Error GoTo 0
    
    If errorAsignacion Then Exit Sub
    
    ' 1. INGESTA ESTÁTICA Y ENSAYOS
    Dim dictDureza As Object: Set dictDureza = CreateObject("Scripting.Dictionary"): dictDureza.CompareMode = vbTextCompare
    Dim ultFilaStatic As Long: ultFilaStatic = wsStatic.Cells(wsStatic.Rows.count, "B").End(xlUp).Row
    If ultFilaStatic >= 5 Then
        Dim arrStatic As Variant: arrStatic = wsStatic.Range("B5:D" & ultFilaStatic).Value
        Dim i As Long: For i = 1 To UBound(arrStatic, 1)
            If Trim(CStr(arrStatic(i, 1))) <> "" Then dictDureza(Trim(CStr(arrStatic(i, 1)))) = Array(val(Replace(CStr(arrStatic(i, 2)), ",", ".")), val(Replace(CStr(arrStatic(i, 3)), ",", ".")))
        Next i
    End If
    
    Dim dictEnsayos As Object: Set dictEnsayos = CreateObject("Scripting.Dictionary"): dictEnsayos.CompareMode = vbTextCompare
    Dim ultFilaEnsayos As Long: ultFilaEnsayos = wsEnsayos.Cells(wsEnsayos.Rows.count, "B").End(xlUp).Row
    If ultFilaEnsayos >= 2 Then
        Dim arrEnsayos As Variant: arrEnsayos = wsEnsayos.Range("B2:J" & ultFilaEnsayos).Value
        For i = 1 To UBound(arrEnsayos, 1)
            If Trim(CStr(arrEnsayos(i, 1))) <> "" Then
                dictEnsayos(Trim(CStr(arrEnsayos(i, 1)))) = Array(arrEnsayos(i, 2), arrEnsayos(i, 3), arrEnsayos(i, 4), arrEnsayos(i, 5), arrEnsayos(i, 6), arrEnsayos(i, 7), arrEnsayos(i, 8), arrEnsayos(i, 9))
            End If
        Next i
    End If
    
    ' 2. PRE-CACHÉ VECINOS (Matriz 1x8 por Familia)
    Dim arrProdClaves As Variant: arrProdClaves = wsProd.Range("B5:B" & ultimaFila).Value
    Dim arrProdDensi As Variant: arrProdDensi = wsProd.Range("E5:E" & ultimaFila).Value
    Dim arrProdAncho As Variant: arrProdAncho = wsProd.Range("G5:G" & ultimaFila).Value
    
    Dim dictPromedios As Object: Set dictPromedios = CreateObject("Scripting.Dictionary"): dictPromedios.CompareMode = vbTextCompare
    Dim DNI As String, kFam As String, datsEnsayo As Variant, j As Integer
    
    For i = 1 To UBound(arrProdClaves, 1)
        DNI = Trim(CStr(arrProdClaves(i, 1)))
        If dictEnsayos.Exists(DNI) Then
            kFam = UCase(Trim(CStr(arrProdDensi(i, 1)))) & "|" & val(Replace(CStr(arrProdAncho(i, 1)), ",", "."))
            datsEnsayo = dictEnsayos(DNI)
            
            If Not dictPromedios.Exists(kFam) Then
                Dim acc(1 To 16) As Double ' Array par: [Suma1, Cnt1, Suma2, Cnt2...]
                For j = 1 To 8
                    If IsNumeric(datsEnsayo(j - 1)) And datsEnsayo(j - 1) <> "" Then
                        acc((j * 2) - 1) = CDbl(datsEnsayo(j - 1))
                        acc(j * 2) = 1
                    End If
                Next j
                dictPromedios.Add kFam, acc
            Else
                Dim accExistente As Variant: accExistente = dictPromedios(kFam)
                For j = 1 To 8
                    If IsNumeric(datsEnsayo(j - 1)) And datsEnsayo(j - 1) <> "" Then
                        accExistente((j * 2) - 1) = accExistente((j * 2) - 1) + CDbl(datsEnsayo(j - 1))
                        accExistente(j * 2) = accExistente(j * 2) + 1
                    End If
                Next j
                dictPromedios(kFam) = accExistente
            End If
        End If
    Next i
    
    Dim k As Variant
    For Each k In dictPromedios.keys
        Dim accConvert As Variant: accConvert = dictPromedios(k)
        Dim avgFinal(0 To 7) As Variant
        For j = 1 To 8
            If accConvert(j * 2) > 0 Then avgFinal(j - 1) = Round(accConvert((j * 2) - 1) / accConvert(j * 2), 1) Else avgFinal(j - 1) = ""
        Next j
        dictPromedios(k) = avgFinal
    Next k
    
    ' 3. MOTOR DE IMPUTACIÓN Y ALARMAS
    Dim arrSalida() As Variant: ReDim arrSalida(1 To UBound(arrProdClaves, 1), 1 To 8)
    Dim rngRojo As Range: Set rngRojo = Nothing
    Dim rngAzul As Range: Set rngAzul = Nothing
    Dim rngVecinos As Range: Set rngVecinos = Nothing
    
    Dim c As Integer
    For i = 1 To UBound(arrProdClaves, 1)
        DNI = Trim(CStr(arrProdClaves(i, 1)))
        kFam = UCase(Trim(CStr(arrProdDensi(i, 1)))) & "|" & val(Replace(CStr(arrProdAncho(i, 1)), ",", "."))
        
        If dictEnsayos.Exists(DNI) Then
            ' DATO REAL
            datsEnsayo = dictEnsayos(DNI)
            arrSalida(i, 1) = datsEnsayo(2): arrSalida(i, 2) = datsEnsayo(1): arrSalida(i, 3) = datsEnsayo(0)
            arrSalida(i, 4) = datsEnsayo(5): arrSalida(i, 5) = datsEnsayo(4): arrSalida(i, 6) = datsEnsayo(3)
            arrSalida(i, 7) = datsEnsayo(7): arrSalida(i, 8) = datsEnsayo(6)
            
            Dim objDensi As Double: objDensi = val(Replace(Trim(CStr(arrProdDensi(i, 1))), ",", "."))
            If objDensi > 0 Then
                Dim umbralDensi As Double: umbralDensi = objDensi - 0.2
                For c = 1 To 3
                    If IsNumeric(arrSalida(i, c)) Then
                        If arrSalida(i, c) >= umbralDensi Then
                            If rngRojo Is Nothing Then Set rngRojo = wsProd.Cells(i + 4, 72 + c) Else Set rngRojo = Union(rngRojo, wsProd.Cells(i + 4, 72 + c))
                        End If
                    End If
                Next c
            End If
            
            Dim strDen As String: strDen = Trim(CStr(arrProdDensi(i, 1)))
            If dictDureza.Exists(strDen) Then
                Dim minDur As Double: minDur = dictDureza(strDen)(0) - dictDureza(strDen)(1)
                Dim maxDur As Double: maxDur = dictDureza(strDen)(0) + dictDureza(strDen)(1)
                For c = 4 To 6
                    If IsNumeric(arrSalida(i, c)) Then
                        If arrSalida(i, c) < minDur Then
                            If rngAzul Is Nothing Then Set rngAzul = wsProd.Cells(i + 4, 72 + c) Else Set rngAzul = Union(rngAzul, wsProd.Cells(i + 4, 72 + c))
                        ElseIf arrSalida(i, c) > maxDur Then
                            If rngRojo Is Nothing Then Set rngRojo = wsProd.Cells(i + 4, 72 + c) Else Set rngRojo = Union(rngRojo, wsProd.Cells(i + 4, 72 + c))
                        End If
                    End If
                Next c
            End If
            
        Else
            ' DATO INFERIDO (VECINO)
            If dictPromedios.Exists(kFam) Then
                Dim avgDats As Variant: avgDats = dictPromedios(kFam)
                arrSalida(i, 1) = avgDats(2): arrSalida(i, 2) = avgDats(1): arrSalida(i, 3) = avgDats(0)
                arrSalida(i, 4) = avgDats(5): arrSalida(i, 5) = avgDats(4): arrSalida(i, 6) = avgDats(3)
                arrSalida(i, 7) = avgDats(7): arrSalida(i, 8) = avgDats(6)
                
                Dim rngFila As Range: Set rngFila = wsProd.Range(wsProd.Cells(i + 4, 73), wsProd.Cells(i + 4, 80))
                If rngVecinos Is Nothing Then Set rngVecinos = rngFila Else Set rngVecinos = Union(rngVecinos, rngFila)
            Else
                For c = 1 To 8: arrSalida(i, c) = Empty: Next c
            End If
        End If
    Next i
    
    ' 4. INYECCIÓN BATCH
    Application.ScreenUpdating = False
    With wsProd.Range("BU5").Resize(UBound(arrSalida, 1), 8)
        .Interior.ColorIndex = xlNone: .Font.ColorIndex = xlAutomatic
        .Font.Bold = False: .Font.Italic = False
        .Value = arrSalida
    End With
    
    If Not rngVecinos Is Nothing Then
        With rngVecinos.Font
            .Color = RGB(0, 112, 192): .Italic = True
        End With
    End If
    If Not rngAzul Is Nothing Then
        With rngAzul.Font
            .Color = RGB(0, 0, 255): .Bold = True: .Italic = False
        End With
    End If
    If Not rngRojo Is Nothing Then
        With rngRojo.Font
            .Color = RGB(255, 0, 0): .Bold = True: .Italic = False
        End With
    End If
    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' FUNCIONES AUXILIARES DE LIMPIEZA Y ENSAMBLAJE DE RANGOS
' ==============================================================================
Private Function SafeDblAnalisis(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        SafeDbl = val(Replace(CStr(v), ",", "."))
    Else
        SafeDbl = 0
    End If
End Function

Private Function FormatoSalida(v As Variant) As Variant
    If IsEmpty(v) Or Trim(CStr(v & "")) = "" Then
        FormatoSalida = Empty 'Devuelve un vacío puro a la celda
    ElseIf IsNumeric(v) Then
        FormatoSalida = SafeDbl(v)
    Else
        FormatoSalida = v
    End If
End Function

Private Sub AñadirARango(ByRef rngAcumulador As Range, rngCelda As Range)
    If rngAcumulador Is Nothing Then
        Set rngAcumulador = rngCelda
    Else
        Set rngAcumulador = Union(rngAcumulador, rngCelda)
    End If
End Sub




' ==============================================================================
' MOTOR DE SINCRONIZACION: ORDEN CRONOLOGICO (Fase Pre-Derrame) V3.0
' Origen: Hoja "Ho" (Col. A = Nº Fab, Col. B = Bloque, Col. D = Orden Decimal)
' Destino: Hoja "PROD" (Columna BT = Orden Físico/Gravedad)
' Arquitectura: Clave Compuesta (DNI|Bloque) para Desplazamiento Fantasma
' ==============================================================================
Sub SincronizarOrdenCronologico(wsProd As Worksheet, ultimaFilaProd As Long)

    If ultimaFilaProd < 5 Then Exit Sub
    
    'Definición interna de la hoja origen
    Dim wsHo As Worksheet
    On Error Resume Next
    Set wsHo = ThisWorkbook.Sheets("Ho")
    On Error GoTo 0
    If wsHo Is Nothing Then Exit Sub
    
    '1. CREACION DEL DICCIONARIO HASH
    Dim dictOrden As Object
    Set dictOrden = CreateObject("Scripting.Dictionary")
    dictOrden.CompareMode = vbTextCompare 'Búsqueda insensible a mayúsculas
    
    'Determinar la última fila de la hoja de extracción "Ho"
    Dim ultimaFilaHo As Long
    ultimaFilaHo = wsHo.Cells(wsHo.Rows.count, "A").End(xlUp).Row
    
    '2. INGESTA DE LA TABLA DE "Ho" EN MEMORIA (Clave Compuesta)
    If ultimaFilaHo >= 2 Then
        Dim datosHo As Variant
        datosHo = wsHo.Range("A2:D" & ultimaFilaHo).Value
        
        Dim i As Long
        Dim clave As String
        Dim valorOrden As Variant
        
        For i = 1 To UBound(datosHo, 1)
            ' Clave Compuesta: Nº Fab | Bloque (Ej: "2392101|1")
            clave = Trim(CStr(datosHo(i, 1))) & "|" & Trim(CStr(datosHo(i, 2)))
            valorOrden = datosHo(i, 4)        ' Columna D (Orden Anomalía)
            
            'Solo memorizamos si hay un Nº de Fab válido y la celda de orden No está vacía
            If Trim(CStr(datosHo(i, 1))) <> "" And Trim(CStr(valorOrden & "")) <> "" Then
                dictOrden(clave) = valorOrden
            End If
        Next i
    End If
    
    '3. EXTRACCIÓN DE LAS CLAVES DESTINO "PROD" (Rango B a D)
    Dim clavesProd As Variant
    ' Col B = Nº Fab, Col C = Total Bloques, Col D = Bloque Actual
    clavesProd = wsProd.Range("B5:D" & ultimaFilaProd).Value
    
    Dim arraySalida() As Variant
    ReDim arraySalida(1 To UBound(clavesProd, 1), 1 To 1)
    
    '4. CRUCE Y MAPEADO INSTANTÁNEO
    Dim claveProd As String
    For i = 1 To UBound(clavesProd, 1)
        ' Generamos la clave compuesta del bloque físico en PROD
        claveProd = Trim(CStr(clavesProd(i, 1))) & "|" & Trim(CStr(clavesProd(i, 3)))
        
        'Si el diccionario reconoce el bloque exacto, inyecta su gravedad decimal
        If dictOrden.Exists(claveProd) Then
            arraySalida(i, 1) = dictOrden(claveProd)
        Else
            arraySalida(i, 1) = ""
        End If
    Next i
       
    '5. INYECCIÓN SÍNCRONA EN LA COLUMNA BT
    Application.ScreenUpdating = False
    
    With wsProd.Range("BT5").Resize(UBound(arraySalida, 1), 1)
       .NumberFormat = "General"
       .Value = arraySalida
    End With
    
    Application.ScreenUpdating = True
End Sub


' ==============================================================================
' FUNCIÓN DE INGENIERÍA: GENERADOR DE MAPA DE PUNTEROS (Index Mapping) V3.0
' Mapea la escala absoluta de filas Excel para integrar desplazamientos decimales
' ==============================================================================
Public Function ObtenerMapaPunteros(ws As Worksheet, ultimaFila As Long, ByRef esSimulacion As Boolean) As Long()
    Dim arrBT As Variant
    arrBT = ws.Range("BT5:BT" & ultimaFila).Value
    
    Dim numFilas As Long
    numFilas = UBound(arrBT, 1)
    
    Dim punteros() As Long: ReDim punteros(1 To numFilas)
    Dim sortKeys() As Double: ReDim sortKeys(1 To numFilas)
    
    Dim i As Long, valBT As String
    esSimulacion = False
    
    ' 1. Detección de Simulación y Asignación de Gravedad Absoluta
    For i = 1 To numFilas
        punteros(i) = i
        valBT = Trim(CStr(arrBT(i, 1) & ""))
        
        If valBT <> "" And IsNumeric(valBT) Then
            esSimulacion = True
            sortKeys(i) = val(Replace(valBT, ",", "."))
        Else
            ' OJO AQUÍ: La gravedad natural ya no es 1,2,3...
            ' Es su fila física real en Excel (i + 4) para que el decimal del operario encaje.
            sortKeys(i) = i + 4
        End If
    Next i
    
    ' 2. Ordenamiento del Vector (Bubble Sort en RAM)
    If esSimulacion Then
        Dim j As Long, tempP As Long, tempK As Double
        For i = 1 To numFilas - 1
            For j = i + 1 To numFilas
                If sortKeys(j) < sortKeys(i) Then
                    tempK = sortKeys(i): sortKeys(i) = sortKeys(j): sortKeys(j) = tempK
                    tempP = punteros(i): punteros(i) = punteros(j): punteros(j) = tempP
                End If
            Next j
        Next i
    End If
    
    ObtenerMapaPunteros = punteros
End Function





' ==============================================================================
' MOTOR DE INVENTARIO Y WORK IN PROGRESS (WIP) - METROS PENDIENTES V1.2
' Origen: Columnas C, V, AY, BE
' Destino: Columna BS (Metros Pendientes)
' Lógica: Escáner InStr, Mantisa Flotante, Ventanas de Tolerancia (5m / 10m) y Alarma > 58m
' ==============================================================================
Sub CalcularMetrosPendientes(wsProd As Worksheet, ultimaFila As Long)
    If ultimaFila < 5 Then Exit Sub
    
    ' 1. EXTRACCIÓN MASIVA EN MEMORIA RAM (Matriz Unificada)
    Dim datosWIP As Variant
    datosWIP = wsProd.Range("C5:BE" & ultimaFila).Value
    
    Dim numFilas As Long
    numFilas = UBound(datosWIP, 1)
    
    Dim arraySalida() As Variant
    ReDim arraySalida(1 To numFilas, 1 To 1)
    
    Dim i As Long, filaReal As Long
    Dim valC As Double, valAY As Double, valBE As Double
    Dim valV As String
    Dim esFinalizacion As Boolean
    Dim anclaBase As Double, longitudConsumida As Double
    Dim metrosPendientes As Double
    Dim fraccionCola As Double
    Dim ventanaTolerancia As Double
    
    ' Buffer de memoria para el marcado de alarmas gráficas
    Dim rngRojoBS As Range
    Set rngRojoBS = Nothing
    
    ' 2. BARRIDO LÓGICO DE LA MÁQUINA DE ESTADOS INDUSTRIAL
    For i = 1 To numFilas
        filaReal = i + 4
        
        ' Lectura blindada contra Nulls de Power Query
        valAY = SafeDblWIP(datosWIP(i, 49)) ' Col AY (Largo LineaA)
        valBE = SafeDblWIP(datosWIP(i, 55)) ' Col BE (Largo Laminado)
        
        ' Condición de Ignición: Si no hay consumo en ningún ERP, la celda queda limpia
        If valAY = 0 And valBE = 0 Then
            arraySalida(i, 1) = ""
        Else
            ' =========================================================================
            ' NUEVA GOBERNANZA: Laminado prevalece sobre LineaA/LineaB en caso de coexistencia
            ' Evita inventarios fantasmas por saneamientos previos de derrames
            ' =========================================================================
            If valBE > 0 Then
                longitudConsumida = valBE
            Else
                longitudConsumida = valAY
            End If
            
            ' AFINAMIENTO 1: Escáner de Patrones Subcadena (InStr) para cadenas combinadas
            valV = UCase(Trim(CStr(datosWIP(i, 20) & ""))) ' Col V (Eventos)
            esFinalizacion = (InStr(valV, "FIN CONV.") > 0) Or _
                             (InStr(valV, "FIN VISCO") > 0) Or _
                             (InStr(valV, "FIN DIA") > 0) Or _
                             (InStr(valV, "PARADA") > 0)
            
            ' AFINAMIENTO 2: Cálculo Matemático del Ancla y Ventanas de Tolerancia
            If esFinalizacion Then
                valC = SafeDblWIP(datosWIP(i, 1)) ' Col C (Total Bloques)
                
                ' Extraemos la mantisa redondeando a 4 decimales para blindar la precisión de la CPU
                fraccionCola = Round(valC - Int(valC), 4)
                
                If fraccionCola > 0.0001 Then
                    anclaBase = fraccionCola * 55.5
                Else
                    anclaBase = 55.5 ' Seguro contra colas que miden bloques enteros
                End If
                
                ' Asignación dinámica de la ventana de tolerancia según el tipo de cola
                If fraccionCola <= 0.2001 Then
                    ventanaTolerancia = 5#  ' Cola estándar de todos los días (aprox 11.1 metros)
                Else
                    ventanaTolerancia = 10# ' Cola larga por incidencias o paradas forzadas
                End If
                
                ' Evaluación de la vecindad matemática para absorción de mermas
                If Abs(anclaBase - longitudConsumida) <= ventanaTolerancia Then
                    metrosPendientes = 0
                Else
                    metrosPendientes = anclaBase - longitudConsumida
                End If
            Else
                ' Bloque Estándar No Sujeto a Finalización
                anclaBase = 55.5
                
                ' Heurística de Consumo Normal (Límite de chatarra virtual)
                If longitudConsumida >= 43# Then
                    metrosPendientes = 0
                Else
                    metrosPendientes = anclaBase - longitudConsumida
                End If
            End If
            
            ' Seguro contra Saldos Negativos (Truncamiento a cero instantáneo)
            If metrosPendientes < 0 Then metrosPendientes = 0
            
            arraySalida(i, 1) = metrosPendientes
            
            ' ==============================================================
            ' ALARMA DE GOBERNANZA: IMPOSIBILIDAD FÍSICA (> 58m en Racks)
            ' ==============================================================
            If longitudConsumida > 58# Then
                If rngRojoBS Is Nothing Then
                    Set rngRojoBS = wsProd.Range("BS" & filaReal)
                Else
                    Set rngRojoBS = Union(rngRojoBS, wsProd.Range("BS" & filaReal))
                End If
            End If
            
        End If
    Next i
    
    ' 3. INYECCIÓN SÍNCRONA AL LIENZO EXCEL
    Application.ScreenUpdating = False
    
    ' Limpieza preventiva de estilos
    With wsProd.Range("BS5:BS" & ultimaFila).Font
        .ColorIndex = xlAutomatic
        .Bold = False
    End With
    
    ' Volcado masivo del vector calculado
    With wsProd.Range("BS5").Resize(numFilas, 1)
        .Value = arraySalida
        .NumberFormat = "0.000"
    End With
    
    ' Disparo quirúrgico del formato condicional de error humano
    If Not rngRojoBS Is Nothing Then
        With rngRojoBS.Font
            .Color = vbRed
            .Bold = True
        End With
    End If
    
    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' Función Auxiliar Blindada Local (Garantiza estabilidad ante comas regionales)
' ==============================================================================
Private Function SafeDblWIP(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        SafeDblWIP = val(Replace(CStr(v), ",", "."))
    Else
        SafeDblWIP = 0
    End If
End Function

' ==============================================================================
' MÓDULO DE INTEGRACIÓN ERP (SECCIÓN LINEA_LAMINADO_C) - EMBUDO VOLUMÉTRICO V7.5
' Novedades:
' - Caso A: Cruce largoLoop <= 37m vs L_Disp (AE - AY) para rescatar errores de tecleo
' - Caso Mixto: Descuento de tramo LineaA (AY >= 5m) cuando en Laminado dejan 54m por rutina
' - Caso B: Detección de bloque a medias / rollo suelto sensible a Viscoelástica
' - Caso C: Doble verificación BJ > BI -> BH con tolerancia de elongación del 3%
' ==============================================================================
Sub IntegrarDatosERPLaminado(wsDestino As Worksheet, filaInicio As Long, filaFinalDestino As Long)
    If filaFinalDestino < filaInicio Then Exit Sub
    
    Dim wsLaminado As Worksheet
    On Error Resume Next
    Set wsLaminado = ThisWorkbook.Sheets("ERP_LAMINADO")
    On Error GoTo 0
    If wsLaminado Is Nothing Then Exit Sub
    
    Dim ultFilaLaminado As Long: ultFilaLaminado = wsLaminado.Cells(wsLaminado.Rows.count, 1).End(xlUp).Row
    If ultFilaLaminado < 2 Then Exit Sub
    
    Dim datosLaminado As Variant: datosLaminado = wsLaminado.Range("A2:N" & ultFilaLaminado).Value
    Dim dictLaminado As Object: Set dictLaminado = CreateObject("Scripting.Dictionary")
    dictLaminado.CompareMode = vbTextCompare
    
    Dim i As Long, clave As String, nFab As String, blq As String
    Dim vLargoLamina As Double, vAnchoLamina As Double, vAltoLamina As Double
    Dim vLargoBloque As Double, vAltoBloque As Double, vVf As Double
    Dim esCorrupto As Boolean, fecActual As String
    
    ' FASE 1A: Carga del Diccionario ERP_LAMINADO
    For i = 1 To UBound(datosLaminado)
        nFab = Trim(CStr(datosLaminado(i, 2) & ""))
        blq = Trim(CStr(datosLaminado(i, 3) & ""))
        
        If nFab <> "" And blq <> "" Then
            clave = nFab & "-" & blq
            fecActual = Trim(CStr(datosLaminado(i, 1) & ""))
            vLargoLamina = SafeDbl(datosLaminado(i, 7))
            vAnchoLamina = SafeDbl(datosLaminado(i, 8))
            vAltoLamina = SafeDbl(datosLaminado(i, 9))
            vVf = SafeDbl(datosLaminado(i, 12))
            vLargoBloque = SafeDbl(datosLaminado(i, 13))
            vAltoBloque = SafeDbl(datosLaminado(i, 14))
            
            'Detectar altura tecleada erróneamente
            Dim esAltoEscalaLila As Boolean: esAltoEscalaLila = False
            If vAltoBloque > 10# Then
                  vAltoBloque = vAltoBloque / 100#
                  esAltoEscalaLila = True
            End If
            
            esCorrupto = (vAltoLamina >= 0.5)
            
            If esCorrupto Then
                If i > 1 Then vAltoLamina = SafeDbl(datosLaminado(i - 1, 9))
                vVf = vLargoLamina * vAnchoLamina * vAltoLamina
            End If
            
            If Not dictLaminado.Exists(clave) Then
                dictLaminado.Add clave, Array(vVf, vLargoBloque, vAnchoLamina, 1, vAltoBloque, esCorrupto, "LINEA_LAMINADO_C", fecActual, fecActual, esAltoEscalaLila)
            Else
                Dim arrTemp As Variant: arrTemp = dictLaminado(clave)
                arrTemp(0) = arrTemp(0) + vVf
                If vLargoBloque > 0 Then arrTemp(1) = vLargoBloque
                arrTemp(3) = arrTemp(3) + 1
                If vAltoBloque > 0 Then arrTemp(4) = vAltoBloque
                If esCorrupto Then arrTemp(5) = True
                If esAltoEscalaLila Then arrTemp(9) = True
                
                If arrTemp(8) <> fecActual Then
                    arrTemp(6) = arrTemp(6) & " / LINEA_LAMINADO_C"
                    arrTemp(7) = arrTemp(7) & " / " & fecActual
                    arrTemp(8) = fecActual
                End If
                dictLaminado(clave) = arrTemp
            End If
        End If
    Next i
    
    ' FASE 1B: Pre-Cálculo de Altura Bruta Promedio (Vecinos)
    ' Ampliado hasta AZ (col 52 -> índice 51 desde B) para leer AE (30) y AY (50)
    Dim numFilas As Long: numFilas = filaFinalDestino - filaInicio + 1
    Dim datosProd As Variant: datosProd = wsDestino.Range("B" & filaInicio & ":AZ" & filaFinalDestino).Value
    
    Dim dictVecinosLaminado As Object: Set dictVecinosLaminado = CreateObject("Scripting.Dictionary")
    dictVecinosLaminado.CompareMode = vbTextCompare
    
    Dim j As Long, filaReal As Long
    For j = 1 To numFilas
        filaReal = filaInicio + j - 1
        Dim vH1 As Double: vH1 = SafeDbl(wsDestino.Cells(filaReal, "AQ").Value)
        Dim vH2 As Double: vH2 = SafeDbl(wsDestino.Cells(filaReal, "AR").Value)
        Dim vH3 As Double: vH3 = SafeDbl(wsDestino.Cells(filaReal, "AS").Value)
        
        Dim vHMax As Double: vHMax = vH1
        If vH2 > vHMax Then vHMax = vH2
        If vH3 > vHMax Then vHMax = vH3
        If vHMax >= 0.85 Then
            If vH1 < (vHMax * 0.45) Then vH1 = 0
            If vH2 < (vHMax * 0.45) Then vH2 = 0
            If vH3 < (vHMax * 0.45) Then vH3 = 0
        End If
        
        Dim smH As Double: smH = 0
        Dim cntH As Integer: cntH = 0
        If vH1 > 0 Then: smH = smH + vH1: cntH = cntH + 1
        If vH2 > 0 Then: smH = smH + vH2: cntH = cntH + 1
        If vH3 > 0 Then: smH = smH + vH3: cntH = cntH + 1
        
        If cntH > 0 Then
            Dim avgH As Double: avgH = smH / cntH
            Dim kD As String: kD = Trim(CStr(datosProd(j, 4) & "")) & "|" & Trim(CStr(datosProd(j, 6) & "")) ' Dens|Ancho
            If kD <> "|" Then
                If Not dictVecinosLaminado.Exists(kD) Then
                    dictVecinosLaminado.Add kD, Array(avgH, 1)
                Else
                    Dim tmpV As Variant: tmpV = dictVecinosLaminado(kD)
                    tmpV(0) = tmpV(0) + avgH: tmpV(1) = tmpV(1) + 1
                    dictVecinosLaminado(kD) = tmpV
                End If
            End If
        End If
    Next j
    
    Dim kVec As Variant
    For Each kVec In dictVecinosLaminado.keys
        Dim arV As Variant: arV = dictVecinosLaminado(kVec)
        dictVecinosLaminado(kVec) = arV(0) / arV(1)
    Next kVec
    
    ' FASE 2: PROCESAMIENTO DEL EMBUDO Y CÁLCULO DE KPIs
    Dim resultados() As Variant: ReDim resultados(1 To numFilas, 1 To 9)
    Dim datosHistorial As Variant: datosHistorial = wsDestino.Range("BM" & filaInicio & ":BN" & filaFinalDestino).Value
    
    Dim rngRojo As Range, rngAzul As Range, rngMagenta As Range, rngRojoLargoBE As Range, rngAzulBruto As Range
    Dim rngNaranjaLargoBE As Range, rngNaranjaBK As Range, rngLilaBG As Range
    Set rngRojo = Nothing: Set rngAzul = Nothing: Set rngMagenta = Nothing: Set rngRojoLargoBE = Nothing: Set rngAzulBruto = Nothing
    Set rngNaranjaLargoBE = Nothing: Set rngNaranjaBK = Nothing: Set rngLilaBG = Nothing
    
    Dim dArray As Variant, anchoLaminado As Double, largoLoop As Double, altoERP As Double
    Dim vfTotal As Double, volERP As Double, volBrutoBH As Double, altoConsumido As Double
    Dim sumaH As Double, contadorH As Integer, altoBrutoPromedio As Double
    
    For j = 1 To numFilas
        filaReal = filaInicio + j - 1
        nFab = Trim(CStr(datosProd(j, 1) & ""))
        blq = Trim(CStr(datosProd(j, 3) & ""))
        
        If nFab <> "" And blq <> "" Then
            clave = nFab & "-" & blq
            If dictLaminado.Exists(clave) Then
                dArray = dictLaminado(clave)
                vfTotal = dArray(0)
                largoLoop = dArray(1)
                anchoLaminado = dArray(2)
                altoERP = dArray(4)
                
                Dim strDensFila As String: strDensFila = Trim(CStr(datosProd(j, 4) & ""))   ' Col E (Densidad)
                Dim strEvFila As String: strEvFila = UCase(Trim(CStr(datosProd(j, 21) & ""))) ' Col V (Eventos)
                Dim isViscoLaminado As Boolean
                isViscoLaminado = EsViscoelasticaPorDensidad(strDensFila) Or (InStr(strEvFila, "VISCO") > 0)
                
                Dim valAE_N As Double: valAE_N = SumarDerramesLaminadoLocal(CStr(datosProd(j, 30) & "")) ' Col AE
                If valAE_N <= 0 Then valAE_N = 55.5
                Dim valAY_N As Double: valAY_N = SafeDbl(datosProd(j, 50))                            ' Col AY
                Dim L_Disp As Double: L_Disp = valAE_N - valAY_N
                If L_Disp < 0 Then L_Disp = 0
                
                resultados(j, 1) = anchoLaminado
                
                Dim valH1 As Double: valH1 = SafeDbl(wsDestino.Cells(filaReal, "AQ").Value)
                Dim valH2 As Double: valH2 = SafeDbl(wsDestino.Cells(filaReal, "AR").Value)
                Dim valH3 As Double: valH3 = SafeDbl(wsDestino.Cells(filaReal, "AS").Value)
                
                Dim valHMax As Double: valHMax = valH1
                If valH2 > valHMax Then valHMax = valH2
                If valH3 > valHMax Then valHMax = valH3
                If valHMax >= 0.85 Then
                    If valH1 < (valHMax * 0.45) Then valH1 = 0
                    If valH2 < (valHMax * 0.45) Then valH2 = 0
                    If valH3 < (valHMax * 0.45) Then valH3 = 0
                End If
                
                sumaH = 0: contadorH = 0
                If valH1 > 0 Then: sumaH = sumaH + valH1: contadorH = contadorH + 1
                If valH2 > 0 Then: sumaH = sumaH + valH2: contadorH = contadorH + 1
                If valH3 > 0 Then: sumaH = sumaH + valH3: contadorH = contadorH + 1
                
                If contadorH > 0 Then
                    altoBrutoPromedio = sumaH / contadorH
                    resultados(j, 3) = altoBrutoPromedio
                Else
                    Dim kBusca As String: kBusca = strDensFila & "|" & Trim(CStr(datosProd(j, 6) & ""))
                    If dictVecinosLaminado.Exists(kBusca) Then
                        altoBrutoPromedio = dictVecinosLaminado(kBusca)
                        resultados(j, 3) = altoBrutoPromedio
                        If rngAzulBruto Is Nothing Then Set rngAzulBruto = wsDestino.Range("BF" & filaReal) Else Set rngAzulBruto = Union(rngAzulBruto, wsDestino.Range("BF" & filaReal))
                    Else
                        altoBrutoPromedio = 0
                        resultados(j, 3) = ""
                    End If
                End If
                
                resultados(j, 4) = altoERP
                If CBool(dArray(9)) = True Then
                    If rngLilaBG Is Nothing Then Set rngLilaBG = wsDestino.Range("BG" & filaReal) Else Set rngLilaBG = Union(rngLilaBG, wsDestino.Range("BG" & filaReal))
                End If
                
                
                Dim largoImputado As Double: largoImputado = largoLoop
                Dim altoConsumidoTeorico As Double
                If anchoLaminado > 0 And largoLoop > 0 Then altoConsumidoTeorico = vfTotal / (anchoLaminado * largoLoop) Else altoConsumidoTeorico = 0
                
                ' --- CASO A: Largo tecleado de menos en LINEA_LAMINADO_C (largoLoop <= 37m) vs L_Disp (AE - AY) ---
                Dim excesoAlturaTeo As Boolean
                excesoAlturaTeo = (altoConsumidoTeorico > 1.6) Or (altoERP > 0 And altoConsumidoTeorico > (altoERP * 1.15))
                
                If excesoAlturaTeo And largoLoop <= 37# Then
                    If L_Disp > (largoLoop + 5#) Then
                        ' AE confirma que el bloque era largo -> Rescatamos el largo real y pintamos BE en Rojo
                        If valAY_N = 0 And valAE_N >= 54# Then
                            largoImputado = 54#
                        ElseIf valAE_N >= 54# Then
                            largoImputado = 54# - valAY_N
                        Else
                            largoImputado = L_Disp
                        End If
                        If rngRojoLargoBE Is Nothing Then Set rngRojoLargoBE = wsDestino.Cells(filaReal, "BE") Else Set rngRojoLargoBE = Union(rngRojoLargoBE, wsDestino.Cells(filaReal, "BE"))
                    End If
                ' --- CASO MIXTO MITAD LINEA_CORTE_A / MITAD LINEA_LAMINADO_C: Operario deja 54m por rutina cuando AY >= 5m ---
                ElseIf valAY_N >= 5# And (valAY_N + largoLoop) > (valAE_N + 2#) Then
                    Dim lRestanteLaminado As Double
                    If valAE_N >= 54# Then lRestanteLaminado = 54# - valAY_N Else lRestanteLaminado = valAE_N - valAY_N
                    If lRestanteLaminado > 0 Then
                        Dim hConsConResto As Double
                        If anchoLaminado > 0 Then hConsConResto = vfTotal / (anchoLaminado * lRestanteLaminado) Else hConsConResto = 0
                        ' Solo ajustamos si la lámina cabe físicamente en el tramo restante (evita tocar rollos cruzados del Caso B)
                        If altoERP <= 0 Or hConsConResto <= (altoERP * 1.15) Then
                            largoImputado = lRestanteLaminado
                            If rngNaranjaLargoBE Is Nothing Then Set rngNaranjaLargoBE = wsDestino.Cells(filaReal, "BE") Else Set rngNaranjaLargoBE = Union(rngNaranjaLargoBE, wsDestino.Cells(filaReal, "BE"))
                        End If
                    End If
                End If
                
                resultados(j, 2) = largoLoop ' Muestra el dato original (ej. 35) para telemetría visual
                
                If altoBrutoPromedio > 0 And largoImputado > 0 And anchoLaminado > 0 Then
                    volBrutoBH = anchoLaminado * largoImputado * altoBrutoPromedio
                    resultados(j, 5) = volBrutoBH
                Else
                    volBrutoBH = 0
                    resultados(j, 5) = ""
                End If
                
                volERP = anchoLaminado * largoImputado * altoERP
                resultados(j, 6) = volERP
                resultados(j, 7) = vfTotal
                
                If anchoLaminado > 0 And largoImputado > 0 Then
                    altoConsumido = vfTotal / (anchoLaminado * largoImputado)
                    resultados(j, 8) = altoConsumido
                Else
                    altoConsumido = 0: resultados(j, 8) = 0
                End If
                
                If altoERP > 0 Then resultados(j, 9) = altoERP - altoConsumido Else resultados(j, 9) = ""
                
                ' Historial
                Dim maqExistente As String: maqExistente = Trim(CStr(datosHistorial(j, 1)))
                Dim fecExistente As String: fecExistente = Trim(CStr(datosHistorial(j, 2)))
                If maqExistente <> "" Then
                    If InStr(1, maqExistente, dArray(6)) = 0 Then datosHistorial(j, 1) = maqExistente & " / " & dArray(6)
                Else
                    datosHistorial(j, 1) = dArray(6)
                End If
                
                If fecExistente <> "" Then
                    If InStr(1, fecExistente, dArray(7)) = 0 Then datosHistorial(j, 2) = fecExistente & " / " & dArray(7)
                Else
                    datosHistorial(j, 2) = dArray(7)
                End If
                
                ' --- CASO B: Alerta Naranja en BK para bloque a medias o rollo suelto (Sensible a Viscoelástica) ---
                Dim ratioMinConsumo As Double: ratioMinConsumo = IIf(isViscoLaminado, 0.4, 0.5)
                Dim esConsumoBajo As Boolean: esConsumoBajo = False
                If altoConsumido > 0 Then
                    If altoERP > 0 Then
                        If altoConsumido < (altoERP * ratioMinConsumo) Then esConsumoBajo = True
                    ElseIf altoConsumido < 0.09 Then
                        esConsumoBajo = True
                    End If
                End If
                
                If dArray(5) = True Then
                    If rngMagenta Is Nothing Then Set rngMagenta = wsDestino.Range("BK" & filaReal) Else Set rngMagenta = Union(rngMagenta, wsDestino.Range("BK" & filaReal))
                ElseIf esConsumoBajo Then
                    If rngNaranjaBK Is Nothing Then Set rngNaranjaBK = wsDestino.Range("BK" & filaReal) Else Set rngNaranjaBK = Union(rngNaranjaBK, wsDestino.Range("BK" & filaReal))
                End If
                
                ' --- CASO C: Doble Verificación BJ > BI -> BH con Tolerancia del 3% ---
                If volERP > 0 Then
                    Dim superaBI As Boolean: superaBI = (vfTotal > (volERP * 1.03))
                    Dim superaBH As Boolean
                    If volBrutoBH > 0 Then superaBH = (vfTotal > (volBrutoBH * 1.03)) Else superaBH = True
                    
                    If superaBI And superaBH Then
                        If rngRojo Is Nothing Then Set rngRojo = wsDestino.Range("BJ" & filaReal) Else Set rngRojo = Union(rngRojo, wsDestino.Range("BJ" & filaReal))
                    End If
                Else
                    If vfTotal > 0 Then
                        If rngAzul Is Nothing Then Set rngAzul = wsDestino.Range("BJ" & filaReal) Else Set rngAzul = Union(rngAzul, wsDestino.Range("BJ" & filaReal))
                    End If
                End If
                
            Else
                Dim k As Integer: For k = 1 To 9: resultados(j, k) = "": Next k
            End If
        Else
            For k = 1 To 9: resultados(j, k) = "": Next k
        End If
    Next j
    
    ' FASE 3: INYECCIÓN MASIVA
    Application.ScreenUpdating = False
    
    With wsDestino.Range("BD" & filaInicio & ":BL" & filaFinalDestino)
        .Font.ColorIndex = xlAutomatic
        .Font.Bold = False
        .Font.Italic = False
    End With
    
    wsDestino.Range("BD" & filaInicio).Resize(numFilas, 9).Value = resultados
    wsDestino.Range("BD" & filaInicio & ":BL" & filaFinalDestino).NumberFormat = "0.000"
    
    wsDestino.Range("BN" & filaInicio & ":BN" & filaFinalDestino).NumberFormat = "@"
    wsDestino.Range("BM" & filaInicio).Resize(numFilas, 2).Value = datosHistorial
    
    If Not rngRojoLargoBE Is Nothing Then
        rngRojoLargoBE.Font.Color = vbRed
        rngRojoLargoBE.Font.Bold = True
    End If
    If Not rngNaranjaLargoBE Is Nothing Then
        rngNaranjaLargoBE.Font.Color = RGB(255, 140, 0)
        rngNaranjaLargoBE.Font.Bold = True
    End If
    If Not rngNaranjaBK Is Nothing Then
        rngNaranjaBK.Font.Color = RGB(255, 140, 0)
        rngNaranjaBK.Font.Bold = True
    End If
    If Not rngMagenta Is Nothing Then
        rngMagenta.Font.Color = RGB(255, 102, 255)
        rngMagenta.Font.Bold = True
    End If
    If Not rngAzul Is Nothing Then
        rngAzul.Font.Color = vbBlue
        rngAzul.Font.Bold = True
    End If
    If Not rngRojo Is Nothing Then
        rngRojo.Font.Color = vbRed
        rngRojo.Font.Bold = True
    End If
    
    If Not rngAzulBruto Is Nothing Then
        With rngAzulBruto.Font
            .Color = vbBlue
            .Italic = True
        End With
    End If
    
    If Not rngLilaBG Is Nothing Then
        With rngLilaBG.Font
            .Color = RGB(153, 50, 204)
            .Bold = True
        End With
    End If
    
    Application.ScreenUpdating = True
End Sub

Private Function SumarDerramesLaminadoLocal(ByVal strVal As String) As Double
    Dim s As Double: s = 0
    Dim arr() As String, idx As Integer
    If Trim(strVal) <> "" And Trim(strVal) <> "0" Then
        arr = Split(strVal, "/")
        For idx = LBound(arr) To UBound(arr)
            If IsNumeric(arr(idx)) Then s = s + val(Replace(CStr(arr(idx)), ",", "."))
        Next idx
    End If
    SumarDerramesLaminadoLocal = s
End Function





' ==============================================================================
' MOTOR DE DERRAME Y MÁQUINA DE ESTADOS (MASTER V3.0 - SANDWICH FIX)
' Origen: Columnas B, C, D, V | Sensores: AY, BE | Secuencia: BT (Mapeada)
' Destino: Columna AE (Metros Asignados / Derrames)
' Arquitectura: Memoria Caché de Reservas para DNIs Intercalados + Telemetría
' ==============================================================================
Sub TestMaquinaEstadosDerrame(wsProd As Worksheet, ultimaFila As Long)
    If ultimaFila < 5 Then Exit Sub
   
    Dim esSimulacion As Boolean
    Dim mapa() As Long
    mapa = ObtenerMapaPunteros(wsProd, ultimaFila, esSimulacion)
   
    ' 1. EXTRACCIÓN MASIVA EN MEMORIA RAM
    Dim datos As Variant
    datos = wsProd.Range("B5:BE" & ultimaFila).Value
   
    Dim numFilas As Long
    numFilas = UBound(datos, 1)
   
    Dim arraySalida() As Variant
    ReDim arraySalida(1 To numFilas, 1 To 1)
   
    ' ==========================================================================
    ' FASE PREVIA: MAPEO DEL FINAL ABSOLUTO DE CADA DNI
    ' Identifica cuál es la verdadera última aparición de un DNI en la planta
    ' ==========================================================================
    Dim dictUltimoK As Object
    Set dictUltimoK = CreateObject("Scripting.Dictionary")
    Dim nFabTemp As String
    Dim kTemp As Long
    For kTemp = 1 To numFilas
        nFabTemp = Trim(CStr(datos(mapa(kTemp), 1) & ""))
        If nFabTemp <> "" Then dictUltimoK(nFabTemp) = kTemp
    Next kTemp

    ' ==========================================================================
    ' LAS 4 CÁMARAS DE LA MÁQUINA DE ESTADOS
    ' ==========================================================================
    Dim dictReservas As Object
    Set dictReservas = CreateObject("Scripting.Dictionary")
   
    Dim reservaActual As Double: reservaActual = 0#
    Dim debitoPendiente As Double: debitoPendiente = 0#
    Dim creditoHuerfano As Double: creditoHuerfano = 0#
    Dim excedenteHeredado As Double: excedenteHeredado = 0#
   
    Dim ultimoNFab As String: ultimoNFab = ""
    Dim picoConsumidoDNI As Boolean: picoConsumidoDNI = False
    Dim esParadaForzada As Boolean
    Dim pico As Double
   
    Dim i As Long, k As Long, sigIndex As Long
    Dim nFab As String, evento As String
    Dim totBloques As Double, bloqueIdx As Integer, valAY As Double
    Dim esFinalizacion As Boolean, esUltimaFilaDNI As Boolean
    Dim demanda As Double, faltante As Double
    Dim m1 As Double, m2 As Double
    Dim sigLleno As Boolean, rechazarHuerfano As Boolean
   
    Dim fraccionTeorica As Double, fraccionTeorica_sig As Double
    Dim matchFraccionAY As Boolean, matchFullAY As Boolean, deferirAsignacion As Boolean
   
    ' 2. BARRIDO LÓGICO DE LA MÁQUINA DE ESTADOS
    For k = 1 To numFilas
        i = mapa(k)
       
        nFab = Trim(CStr(datos(i, 1) & "")) ' Col B
       
        If nFab <> "" Then
            totBloques = SafeDblAE(datos(i, 2))       ' Col C
            bloqueIdx = CInt(SafeDblAE(datos(i, 3)))  ' Col D
            evento = UCase(Trim(CStr(datos(i, 21) & ""))) ' Col V
            valAY = SafeDblAE(datos(i, 50))            ' Col AY
           
            ' Detección del verdadero final absoluto del DNI (Ignora interrupciones por Sándwich)
            esUltimaFilaDNI = (k = dictUltimoK(nFab))
           
            ' A. INICIALIZACIÓN DE ORDEN Y DEUDA CON MEMORIA RAM
            If nFab <> ultimoNFab Then
                ultimoNFab = nFab
               
                If Not dictReservas.Exists(nFab) Then
                    ' PRIMERA VEZ ABSOLUTA QUE VEMOS EL DNI
                    reservaActual = Round(totBloques - debitoPendiente, 4)
                    picoConsumidoDNI = False
                Else
                    ' RETOMAMOS UN DNI INTERRUMPIDO
                    Dim estadoPrevio As Variant
                    estadoPrevio = dictReservas(nFab)
                    reservaActual = estadoPrevio(0)
                    picoConsumidoDNI = estadoPrevio(1)
                   
                    ' Si el intruso dejó deuda, el bloque retomado debe pagarla
                    reservaActual = Round(reservaActual - debitoPendiente, 4)
                End If
               
                If reservaActual <= -0.0001 Then
                    debitoPendiente = Abs(reservaActual)
                    reservaActual = 0#
                Else
                    debitoPendiente = 0#
                End If
            End If
           
            ' Escáner de Eventos Críticos
            esParadaForzada = (InStr(evento, "PARADA") > 0)
            esFinalizacion = (InStr(evento, "FIN CONV.") > 0) Or _
                             (InStr(evento, "FIN VISCO") > 0) Or _
                             (InStr(evento, "FIN DIA") > 0)
                             
            ' =================================================================
            ' 1. ANÁLISIS DE FÍSICA TOPOLÓGICA
            ' =================================================================
            If bloqueIdx <= Int(totBloques) Then
                fraccionTeorica = 1#
            Else
                fraccionTeorica = Round(totBloques - Fix(totBloques), 4)
            End If
           
            matchFraccionAY = False
            If valAY > 0 And fraccionTeorica > 0 And fraccionTeorica < 1# Then
                If Abs(valAY - (fraccionTeorica * 55.5)) <= 10# Then matchFraccionAY = True
            End If
           
            matchFullAY = False
            If valAY > 0 Then
                If Abs(valAY - 55.5) <= 13# Then matchFullAY = True
            End If
           
            fraccionTeorica_sig = 1#
            If k < numFilas And Not esUltimaFilaDNI Then
                Dim totBloques_sig As Double: totBloques_sig = SafeDblAE(datos(mapa(k + 1), 2))
                Dim bloqueIdx_sig As Integer: bloqueIdx_sig = CInt(SafeDblAE(datos(mapa(k + 1), 3)))
                If bloqueIdx_sig > Int(totBloques_sig) Then
                    fraccionTeorica_sig = Round(totBloques_sig - Fix(totBloques_sig), 4)
                End If
            End If
           
            deferirAsignacion = False
            If valAY = 0 And k < numFilas And Not esUltimaFilaDNI Then
                Dim valAY_sig As Double: valAY_sig = SafeDblAE(datos(mapa(k + 1), 50))
                If Abs(valAY_sig - 55.5) <= 13# And reservaActual >= 0.95 Then
                    If Not (fraccionTeorica = 1# And fraccionTeorica_sig = 1#) Then
                        deferirAsignacion = True
                    End If
                End If
            End If
           
            ' =================================================================
            ' 2. BYPASS FANTASMA
            ' =================================================================
            If reservaActual <= 0.0001 And creditoHuerfano <= 0.0001 And excedenteHeredado <= 0.0001 Then
                If esFinalizacion Or esParadaForzada Then
                    If valAY > 0 Then
                        arraySalida(i, 1) = FormatearMetros(valAY)
                    Else
                        arraySalida(i, 1) = FormatearMetros(fraccionTeorica * 55.5)
                    End If
                    If esFinalizacion Then
                        debitoPendiente = 0#: creditoHuerfano = 0#: excedenteHeredado = 0#
                    End If
                Else
                    arraySalida(i, 1) = ""
                End If
            Else
                ' =============================================================
                ' 3. LÓGICA ACTIVA
                ' =============================================================
                If esParadaForzada Then
                    pico = Round(totBloques - Fix(totBloques), 4)
                    If pico > 0 And Not picoConsumidoDNI Then
                        demanda = pico
                        picoConsumidoDNI = True
                    Else
                        demanda = 1#
                    End If
                   
                    If reservaActual >= demanda Then
                        arraySalida(i, 1) = FormatearMetros(demanda * 55.5)
                        reservaActual = Round(reservaActual - demanda, 4)
                    Else
                        If reservaActual > 0.0001 Then
                            arraySalida(i, 1) = FormatearMetros(reservaActual * 55.5)
                        Else
                            arraySalida(i, 1) = FormatearMetros(demanda * 55.5)
                        End If
                        reservaActual = 0#
                    End If
                   
                ElseIf esFinalizacion Then
                    If creditoHuerfano > 0.0001 Then
                        arraySalida(i, 1) = FormatearMetros(creditoHuerfano * 55.5)
                    ElseIf excedenteHeredado > 0.0001 Then
                        m1 = excedenteHeredado * 55.5
                        m2 = reservaActual * 55.5
                        If m2 > 0.0001 Then
                            arraySalida(i, 1) = FormatearMetros(m1) & " / " & FormatearMetros(m2)
                        Else
                            arraySalida(i, 1) = FormatearMetros(m1)
                        End If
                    Else
                        If reservaActual > 0.0001 Then
                            arraySalida(i, 1) = FormatearMetros(reservaActual * 55.5)
                        Else
                            arraySalida(i, 1) = FormatearMetros(55.5)
                        End If
                    End If
                   
                    reservaActual = 0#: debitoPendiente = 0#
                    creditoHuerfano = 0#: excedenteHeredado = 0#
                    picoConsumidoDNI = False
                   
                Else
                    If creditoHuerfano > 0.0001 Then
                        demanda = creditoHuerfano
                        arraySalida(i, 1) = FormatearMetros(demanda * 55.5)
                        reservaActual = Round(reservaActual - demanda, 4)
                        creditoHuerfano = 0#
                        If reservaActual < -0.0001 Then
                            debitoPendiente = Abs(reservaActual)
                            reservaActual = 0#
                        End If
                    ElseIf excedenteHeredado > 0.0001 Then
                        demanda = 1#
                        m1 = excedenteHeredado * 55.5
                        faltante = Round(demanda - excedenteHeredado, 4)
                        reservaActual = Round(reservaActual - faltante, 4)
                        excedenteHeredado = 0#
                       
                        If faltante > 0.0001 Then
                            m2 = faltante * 55.5
                            arraySalida(i, 1) = FormatearMetros(m1) & " / " & FormatearMetros(m2)
                        Else
                            arraySalida(i, 1) = FormatearMetros(m1)
                        End If
                       
                        If reservaActual < -0.0001 Then
                            debitoPendiente = Abs(reservaActual)
                            reservaActual = 0#
                        End If
                    Else
                        If deferirAsignacion Then
                            arraySalida(i, 1) = ""
                        Else
                            demanda = 1#
                            If matchFraccionAY Then demanda = fraccionTeorica
                           
                            If reservaActual >= demanda Then
                                arraySalida(i, 1) = FormatearMetros(demanda * 55.5)
                                reservaActual = Round(reservaActual - demanda, 4)
                            Else
                                m1 = reservaActual * 55.5
                                faltante = Round(demanda - reservaActual, 4)
                                m2 = faltante * 55.5
                               
                                If valAY > 0 And Abs(valAY - m1) <= 5# Then
                                    rechazarHuerfano = False
                                    If k < numFilas Then
                                        sigIndex = mapa(k + 1)
                                        sigLleno = (SafeDblAE(datos(sigIndex, 50)) >= 43#) Or (SafeDblAE(datos(sigIndex, 56)) >= 43#)
                                        If sigLleno And (m2 < 30#) Then rechazarHuerfano = True
                                    End If
                                   
                                    If rechazarHuerfano Then
                                        arraySalida(i, 1) = FormatearMetros(m1) & " / " & FormatearMetros(m2)
                                        debitoPendiente = faltante
                                    Else
                                        arraySalida(i, 1) = FormatearMetros(m1)
                                        creditoHuerfano = faltante
                                        debitoPendiente = 0#
                                    End If
                                Else
                                    arraySalida(i, 1) = FormatearMetros(m1) & " / " & FormatearMetros(m2)
                                    debitoPendiente = faltante
                                End If
                                reservaActual = 0#
                            End If
                        End If
                    End If
                End If
            End If
           
            ' =================================================================
            ' D. RECOLECTOR DE EXCEDENTES (Fin absoluto de DNI)
            ' =================================================================
            If esUltimaFilaDNI And reservaActual > 0.0001 Then
                excedenteHeredado = reservaActual
                reservaActual = 0#
            End If
           
            ' GUARDAMOS EL ESTADO DEL DNI ANTES DE PASAR A LA SIGUIENTE FILA CRONOLÓGICA
            dictReservas(nFab) = Array(reservaActual, picoConsumidoDNI)
           
        Else
            arraySalida(i, 1) = ""
        End If
    Next k
   
    ' 3. INYECCIÓN SÍNCRONA AL LIENZO EXCEL (Limpieza de Formatos Locos)
    Application.ScreenUpdating = False
   
    With wsProd.Range("AE5:AE" & ultimaFila)
        .Font.ColorIndex = xlAutomatic
        .Font.Bold = False
        .Value = arraySalida
        .HorizontalAlignment = xlCenter
    End With
   
   
    Application.ScreenUpdating = True
End Sub


' ==============================================================================
' Funciones Auxiliares Locales
' ==============================================================================
Private Function SafeDblAE(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        SafeDblAE = val(Replace(CStr(v), ",", "."))
    Else
        SafeDblAE = 0
    End If
End Function

Private Function FormatearMetros(valor As Double) As String
    FormatearMetros = Replace(Format(valor, "0.0"), ".", ",")
End Function


' ==============================================================================
' MÓDULO SPC: AUDITORÍA GEOMÉTRICA DE LA MATRIZ DE ANCHOS (9 PUNTOS) V2.0
' Origen: Columna G (Objetivo) y Columnas AH:AP (Matriz Medida)
' Destino: BA (Defectos Texto), BB (Descuentos Mag.), BC (Márgenes Mag.)
' OPTIMIZACIÓN: Blindaje Térmico contra Strings Vacíos y Estandarización de Comas
' ==============================================================================
Sub AuditarMatrizAnchos(wsDestino As Worksheet, filaInicioObjetivo As Long, filaFinalDestino As Long)
    
    Dim numFilas As Long
    numFilas = filaFinalDestino - filaInicioObjetivo + 1
    If numFilas < 1 Then Exit Sub
    
    ' 1. CARGA DE DATOS EN MEMORIA RAM
    Dim datosObjetivo As Variant
    Dim datosMatriz As Variant
    
    If numFilas = 1 Then
        ReDim datosObjetivo(1 To 1, 1 To 1)
        datosObjetivo(1, 1) = wsDestino.Range("G" & filaInicioObjetivo).Value2
        datosMatriz = wsDestino.Range("AH" & filaInicioObjetivo & ":AP" & filaFinalDestino).Value2
    Else
        datosObjetivo = wsDestino.Range("G" & filaInicioObjetivo & ":G" & filaFinalDestino).Value2
        datosMatriz = wsDestino.Range("AH" & filaInicioObjetivo & ":AP" & filaFinalDestino).Value2
    End If
    
    ' Matriz de salida: 3 columnas (BA, BB, BC)
    Dim arraySalida() As Variant
    ReDim arraySalida(1 To numFilas, 1 To 3)
    
    Dim acronimos() As Variant
    acronimos = Array("IA", "MA", "FA", "IC", "MC", "FC", "IB", "MB", "FB")
    
    Dim i As Long, j As Long
    Dim anchoObjetivo As Double
    Dim valorMedido As Double
    Dim diferencia As Double
    Dim hayDatosEnMatriz As Boolean
    
    Dim cestaBA As String, cestaBB As String, cestaBC As String
    
    ' 2. BARRIDO LÓGICO DE LA MATRIZ
    For i = 1 To numFilas
        cestaBA = "": cestaBB = "": cestaBC = ""
        hayDatosEnMatriz = False
        
        ' Lectura Blindada del Objetivo (Evitamos Nulls y comas locales)
        If Trim(CStr(datosObjetivo(i, 1) & "")) <> "" And IsNumeric(datosObjetivo(i, 1)) Then
            anchoObjetivo = val(Replace(CStr(datosObjetivo(i, 1)), ",", "."))
            
            ' Evaluación de los 9 puntos de la matriz topográfica
            For j = 1 To 9
                ' Lectura Blindada del Medido
                If Trim(CStr(datosMatriz(i, j) & "")) <> "" And IsNumeric(datosMatriz(i, j)) Then
                    hayDatosEnMatriz = True
                    valorMedido = val(Replace(CStr(datosMatriz(i, j)), ",", "."))
                    diferencia = valorMedido - anchoObjetivo
                    
                    ' CLASIFICACIÓN DE DESVIACIÓN DIMENSIONAL
                    If diferencia < -0.001 Then ' Tolerancia infinitesimal para evitar falsos negativos por redondeo flotante
                        ' Caso: DEFECTO (Menor al ancho objetivo)
                        cestaBA = cestaBA & "[" & acronimos(j - 1) & "] - "
                        cestaBB = cestaBB & "[" & acronimos(j - 1) & ": " & Replace(Format(diferencia, "0.00"), ",", ".") & "] - "
                    Else
                        ' Caso: MARGEN / OK (Igual o mayor al ancho objetivo)
                        cestaBC = cestaBC & "[" & acronimos(j - 1) & ": +" & Replace(Format(diferencia, "0.00"), ",", ".") & "] - "
                    End If
                End If
            Next j
        End If
        
        ' 3. CONSTRUCCIÓN DE STRINGS DE SALIDA (Output Formatting)
        If Not hayDatosEnMatriz Then
            arraySalida(i, 1) = ""
            arraySalida(i, 2) = ""
            arraySalida(i, 3) = ""
        Else
            If Len(cestaBA) > 0 Then
                arraySalida(i, 1) = Left(cestaBA, Len(cestaBA) - 3)
                arraySalida(i, 2) = Left(cestaBB, Len(cestaBB) - 3)
            Else
                arraySalida(i, 1) = "OK"
                arraySalida(i, 2) = ""
            End If
            
            If Len(cestaBC) > 0 Then
                arraySalida(i, 3) = Left(cestaBC, Len(cestaBC) - 3)
            Else
                arraySalida(i, 3) = ""
            End If
        End If
    Next i
    
    ' 4. VOLCADO QUIRÚRGICO A LA HOJA
    Application.ScreenUpdating = False
    
    With wsDestino.Range("BA" & filaInicioObjetivo).Resize(numFilas, 3)
        .Value = arraySalida
        .HorizontalAlignment = xlLeft
    End With
    
    Application.ScreenUpdating = True
End Sub




' ==============================================================================
' MÓDULO DE INTEGRACIÓN DATOS ERP - RECONSTRUCCIÓN ESPACIAL AVANZADA V8.6
' Novedad: Cortafuegos Físico 55.5m y Regla de Bloques Mixtos Laminado-LineaA
' ==============================================================================
Sub IntegrarDatosERP(wsDestino As Worksheet, filaInicioObjetivo As Long, filaFinalDestino As Long)
    If filaFinalDestino < filaInicioObjetivo Then Exit Sub
    
    Dim wsERP As Worksheet
    On Error Resume Next
    Set wsERP = ThisWorkbook.Sheets("ERP")
    On Error GoTo 0
    If wsERP Is Nothing Then Exit Sub
    
    Dim ultimaFilaERP As Long: ultimaFilaERP = wsERP.Cells(wsERP.Rows.count, 1).End(xlUp).Row
    If ultimaFilaERP < 2 Then Exit Sub
    
    Dim datosERP As Variant: datosERP = wsERP.Range("A2:M" & ultimaFilaERP).Value
    
    Const cERP_Maq As Integer = 1: Const cERP_Fec As Integer = 2
    Const cERP_Fab As Integer = 3: Const cERP_Blq As Integer = 4
    Const cERP_SubB As Integer = 5: Const cERP_Color As Integer = 6
    Const cERP_Largo As Integer = 7: Const cERP_Ancho As Integer = 8
    Const cERP_Alto As Integer = 9: Const cERP_Vol As Integer = 12
    Const cERP_Dens As Integer = 13
    
    Dim dictERP As Object: Set dictERP = CreateObject("Scripting.Dictionary")
    dictERP.CompareMode = vbTextCompare
    
    Dim i As Long, claveDNI As String, tempArr As Variant
    Dim nuevoAnchoStr As String, anchosExistentes() As String
    Dim anchoExiste As Boolean, k As Integer
    Dim maqActual As String, fecActual As String, densActual As String
    Dim colActual As String, largoSubB As Double, subActual As String
    Dim volSubB As Double
    Dim colMaq As Object, colDens As Object, colCol As Object, colLong As Object, colSubID As Object
    
    ' FASE 1: CONSTRUCCIÓN DEL DICCIONARIO CON CORTAFUEGOS 55.5M
    For i = 1 To UBound(datosERP, 1)
        If Trim(CStr(datosERP(i, cERP_Fab) & "")) <> "" And Trim(CStr(datosERP(i, cERP_Blq) & "")) <> "" Then
            claveDNI = Trim(CStr(datosERP(i, cERP_Fab))) & "-" & Trim(CStr(datosERP(i, cERP_Blq)))
            
            If IsNumeric(datosERP(i, cERP_Vol)) And Trim(CStr(datosERP(i, cERP_Vol) & "")) <> "" Then
                nuevoAnchoStr = Trim(CStr(datosERP(i, cERP_Ancho) & ""))
                maqActual = UCase(Trim(CStr(datosERP(i, cERP_Maq) & "")))
                fecActual = Trim(CStr(datosERP(i, cERP_Fec) & ""))
                densActual = NormalizarDensidad(CStr(datosERP(i, cERP_Dens) & ""))
                colActual = UCase(Trim(CStr(datosERP(i, cERP_Color) & "")))
                subActual = Trim(CStr(datosERP(i, cERP_SubB) & ""))
                
                largoSubB = SafeDbl(datosERP(i, cERP_Largo))
                volSubB = SafeDbl(datosERP(i, cERP_Vol))
                
                Dim blockIsCapped As Boolean: blockIsCapped = False
                If dictERP.Exists(claveDNI) Then
                    tempArr = dictERP(claveDNI)
                    If tempArr(2) >= 55.5 Then blockIsCapped = True
                End If
                
                ' Si el bloque ya está capado al máximo, saltamos el registro
                If Not blockIsCapped Then
                    If dictERP.Exists(claveDNI) Then
                        
                        ' CORTAFUEGOS: Truncamiento Proporcional
                        If tempArr(2) + largoSubB > 55.5 Then
                            Dim exceso As Double: exceso = (tempArr(2) + largoSubB) - 55.5
                            Dim largoPermitido As Double: largoPermitido = largoSubB - exceso
                            If largoSubB > 0 Then volSubB = volSubB * (largoPermitido / largoSubB)
                            largoSubB = largoPermitido
                        End If
                        
                        anchoExiste = False
                        anchosExistentes = Split(tempArr(0), " / ")
                        For k = LBound(anchosExistentes) To UBound(anchosExistentes)
                            If Trim(anchosExistentes(k)) = nuevoAnchoStr Then anchoExiste = True: Exit For
                        Next k
                        If Not anchoExiste Then tempArr(0) = tempArr(0) & " / " & nuevoAnchoStr
                        
                        tempArr(1) = tempArr(1) + SafeDbl(datosERP(i, cERP_Alto))
                        tempArr(2) = tempArr(2) + largoSubB
                        tempArr(3) = tempArr(3) + volSubB
                        tempArr(4) = tempArr(4) + 1
                        
                        If tempArr(8) <> maqActual Or tempArr(9) <> fecActual Then
                            tempArr(6) = tempArr(6) & " / " & maqActual
                            tempArr(7) = tempArr(7) & " / " & fecActual
                            tempArr(8) = maqActual
                            tempArr(9) = fecActual
                        End If
                        
                        Set colMaq = tempArr(10): Set colDens = tempArr(11)
                        Set colCol = tempArr(12): Set colLong = tempArr(13): Set colSubID = tempArr(14)
                        
                        colMaq.Add maqActual: colDens.Add densActual: colCol.Add colActual
                        colLong.Add largoSubB: colSubID.Add subActual
                        
                        dictERP(claveDNI) = tempArr
                    Else
                        ' Primer Sub-bloque del DNI (Por si viene ya > 55.5)
                        If largoSubB > 55.5 Then
                            If largoSubB > 0 Then volSubB = volSubB * (55.5 / largoSubB)
                            largoSubB = 55.5
                        End If
                        
                        Set colMaq = CreateObject("System.Collections.ArrayList")
                        Set colDens = CreateObject("System.Collections.ArrayList")
                        Set colCol = CreateObject("System.Collections.ArrayList")
                        Set colLong = CreateObject("System.Collections.ArrayList")
                        Set colSubID = CreateObject("System.Collections.ArrayList")
                        
                        colMaq.Add maqActual: colDens.Add densActual: colCol.Add colActual
                        colLong.Add largoSubB: colSubID.Add subActual
                        
                        dictERP.Add claveDNI, Array(nuevoAnchoStr, SafeDbl(datosERP(i, cERP_Alto)), largoSubB, volSubB, 1, colActual, maqActual, fecActual, maqActual, fecActual, colMaq, colDens, colCol, colLong, colSubID)
                    End If
                End If
            End If
        End If
    Next i
    
    ' FASE 2: CARGA DE DATOS DESTINO (PROD) EN RAM
    Dim numFilas As Long: numFilas = filaFinalDestino - filaInicioObjetivo + 1
    
    Dim datosClaves As Variant: datosClaves = wsDestino.Range("B" & filaInicioObjetivo & ":F" & filaFinalDestino).Value
    Dim datosAE As Variant: datosAE = wsDestino.Range("AE" & filaInicioObjetivo & ":AE" & filaFinalDestino).Value
    Dim datosBE As Variant: datosBE = wsDestino.Range("BE" & filaInicioObjetivo & ":BE" & filaFinalDestino).Value
    Dim datosAU As Variant: datosAU = wsDestino.Range("AU" & filaInicioObjetivo & ":AU" & filaFinalDestino).Value
    Dim datosAV As Variant: datosAV = wsDestino.Range("AV" & filaInicioObjetivo & ":AV" & filaFinalDestino).Value
    Dim datosHistorial As Variant: datosHistorial = wsDestino.Range("BM" & filaInicioObjetivo & ":BN" & filaFinalDestino).Value
    Dim datosMixtos As Variant: datosMixtos = wsDestino.Range("BO" & filaInicioObjetivo & ":BR" & filaFinalDestino).Value
    
    Dim arraySalida() As Variant: ReDim arraySalida(1 To numFilas, 1 To 4)
    Dim datosCY() As Variant: ReDim datosCY(1 To numFilas, 1 To 1)
    
    Dim rngAzul As Range, rngRojo As Range, celdaAZ As Range, celdaAY As Range, rngRojoLargo As Range
    Set rngAzul = Nothing: Set rngRojo = Nothing: Set rngRojoLargo = Nothing
    
    Dim n As Long, pStart As Long, pEnd As Long, idx As Long, p As Long
    Dim physDens() As String, physCol() As String, physLong() As Double, physID() As String
    Dim verdDens As String, verdCol As String
    Dim strDens As String, strCol As String, strLong As String, strBR As String
    Dim lastDens As String, lastCol As String
    Dim sumLong As Double, segCount As Integer
    
    ' FASE 3: PROCESAMIENTO, RECONSTRUCCIÓN ESPACIAL Y AUDITORÍA
    For i = 1 To numFilas
        If Trim(CStr(datosClaves(i, 1) & "")) <> "" And Trim(CStr(datosClaves(i, 3) & "")) <> "" Then
            claveDNI = Trim(CStr(datosClaves(i, 1))) & "-" & Trim(CStr(datosClaves(i, 3)))
            
            If dictERP.Exists(claveDNI) Then
                tempArr = dictERP(claveDNI)
                
                
                arraySalida(i, 1) = tempArr(0)
                arraySalida(i, 2) = tempArr(1) / tempArr(4)
                arraySalida(i, 3) = tempArr(2)
                arraySalida(i, 4) = tempArr(3)
                datosHistorial(i, 1) = tempArr(6)
                datosHistorial(i, 2) = tempArr(7)
                datosCY(i, 1) = tempArr(4)
                
                Set colMaq = tempArr(10): Set colDens = tempArr(11)
                Set colCol = tempArr(12): Set colLong = tempArr(13): Set colSubID = tempArr(14)
                n = colDens.count
                
                ReDim physDens(1 To n): ReDim physCol(1 To n): ReDim physLong(1 To n): ReDim physID(1 To n)
                pStart = 1: pEnd = n
                
                For idx = 0 To n - 1
                    If colMaq(idx) = "LINEA_CORTE_B" Then
                        physDens(pEnd) = colDens(idx): physCol(pEnd) = colCol(idx)
                        physLong(pEnd) = colLong(idx): physID(pEnd) = colSubID(idx)
                        pEnd = pEnd - 1
                    Else
                        physDens(pStart) = colDens(idx): physCol(pStart) = colCol(idx)
                        physLong(pStart) = colLong(idx): physID(pStart) = colSubID(idx)
                        pStart = pStart + 1
                    End If
                Next idx
                
                verdDens = NormalizarDensidad(CStr(datosClaves(i, 4) & ""))
                verdCol = NormalizarColorContextual(verdDens, CStr(datosClaves(i, 5) & ""))
                
                strDens = "": strCol = "": strLong = "": strBR = ""
                lastDens = "": lastCol = "": sumLong = 0: segCount = 0
                
                For p = 1 To n
                    If physDens(p) <> verdDens Or physCol(p) <> verdCol Then
                        If strBR <> "" Then strBR = strBR & "/"
                        strBR = strBR & physID(p)
                    End If
                    
                    If physDens(p) <> lastDens Or physCol(p) <> lastCol Then
                        If segCount > 0 Then
                            If strLong <> "" Then strLong = strLong & " / "
                            strLong = strLong & Format(sumLong, "0.00")
                        End If
                        
                        If strDens <> "" Then strDens = strDens & " / "
                        strDens = strDens & physDens(p)
                        
                        If strCol <> "" Then strCol = strCol & " / "
                        strCol = strCol & physCol(p)
                        
                        sumLong = physLong(p): lastDens = physDens(p): lastCol = physCol(p): segCount = segCount + 1
                    Else
                        sumLong = sumLong + physLong(p)
                    End If
                Next p
                
                If segCount > 0 Then
                    If strLong <> "" Then strLong = strLong & " / "
                    strLong = strLong & Format(sumLong, "0.00")
                End If
                
                If segCount > 1 Then
                    datosMixtos(i, 1) = strDens: datosMixtos(i, 2) = strCol
                    datosMixtos(i, 3) = strLong: datosMixtos(i, 4) = strBR
                Else
                    datosMixtos(i, 1) = "": datosMixtos(i, 2) = "": datosMixtos(i, 3) = "": datosMixtos(i, 4) = ""
                End If
                
                Set celdaAY = wsDestino.Range("AY" & (filaInicioObjetivo + i - 1))
                Set celdaAZ = wsDestino.Range("AZ" & (filaInicioObjetivo + i - 1))
                
                If arraySalida(i, 3) > 57 Then
                    If rngRojoLargo Is Nothing Then Set rngRojoLargo = celdaAY Else Set rngRojoLargo = Union(rngRojoLargo, celdaAY)
                End If
                
                Dim volReferencia As Variant: volReferencia = Empty
                If IsNumeric(datosAU(i, 1)) And Trim(CStr(datosAU(i, 1) & "")) <> "" Then
                    volReferencia = CDbl(datosAU(i, 1))
                ElseIf IsNumeric(datosAV(i, 1)) And Trim(CStr(datosAV(i, 1) & "")) <> "" Then
                    volReferencia = CDbl(datosAV(i, 1))
                End If
                
                If Not IsEmpty(volReferencia) Then
                    If tempArr(3) > volReferencia Then
                        If rngRojo Is Nothing Then Set rngRojo = celdaAZ Else Set rngRojo = Union(rngRojo, celdaAZ)
                        GoTo SiguienteFila
                    End If
                Else
                    If rngAzul Is Nothing Then Set rngAzul = celdaAZ Else Set rngAzul = Union(rngAzul, celdaAZ)
                End If
                
            End If
        End If
SiguienteFila:
    Next i
    
    ' FASE 4: VOLCADO QUIRÚRGICO DE LA INTERFAZ
    Application.ScreenUpdating = False
    
    With wsDestino.Range("AW" & filaInicioObjetivo & ":AY" & filaFinalDestino).Font
        .ColorIndex = xlAutomatic
        .Bold = False
    End With
    wsDestino.Range("AZ" & filaInicioObjetivo & ":AZ" & filaFinalDestino).Font.ColorIndex = xlAutomatic
    wsDestino.Range("AZ" & filaInicioObjetivo & ":AZ" & filaFinalDestino).Font.Bold = True
    
    wsDestino.Range("BN" & filaInicioObjetivo & ":BN" & filaFinalDestino).NumberFormat = "@"
    wsDestino.Range("BO" & filaInicioObjetivo & ":BR" & filaFinalDestino).NumberFormat = "@"
    wsDestino.Range("CY" & filaInicioObjetivo & ":CY" & filaFinalDestino).NumberFormat = "0"
    
    wsDestino.Range("AW" & filaInicioObjetivo).Resize(numFilas, 4).Value = arraySalida
    wsDestino.Range("AX" & filaInicioObjetivo).Resize(numFilas, 3).NumberFormat = "0.000"
    
    wsDestino.Range("BM" & filaInicioObjetivo).Resize(numFilas, 2).Value = datosHistorial
    wsDestino.Range("BO" & filaInicioObjetivo).Resize(numFilas, 4).Value = datosMixtos
    
    wsDestino.Range("CY" & filaInicioObjetivo).Resize(numFilas, 1).Value = datosCY
    wsDestino.Range("CY" & filaInicioObjetivo & ":CY" & filaFinalDestino).HorizontalAlignment = xlCenter
    
    Dim r As Long, cellAW As Range, currentAnchoG As String
    Dim subAnchos() As String, startPos As Integer

    For r = filaInicioObjetivo To filaFinalDestino
        Set cellAW = wsDestino.Cells(r, "AW")
        currentAnchoG = Trim(CStr(wsDestino.Cells(r, "G").Value & ""))
        
        If Trim(CStr(cellAW.Value & "")) <> "" And Trim(CStr(cellAW.Value & "")) <> currentAnchoG Then
            subAnchos = Split(CStr(cellAW.Value), " / ")
            startPos = 1
            For k = LBound(subAnchos) To UBound(subAnchos)
                If Trim(subAnchos(k)) <> currentAnchoG Then
                    With cellAW.Characters(startPos, Len(subAnchos(k))).Font
                        .Color = vbRed
                        .Bold = True
                    End With
                End If
                startPos = startPos + Len(subAnchos(k)) + 3
            Next k
        End If
    Next r
    
    If Not rngRojoLargo Is Nothing Then
        rngRojoLargo.Font.Color = vbRed
        rngRojoLargo.Font.Bold = True
    End If
    If Not rngAzul Is Nothing Then rngAzul.Font.Color = vbBlue
    If Not rngRojo Is Nothing Then rngRojo.Font.Color = vbRed
    
    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' FUNCIÓN DE NORMALIZACIÓN CONTEXTUAL DE COLOR (MDM)
' Traduce exenciones físicas (Ej. STD_20 Blanco a Verde) para alineación con ERP
' ==============================================================================
Private Function NormalizarColorContextual(ByVal dens As String, ByVal col As String) As String
    Dim cLimpio As String
    cLimpio = UCase(Trim(col))

    ' Excepción MDM: El ERP estandariza STD_20 Blanco bajo código VERDE
    If dens = "STD_20" And cLimpio = "BLANCO" Then
        NormalizarColorContextual = "VERDE"
    Else
        NormalizarColorContextual = cLimpio
    End If
End Function

' ==============================================================================
' FUNCIÓN DE NORMALIZACIÓN: DICCIONARIO DE SINÓNIMOS (MDM)
' ==============================================================================
Private Function NormalizarDensidad(ByVal dens As String) As String
    Dim dLimpia As String
    dLimpia = Replace(UCase(Trim(dens)), " ", "")

    ' Catálogo sintético de sinónimos MDM (Reactor -> ERP)
    Select Case dLimpia
        Case "15", "15S", "STD15":    NormalizarDensidad = "STD_15"
        Case "20", "20S", "STD20":    NormalizarDensidad = "STD_20"
        Case "23", "23S", "STD23":    NormalizarDensidad = "STD_23"
        Case "28", "28S", "STD28":    NormalizarDensidad = "STD_28"
        Case "35HR", "HR35":          NormalizarDensidad = "HR_35"
        Case "V35", "VISCO35":        NormalizarDensidad = "VISCO_35"
        Case "V44", "VISCO44":        NormalizarDensidad = "VISCO_44"
        Case "V80", "VISCO80":        NormalizarDensidad = "VISCO_80"
        Case Else:                    NormalizarDensidad = dLimpia
    End Select
End Function


' ==============================================================================
' MÓDULO DE INTEGRACIÓN DE ALTURA INICIAL (H0) V3.0 (IMPUTACIÓN VECINAL)
' Blindaje contra Nulls y Auto-Sanación de datos faltantes por Densidad+Ancho
' ==============================================================================
Sub IntegrarAlturaInicial(wsDestino As Worksheet, filaFinalDestino As Long)
    
    Dim filaInicio As Long
    filaInicio = 1863 ' Frontera estricta de "Hot Data"
    
    If filaFinalDestino < filaInicio Then Exit Sub
    
    Dim wsHo As Worksheet
    On Error Resume Next
    Set wsHo = ThisWorkbook.Sheets("Ho")
    On Error GoTo 0
    If wsHo Is Nothing Then Exit Sub
    
    ' -------------------------------------------------------------------------
    ' FASE 1: LECTURA Y DICCIONARIO DE LA "VERDAD ABSOLUTA" (Datos del Operario)
    ' -------------------------------------------------------------------------
    Dim ultimaFilaHo As Long
    ultimaFilaHo = wsHo.Cells(wsHo.Rows.count, 1).End(xlUp).Row
    
    Dim dictHo As Object
    Set dictHo = CreateObject("Scripting.Dictionary")
    dictHo.CompareMode = vbTextCompare
    
    Dim i As Long, claveDNI As String
    
    If ultimaFilaHo >= 2 Then
        Dim datosHo As Variant
        datosHo = wsHo.Range("A2:C" & ultimaFilaHo).Value
        
        For i = 1 To UBound(datosHo, 1)
            ' BLINDAJE: Rechazar cadenas vacías derivadas de Nulls de PQ
            If Trim(CStr(datosHo(i, 1) & "")) <> "" And Trim(CStr(datosHo(i, 2) & "")) <> "" Then
                claveDNI = Trim(CStr(datosHo(i, 1))) & "-" & Trim(CStr(datosHo(i, 2)))
                If IsNumeric(datosHo(i, 3)) And Trim(CStr(datosHo(i, 3) & "")) <> "" Then
                    If Not dictHo.Exists(claveDNI) Then
                        dictHo.Add claveDNI, val(Replace(CStr(datosHo(i, 3)), ",", "."))
                    End If
                End If
            End If
        Next i
    End If
    
    ' -------------------------------------------------------------------------
    ' FASE 2: PRE-CÁLCULO DEL PROMEDIO VECINAL (Densidad + Ancho)
    ' -------------------------------------------------------------------------
    Dim numFilasProcesar As Long
    numFilasProcesar = filaFinalDestino - filaInicio + 1
    
    ' Leemos de B a G para capturar: B(N Fab), D(Bloque), E(Densidad), G(Ancho)
    Dim datosClavesDestino As Variant
    datosClavesDestino = wsDestino.Range("B" & filaInicio & ":G" & filaFinalDestino).Value
    
    Dim dictVecinosHo As Object
    Set dictVecinosHo = CreateObject("Scripting.Dictionary")
    dictVecinosHo.CompareMode = vbTextCompare
    
    Dim densidad As String, ancho As String, claveVecino As String
    Dim valorFisico As Double
    
    ' Primera pasada: Alimentamos los promedios SOLO con datos reales
    For i = 1 To numFilasProcesar
        If Trim(CStr(datosClavesDestino(i, 1) & "")) <> "" And Trim(CStr(datosClavesDestino(i, 3) & "")) <> "" Then
            claveDNI = Trim(CStr(datosClavesDestino(i, 1))) & "-" & Trim(CStr(datosClavesDestino(i, 3)))
            
            If dictHo.Exists(claveDNI) Then
                valorFisico = dictHo(claveDNI)
                densidad = Trim(CStr(datosClavesDestino(i, 4)))
                ancho = Trim(CStr(datosClavesDestino(i, 6)))
                
                If densidad <> "" And ancho <> "" And valorFisico > 0 Then
                    claveVecino = densidad & "|" & ancho
                    If Not dictVecinosHo.Exists(claveVecino) Then
                        dictVecinosHo.Add claveVecino, Array(valorFisico, 1) ' [0] Suma, [1] Conteo
                    Else
                        Dim arrV As Variant: arrV = dictVecinosHo(claveVecino)
                        arrV(0) = arrV(0) + valorFisico
                        arrV(1) = arrV(1) + 1
                        dictVecinosHo(claveVecino) = arrV
                    End If
                End If
            End If
        End If
    Next i
    
    ' Normalizamos a Promedio Final
    Dim keyV As Variant
    For Each keyV In dictVecinosHo.keys
        Dim arrT As Variant: arrT = dictVecinosHo(keyV)
        dictVecinosHo(keyV) = arrT(0) / arrT(1)
    Next keyV
    
    ' -------------------------------------------------------------------------
    ' FASE 3: CRUCE, IMPUTACIÓN E INYECCIÓN EN MATRIZ DE DESTINO
    ' -------------------------------------------------------------------------
    Dim arraySalidaAT() As Variant
    ReDim arraySalidaAT(1 To numFilasProcesar, 1 To 1)
    
    Dim rngAzul As Range: Set rngAzul = Nothing
    Dim rngNegro As Range: Set rngNegro = Nothing
    Dim filaExcel As Long
    
    For i = 1 To numFilasProcesar
        filaExcel = filaInicio + i - 1
        If Trim(CStr(datosClavesDestino(i, 1) & "")) <> "" And Trim(CStr(datosClavesDestino(i, 3) & "")) <> "" Then
            claveDNI = Trim(CStr(datosClavesDestino(i, 1))) & "-" & Trim(CStr(datosClavesDestino(i, 3)))
            densidad = Trim(CStr(datosClavesDestino(i, 4)))
            ancho = Trim(CStr(datosClavesDestino(i, 6)))
            claveVecino = densidad & "|" & ancho
            
            If dictHo.Exists(claveDNI) Then
                ' Dato Real (La Verdad Física)
                arraySalidaAT(i, 1) = dictHo(claveDNI)
                If rngNegro Is Nothing Then Set rngNegro = wsDestino.Cells(filaExcel, "AT") Else Set rngNegro = Union(rngNegro, wsDestino.Cells(filaExcel, "AT"))
            Else
                ' Dato Faltante: Intento de Imputación Vecinal
                If dictVecinosHo.Exists(claveVecino) Then
                    arraySalidaAT(i, 1) = dictVecinosHo(claveVecino)
                    If rngAzul Is Nothing Then Set rngAzul = wsDestino.Cells(filaExcel, "AT") Else Set rngAzul = Union(rngAzul, wsDestino.Cells(filaExcel, "AT"))
                Else
                    arraySalidaAT(i, 1) = ""
                    If rngNegro Is Nothing Then Set rngNegro = wsDestino.Cells(filaExcel, "AT") Else Set rngNegro = Union(rngNegro, wsDestino.Cells(filaExcel, "AT"))
                End If
            End If
        Else
            arraySalidaAT(i, 1) = ""
        End If
    Next i
    
    ' -------------------------------------------------------------------------
    ' FASE 4: VOLCADO MASIVO A COLUMNA AT Y RENDERIZADO VISUAL
    ' -------------------------------------------------------------------------
    Application.ScreenUpdating = False
    
    With wsDestino.Range("AT" & filaInicio).Resize(numFilasProcesar, 1)
        .Value = arraySalidaAT
        .NumberFormat = "0.000"
    End With
    
    ' Aplicación quirúrgica de formatos (Self-Healing UI)
    If Not rngNegro Is Nothing Then
        With rngNegro.Font
            .Color = vbBlack
            .Italic = False
        End With
    End If
    
    If Not rngAzul Is Nothing Then
        With rngAzul.Font
            .Color = vbBlue
            .Italic = True
        End With
    End If
    
    Application.ScreenUpdating = True
End Sub





' ==============================================================================
' MOTOR DE CÁLCULO VOLUMÉTRICO BIFURCADO V5.1 (INSPECTOR ADYACENTE Y TELEMETRÍA LILA)
' Novedades:
' - Carga desde Columna B (B5:BL) para validar mismo NºFab en bloques adyacentes
' - Fase 1 (KNN): Blindada contra alturas con errata de tecleo (<45% de hMax)
' - Fase 2: Inspector Lookbehind (H1 vs H3_ant) y Lookahead (H3 vs H1_sig) con tol. ±0,15m
' - Protección nativa de H1 en Arranques y de A_Base recta en Colas
' ==============================================================================
Sub CalcularVolumenBruto(wsProd As Worksheet, ultimaFila As Long)
    If ultimaFila < 1773 Then Exit Sub
    
    ' Cargamos desde B5 hasta BL (Col B = 1 [NºFab], Col C = 2, ..., Col BL = 63)
    Dim datosEntrada As Variant
    datosEntrada = wsProd.Range("B5:BL" & ultimaFila).Value
    Dim totalFilas As Long: totalFilas = UBound(datosEntrada, 1)
    
    Dim resEstricto() As Variant: ReDim resEstricto(1 To totalFilas, 1 To 1)
    Dim resEstimado() As Variant: ReDim resEstimado(1 To totalFilas, 1 To 1)
    
    Dim i As Long, L_real As Double
    Dim valAE As Double, valAY As Double, valAZ As Double, valBE As Double, valAX As Double
    Dim A1 As Double, A2 As Double, A3 As Double
    Dim tieneW1 As Boolean, tieneH1 As Boolean, valido1 As Boolean
    Dim tieneW2 As Boolean, tieneH2 As Boolean, valido2 As Boolean
    Dim tieneW3 As Boolean, tieneH3 As Boolean, valido3 As Boolean
    Dim errorDatos As Boolean, numValidos As Integer
    Dim filaExcel As Long
    Dim diffAZ As Double, umbralAZ As Double

    With wsProd.Range("AU1773:AV" & ultimaFila).Font
        .Color = vbBlack
        .Bold = False
        .Italic = False
    End With
    With wsProd.Range("AQ1773:AS" & ultimaFila).Font
        .Color = vbBlack
        .Bold = False
    End With
    wsProd.Range("AZ1773:AZ" & ultimaFila).Font.Color = vbBlack
    
    Dim rngEstimadoRojo As Range: Set rngEstimadoRojo = Nothing
    Dim rngEstimadoAzul As Range: Set rngEstimadoAzul = Nothing
    Dim rngEstimadoCero As Range: Set rngEstimadoCero = Nothing
    Dim rngRescateLila As Range: Set rngRescateLila = Nothing
    Dim rngRescateNaranja As Range: Set rngRescateNaranja = Nothing
    Dim rngAlturaLila As Range: Set rngAlturaLila = Nothing

    ' ==========================================================================
    ' FASE 1: PRE-CÁLCULO DEL ÁREA TRANSVERSAL (m²) PROMEDIO POR FAMILIA (BLINDADO)
    ' ==========================================================================
    Dim dictVecinosArea As Object: Set dictVecinosArea = CreateObject("Scripting.Dictionary")
    dictVecinosArea.CompareMode = vbTextCompare
    
    For i = 1 To totalFilas
        If (i + 4) >= 1773 Then
            valAY = ExtraerMedida(datosEntrada(i, 50)) ' Col AY
            valBE = ExtraerMedida(datosEntrada(i, 56)) ' Col BE
            Dim lEntreno As Double: lEntreno = IIf(valAY >= 42, valAY, IIf(valBE >= 42, valBE, 0))
            
            If lEntreno >= 42 Then
                Dim h1_E As Double: h1_E = ExtraerMedida(datosEntrada(i, 42)) ' Col AQ
                Dim h2_E As Double: h2_E = ExtraerMedida(datosEntrada(i, 43)) ' Col AR
                Dim h3_E As Double: h3_E = ExtraerMedida(datosEntrada(i, 44)) ' Col AS
                
                Dim hMax_E As Double: hMax_E = h1_E
                If h2_E > hMax_E Then hMax_E = h2_E
                If h3_E > hMax_E Then hMax_E = h3_E
                
                ' Exigir que las 3 alturas sean coherentes entre sí (ninguna errata < 45% de hMax)
                Dim alturasSanasKNN As Boolean: alturasSanasKNN = True
                If hMax_E >= 0.85 Then
                    If h1_E < (hMax_E * 0.45) Or h2_E < (hMax_E * 0.45) Or h3_E < (hMax_E * 0.45) Then
                        alturasSanasKNN = False
                    End If
                End If
                
                valido1 = (ExtraerMedida(datosEntrada(i, 33)) > 0 And h1_E > 0)
                valido2 = (ExtraerMedida(datosEntrada(i, 34)) > 0 And h2_E > 0)
                valido3 = (ExtraerMedida(datosEntrada(i, 35)) > 0 And h3_E > 0)
                
                If valido1 And valido2 And valido3 And alturasSanasKNN Then
                    A1 = CalcularAreaSeccion(datosEntrada(i, 33), datosEntrada(i, 36), datosEntrada(i, 39), h1_E)
                    A2 = CalcularAreaSeccion(datosEntrada(i, 34), datosEntrada(i, 37), datosEntrada(i, 40), h2_E)
                    A3 = CalcularAreaSeccion(datosEntrada(i, 35), datosEntrada(i, 38), datosEntrada(i, 41), h3_E)
                    
                    If A1 > 0 And A2 > 0 And A3 > 0 Then
                        Dim volCompleto As Double: volCompleto = (lEntreno / 6) * (A1 + (4 * A2) + A3)
                        Dim areaMedia As Double: areaMedia = volCompleto / lEntreno
                        Dim claveV As String: claveV = Trim(CStr(datosEntrada(i, 4))) & "|" & Trim(CStr(datosEntrada(i, 6)))
                        
                        If Not dictVecinosArea.Exists(claveV) Then
                            dictVecinosArea.Add claveV, Array(areaMedia, 1)
                        Else
                            Dim arrV As Variant: arrV = dictVecinosArea(claveV)
                            arrV(0) = arrV(0) + areaMedia: arrV(1) = arrV(1) + 1
                            dictVecinosArea(claveV) = arrV
                        End If
                    End If
                End If
            End If
        End If
    Next i
    
    Dim keyA As Variant
    For Each keyA In dictVecinosArea.keys
        Dim arT As Variant: arT = dictVecinosArea(keyA)
        dictVecinosArea(keyA) = arT(0) / arT(1)
    Next keyA

    ' ==========================================================================
    ' FASE 2: CÁLCULO VOLUMÉTRICO, INSPECTOR ADYACENTE E IMPUTACIÓN DE VACÍOS
    ' ==========================================================================
    For i = 1 To totalFilas
        filaExcel = i + 4
        If filaExcel >= 1773 Then
            valAE = ParsearDerramesLocal(CStr(datosEntrada(i, 30) & "")) ' Col AE
            valAX = ExtraerMedida(datosEntrada(i, 49))                   ' Col AX: H_Bloque ERP
            valAY = ExtraerMedida(datosEntrada(i, 50))                   ' Col AY: Largo_Bloque ERP
            valAZ = ExtraerMedida(datosEntrada(i, 51))                   ' Col AZ: Vf_Bloque ERP
            valBE = ExtraerMedida(datosEntrada(i, 56))                   ' Col BE: L_Laminado
            
            If valBE > 0 And valAY = 0 Then
                L_real = 0
                resEstricto(i, 1) = ""
                resEstimado(i, 1) = ""
            ElseIf valAY > 0 Then
                L_real = valAY
            Else
                L_real = valAE
            End If
                
            If L_real > 0 Then
                Dim nFabActual As String: nFabActual = Trim(CStr(datosEntrada(i, 1) & "")) ' Col B: NºFab
                Dim strEvento As String: strEvento = UCase(Trim(CStr(datosEntrada(i, 21) & ""))) ' Col V: Eventos
                
                Dim isCola As Boolean
                isCola = (InStr(strEvento, "FIN DIA") > 0 Or InStr(strEvento, "FIN VISCO") > 0 Or InStr(strEvento, "FIN CONV") > 0 Or InStr(strEvento, "PARADA") > 0)
                Dim isArranque As Boolean
                isArranque = (InStr(strEvento, "ARRANQUE") > 0)
                Dim isVisco As Boolean
                isVisco = EsViscoelasticaPorDensidad(CStr(datosEntrada(i, 4))) Or (InStr(strEvento, "VISCO") > 0)

                Dim rawH1 As Double: rawH1 = ExtraerMedida(datosEntrada(i, 42)) ' Col AQ (H1)
                Dim rawH2 As Double: rawH2 = ExtraerMedida(datosEntrada(i, 43)) ' Col AR (H2)
                Dim rawH3 As Double: rawH3 = ExtraerMedida(datosEntrada(i, 44)) ' Col AS (H3)
                
                Dim hMaxBloque As Double: hMaxBloque = rawH1
                If rawH2 > hMaxBloque Then hMaxBloque = rawH2
                If rawH3 > hMaxBloque Then hMaxBloque = rawH3

                tieneW1 = (ExtraerMedida(datosEntrada(i, 33)) > 0 And ExtraerMedida(datosEntrada(i, 36)) > 0 And ExtraerMedida(datosEntrada(i, 39)) > 0)
                tieneW2 = (ExtraerMedida(datosEntrada(i, 34)) > 0 And ExtraerMedida(datosEntrada(i, 37)) > 0 And ExtraerMedida(datosEntrada(i, 40)) > 0)
                tieneW3 = (ExtraerMedida(datosEntrada(i, 35)) > 0 And ExtraerMedida(datosEntrada(i, 38)) > 0 And ExtraerMedida(datosEntrada(i, 41)) > 0)
                
                tieneH1 = (rawH1 > 0)
                tieneH2 = (rawH2 > 0)
                tieneH3 = (rawH3 > 0)
                
                ' ==============================================================
                ' INSPECTOR ADYACENTE (LOOKBEHIND / LOOKAHEAD) Y FILTRO DE ERRATAS
                ' ==============================================================
                Dim hAnuladaLila As Boolean: hAnuladaLila = False
                
                If Not isCola And hMaxBloque >= 0.85 Then
                    ' 1. Evaluación de H1 (Exenta si es Arranque; si no, consulta H3 de fila i-1 del mismo NºFab)
                    If tieneH1 And Not isArranque And rawH1 < (hMaxBloque * 0.45) Then
                        Dim h1CoherenteVecino As Boolean: h1CoherenteVecino = False
                        If i > 1 And nFabActual <> "" Then
                            If Trim(CStr(datosEntrada(i - 1, 1) & "")) = nFabActual Then
                                Dim h3VecinoAnt As Double: h3VecinoAnt = ExtraerMedida(datosEntrada(i - 1, 44)) ' AS de i-1
                                If h3VecinoAnt > 0 Then
                                    If Abs(rawH1 - h3VecinoAnt) <= 0.15 Then h1CoherenteVecino = True
                                End If
                            End If
                        End If
                        If Not h1CoherenteVecino Then
                            tieneH1 = False: hAnuladaLila = True
                            If rngAlturaLila Is Nothing Then Set rngAlturaLila = wsProd.Cells(filaExcel, 43) Else Set rngAlturaLila = Union(rngAlturaLila, wsProd.Cells(filaExcel, 43))
                        End If
                    End If
                    
                    ' 2. Evaluación de H2 (Centro del bloque: sin vecino adyacente)
                    If tieneH2 And rawH2 < (hMaxBloque * 0.45) Then
                        tieneH2 = False: hAnuladaLila = True
                        If rngAlturaLila Is Nothing Then Set rngAlturaLila = wsProd.Cells(filaExcel, 44) Else Set rngAlturaLila = Union(rngAlturaLila, wsProd.Cells(filaExcel, 44))
                    End If
                    
                    ' 3. Evaluación de H3 (Consulta H1 de fila i+1 del mismo NºFab antes de anular)
                    If tieneH3 And rawH3 < (hMaxBloque * 0.45) Then
                        Dim h3CoherenteVecino As Boolean: h3CoherenteVecino = False
                        If i < totalFilas And nFabActual <> "" Then
                            If Trim(CStr(datosEntrada(i + 1, 1) & "")) = nFabActual Then
                                Dim h1VecinoSig As Double: h1VecinoSig = ExtraerMedida(datosEntrada(i + 1, 42)) ' AQ de i+1
                                If h1VecinoSig > 0 Then
                                    If Abs(rawH3 - h1VecinoSig) <= 0.15 Then h3CoherenteVecino = True
                                End If
                            End If
                        End If
                        If Not h3CoherenteVecino Then
                            tieneH3 = False: hAnuladaLila = True
                            If rngAlturaLila Is Nothing Then Set rngAlturaLila = wsProd.Cells(filaExcel, 45) Else Set rngAlturaLila = Union(rngAlturaLila, wsProd.Cells(filaExcel, 45))
                        End If
                    End If
                    
                ElseIf isCola And hMaxBloque >= 0.65 Then
                    ' En una Cola (FIN DIA / PARADA), si el operario midió la punta de la parábola en H3 o H2 (<65% de H1),
                    ' no es un error (no se pinta en lila), pero excluimos esa punta del cálculo de A_Base recta
                    ' para no aplicar dos veces el descuento parabólico.
                    If tieneH1 And tieneH3 And rawH3 < (rawH1 * 0.65) Then tieneH3 = False
                    If tieneH1 And tieneH2 And rawH2 < (rawH1 * 0.65) Then tieneH2 = False
                End If

                valido1 = tieneW1 And tieneH1
                valido2 = tieneW2 And tieneH2
                valido3 = tieneW3 And tieneH3
                numValidos = Abs(CInt(valido1)) + Abs(CInt(valido2)) + Abs(CInt(valido3))
                
                If isCola Or hAnuladaLila Then
                    errorDatos = False
                Else
                    errorDatos = (tieneW1 <> tieneH1) Or (tieneW2 <> tieneH2) Or (tieneW3 <> tieneH3)
                End If
                
                Dim keyBuscada As String: keyBuscada = Trim(CStr(datosEntrada(i, 4))) & "|" & Trim(CStr(datosEntrada(i, 6)))

                A1 = IIf(valido1, CalcularAreaSeccion(datosEntrada(i, 33), datosEntrada(i, 36), datosEntrada(i, 39), rawH1), 0)
                A2 = IIf(valido2, CalcularAreaSeccion(datosEntrada(i, 34), datosEntrada(i, 37), datosEntrada(i, 40), rawH2), 0)
                A3 = IIf(valido3, CalcularAreaSeccion(datosEntrada(i, 35), datosEntrada(i, 38), datosEntrada(i, 41), rawH3), 0)

                Dim volCalcAux As Double: volCalcAux = 0
                Dim usoEstricto As Boolean: usoEstricto = False
                Dim esRescateAZ As Boolean: esRescateAZ = False
                
                ' Pre-cálculo de Área Salvavidas (BF -> BG -> AT) para familias de Laminado sin sensores AH:AP
                Dim areaSalvavidas As Double: areaSalvavidas = 0
                Dim wSalv As Double: wSalv = ExtraerMedida(datosEntrada(i, 6))       ' Col G (Ancho Obj)
                If wSalv <= 0 Then wSalv = ExtraerMedida(datosEntrada(i, 55))        ' Col BD (Ancho Laminado)
                Dim hSalv As Double: hSalv = ExtraerMedida(datosEntrada(i, 57))      ' 1ª Prioridad: Col BF (Alto Bruto Laminado)
                If hSalv <= 0 Then hSalv = ExtraerMedida(datosEntrada(i, 58))        ' 2ª Prioridad: Col BG (Alto ERP Laminado)
                If hSalv <= 0 Then hSalv = ExtraerMedida(datosEntrada(i, 45)) - 0.05 ' 3ª Prioridad: Col AT (H0 - 0.05)
                If wSalv > 0 And hSalv > 0 Then areaSalvavidas = (wSalv + 0.02) * hSalv

                If isCola Then
                    Dim A_Base As Double: A_Base = 0
                    If numValidos = 0 Then
                        If dictVecinosArea.Exists(keyBuscada) Then A_Base = dictVecinosArea(keyBuscada)
                        If A_Base <= 0 Then A_Base = areaSalvavidas
                    ElseIf numValidos = 1 Then
                        A_Base = IIf(valido1, A1, IIf(valido2, A2, A3))
                    ElseIf numValidos = 2 Then
                        If valido1 And valido2 Then A_Base = (A1 + A2) / 2
                        If valido2 And valido3 Then A_Base = (A2 + A3) / 2
                        If valido1 And valido3 Then A_Base = (A1 + A3) / 2
                    Else
                        A_Base = (A1 + A2 + A3) / 3
                    End If
                    
                    Dim L_caida As Double: L_caida = IIf(isVisco, 9#, 8#)
                    Dim F_cola As Double: F_cola = IIf(isVisco, 0.7, 0.8)
                    If A_Base > 0 Then
                        If L_real > L_caida Then volCalcAux = ((L_real - L_caida) * A_Base) + (L_caida * A_Base * F_cola) Else volCalcAux = L_real * A_Base * F_cola
                    End If
                    
                ElseIf errorDatos Or numValidos = 0 Then
                    If dictVecinosArea.Exists(keyBuscada) Then
                        volCalcAux = dictVecinosArea(keyBuscada) * L_real
                    ElseIf areaSalvavidas > 0 Then
                        volCalcAux = areaSalvavidas * L_real
                    End If
                Else
                    If L_real >= 42 Then
                        If numValidos = 2 Then
                            If Not valido3 Then A3 = A2
                            If Not valido1 Then A1 = A2
                            If Not valido2 Then A2 = (A1 + A3) / 2
                        ElseIf numValidos = 1 Then
                            If valido1 Then A2 = A1: A3 = A1
                            If valido2 Then A1 = A2: A3 = A2
                            If valido3 Then A1 = A3: A2 = A3
                        End If
                        volCalcAux = (L_real / 6) * (A1 + (4 * A2) + A3)
                        usoEstricto = True
                    Else
                        If numValidos = 3 Then
                            volCalcAux = (L_real / 6) * (A1 + (4 * A2) + A3)
                            usoEstricto = True
                        ElseIf numValidos = 2 Then
                            If valido1 And valido2 Then volCalcAux = (L_real / 2) * (A1 + A2)
                            If valido2 And valido3 Then volCalcAux = (L_real / 2) * (A2 + A3)
                            If valido1 And valido3 Then volCalcAux = (L_real / 2) * (A1 + A3)
                        ElseIf numValidos = 1 Then
                            If valido1 Then volCalcAux = L_real * A1
                            If valido2 Then volCalcAux = L_real * A2
                            If valido3 Then volCalcAux = L_real * A3
                        End If
                    End If
                End If

                ' Protección Plancha Fina en Mixtos (ej. H_Bloque AX = 0,038m o 0,082m sacada en LineaA de un bloque de Laminado)
                If valBE > 0 And valAY > 0 And valAY < 5# And valAX > 0 And valAX < 0.25 And valAZ > 0 Then
                    volCalcAux = L_real * (wSalv + 0.02) * (valAX + 0.02)
                    If volCalcAux < valAZ Then volCalcAux = valAZ
                    usoEstricto = False
                End If

                ' Regla de Oro (Visual): AZ > volCalcAux -> Pintamos en Lila (<=10%) o Naranja (>10%) sin machacar el valor
                If valAZ > volCalcAux And volCalcAux > 0 Then
                    diffAZ = valAZ - volCalcAux
                    umbralAZ = volCalcAux * 0.1 ' Tolerancia del 10%
                    esRescateAZ = True
                    
                    If diffAZ > umbralAZ Then
                        If rngRescateNaranja Is Nothing Then Set rngRescateNaranja = wsProd.Cells(filaExcel, IIf(usoEstricto, 47, 48)) Else Set rngRescateNaranja = Union(rngRescateNaranja, wsProd.Cells(filaExcel, IIf(usoEstricto, 47, 48)))
                    Else
                        If rngRescateLila Is Nothing Then Set rngRescateLila = wsProd.Cells(filaExcel, IIf(usoEstricto, 47, 48)) Else Set rngRescateLila = Union(rngRescateLila, wsProd.Cells(filaExcel, IIf(usoEstricto, 47, 48)))
                    End If
                End If
                
                ' Asignación a Array Final
                If usoEstricto Then
                    resEstricto(i, 1) = volCalcAux
                    resEstimado(i, 1) = ""
                Else
                    resEstricto(i, 1) = ""
                    resEstimado(i, 1) = volCalcAux
                    
                    If volCalcAux > 0 And Not esRescateAZ Then
                        If rngEstimadoAzul Is Nothing Then Set rngEstimadoAzul = wsProd.Cells(filaExcel, 48) Else Set rngEstimadoAzul = Union(rngEstimadoAzul, wsProd.Cells(filaExcel, 48))
                    ElseIf volCalcAux = 0 Then
                        If rngEstimadoCero Is Nothing Then Set rngEstimadoCero = wsProd.Cells(filaExcel, 48) Else Set rngEstimadoCero = Union(rngEstimadoCero, wsProd.Cells(filaExcel, 48))
                    End If
                    
                    If errorDatos And Not esRescateAZ Then
                        If rngEstimadoRojo Is Nothing Then Set rngEstimadoRojo = wsProd.Cells(filaExcel, 48) Else Set rngEstimadoRojo = Union(rngEstimadoRojo, wsProd.Cells(filaExcel, 48))
                    End If
                End If
                
            End If
        End If
    Next i

    ' ==========================================================================
    ' FASE 3: INYECCIÓN Y RENDERIZADO VISUAL DE LA HOJA
    ' ==========================================================================
    Application.ScreenUpdating = False
    
    With wsProd.Range("AU5").Resize(totalFilas, 1)
        .Value = resEstricto
        .Font.Bold = True
    End With
    
    With wsProd.Range("AV5").Resize(totalFilas, 1)
        .Value = resEstimado
        .Font.Bold = True
    End With
    wsProd.Range("AU1773:AV" & ultimaFila).NumberFormat = "0.000"
    
    If Not rngEstimadoCero Is Nothing Then
        With rngEstimadoCero.Font
            .Color = RGB(0, 100, 0) ' Verde Oscuro para agujeros ciegos
            .Italic = False
        End With
    End If
    If Not rngEstimadoAzul Is Nothing Then
        With rngEstimadoAzul.Font
            .Color = RGB(0, 112, 192)
            .Italic = True
        End With
    End If
    If Not rngRescateLila Is Nothing Then
        With rngRescateLila.Font
            .Color = RGB(153, 50, 204) ' Lila (Rescate menor al 10%)
            .Bold = True
            .Italic = False
        End With
    End If
    If Not rngRescateNaranja Is Nothing Then
        With rngRescateNaranja.Font
            .Color = RGB(255, 140, 0) ' Naranja Oscuro (Alerta, rescate mayor al 10%)
            .Bold = True
            .Italic = False
        End With
    End If
    If Not rngEstimadoRojo Is Nothing Then
        With rngEstimadoRojo.Font
            .Color = vbRed
            .Bold = True
            .Italic = False
        End With
    End If
    If Not rngAlturaLila Is Nothing Then
        With rngAlturaLila.Font
            .Color = RGB(153, 50, 204) ' Lila en AQ/AR/AS: Altura con errata de tecleo ignorada en el cálculo
            .Bold = True
        End With
    End If
    
    Application.ScreenUpdating = True
End Sub

Private Function ParsearDerramesLocal(ByVal strP As String) As Double
    Dim total As Double: total = 0
    Dim arr() As String, k As Integer
    If Trim(strP) = "" Then
        ParsearDerramesLocal = 0
        Exit Function
    End If
    arr = Split(strP, "/")
    For k = LBound(arr) To UBound(arr)
        total = total + ExtraerMedida(arr(k))
    Next k
    ParsearDerramesLocal = total
End Function

Private Function ExtraerMedida(v As Variant) As Double
    If Trim(CStr(v & "")) <> "" And IsNumeric(v) Then
        ExtraerMedida = val(Replace(CStr(v), ",", "."))
    Else
        ExtraerMedida = 0
    End If
End Function

Private Function CalcularAreaSeccion(wArr As Variant, wCen As Variant, wAba As Variant, h As Variant) As Double
    Dim fwArr As Double, fwCen As Double, fwAba As Double, fH As Double
    If Trim(CStr(wArr & "")) <> "" And Trim(CStr(wCen & "")) <> "" And Trim(CStr(wAba & "")) <> "" And Trim(CStr(h & "")) <> "" Then
        fwArr = val(Replace(CStr(wArr), ",", "."))
        fwCen = val(Replace(CStr(wCen), ",", "."))
        fwAba = val(Replace(CStr(wAba), ",", "."))
        fH = val(Replace(CStr(h), ",", "."))
        If fwArr > 0 And fwCen > 0 And fwAba > 0 And fH > 0 Then
            CalcularAreaSeccion = (fH / 6) * (fwAba + (4 * fwCen) + fwArr)
            Exit Function
        End If
    End If
    CalcularAreaSeccion = -1
End Function







' ==============================================================================
' MOTOR DE INYECCIÓN DE DIMENSIONES (INYECCIÓN LIBRE + CHIVATO AMARILLO) V2.0
' TRANSPARENTE: Formatos, colores y áreas afectadas idénticos.
' OPTIMIZACIÓN: Blindaje de DNI contra Nulls de PQ y Matemáticas Puras en chivato.
' ==============================================================================
Sub SincronizarDimensionesGemelo(wsProd As Worksheet, filaInicio As Long, ultimaFilaProd As Long)
    
    Dim wsDim As Worksheet
    Dim dictDim As Object
    Set dictDim = CreateObject("Scripting.Dictionary")
    dictDim.CompareMode = vbTextCompare
    
    ' 1. Localización de la Base de Datos
    On Error Resume Next
    Set wsDim = ThisWorkbook.Sheets("DB_DIMENSIONES")
    On Error GoTo 0
    
    If wsDim Is Nothing Then
        MsgBox "Error: No se encuentra la hoja 'DB_DIMENSIONES'.", vbCritical
        Exit Sub
    End If
    
    ' 2. Carga en RAM de la Matriz Maestra
    Dim ultFilaDim As Long
    ultFilaDim = wsDim.Cells(wsDim.Rows.count, 1).End(xlUp).Row
    If ultFilaDim < 2 Then Exit Sub
    
    Dim datosDim As Variant
    datosDim = wsDim.Range("A2:P" & ultFilaDim).Value
    
    Dim i As Long, clave As String
    
    For i = 1 To UBound(datosDim)
        ' CLAVE DOBLE (Blindada contra cadenas vacías de Power Query)
        If Trim(CStr(datosDim(i, 2) & "")) <> "" And Trim(CStr(datosDim(i, 3) & "")) <> "" Then
            
            clave = Trim(CStr(datosDim(i, 2) & "")) & "|" & Trim(CStr(datosDim(i, 3) & ""))
            
            Dim medTemp(1 To 13) As Variant
            Dim m As Integer
            For m = 1 To 12: medTemp(m) = datosDim(i, m + 3): Next m
            medTemp(13) = datosDim(i, 16) ' Ancho objetivo
            
            If Not dictDim.Exists(clave) Then
                dictDim.Add clave, medTemp
            End If
        End If
    Next i
    
    ' 3. Proceso de Inyección y Validación de Anchos
    If filaInicio > ultimaFilaProd Then Exit Sub
    
    Dim numFilas As Long: numFilas = ultimaFilaProd - filaInicio + 1
    
    ' Matriz DNI de Producción (B hasta G)
    Dim datosProdDNI As Variant
    datosProdDNI = wsProd.Range("B" & filaInicio & ":G" & ultimaFilaProd).Value
    
    Dim resultados() As Variant
    ReDim resultados(1 To numFilas, 1 To 12)
    
    Dim j As Long, k As Integer, dArray As Variant
    Dim rngAmarillo As Range: Set rngAmarillo = Nothing
    Dim filaActualExcel As Long
    
    ' Variables para matemáticas puras
    Dim anchoProd As Double, anchoObj As Double
    
    For j = 1 To numFilas
        filaActualExcel = filaInicio + j - 1
        
        ' Blindaje contra celdas vacías en Producción
        If Trim(CStr(datosProdDNI(j, 1) & "")) <> "" And Trim(CStr(datosProdDNI(j, 3) & "")) <> "" Then
            
            clave = Trim(CStr(datosProdDNI(j, 1) & "")) & "|" & Trim(CStr(datosProdDNI(j, 3) & ""))
            
            If dictDim.Exists(clave) Then
                dArray = dictDim(clave)
                
                For k = 1 To 12: resultados(j, k) = dArray(k): Next k
                
                ' ==============================================================
                ' VALIDACIÓN DEL CHIVATO AMARILLO (Matemáticas Puras)
                ' ==============================================================
                ' Solo evaluamos si ambas celdas contienen datos convertibles a número
                If Trim(CStr(datosProdDNI(j, 6) & "")) <> "" And Trim(CStr(dArray(13) & "")) <> "" Then
                    
                    anchoProd = val(Replace(CStr(datosProdDNI(j, 6) & ""), ",", "."))
                    anchoObj = val(Replace(CStr(dArray(13) & ""), ",", "."))
                    
                    ' Evaluación de discrepancia matemática estricta (Tolerancia de 0.001)
                    If Abs(anchoProd - anchoObj) > 0.001 Then
                        If rngAmarillo Is Nothing Then
                            Set rngAmarillo = wsProd.Range("AH" & filaActualExcel & ":AP" & filaActualExcel)
                        Else
                            Set rngAmarillo = Union(rngAmarillo, wsProd.Range("AH" & filaActualExcel & ":AP" & filaActualExcel))
                        End If
                    End If
                End If
                
            Else
                For k = 1 To 12: resultados(j, k) = "": Next k
            End If
        Else
            For k = 1 To 12: resultados(j, k) = "": Next k
        End If
    Next j
    
    ' 4. Escritura Masiva y Formato Estético
    Application.ScreenUpdating = False
    
    With wsProd.Range("AH" & filaInicio & ":AS" & ultimaFilaProd)
        .Font.Color = RGB(0, 0, 0)
        .Font.Bold = False
    End With
    
    wsProd.Range("AH" & filaInicio).Resize(numFilas, 12).Value = resultados
    
    ' Inyección del formato original
    If Not rngAmarillo Is Nothing Then
        With rngAmarillo.Font
            .Color = RGB(204, 153, 0) ' Amarillo Ocre original
            .Bold = True
        End With
    End If
    
    Application.ScreenUpdating = True
End Sub







' ==============================================================================
' FUNCIÓN AUXILIAR: TUPLAS ORDENADAS (Motor de Estandarización de Textos)
' ==============================================================================
Function UnificarYOrdenarTuplas(strTipos As String, strLados As String, strLongs As String) As String
    Dim arrT() As String: arrT = Split(strTipos, "/")
    Dim arrL() As String: arrL = Split(strLados, "/")
    Dim arrLo() As String: arrLo = Split(strLongs, "/")
    
    Dim i As Integer, count As Integer
    count = UBound(arrT)
    
    If count < 0 Then
        UnificarYOrdenarTuplas = ""
        Exit Function
    End If
    
    Dim arrTriplets() As String
    ReDim arrTriplets(0 To count)
    
    ' Empaquetar y Traducir
    For i = 0 To count
        Dim t As String, L As String, lo As String
        
        ' Traducción Tipo
        t = UCase(Trim(arrT(i)))
        Select Case t
            Case "CHIM", "CHIMENEAS", "CHIMENEA": t = "1"
            Case "CF", "COLD FLOW": t = "2"
            Case "COLOR", "COL": t = "3"
            Case "EXP", "EXPLOSION": t = "4"
            Case "CRE", "CRECIMIENTO": t = "5"
            Case "BOL", "BOLSILLO": t = "6"
            Case "RS": t = "7"
            Case "WF", "WEAK FOAM": t = "8"
        End Select
        
        ' Traducción Lado
        L = "NO LOC."
        If i <= UBound(arrL) Then
            L = UCase(Trim(arrL(i)))
            Select Case L
                Case "I", "IZQ", "IZQUIERDA", "IZQUIERDO": L = "IZQUIERDA"
                Case "D", "DER", "DERECHA", "DERECHO": L = "DERECHA"
                Case "C", "CEN", "CENTRO": L = "CENTRO"
                Case "A", "AMB", "AMBOS": L = "AMBOS"
                Case "NL", "NO.LOC", "NO LOC", "NO LOC.": L = "NO LOC."
            End Select
        End If
        
        ' Longitud
        lo = "0"
        If i <= UBound(arrLo) Then lo = Replace(Trim(arrLo(i)), ",", ".")
        
        arrTriplets(i) = t & " / " & L & " / " & lo & "m"
    Next i
    
    ' Ordenación Burbuja Lógica
    Dim j As Integer, temp As String
    For i = 0 To count - 1
        For j = i + 1 To count
            If arrTriplets(i) > arrTriplets(j) Then
                temp = arrTriplets(i)
                arrTriplets(i) = arrTriplets(j)
                arrTriplets(j) = temp
            End If
        Next j
    Next i
    
    UnificarYOrdenarTuplas = Join(arrTriplets, " | ")
End Function

' ==============================================================================
' MOTOR BIDIRECCIONAL DE AUDITORÍA (MATRIZ DE LA VERDAD) V2.0
' RAM Optimizada, Lógica de Dominio Intacta.
' ==============================================================================
Sub EjecutarAuditoriaLineaA()
    Dim wsProd As Worksheet, wsAudit As Worksheet, wsAuditProd As Worksheet
    Set wsProd = ThisWorkbook.Sheets("PROD")
    Set wsAudit = ThisWorkbook.Sheets("AUDIT_CORTE")
    Set wsAuditProd = ThisWorkbook.Sheets("AUDIT_PROD")
    
    ' 0. SINCRONIZACIÓN POWER QUERY FORZADA (Bloquea VBA hasta terminar)
    ' Envolvemos en On Error por si cambiaste el nombre de las conexiones
    On Error Resume Next
    With ThisWorkbook.Connections("Consulta - Audit_Corte").OLEDBConnection
        .BackgroundQuery = False
        .Refresh
    End With
    With ThisWorkbook.Connections("Consulta - Audit_Prod").OLEDBConnection
        .BackgroundQuery = False
        .Refresh
    End With
    On Error GoTo 0
    
    ' 1. CONSTRUCCIÓN DE DICCIONARIOS DE VERDAD (AUDITORÍAS)
    Dim dictAudit As Object: Set dictAudit = CreateObject("Scripting.Dictionary")
    Dim dictProd As Object: Set dictProd = CreateObject("Scripting.Dictionary")
    dictAudit.CompareMode = vbTextCompare
    dictProd.CompareMode = vbTextCompare
    
    Dim ultFilaAudit As Long: ultFilaAudit = wsAudit.Cells(wsAudit.Rows.count, 1).End(xlUp).Row
    Dim ultFilaAuditProd As Long: ultFilaAuditProd = wsAuditProd.Cells(wsAuditProd.Rows.count, "A").End(xlUp).Row
    
    Dim i As Long, clave As String
    
    ' Diccionario Corte
    If ultFilaAudit > 1 Then
        Dim datosAudit As Variant: datosAudit = wsAudit.Range("A2:E" & ultFilaAudit).Value
        For i = 1 To UBound(datosAudit)
            clave = Trim(CStr(datosAudit(i, 1) & "")) & "|" & Trim(CStr(datosAudit(i, 2) & ""))
            If Not dictAudit.Exists(clave) Then
                dictAudit.Add clave, UnificarYOrdenarTuplas(CStr(datosAudit(i, 3) & ""), CStr(datosAudit(i, 4) & ""), CStr(datosAudit(i, 5) & ""))
            End If
        Next i
    End If
    
    ' Diccionario Producción
    If ultFilaAuditProd > 1 Then
        Dim datosAuditProd As Variant: datosAuditProd = wsAuditProd.Range("A2:E" & ultFilaAuditProd).Value
        For i = 1 To UBound(datosAuditProd)
            clave = Trim(CStr(datosAuditProd(i, 1) & "")) & "|" & Trim(CStr(datosAuditProd(i, 2) & ""))
            If Not dictProd.Exists(clave) Then
                dictProd.Add clave, UnificarYOrdenarTuplas(CStr(datosAuditProd(i, 3) & ""), CStr(datosAuditProd(i, 4) & ""), CStr(datosAuditProd(i, 5) & ""))
            End If
        Next i
    End If
    
    ' 2. MATRICES DE LECTURA DE PRODUCCIÓN (Para evitar I/O Blasting)
    Dim ultFilaProd As Long: ultFilaProd = wsProd.Cells(wsProd.Rows.count, 2).End(xlUp).Row
    If ultFilaProd < 5 Then Exit Sub
    
    Dim arrDNI As Variant: arrDNI = wsProd.Range("B5:D" & ultFilaProd).Value ' B=1(Nfab), D=3(Bloque)
    Dim arrValores As Variant: arrValores = wsProd.Range("N5:P" & ultFilaProd).Value ' N=1(Tipo), O=2(Lado), P=3(Long)
    
    Dim colAudit As Integer: colAudit = 32 ' AF
    Dim colAuditProd1 As Integer: colAuditProd1 = 33 ' AG
    
    ' LIMPIEZA DE TABLEROS (Intacta)
    Application.ScreenUpdating = False
    With wsProd.Range(wsProd.Cells(5, colAudit), wsProd.Cells(ultFilaProd, colAuditProd1))
        .ClearContents
        .Interior.Pattern = xlNone
        .Font.Bold = False
    End With
    
    ' 3. BUCLE DE CRUCE (MATRIZ DE LA VERDAD)
    Dim colorCelda As Long
    Dim prodUnificado As String, manualUnificado As String
    Dim tieneLineaAPROD As Boolean, tieneLineaAAUDIT As Boolean
    Dim tieneManualPROD As Boolean, existeEnAuditProd As Boolean
    
    For i = 1 To UBound(arrDNI)
        
        clave = Trim(CStr(arrDNI(i, 1) & "")) & "|" & Trim(CStr(arrDNI(i, 3) & ""))
        
        ' Lectura obligatoria de color directo a la celda en Excel (Fila Excel = i + 4, Columna N = 14)
        colorCelda = wsProd.Cells(i + 4, 14).Font.Color
        
        ' --- A. LECTURA Y ESTANDARIZACIÓN LINEA_CORTE_A / MANUAL ---
        If colorCelda <> RGB(0, 0, 0) And colorCelda <> 0 And UCase(Trim(CStr(arrValores(i, 1) & ""))) <> "NO" Then
            tieneLineaAPROD = True
            prodUnificado = UnificarYOrdenarTuplas(CStr(arrValores(i, 1) & ""), CStr(arrValores(i, 2) & ""), CStr(arrValores(i, 3) & ""))
        Else
            tieneLineaAPROD = False
            prodUnificado = ""
        End If
        
        If colorCelda = RGB(0, 0, 0) And UCase(Trim(CStr(arrValores(i, 1) & ""))) <> "NO" Then
            tieneManualPROD = True
            manualUnificado = UnificarYOrdenarTuplas(CStr(arrValores(i, 1) & ""), CStr(arrValores(i, 2) & ""), CStr(arrValores(i, 3) & ""))
        Else
            tieneManualPROD = False
            manualUnificado = ""
        End If
        
        tieneLineaAAUDIT = dictAudit.Exists(clave)
        existeEnAuditProd = dictProd.Exists(clave)
        
        ' --- B. EVALUACIÓN CORTE LINEA_CORTE_A (Col AF) ---
        If Not tieneLineaAPROD And tieneLineaAAUDIT Then
            With wsProd.Cells(i + 4, colAudit)
                .Value = "FALTA INCIDENCIA": .Font.Bold = True: .Interior.Color = RGB(247, 180, 121)
            End With
        ElseIf tieneLineaAPROD And Not tieneLineaAAUDIT Then
            With wsProd.Cells(i + 4, colAudit)
                .Value = "DATO DESLIZADO": .Font.Bold = True: .Interior.Color = RGB(124, 223, 243)
            End With
        ElseIf tieneLineaAPROD And tieneLineaAAUDIT Then
            If prodUnificado = dictAudit(clave) Then
                With wsProd.Cells(i + 4, colAudit)
                    .Value = "OK": .Font.Bold = True: .Interior.Color = RGB(198, 239, 206)
                End With
            Else
                With wsProd.Cells(i + 4, colAudit)
                    .Value = " " & dictAudit(clave): .Font.Bold = True: .Interior.Color = RGB(249, 112, 112)
                End With
            End If
        End If
        
        ' --- C. EVALUACIÓN PRODUCCIÓN (Col AG) ---
        If Not tieneManualPROD And existeEnAuditProd Then
            If colorCelda = RGB(255, 0, 0) Or colorCelda = RGB(68, 134, 252) Then
                With wsProd.Cells(i + 4, colAuditProd1)
                    .Value = "BLOQUE CORTADO": .Font.Bold = True: .Interior.Color = RGB(255, 235, 156)
                End With
            Else
                With wsProd.Cells(i + 4, colAuditProd1)
                    .Value = "FALTA INCIDENCIA": .Font.Bold = True: .Interior.Color = RGB(182, 249, 82)
                End With
            End If
        ElseIf tieneManualPROD And Not existeEnAuditProd Then
            With wsProd.Cells(i + 4, colAuditProd1)
                .Value = "DATO DESLIZADO": .Font.Bold = True: .Interior.Color = RGB(204, 153, 255)
            End With
        ElseIf tieneManualPROD And existeEnAuditProd Then
            If manualUnificado = dictProd(clave) Then
                With wsProd.Cells(i + 4, colAuditProd1)
                    .Value = "OK": .Font.Bold = True: .Interior.Color = RGB(198, 239, 206)
                End With
            Else
                With wsProd.Cells(i + 4, colAuditProd1)
                    .Value = " " & dictProd(clave): .Font.Bold = True: .Interior.Color = RGB(249, 112, 112)
                End With
            End If
        End If
    Next i
    
    Application.ScreenUpdating = True
    
    ' Renderizado Final Estático (Intacto)
    Call ConvertirEnTablasExcel
    Call ConfigurarEncabezados
    Call AjustarRangoTablaExcel(wsProd)
    
    MsgBox "Auditoría completada. Revisar panel AF/AG.", vbInformation, "Check de Datos"
End Sub




Sub BorrarInformeAnalisis()
    ' ==========================================================================
    ' BORRA EL INFORME Y EL BOTÓN TEMPORAL, RESPETANDO LA FILA 1 (Botón Fijo)
    ' E INCLUYE LA DESTRUCCIÓN DE LA HOJA HISTÓRICA DE DENSIDADES
    ' ==========================================================================
    Dim ws As Worksheet
    Dim wsHist As Worksheet
    Set ws = ThisWorkbook.Sheets("ANALISIS")
    
    ' 1. Confirmación de seguridad
    If MsgBox("¿Borrar el informe actual y el registro histórico?", vbYesNo + vbQuestion, "Limpiar") = vbNo Then Exit Sub
    
    ws.Activate
    
    ' 2. BORRADO SEGURO (Hoja Análisis)
    ' Borramos desde la fila 2 hasta el final de la hoja.
    ' Esto elimina títulos (B2, B3), tablas y cualquier dato, respetando la Fila 1.
    ws.Rows("2:" & ws.Rows.count).Clear
    
    ' 3. ELIMINAR EL BOTÓN TEMPORAL (Por su nombre específico)
    On Error Resume Next
    ws.Shapes("btnBorrarTemp").Delete
    On Error GoTo 0
    
    ' 4. DESTRUCCIÓN SILENCIOSA DE LA HOJA HISTÓRICA
    On Error Resume Next
    Set wsHist = ThisWorkbook.Sheets("HISTORICO_DENSIDADES")
    On Error GoTo 0
    
    If Not wsHist Is Nothing Then
        ' Apagamos las alertas nativas de Excel para evitar el pop-up de confirmación
        Application.DisplayAlerts = False
        wsHist.Delete
        Application.DisplayAlerts = True
    End If
    
    
    
    
    '#######################################
    ' DESTRUCCIÓN SILENCIOSA DE LA HOJA HISTÓRICA DE DEBUG
    Dim wsDebug As Worksheet
    On Error Resume Next
    Set wsDebug = ThisWorkbook.Sheets("DEBUG_ENGINE")
    On Error GoTo 0
    If Not wsDebug Is Nothing Then wsDebug.Rows("1:" & wsDebug.Rows.count).Clear
    
    
    ' 5. Posicionarse en A1
    ws.Range("A1").Select

End Sub


' ==============================================================================
' ANALIZA LA DENSIDAD REAL (Columna AC) vs TEÓRICA (Columna E) V3.0 (KNN Predictivo)
' Integra Ancho Objetivo (Col G) para creación de Familias y Promedios.
' ==============================================================================
Sub AnalizarDesviacionDensidad()
    Dim ws As Worksheet: Set ws = ThisWorkbook.Sheets("PROD")
    Dim ultimaFila As Long: ultimaFila = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    If ultimaFila < 5 Then Exit Sub
    
    ' 1. LIMPIEZA INICIAL (Columna AC - Índice 29)
    With ws.Range("AC5:AC" & ultimaFila).Font
        .Color = RGB(0, 0, 0)
        .Bold = False
        .Italic = False
    End With
    
    ' 2. CARGA A MEMORIA RAM
    Dim arrTeorico As Variant: arrTeorico = ws.Range("E5:E" & ultimaFila).Value
    Dim arrAncho As Variant: arrAncho = ws.Range("G5:G" & ultimaFila).Value ' Ancho Objetivo
    Dim arrReal As Variant: arrReal = ws.Range("AC5:AC" & ultimaFila).Value
    
    ' 3. FASE DE ENTRENAMIENTO (Aprender de los Vecinos)
    Dim dictPromedios As Object: Set dictPromedios = CreateObject("Scripting.Dictionary")
    dictPromedios.CompareMode = vbTextCompare
    
    Dim i As Long, kFam As String
    For i = 1 To UBound(arrTeorico)
        If IsNumeric(arrReal(i, 1)) And arrReal(i, 1) <> "" Then
            kFam = UCase(Trim(arrTeorico(i, 1))) & "|" & val(Replace(CStr(arrAncho(i, 1)), ",", "."))
            If Not dictPromedios.Exists(kFam) Then
                dictPromedios.Add kFam, Array(CDbl(arrReal(i, 1)), 1) ' [Suma, Conteo]
            Else
                Dim temp As Variant: temp = dictPromedios(kFam)
                temp(0) = temp(0) + CDbl(arrReal(i, 1)): temp(1) = temp(1) + 1
                dictPromedios(kFam) = temp
            End If
        End If
    Next i
    
    Dim k As Variant
    For Each k In dictPromedios.keys
        dictPromedios(k) = dictPromedios(k)(0) / dictPromedios(k)(1) ' Media final
    Next k
    
    ' 4. FASE DE IMPUTACIÓN Y ALERTAS
    Dim rngParaPintar As Range: Set rngParaPintar = Nothing
    Dim rngVecinos As Range: Set rngVecinos = Nothing
    Dim valTeorico As Double, valReal As Double, umbral As Double
    
    For i = 1 To UBound(arrTeorico)
        kFam = UCase(Trim(arrTeorico(i, 1))) & "|" & val(Replace(CStr(arrAncho(i, 1)), ",", "."))
        valTeorico = val(Replace(Trim(CStr(arrTeorico(i, 1) & "")), ",", "."))
        
        If IsNumeric(arrReal(i, 1)) And arrReal(i, 1) <> "" Then
            ' DATO REAL: Lógica estricta de alarmas
            valReal = CDbl(arrReal(i, 1))
            If valTeorico > 0 Then
                umbral = IIf(valTeorico >= 26, valTeorico - 0.2, valTeorico - 0.4)
                If valReal > umbral Then
                    If rngParaPintar Is Nothing Then Set rngParaPintar = ws.Cells(i + 4, 29) Else Set rngParaPintar = Union(rngParaPintar, ws.Cells(i + 4, 29))
                End If
            End If
        Else
            ' SIN DATO: Imputación de Vecinos
            If dictPromedios.Exists(kFam) Then
                arrReal(i, 1) = Round(dictPromedios(kFam), 1)
                If rngVecinos Is Nothing Then Set rngVecinos = ws.Cells(i + 4, 29) Else Set rngVecinos = Union(rngVecinos, ws.Cells(i + 4, 29))
            End If
        End If
    Next i
    
    ' 5. VOLCADO Y PINTADO BATCH
    Application.ScreenUpdating = False
    ws.Range("AC5:AC" & ultimaFila).Value = arrReal
    
    If Not rngVecinos Is Nothing Then
        With rngVecinos.Font
            .Color = RGB(0, 112, 192) ' Azul elegante para estimaciones
            .Italic = True
        End With
    End If
    If Not rngParaPintar Is Nothing Then
        With rngParaPintar.Font
            .Color = RGB(255, 0, 0) ' Alarma en rojo puro
            .Bold = True
            .Italic = False
        End With
    End If
    Application.ScreenUpdating = True
End Sub


' ==============================================================================
' ANALIZA LA DUREZA REAL (Columna AD) vs ESTÁNDAR V3.0 (KNN Predictivo)
' ==============================================================================
Sub AnalizarDesviacionDureza()
    Dim wsProd As Worksheet: Set wsProd = ThisWorkbook.Sheets("PROD")
    Dim wsStatic As Worksheet: Set wsStatic = ThisWorkbook.Sheets("STATIC")
    
    Dim ultFilaProd As Long: ultFilaProd = wsProd.Cells(wsProd.Rows.count, 1).End(xlUp).Row
    If ultFilaProd < 5 Then Exit Sub
    
    With wsProd.Range("AD5:AD" & ultFilaProd).Font
        .Color = RGB(0, 0, 0): .Bold = False: .Italic = False
    End With
    
    ' 1. CARGAR TOLERANCIAS ESTATÍSTICAS
    Dim dictDatos As Object: Set dictDatos = CreateObject("Scripting.Dictionary")
    dictDatos.CompareMode = vbTextCompare
    Dim ultFilaStatic As Long: ultFilaStatic = wsStatic.Cells(wsStatic.Rows.count, 2).End(xlUp).Row
    If ultFilaStatic >= 5 Then
        Dim arrStatic As Variant: arrStatic = wsStatic.Range("B5:D" & ultFilaStatic).Value
        Dim k As Long
        For k = 1 To UBound(arrStatic)
            If Trim(CStr(arrStatic(k, 1) & "")) <> "" And IsNumeric(arrStatic(k, 2)) And IsNumeric(arrStatic(k, 3)) Then
                dictDatos.Add UCase(Trim(CStr(arrStatic(k, 1)))), Array(CDbl(arrStatic(k, 2)), CDbl(arrStatic(k, 3)))
            End If
        Next k
    End If
    
    ' 2. CARGA A MEMORIA Y ENTRENAMIENTO DE VECINOS
    Dim arrProdDensidad As Variant: arrProdDensidad = wsProd.Range("E5:E" & ultFilaProd).Value
    Dim arrAncho As Variant: arrAncho = wsProd.Range("G5:G" & ultFilaProd).Value
    Dim arrProdDureza As Variant: arrProdDureza = wsProd.Range("AD5:AD" & ultFilaProd).Value
    
    Dim dictPromedios As Object: Set dictPromedios = CreateObject("Scripting.Dictionary")
    dictPromedios.CompareMode = vbTextCompare
    
    Dim i As Long, kFam As String
    For i = 1 To UBound(arrProdDensidad)
        If IsNumeric(arrProdDureza(i, 1)) And arrProdDureza(i, 1) <> "" Then
            kFam = UCase(Trim(arrProdDensidad(i, 1))) & "|" & val(Replace(CStr(arrAncho(i, 1)), ",", "."))
            If Not dictPromedios.Exists(kFam) Then
                dictPromedios.Add kFam, Array(CDbl(arrProdDureza(i, 1)), 1)
            Else
                Dim temp As Variant: temp = dictPromedios(kFam)
                temp(0) = temp(0) + CDbl(arrProdDureza(i, 1)): temp(1) = temp(1) + 1
                dictPromedios(kFam) = temp
            End If
        End If
    Next i
    
    Dim key As Variant
    For Each key In dictPromedios.keys
        dictPromedios(key) = dictPromedios(key)(0) / dictPromedios(key)(1)
    Next key
    
    ' 3. FASE DE IMPUTACIÓN Y ALERTAS
    Dim rngRojo As Range: Set rngRojo = Nothing
    Dim rngAzul As Range: Set rngAzul = Nothing
    Dim rngVecinos As Range: Set rngVecinos = Nothing
    Dim durezaReal As Double, densActual As String
    
    For i = 1 To UBound(arrProdDensidad)
        densActual = UCase(Trim(CStr(arrProdDensidad(i, 1) & "")))
        kFam = densActual & "|" & val(Replace(CStr(arrAncho(i, 1)), ",", "."))
        
        If IsNumeric(arrProdDureza(i, 1)) And arrProdDureza(i, 1) <> "" Then
            ' DATO REAL
            If dictDatos.Exists(densActual) Then
                durezaReal = CDbl(arrProdDureza(i, 1))
                Dim limiteSuperior As Double: limiteSuperior = dictDatos(densActual)(0) + dictDatos(densActual)(1)
                Dim limiteInferior As Double: limiteInferior = dictDatos(densActual)(0) - dictDatos(densActual)(1)
                
                If durezaReal > limiteSuperior Then
                    If rngRojo Is Nothing Then Set rngRojo = wsProd.Cells(i + 4, 30) Else Set rngRojo = Union(rngRojo, wsProd.Cells(i + 4, 30))
                ElseIf durezaReal < limiteInferior Then
                    If rngAzul Is Nothing Then Set rngAzul = wsProd.Cells(i + 4, 30) Else Set rngAzul = Union(rngAzul, wsProd.Cells(i + 4, 30))
                End If
            End If
        Else
            ' DATO INFERIDO (Vecino)
            If dictPromedios.Exists(kFam) Then
                arrProdDureza(i, 1) = Round(dictPromedios(kFam), 1)
                If rngVecinos Is Nothing Then Set rngVecinos = wsProd.Cells(i + 4, 30) Else Set rngVecinos = Union(rngVecinos, wsProd.Cells(i + 4, 30))
            End If
        End If
    Next i
    
    ' 4. APLICAR BATCH
    Application.ScreenUpdating = False
    wsProd.Range("AD5:AD" & ultFilaProd).Value = arrProdDureza
    
    If Not rngVecinos Is Nothing Then
        With rngVecinos.Font
            .Color = RGB(0, 112, 192): .Italic = True
        End With
    End If
    If Not rngRojo Is Nothing Then
        With rngRojo.Font
            .Color = RGB(255, 0, 0): .Bold = True: .Italic = False
        End With
    End If
    If Not rngAzul Is Nothing Then
        With rngAzul.Font
            .Color = RGB(0, 0, 255): .Bold = True: .Italic = False
        End With
    End If
    Application.ScreenUpdating = True
End Sub




Sub EnfocarUltimoDiaProduccion(ws As Worksheet)
' ==============================================================================
' UX: Hace scroll automático hasta el inicio del último día registrado
' ==============================================================================
    Dim ultimaFila As Long
    Dim ultimaFecha As Double
    Dim filaInicioDia As Variant ' Variant para capturar posibles errores de Match
    
    ' 1. Buscar la última fila con datos
    ultimaFila = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    If ultimaFila < 5 Then Exit Sub ' Si está vacía, no hacemos nada
    
    ' 2. Obtener la fecha más reciente (la que está al final del todo)
    ' Usamos .Value2 para trabajar con el número de serie de la fecha (más seguro)
    ultimaFecha = ws.Cells(ultimaFila, 1).Value2
    
    ' 3. Encontrar la PRIMERA fila donde aparece esa fecha
    ' Application.Match devuelve la posición de la primera coincidencia
    ' Buscamos en la Columna 1 (A:A) entera.
    On Error Resume Next
    filaInicioDia = Application.Match(ultimaFecha, ws.Columns(1), 0)
    On Error GoTo 0
    
    ' 4. Ejecutar el Scroll
    If IsNumeric(filaInicioDia) Then
        ws.Activate
        
        ' Application.Goto con Scroll:=True fuerza a que esa celda
        ' se coloque en la esquina superior izquierda de la ventana visible.
        Application.GoTo Reference:=ws.Cells(filaInicioDia, 1), Scroll:=True
        
        ' Seleccionamos la fila entera para resaltar el inicio del día
        ws.Rows(filaInicioDia).Select
        
        ' Opcional: Seleccionar solo la celda A para no "pintar" toda la fila de gris selección
        ' ws.Cells(filaInicioDia, 1).Select
    End If

End Sub


Sub InicializarIncidenciasPorDefecto()
' ==============================================================================
' FRANCOTIRADOR M-P: Rellena solo huecos vacíos en Incidencias
' M-O: "NO" | P: 0
' ==============================================================================
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("PROD")
    
    Dim ultimaFila As Long
    ' Calculamos la última fila basándonos en la Columna A (que siempre tiene datos)
    ultimaFila = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    
    ' Si no hay datos (solo encabezados), salimos para no romper nada
    If ultimaFila < 5 Then Exit Sub
    
    ' Desactivar alertas y errores momentáneamente
    ' (Si no hay celdas vacías, SpecialCells daría error sin esto)
    On Error Resume Next
    Application.ScreenUpdating = False
    
    ' 1. GRUPO TEXTO: Columnas M, N, O (Grietas, Tipo, Lado)
    ' Definimos el rango exacto desde M5 hasta O[Final]
    ' Solo disparamos a las celdas vacías (xlCellTypeBlanks)
    ws.Range("M5:O" & ultimaFila).SpecialCells(xlCellTypeBlanks).Value = "NO"
    
    ' 2. GRUPO NUMÉRICO: Columna P (Longitud)
    ' Definimos el rango exacto desde P5 hasta P[Final]
    ws.Range("P5:P" & ultimaFila).SpecialCells(xlCellTypeBlanks).Value = 0
    
    
    ' 3. GRUPO PARADAS MANUALES: Columna X
    ' Rellenar huecos con 0
    ws.Range("X5:X" & ultimaFila).SpecialCells(xlCellTypeBlanks).Value = 0
    
    Application.ScreenUpdating = True
    On Error GoTo 0
    
    Debug.Print "Relleno de seguridad completado en rango M-P, y Col X."
End Sub





' ==============================================================================
' CÁLCULO DE DELTAS OPTIMIZADO (ARRAYS + STATE PASSING + FILTRO DE PARADAS) V2.3
' ==============================================================================
Sub CalcularDeltasOptimizado(ws As Worksheet, ultimaFila As Long)
    If ultimaFila < 6 Then Exit Sub
    
    Dim esSimulacion As Boolean
    Dim mapa() As Long
    mapa = ObtenerMapaPunteros(ws, ultimaFila, esSimulacion)
    
    Dim datosEntrada As Variant
    datosEntrada = ws.Range("A5:X" & ultimaFila).Value
    Dim numFilas As Long: numFilas = UBound(datosEntrada, 1)
    
    Dim datosSalida() As Variant
    ReDim datosSalida(1 To numFilas, 1 To 4)
    
    Dim k As Long, i As Long, prev_i As Long
    Dim densActual As Double, densAnt As Double
    Dim vacioActual As Double, vacioAnt As Double
    Dim anchoActual As Double, anchoAnt As Double
    Dim colorActual As String, colorAnt As String
    Dim fechaActual As String, fechaAnt As String
    Dim esViscoActual As Boolean, esViscoAnt As Boolean
    Dim densidadTextoActual As String
    Dim valXAnt As Double
    Dim vinoDeParada As Boolean
    
    i = mapa(1)
    datosSalida(i, 1) = 0
    datosSalida(i, 2) = 0
    datosSalida(i, 3) = "NO"
    datosSalida(i, 4) = 0
    
    fechaAnt = Trim(CStr(datosEntrada(i, 1) & ""))
    densidadTextoActual = CStr(datosEntrada(i, 5) & "")
    esViscoAnt = EsViscoPuraDesperdicios(densidadTextoActual)
    densAnt = val(Replace(densidadTextoActual, ",", "."))
    vacioAnt = val(Replace(CStr(datosEntrada(i, 8) & ""), ",", "."))
    colorAnt = Trim(UCase(CStr(datosEntrada(i, 6) & "")))
    anchoAnt = val(Replace(CStr(datosEntrada(i, 7) & ""), ",", "."))
    
    For k = 2 To numFilas
        i = mapa(k)
        prev_i = mapa(k - 1)
        
        fechaActual = Trim(CStr(datosEntrada(i, 1) & ""))
        densidadTextoActual = CStr(datosEntrada(i, 5) & "")
        esViscoActual = EsViscoPuraDesperdicios(densidadTextoActual)
        
        densActual = val(Replace(densidadTextoActual, ",", "."))
        vacioActual = val(Replace(CStr(datosEntrada(i, 8) & ""), ",", "."))
        colorActual = Trim(UCase(CStr(datosEntrada(i, 6) & "")))
        anchoActual = val(Replace(CStr(datosEntrada(i, 7) & ""), ",", "."))
        
        valXAnt = 0#
        If IsNumeric(datosEntrada(prev_i, 24)) And Not IsEmpty(datosEntrada(prev_i, 24)) Then
            valXAnt = val(Replace(CStr(datosEntrada(prev_i, 24)), ",", "."))
        End If
        
        vinoDeParada = (valXAnt > 0.0001)
        
        If (fechaActual <> fechaAnt) Or (esViscoActual <> esViscoAnt) Or vinoDeParada Then
            datosSalida(i, 1) = 0
            datosSalida(i, 2) = 0
            datosSalida(i, 3) = "NO"
            datosSalida(i, 4) = 0
        Else
            datosSalida(i, 1) = Abs(densActual - densAnt)
            datosSalida(i, 2) = Abs(vacioActual - vacioAnt)
            datosSalida(i, 3) = IIf(colorActual = colorAnt, "NO", "SI")
            datosSalida(i, 4) = Abs(anchoActual - anchoAnt)
        End If
        
        fechaAnt = fechaActual
        esViscoAnt = esViscoActual
        densAnt = densActual
        vacioAnt = vacioActual
        colorAnt = colorActual
        anchoAnt = anchoActual
    Next k
    
    Application.ScreenUpdating = False
    With ws.Range("I5").Resize(numFilas, 4)
        .Value = datosSalida
        .Font.ColorIndex = xlAutomatic
        .Font.Bold = False
    End With
    Application.ScreenUpdating = True
End Sub




' ==============================================================================
' MOTOR MAESTRO UNIFICADO DE DESPERDICIOS Y CAMBIOS V4.0
' Optimizado: Eliminación del ancla "55" para ratio de bloques diarios.
' Dependencia absoluta de la producción real contada.
' ==============================================================================
Sub CalcularEcosistemaDesperdicios(ws As Worksheet, ultimaFila As Long)
   
    If ultimaFila < 5 Then Exit Sub
   
    Dim esSimulacion As Boolean
    Dim mapa() As Long
    mapa = ObtenerMapaPunteros(ws, ultimaFila, esSimulacion)
   
    ' 1. CARGA ÚNICA A MEMORIA RAM
    Dim rangoDatos As Variant
    rangoDatos = ws.Range("A5:AE" & ultimaFila).Value
    Dim numFilas As Long: numFilas = UBound(rangoDatos, 1)
   
    Dim resDesp() As Variant: ReDim resDesp(1 To numFilas, 1 To 3)
    Dim resAcum() As Variant: ReDim resAcum(1 To numFilas, 1 To 4)
   
    Dim dictTotalesDia As Object
    Set dictTotalesDia = CreateObject("Scripting.Dictionary")
   
    ' Llenamos el diccionario con un Array(MetrosTotales, BloquesTotales) por cada día
    Call CalcularTotalesPorDia(rangoDatos, dictTotalesDia)
   
    ' 3. VARIABLES DE MÁQUINA DE ESTADOS
    Dim k As Long, i As Long, sigIndex As Long
    Dim fechaActual As Date, fechaAnterior As Date, fechaSiguiente As Date
    Dim densActual As String, esViscoActual As Boolean
    Dim esViscoAnterior As Boolean, esViscoSiguiente As Boolean
   
    Dim despManualActual As Double, despManualAnterior As Double
    Dim maxDesperdicio As Double, sumaDesperdicioDia As Double, metrosTotalesDia As Double
    Dim eventosCambioAcumulados As Double, bloquesDia As Double
    Dim tiposCambio As String, etiquetaFin As String
    Dim simultaneidad As Integer
    Dim dVacio As Double, dAncho As Double, dColor As String
    Dim despVacio As Double, despAncho As Double, despColor As Double
   
    Dim esInicioDia As Boolean, esFinDia As Boolean
    Dim vieneDeParada As Boolean, cambioTipo As Boolean
   
    fechaAnterior = 0
    despManualAnterior = 0
    esViscoAnterior = False
    sumaDesperdicioDia = 0
    eventosCambioAcumulados = 0
   
    ' 4. BUCLE DE PASADA ÚNICA
    For k = 1 To numFilas
       i = mapa(k)
       
       If IsDate(rangoDatos(i, 1)) Then fechaActual = Int(CDate(rangoDatos(i, 1))) Else fechaActual = 0
       densActual = Trim(CStr(rangoDatos(i, 5) & ""))
       esViscoActual = EsViscoPuraDesperdicios(densActual)
       despManualActual = SafeDbl(rangoDatos(i, 24))
       
       esInicioDia = (k = 1) Or (fechaActual <> fechaAnterior)
       
       If k = numFilas Then
           esFinDia = True
           esViscoSiguiente = esViscoActual
       Else
           sigIndex = mapa(k + 1)
           If IsDate(rangoDatos(sigIndex, 1)) Then fechaSiguiente = Int(CDate(rangoDatos(sigIndex, 1))) Else fechaSiguiente = 0
           esFinDia = (fechaActual <> fechaSiguiente)
           esViscoSiguiente = EsViscoPuraDesperdicios(Trim(CStr(rangoDatos(sigIndex, 5) & "")))
       End If
       
       vieneDeParada = (despManualAnterior > 0) And Not esInicioDia
       cambioTipo = (esViscoActual <> esViscoAnterior) And Not esInicioDia
       
       If esInicioDia Then
           sumaDesperdicioDia = 0: eventosCambioAcumulados = 0
           If dictTotalesDia.Exists(fechaActual) Then
               Dim arrMetricasDia As Variant
               arrMetricasDia = dictTotalesDia(fechaActual)
               metrosTotalesDia = arrMetricasDia(0)
               ' AQUÍ HEMOS MATADO AL "55". Ahora leemos los bloques reales que hubo ese día.
               bloquesDia = arrMetricasDia(1)
           Else
               metrosTotalesDia = 1: bloquesDia = 1
           End If
       End If
       
       maxDesperdicio = 0: tiposCambio = "": simultaneidad = 0
       
       If esInicioDia Then
           maxDesperdicio = 5: tiposCambio = "ARRANQUE DIA"
       ElseIf vieneDeParada Then
           maxDesperdicio = 5: tiposCambio = "ARRANQUE"
       ElseIf cambioTipo Then
           maxDesperdicio = 5
           If esViscoActual Then tiposCambio = "ARRANQUE VISCO" Else tiposCambio = "ARRANQUE CONV."
       Else
           dVacio = SafeDbl(rangoDatos(i, 10))
           dColor = Trim(UCase(CStr(rangoDatos(i, 11) & "")))
           dAncho = SafeDbl(rangoDatos(i, 12))
           despVacio = 0: despAncho = 0: despColor = 0
       
           If dVacio > 0 Then
               simultaneidad = simultaneidad + 1
               If dVacio <= 50 Then
                   despVacio = 4
                   tiposCambio = "VACIO[0,50]"
               ElseIf dVacio <= 100 Then
                   despVacio = 6
                   tiposCambio = "VACIO(50,100]"
               ElseIf dVacio <= 200 Then
                   despVacio = 10
                   tiposCambio = "VACIO(100,200]"
               Else
                   despVacio = 20
                   tiposCambio = "VACIO>200"
               End If
           End If
           
           If dAncho > 0 Then
               simultaneidad = simultaneidad + 1
               despAncho = 2
               If tiposCambio = "" Then tiposCambio = "ANCHO" Else tiposCambio = tiposCambio & " / ANCHO"
           End If
           
           If dColor = "SI" Then
               simultaneidad = simultaneidad + 1
               despColor = 3
               If tiposCambio = "" Then tiposCambio = "COLOR" Else tiposCambio = tiposCambio & " / COLOR"
           End If
           
           If despVacio > maxDesperdicio Then maxDesperdicio = despVacio
           If despAncho > maxDesperdicio Then maxDesperdicio = despAncho
           If despColor > maxDesperdicio Then maxDesperdicio = despColor
           
           If tiposCambio = "" Then tiposCambio = "SIN CAMBIO"
       End If
       
       If despManualActual > 0 Then
           maxDesperdicio = maxDesperdicio + despManualActual
           If tiposCambio = "SIN CAMBIO" Then tiposCambio = "PARADA" Else tiposCambio = tiposCambio & " / PARADA"
       End If
       
       If esFinDia Then
           maxDesperdicio = maxDesperdicio + 5
           If tiposCambio = "SIN CAMBIO" Then tiposCambio = "FIN DIA" Else tiposCambio = tiposCambio & " / FIN DIA"
       ElseIf esViscoActual <> esViscoSiguiente Then
           maxDesperdicio = maxDesperdicio + 5
           If esViscoActual Then etiquetaFin = "FIN VISCO" Else etiquetaFin = "FIN CONV."
           If tiposCambio = "SIN CAMBIO" Then tiposCambio = etiquetaFin Else tiposCambio = tiposCambio & " / " & etiquetaFin
       End If
       
       sumaDesperdicioDia = sumaDesperdicioDia + maxDesperdicio
       If simultaneidad >= 1 Then eventosCambioAcumulados = eventosCambioAcumulados + 1
       
       resDesp(i, 1) = maxDesperdicio: resDesp(i, 2) = tiposCambio: resDesp(i, 3) = simultaneidad
       resAcum(i, 1) = sumaDesperdicioDia
       If metrosTotalesDia > 0 Then resAcum(i, 2) = sumaDesperdicioDia / metrosTotalesDia Else resAcum(i, 2) = 0
       resAcum(i, 3) = eventosCambioAcumulados
       If bloquesDia > 0 Then resAcum(i, 4) = eventosCambioAcumulados / bloquesDia Else resAcum(i, 4) = 0
       
       fechaAnterior = fechaActual: despManualAnterior = despManualActual: esViscoAnterior = esViscoActual
    Next k
   
    ' 5. INYECCIÓN DIVIDIDA
    Application.ScreenUpdating = False
   
    ws.Range("U5").Resize(numFilas, 3).Value = resDesp
    ws.Range("Y5").Resize(numFilas, 4).Value = resAcum
   
    ws.Range("U5:U" & ultimaFila).NumberFormat = "0.0 ""m"""
    ws.Range("V5:W" & ultimaFila).HorizontalAlignment = xlCenter
    ws.Range("Y5:Y" & ultimaFila).NumberFormat = "0.0 ""m"""
    ws.Range("Z5:Z" & ultimaFila).NumberFormat = "0.00%"
    ws.Range("AA5:AA" & ultimaFila).NumberFormat = "0"
    ws.Range("AB5:AB" & ultimaFila).NumberFormat = "0.00%"
   
    ws.Range("U5:W" & ultimaFila).Font.ColorIndex = xlAutomatic
    ws.Range("Y5:AB" & ultimaFila).Font.ColorIndex = xlAutomatic
    ws.Range("U5:W" & ultimaFila).Font.Bold = False
    ws.Range("Y5:AB" & ultimaFila).Font.Bold = False
   
    Application.ScreenUpdating = True
 
End Sub

' ==============================================================================
' FUNCIONES AUXILIARES
' ==============================================================================
Private Function SafeDbl(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        SafeDbl = val(Replace(CStr(v), ",", "."))
    Else
        SafeDbl = 0
    End If
End Function


Private Function EsViscoPuraDesperdicios(ByVal dens As String) As Boolean
    Dim dU As String: dU = UCase(Trim(dens))
    ' Excluir explícitamente HR_35 para que en Eventos (Col V) siga siendo CONV.
    If InStr(1, dU, "HR_35") > 0 Then
        EsViscoPuraDesperdicios = False
    Else
        EsViscoPuraDesperdicios = EsViscoelasticaPorDensidad(dU)
    End If
End Function

' ==============================================================================
' FUNCIÓN AUXILIAR BLINDADA: Metros Acumulados y Conteo Real de Bloques por Día
' ==============================================================================
Private Sub CalcularTotalesPorDia(ByVal datos As Variant, ByRef dict As Object)
    Dim i As Long
    Dim fec As Date
    Dim mDia As Double
    Dim bloqueConteo As Integer
    Dim arrEstado As Variant
    
    ' DICCIONARIO ADUANA: Para no contar el mismo bloque dos veces (Filas fantasma)
    Dim dictDNI As Object
    Set dictDNI = CreateObject("Scripting.Dictionary")
    Dim claveDNI As String
    
    For i = 1 To UBound(datos, 1)
        If IsDate(datos(i, 1)) Then
            fec = Int(CDate(datos(i, 1)))
            
            ' 1. Sumamos los metros (sean de un bloque entero o un trozo de fila fantasma)
            mDia = ParsearDerramesLocal(CStr(datos(i, 31) & ""))
            
            ' 2. Control de Aduana para el conteo de bloques (Fab = Col 2, Blq = Col 4)
            claveDNI = Trim(CStr(datos(i, 2) & "")) & "|" & Trim(CStr(datos(i, 4) & ""))
            
            If Not dictDNI.Exists(claveDNI) And Trim(CStr(datos(i, 2) & "")) <> "" Then
                dictDNI.Add claveDNI, True
                bloqueConteo = 1 ' Es la primera vez que vemos este bloque hoy
            Else
                bloqueConteo = 0 ' Es una fila fantasma, sumamos metros pero NO bloques
            End If
            
            ' 3. Almacenamiento en el diccionario del día
            If Not dict.Exists(fec) Then
                dict.Add fec, Array(mDia, bloqueConteo)
            Else
                arrEstado = dict(fec)
                arrEstado(0) = arrEstado(0) + mDia
                arrEstado(1) = arrEstado(1) + bloqueConteo
                dict(fec) = arrEstado
            End If
        End If
    Next i
    
    Set dictDNI = Nothing
End Sub


' ==============================================================================
' MOTOR UNIFICADO DE MÉTRICAS ACUMULADAS: DIARIA Y POR LOTE V3.0
' Col Q, R: Metros y % Acumulado por Lote (NºFab)
' Col S, T: Metros y % Acumulado por Día (Fecha)
' NOVEDAD V3.0: Eliminación de Magic Numbers (55). Mapeo de volumen de lote
' real mediante suma de Columna AE (Derrames).
' ==============================================================================
Sub CalcularMetricasAcumuladas(ws As Worksheet, ultimaFila As Long)
   
    If ultimaFila < 5 Then Exit Sub
   
    ' 1. CARGA DE DATOS A MEMORIA RAM
    ' Expandimos la lectura hasta la Columna AE (31) para atrapar el Derrame Real
    Dim rangoEntrada As Variant
    rangoEntrada = ws.Range("A5:AE" & ultimaFila).Value
    Dim numFilas As Long: numFilas = UBound(rangoEntrada, 1)
   
    ' Preparamos una única matriz de salida para las 4 columnas consecutivas (Q, R, S, T)
    ' Índice 1=Q (Metros Lote), 2=R (% Lote), 3=S (Metros Día), 4=T (% Día)
    Dim resultados() As Variant
    ReDim resultados(1 To numFilas, 1 To 4)
   
    ' ==========================================================================
    ' 2. MAPEO PREVIO DE TOTALES (Diccionarios en RAM para O(1) Access)
    ' ==========================================================================
    Dim dictTotalesDia As Object
    Set dictTotalesDia = CreateObject("Scripting.Dictionary")
   
    ' Reutilizamos tu función auxiliar evolucionada para los días
    Call CalcularTotalesPorDia(rangoEntrada, dictTotalesDia)
   
    ' NUEVO: Diccionario para mapear los metros teóricos REALES de cada Lote (DNI)
    Dim dictTotalesLote As Object
    Set dictTotalesLote = CreateObject("Scripting.Dictionary")
   
    Dim j As Long
    Dim tempNFab As String, tempAE As Double
    For j = 1 To numFilas
        tempNFab = Trim(CStr(rangoEntrada(j, 2) & "")) ' Col B (NºFab)
        If tempNFab <> "" Then
            ' Sumamos usando tu parser local para decodificar cadenas "25 / 30"
            tempAE = ParsearDerramesLocal(CStr(rangoEntrada(j, 31) & ""))
            If Not dictTotalesLote.Exists(tempNFab) Then
                dictTotalesLote.Add tempNFab, tempAE
            Else
                dictTotalesLote(tempNFab) = dictTotalesLote(tempNFab) + tempAE
            End If
        End If
    Next j
   
    ' ==========================================================================
    ' 3. BUCLE DE PASADA ÚNICA (MÁQUINA DE ESTADOS PARALELA)
    ' ==========================================================================
    Dim i As Long
    Dim fechaActual As String, fechaAnterior As String
    Dim fabActual As String, fabAnterior As String
   
    Dim sumaAcumDia As Double, metrosTotalesDia As Double
    Dim sumaAcumLote As Double, metrosTotalesLote As Double
    Dim longitudFilaActual As Double
    Dim textoLongitud As String
   
    fechaAnterior = ""
    fabAnterior = ""
    sumaAcumDia = 0
    sumaAcumLote = 0
   
    For i = 1 To numFilas
       
        fechaActual = Trim(CStr(rangoEntrada(i, 1) & ""))  ' Col A
        fabActual = Trim(CStr(rangoEntrada(i, 2) & ""))    ' Col B
        textoLongitud = Trim(CStr(rangoEntrada(i, 16) & "")) ' Col P (Metros Desperdicio Manual)
       
        ' Extraemos la longitud física real de la fila actual (Desperdicio)
        longitudFilaActual = SumarLongitudesEmpaquetadas(textoLongitud)
       
        ' --- MÁQUINA DE ESTADO A: CONTROL DIARIO (Columnas S y T) ---
        If fechaActual <> fechaAnterior Then
            sumaAcumDia = 0 ' Reset acumulador diario
           
            ' Extraemos el objetivo diario (el array devuelve metros y conteo, cogemos metros(0))
            If dictTotalesDia.Exists(CDate(fechaActual)) Then
                ' Protección por si la función devuelve Array o Double
                If IsArray(dictTotalesDia(CDate(fechaActual))) Then
                    metrosTotalesDia = dictTotalesDia(CDate(fechaActual))(0)
                Else
                    metrosTotalesDia = dictTotalesDia(CDate(fechaActual))
                End If
            Else
                metrosTotalesDia = 1 ' Protección anti-división por cero
            End If
            fechaAnterior = fechaActual
        End If
       
        sumaAcumDia = sumaAcumDia + longitudFilaActual
        resultados(i, 3) = sumaAcumDia ' Guardar en S
        If metrosTotalesDia > 0 Then
           resultados(i, 4) = sumaAcumDia / metrosTotalesDia 'Guardar en T
        Else
           resultados(i, 4) = 0
        End If
        
        
       
        ' --- MÁQUINA DE ESTADO B: CONTROL DE LOTE / NºFAB (Columnas Q y R) ---
        If fabActual <> fabAnterior Then
            sumaAcumLote = 0 ' Reset acumulador de lote
           
            ' AQUÍ HEMOS MATADO AL "55"
            ' En lugar de numBloques * 55, leemos el diccionario con la sumatoria real de la Columna AE
            If dictTotalesLote.Exists(fabActual) Then
                metrosTotalesLote = dictTotalesLote(fabActual)
                If metrosTotalesLote <= 0 Then metrosTotalesLote = 1 ' Anti Div/0
            Else
                metrosTotalesLote = 1
            End If
           
            fabAnterior = fabActual
        End If
       
        sumaAcumLote = sumaAcumLote + longitudFilaActual
        resultados(i, 1) = sumaAcumLote ' Guardar en Q
        If metrosTotalesLote > 0 Then
              resultados(i, 2) = sumaAcumLote / metrosTotalesLote ' Guardar en R
        Else
              resultados(i, 2) = 0
        End If
        
       
    Next i
   
    ' ==========================================================================
    ' 5. VOLCADO MASIVO SÍNCRONO A LA HOJA DE EXCEL
    ' ==========================================================================
    Application.ScreenUpdating = False
   
    With ws.Range("Q5").Resize(numFilas, 4)
        .Value = resultados
        .Font.Bold = False
       
        .Columns(1).NumberFormat = "0.00 ""m""" ' Q: Metros Lote
        .Columns(2).NumberFormat = "0.00%"      ' R: % Lote
        .Columns(3).NumberFormat = "0.00 ""m""" ' S: Metros Día
        .Columns(4).NumberFormat = "0.00%"      ' T: % Día
    End With
   
    ' 6. FORMATEO CONDICIONAL INTEGRADO ANTI-BASURA
    Dim rangosPorcentaje As Variant, rngCelda As Range
    rangosPorcentaje = Array("R5:R" & ultimaFila, "T5:T" & ultimaFila)
   
    Dim idxFormat As Integer
    For idxFormat = LBound(rangosPorcentaje) To UBound(rangosPorcentaje)
        Set rngCelda = ws.Range(CStr(rangosPorcentaje(idxFormat)))
        rngCelda.FormatConditions.Delete
       
        With rngCelda.FormatConditions.Add(Type:=xlCellValue, Operator:=xlGreater, Formula1:="=0,5")
            .Font.Color = RGB(255, 0, 0)
            .Font.Bold = True
        End With
    Next idxFormat
   
    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' FUNCIÓN AUXILIAR EVOLUCIONADA: PROCESAMIENTO VECTORIAL DE CADENAS MÚLTIPLES
' ==============================================================================
Private Function SumarLongitudesEmpaquetadas(texto As String) As Double
    Dim textoLimpio As String
    textoLimpio = Trim(texto)
    
    ' Casos base de descarte rápido para evitar llamadas pesadas del motor de strings
    If textoLimpio = "" Or textoLimpio = "NO" Or textoLimpio = "0" Then
        SumarLongitudesEmpaquetadas = 0
        Exit Function
    End If
    
    ' Si es una magnitud numérica estándar limpia, convertimos directo mediante C nativo
    If IsNumeric(textoLimpio) Then
        SumarLongitudesEmpaquetadas = val(Replace(textoLimpio, ",", "."))
        Exit Function
    End If
    
    ' Si el sistema detecta un empaquetamiento mixto por barras de corte "/"
    If InStr(textoLimpio, "/") > 0 Then
        Dim partes() As String
        Dim total As Double
        Dim k As Integer
        
        partes = Split(textoLimpio, "/")
        total = 0
        
        For k = LBound(partes) To UBound(partes)
            ' Suma acumulativa de los sub-componentes métricos normalizados
            total = total + val(Replace(Trim(partes(k)), ",", "."))
        Next k
        
        SumarLongitudesEmpaquetadas = total
    Else
        SumarLongitudesEmpaquetadas = 0
    End If
End Function

Public Function EsViscoelasticaPorDensidad(densidadTexto As String) As Boolean
    '=========================================================
    ' DETERMINA SI UNA DENSIDAD ES VISCOELÁSTICA (Caché Static RAM)
    '=========================================================
    On Error GoTo ErrorHandler

    If Trim(densidadTexto) = "" Then
        EsViscoelasticaPorDensidad = False
        Exit Function
    End If

    Dim densidadLimpia As String
    densidadLimpia = UCase(Trim(densidadTexto))

    ' La variable Static conserva el catálogo sintético en memoria entre llamadas
    Static codigosVisco As Variant
    If IsEmpty(codigosVisco) Then
        codigosVisco = Array("VISCO_35", "VISCO_44", "VISCO_80", "HR_35")
    End If

    Dim i As Integer
    For i = LBound(codigosVisco) To UBound(codigosVisco)
        If InStr(1, densidadLimpia, codigosVisco(i)) > 0 Then
            EsViscoelasticaPorDensidad = True
            Exit Function
        End If
    Next i

    EsViscoelasticaPorDensidad = False
    Exit Function

ErrorHandler:
    EsViscoelasticaPorDensidad = False
End Function




Sub ConfigurarEncabezados()
Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("PROD")
    
    ' Definimos una paleta corporativa sobria (Azul Marino y Gris)
    Dim AzulCorporativo As Long: AzulCorporativo = RGB(47, 85, 151) ' Azul oscuro serio
    Dim GrisEncabezado As Long: GrisEncabezado = RGB(242, 242, 242) ' Gris muy claro
    Dim TextoBlanco As Long: TextoBlanco = RGB(255, 255, 255)
    
   '1. ESCRIBIR LOS TÍTULOS (Ahora hasta DU)
    ws.Range("A4").Resize(1, 125).Value = Array( _
        "FECHA", "NºFAB.", "NºBLOQUES", "BLOQUE", "DENSIDAD", "COLOR", "ANCHO", "VACIO", _
        "Delta Densidad", "Delta Vacío", "Delta Color", "Delta Ancho", _
        "GRIETAS", "TIPO", "LADO", "LONG.", _
        "DENS.", "% DENS.", _
        "PROD. DIARIA", "% DIARIO", _
        "DESPERDICIO", "TIPOS", "SIMULT.", "PARADAS", _
        "DESP. DIARIO", "% DESP. DIARIO", _
        "CAMB. DIARIO", "% CAMB. DIARIO", _
        "DENSIDAD PROM.", "HARDNESS PROM.", _
        "Teórico", "AUDIT_CORTE", "AUDIT_PROD", _
        "INI_ARR", "MIT_ARR", "FIN_ARR", "INI_CEN", "MIT_CEN", "FIN_CEN", "INI_ABA", "MIT_ABA", "FIN_ABA", "H1", "H2", "H3", _
        "Ho", "Vb_Bloque", "Vb_estimado", "Ancho_Bloque", "H_Bloque", "Largo_Bloque", "Vf_Bloque", _
        "Posicion_Descuento", "Ancho_Descuento", "Margen_Ancho", _
        "Ancho_Laminado", "L_Laminado", "H_Bruto", "H_ERP", "Vb_Laminado", "Vf_Laminado", "Vlam_Laminado", "H_laminas", "Waste_al_laminar", _
        "Sección", "Fecha_Corte/Laminado", "Densidad_mixta", "Color_mixto", "Long_mixto", "Sub_mixtos", "M_pendientes", "Orden", _
        "D_Top", "D_Mid", "D_Bot", "H_Top", "H_Mid", "H_Bot", "Resiliencia", "Porosidad", "Posición", "Gravedad", _
        "W_REACTOR", "Sub_Bloques", "L_Sub", "Desc_H", "VH", "Clientes", "VClientes", "W_Sub_Crítico", "VW_Crítico", "Confluencia", _
        "Cambio_Sub", "L_Cambios", "VCambios", "Maq._Sub", "L_Maq.", "VMaq.", "L_H", "L_Clientes", "L_WSano", "L_WNoSano", "Sub_Total", _
        "Sub_O", "L_O", "V_O", "Sub_Final", "L_Final", "V_Final", "KGb_ERP", "KGb.est_ERP", "KGf_ERP", "KGb_Laminado", "KGf_Laminado", _
        "KG_H", "KG_CL", "KG_Crít.", "KG_Cambios", "KG_0", "KG_Final", "T_Días", "Estado_T", "Sub_Bloques_T", _
        "Sub_VIP", "Clientes_Cambios")
    
    ' APLICAR ESTILO A TODOS LOS ENCABEZADOS (A4:DU4)
    ' Unificamos el estilo para que parezca una sola herramienta potente
    With ws.Range("A4:DU4")
        .Font.Bold = True
        .Font.Name = "Segoe UI" ' Tipografía moderna estándar de Office
        .Font.Size = 10
        .Font.Color = TextoBlanco
        .Interior.Color = AzulCorporativo
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(200, 200, 200) ' Borde gris sutil entre encabezados
    End With
    
    ' Opcional: Diferenciar sutilmente las secciones cambiando ligeramente el tono
    ' Sección Incidencias (M-P) un poco más oscura o distinta para resaltar
    'ws.Range("M4:P4").Interior.Color = RGB(41, 70, 120) ' Un azul un pelín más oscuro
    
    ' Ajustar columnas
    ws.Columns("A:DU").AutoFit

End Sub


Sub AjustarRangoTablaExcel(ws As Worksheet)
' ==========================================
' AJUSTAR TABLA (Recibe la hoja como parámetro)
' ==========================================
    
    Dim tbl As ListObject
    
    ' Intentamos buscar la tabla por su nombre correcto
    On Error Resume Next
    Set tbl = ws.ListObjects("TABLA_PRODUCCION")
    On Error GoTo 0
    
    ' Si no la encuentra por nombre, intenta buscar la primera (plan B)
    If tbl Is Nothing Then
        On Error Resume Next
        Set tbl = ws.ListObjects(1)
        On Error GoTo 0
    End If
    
    ' Si encontramos la tabla, la redimensionamos
    If Not tbl Is Nothing Then
        Dim ultimaFila As Long
        ' Calculamos la última fila basándonos en la Columna A (Fechas)
        ultimaFila = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
        
        ' Seguridad: La tabla no puede tener menos filas que el encabezado (4)
        If ultimaFila < 5 Then ultimaFila = 5
        
        ' REDIMENSIONAR:
        ' Definimos el nuevo rango completo desde A4 (Cabecera) hasta DU (Alerta Curado)
        On Error Resume Next
        tbl.Resize ws.Range("A4:DU" & ultimaFila)
        On Error GoTo 0
    End If
    
    ' =========================================================
    ' BLINDAJE DEFINITIVO DE VENTANA Y FREEZEPANES (POR SPLITROW)
    ' =========================================================
    Dim estadoPantalla As Boolean
    estadoPantalla = Application.ScreenUpdating
    Application.ScreenUpdating = True
    
    On Error Resume Next
    ws.Activate
    
    With ActiveWindow
        ' 1. Asegurar vista normal y limpiar cualquier división previa
        If .View <> xlNormalView Then .View = xlNormalView
        .FreezePanes = False
        .Split = False
        
        ' 2. OBLIGATORIO: Subir el encuadre a la fila 1 y columna 1 antes de partir la ventana
        .ScrollRow = 1
        .ScrollColumn = 1
        
        ' 3. Definir el corte exacto bajo la fila 4 (sin usar .Select)
        .SplitColumn = 0
        .SplitRow = 4
        
        ' 4. Congelar los paneles sobre ese corte
        .FreezePanes = True
    End With
    On Error GoTo 0
    
    Application.ScreenUpdating = estadoPantalla

End Sub


Sub ConvertirEnTablasExcel()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim rangoDatos As Range
    
    For Each ws In ThisWorkbook.Sheets
        If ws.Name = "PROD" Then
            
            On Error Resume Next
            Set tbl = ws.ListObjects("TABLA_PRODUCCION")
            On Error GoTo 0
            
            Dim ultimaFila As Long
            ultimaFila = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
            If ultimaFila < 4 Then ultimaFila = 4
            
            ' Si la tabla no existe, la crea limpia
            If tbl Is Nothing Then
                Dim objList As ListObject
                For Each objList In ws.ListObjects
                    objList.Unlist
                Next objList
                
                Set tbl = ws.ListObjects.Add(SourceType:=xlSrcRange, Source:=ws.Range("A4:DU" & ultimaFila), XlListObjectHasHeaders:=xlYes)
                tbl.Name = "TABLA_PRODUCCION"
            End If
            
            ' Renderizado de estilos
            tbl.TableStyle = "TableStyleLight9"
            tbl.ShowTableStyleRowStripes = True
            tbl.ShowTableStyleColumnStripes = False
            
            Set rangoDatos = tbl.DataBodyRange
            If Not rangoDatos Is Nothing Then
                With rangoDatos
                    .Font.Name = "Segoe UI"
                    .Font.Size = 10
                    .VerticalAlignment = xlCenter
                    .HorizontalAlignment = xlCenter
                    .RowHeight = 18
                End With
                
                
                ' 5. EL TRUCO DE LOS SEPARADORES (BORDES BLANCOS GRUESOS)
                ' Esto crea el efecto de "secciones separadas" sin usar columnas vacías.
                
                ' Definimos dónde acaba cada sección:
                ' H (8)  -> Fin de Datos PQ
                ' L (12) -> Fin de Deltas
                ' P (16) -> Fin de Incidencias
                ' T (20) -> Fin de Proporción Grietas
                ' X (24) -> Fin de Desperdicios
                ' AB (28) -> Fin de Proporción Desperdicios y cambios
                ' AD (30) -> Fin de Parámetros físicos
                ' AE (31) -> Largo teórico de cada bloque
                ' AF-AG (32,33) -> Fin de auditoría
                ' AH-AP (34,42) -> Fin Matriz de anchos brutos
                ' AS (45) -> Fin Matriz alturas en bruto
                ' AT (46) -> Altura de bloque recién fabricado
                ' AU (47) -> Volumen bruto real bloque
                ' AV (48) -> Volumen bruto estimado bloque
                ' AW (49) -> Ancho ERP bloque
                ' AX (50) -> Alto ERP bloque
                ' AY (51) -> Largo Bloque ERP bloque
                ' AZ (52) -> Volumen facturable ERP bloque
                ' BA (53) -> Posición de descuento
                ' BB (54) -> Descuento por Ancho menor
                ' BC (55) -> Margen de Ancho
                ' BD (56) -> Ancho ERP Laminado
                ' BE (57) -> Largo ERP LINEA_LAMINADO_C (facturable)
                ' BF (58) -> Alto ERP Laminado en crudo (google sheets)
                ' BG (59) -> Alto ERP LINEA_LAMINADO_C (facturable)
                ' BH (60) -> Volumen en bruto de Laminado
                ' BI (61) -> Volumen facturable de Laminado
                ' BJ (62) -> Volumen facturable del laminado
                ' BK (63) -> Alto del bloque mediante las láminas sumadas
                ' BL (64) -> Perdida de longitud entre el laminado y la altura del bloque antes de laminar
                ' BM (65) -> Sección donde se ha cortado o laminado el bloque
                ' BN (66) -> Fecha de corte o laminado
                ' BO (67) -> Densidad en bloques mixtos (orden de fabriación respetado)
                ' BP (68) -> Color en blqoues mixtos (orden de fabriación respetado)
                ' BQ (69) -> Longitud de cada porción de bloque mixto (orden de fabriación respetado)
                ' BR (70) -> Sub bloques con cambio (orden de fabricación respetado)
                ' BS (71) -> Metros lineales pendientes de cortar o laminar
                ' BT (72) -> Orden de espumación real, ayuda a la columna AE a reflejar el derrame.
                ' BU (73) -> Densidad arriba
                ' BV (74) -> Densidad medio
                ' BW (75) -> Densidad abajo
                ' BX (76) -> Dureza arriba
                ' BY (77) -> Dureza medio
                ' BZ (78) -> Dureza abajo
                ' CA (79) -> Resiliencia
                ' CB (80) -> Porosidad
                ' CC (81) -> Posición de la incidencia 1 y 2 a lo largo del bloque (en crudo)
                ' CD (82) -> Gravedad de la incidencia 1 y 2 a lo largo del bloque (en crudo)
                ' CE (83) -> Ancho real que se le dión en la máquina
                ' CF (84) -> Sub bloques con incidencias (global)
                ' CG (85) -> Metros lineales de esos sub bloques con incidencias globales
                ' CH (86) -> Sub bloques con descuento de altura
                ' CI (87) -> Volumen de la merma para los sub bloques con descuento de altura
                ' CJ (88) -> Sub bloques que van para clientes menos exigentes o nuestras máquinas
                ' CK (89) -> Volumen de esos sub bloques que van para los clientes del diccionario
                ' CL (90) -> Sub bloques que tienen un ancho crítico (ancho < ancho objetivo)
                ' CM (91) -> Volumen de esos sub bloques con un ancho crítico
                ' CN (92) -> Confluencia de esos sub bloques con un ancho crítico:
                             'Código 1: Tiene Ancho Crítico + Va a cliente de Diccionario.
                             'Código 2: Tiene Ancho Crítico + Tiene Descuento de Altura.
                             'Código 3 (Catástrofe): Tiene Ancho Crítico + Cliente Diccionario + Descuento Altura.
                ' CO (93) -> Sub bloques que tienen descuento de altura pero están en los extremos
                ' CP (94) -> Largo de los sub bloques que están en los extremos
                ' CQ (95) -> Volumen de esos sub bloques que están en los extremos
                ' CR (96) -> Sub bloques que tienen descuento de altura, pero no están en los extremos, y no están en los Zn tensores
                ' CS (97) -> Largo de los sub bloques que están en descuento de altura de la col 96
                ' CT (98) -> Volumen de esos sub bloques de la col 96
                ' CU (99) -> Longitud de los sub bloques con descuento de altura
                ' CV (100) -> Longitud de los n sub bloques que van para clientes del diccionario
                ' CW (101) -> Longitud de los n sub bloques con ancho crítico pero que están sanos (puede haber descuento de altura, o van para clientes VIP)
                ' CX (102) -> Longitud de los n sub bloques con ancho crítico que no están sanos (puede haber descuento de altura y/o van para clientes del diccionario)
                ' CY (103) -> Sub bloques totales de cada DNI
                ' CZ (104) -> Sub bloques de arranque
                ' DA (105) -> Metros asociados a los sub bloques de arranque
                ' DB (106) -> Volumen asociado a los sub bloques de arranque
                ' DC (107) -> Sub bloques de finalización
                ' DD (108) -> Metros asociados a los sub bloques de finalización
                ' DE (109) -> Volumen asociado a los sub bloques de finalización
                ' DF (110) -> Kg bruto del volumen asociado a AU
                ' DG (111) -> Kg bruto del volumen asociado a AV
                ' DH (112) -> Kg facturado del volumen asociado a AZ
                ' DI (113) -> Kg bruto del volumen asociado a BH
                ' DJ (114) -> Kg facturado del volumen asociado a BJ
                ' DK (115) -> Kg del volumen asociado a los descuentos de H
                ' DL (116) -> Kg del volumen asociado a las incidencias o downgrade
                ' DM (117) -> Kg del volumen asociado a los anchos críticos
                ' DN (118) -> Kg del volumen asociado a los cambios
                ' DO (119) -> Kg del volumen asociado a los arranques
                ' DP (120) -> Kg del volumen asociado a las finalizaciones
                ' DQ (121) -> Tiempo transcurrido entre producción y corte/laminado
                ' DR (122) -> Alerta por el tiempo de curado. Convencional 48h y visco 72h
                ' DS (123) -> Sub bloques que están fuera del tiempo de curado.
                ' DT (124) -> Sub bloques que están comprometidos por un cambio
                ' DU (125) -> Clientes a los que se les ha enviado los sub bloques con cambio.
                
                
                
                ' Redibujo de separadores lógicos
                Dim colsSeparacion As Variant
                colsSeparacion = Array(8, 12, 16, 20, 24, 28, 30, 31, 33, 42, 45, 46, 48, 51, 52, 53, 54, 55, 59, 60, 61, 62, 64, 65, 66, 69, 70, 71, 72, 75, 78, 80, 82, 83, 85, 87, 89, 92, 95, 98, 102, 103, 106, 109, 112, 114, 117, 118, 120, 123)
                
                Dim k As Integer
                For k = LBound(colsSeparacion) To UBound(colsSeparacion)
                    With rangoDatos.Columns(colsSeparacion(k)).Borders(xlEdgeRight)
                        .LineStyle = xlContinuous
                        .Weight = xlThick
                        .Color = RGB(255, 255, 255)
                    End With
                Next k
                
                ' Borde perimetral derecho (DU)
                With rangoDatos.Columns(125).Borders(xlEdgeRight)
                     .LineStyle = xlContinuous
                     .Weight = xlThin
                     .Color = RGB(191, 191, 191)
                End With
            End If
            
            ws.Columns("A:DU").AutoFit
        End If
    Next ws
End Sub






Sub CrearBotonesInterfazUnificada()

'=========================
'Creamos los botones para la interfaz del usuario
'=========================

Dim wsProd As Worksheet

'Verificamos si la hoja de producción existe
On Error Resume Next
Set wsProd = ThisWorkbook.Sheets("PROD")
On Error GoTo 0

'Si la hoja no existe, salimos con mensaje
If wsProd Is Nothing Then
   MsgBox "Error: No se encontró la Hoja de Producción."
   Exit Sub
End If

'Limpiamos los shapes que ya existen (Incidencias y Cambios)
On Error Resume Next
Dim shp As Shape
For Each shp In wsProd.Shapes
 If shp.Name Like "btn*" Then
    shp.Delete
 End If
Next shp
On Error GoTo 0

'##############
'BOTÓN 1 - INCIDENCIAS (CALIDAD)
'##############

' Ajustamos el rango para que ocupe el espacio M2:P3
Dim rangoBotonIncidencias As Range
Set rangoBotonIncidencias = wsProd.Range("M2:P3")

Dim btnIncidencias As Shape
Set btnIncidencias = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonIncidencias.Left, rangoBotonIncidencias.Top, _
    rangoBotonIncidencias.Width, rangoBotonIncidencias.Height)

With btnIncidencias
     .Name = "btnNuevaIncidencia"
     
     .Fill.ForeColor.RGB = RGB(73, 242, 242) ' Cian
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "INCIDENCIAS"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro del formulario de Incidencias
    .OnAction = "Interfaz_RegistrarIncidencia"
End With


'##############
'BOTÓN 2 - CAMBIOS DE PRODUCCIÓN (EFICIENCIA)
'##############

' Ajustamos el rango para que ocupe el espacio U2:X3
Dim rangoBotonCambios As Range
Set rangoBotonCambios = wsProd.Range("U2:X3")

Dim btnCambios As Shape
Set btnCambios = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonCambios.Left, rangoBotonCambios.Top, _
    rangoBotonCambios.Width, rangoBotonCambios.Height)

With btnCambios
     .Name = "btnNuevoCambio"
     
     ' Usamos un color distinto (Verde) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(160, 247, 67)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "CAMBIOS DE PRODUCCION"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro del formulario de Paradas
    .OnAction = "Interfaz_RegistrarParada"
End With


'##############
'BOTÓN 3 -POP UP PARA EXPLICAR GRIETAS
'##############

' Ajustamos el rango para que ocupe el espacio Q2:T3
Dim rangoBotonGrietas As Range
Set rangoBotonGrietas = wsProd.Range("Q2:T3")

Dim btnGrietas As Shape
Set btnGrietas = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonGrietas.Left, rangoBotonGrietas.Top, _
    rangoBotonGrietas.Width, rangoBotonGrietas.Height)

With btnGrietas
     .Name = "btnNuevaGrieta"
     
     ' Usamos un color distinto (Gris) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(184, 184, 184)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "PROPORCION GRIETAS"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro
    .OnAction = "Interfaz_POPUPGRIETAS"
End With


'##############
'BOTÓN 4 -POP UP PARA EXPLICAR DESPERDICIOS Y CAMBIOS
'##############

' Ajustamos el rango para que ocupe el espacio Y2:AB3
Dim rangoBotonDesp  As Range
Set rangoBotonDesp = wsProd.Range("Y2:AB3")

Dim btnDesp As Shape
Set btnDesp = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonDesp.Left, rangoBotonDesp.Top, _
    rangoBotonDesp.Width, rangoBotonDesp.Height)

With btnDesp
     .Name = "btnNuevaDesp"
     
     ' Usamos un color distinto (Gris) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(184, 184, 184)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "PROPORCION DESPERDICIOS Y CAMBIOS"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro
    .OnAction = "Interfaz_POPUPDESPYCAMBIOS"
End With


'##############
'BOTÓN 5 -EXPLICACIÓN DEL INTERVALO DE LA DENSIDAD Y DUREZA.
'##############

' Ajustamos el rango para que ocupe el espacio AC2:AD3
Dim rangoBotonParametros  As Range
Set rangoBotonParametros = wsProd.Range("AC2:AD3")

Dim btnParametros As Shape
Set btnParametros = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonParametros.Left, rangoBotonParametros.Top, _
    rangoBotonParametros.Width, rangoBotonParametros.Height)

With btnParametros
     .Name = "btnNuevoParametros"
     
     ' Usamos un color distinto (Amarillo) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(245, 245, 142)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "PARAMETROS FISICOS"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro
    .OnAction = "Interfaz_POPUPPARAMETROS"
End With


'##############
'BOTÓN 6 -EXPLICACIÓN DE LOS DELTAS DE PRODUCCION
'##############

' Ajustamos el rango para que ocupe el espacio I2:L3
Dim rangoBotonDeltas  As Range
Set rangoBotonDeltas = wsProd.Range("I2:L3")

Dim btnDeltas As Shape
Set btnDeltas = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonDeltas.Left, rangoBotonDeltas.Top, _
    rangoBotonDeltas.Width, rangoBotonDeltas.Height)

With btnDeltas
     .Name = "btnNuevoDeltas"
     
     ' Usamos un color distinto (Rosa) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(212, 138, 212)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "DELTAS DE PRODUCCION"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro
    .OnAction = "Interfaz_POPUPDELTAS"
End With

'##############
'BOTÓN 7 -EXPLICACIÓN DE LA PRODUCCION DIARIA.
'##############

' Ajustamos el rango para que ocupe el espacio A2:H3
Dim rangoBotonProduccion  As Range
Set rangoBotonProduccion = wsProd.Range("A2:H3")

Dim btnProduccion As Shape
Set btnProduccion = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonProduccion.Left, rangoBotonProduccion.Top, _
    rangoBotonProduccion.Width, rangoBotonProduccion.Height)

With btnProduccion
     .Name = "btnNuevaProduccion"
     
     ' Usamos un color distinto (Naranja) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(245, 182, 125)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "PRODUCCION DIARIA"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro
    .OnAction = "Interfaz_POPUPPRODUCCION"
End With


'##############
'BOTÓN 8 -EXPLICACIÓN DE INCIDENCIAS.
'##############

' Ajustamos el rango para que ocupe el espacio M1:P1
Dim rangoBotonInstrucciones  As Range
Set rangoBotonInstrucciones = wsProd.Range("M1:P1")

Dim btnInstrucciones As Shape
Set btnInstrucciones = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonInstrucciones.Left, rangoBotonInstrucciones.Top, _
    rangoBotonInstrucciones.Width, rangoBotonInstrucciones.Height)

With btnInstrucciones
     .Name = "btnNuevaInstruccion"
     
     ' Usamos un color distinto (Azul claro) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(177, 221, 240)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "INSTRUCCIONES"
           With .Font
             .Bold = msoTrue
             .Size = 8
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro
    .OnAction = "Interfaz_POPUPINSTRUCCIONES"
End With


'##############
'BOTÓN 9 -AUDITORIA INCIDENCIAS.
'##############

' Ajustamos el rango para que ocupe el espacio AF2:AG3
Dim rangoBotonAuditoria  As Range
Set rangoBotonAuditoria = wsProd.Range("AF2:AG3")

Dim btnAuditoria As Shape
Set btnAuditoria = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonAuditoria.Left, rangoBotonAuditoria.Top, _
    rangoBotonAuditoria.Width, rangoBotonAuditoria.Height)

With btnAuditoria
     .Name = "btnNuevaAuditoria"
     
     ' Usamos un color distinto (Rojo) para diferenciarlo visualmente
     .Fill.ForeColor.RGB = RGB(249, 48, 88)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "AUDIT."
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
    
    'Asignamos la macro
    .OnAction = "Interfaz_Auditoria"
End With


'##############
'BOTÓN 10 -ANCHO REAL EN CRUDO.
'##############

' Ajustamos el rango para que ocupe el espacio AH2:AP3
Dim rangoBotonMatrizAnchos  As Range
Set rangoBotonMatrizAnchos = wsProd.Range("AH2:AP3")

Dim btnMatrizAnchos As Shape
Set btnMatrizAnchos = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonMatrizAnchos.Left, rangoBotonMatrizAnchos.Top, _
    rangoBotonMatrizAnchos.Width, rangoBotonMatrizAnchos.Height)

With btnMatrizAnchos
     .Name = "btnNuevaMatrizAnchos"
     
     ' Usamos un color distinto (Lila flojito)
     .Fill.ForeColor.RGB = RGB(204, 153, 255)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "ANCHO REAL EN CRUDO"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_MatrizAnchos"
End With

'##############
'BOTÓN 11 -ALTURA REAL EN CRUDO.
'##############

' Ajustamos el rango para que ocupe el espacio AQ2:AS3
Dim rangoBotonAlturaReal  As Range
Set rangoBotonAlturaReal = wsProd.Range("AQ2:AS3")

Dim btnAlturaReal As Shape
Set btnAlturaReal = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonAlturaReal.Left, rangoBotonAlturaReal.Top, _
    rangoBotonAlturaReal.Width, rangoBotonAlturaReal.Height)

With btnAlturaReal
     .Name = "btnNuevaAlturaReal"
     
     ' Usamos un color distinto (Lila flojito)
     .Fill.ForeColor.RGB = RGB(229, 204, 255)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "ALTURA REAL"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_AlturaReal"
End With


'##############
'BOTÓN 12 -ALTURA DEL BLOQUE AL SALIR DE REACTOR
'##############

' Ajustamos el rango para que ocupe el espacio AT2:AT3
Dim rangoBotonAlturaReactor  As Range
Set rangoBotonAlturaReactor = wsProd.Range("AT2:AT3")

Dim btnAlturaReactor As Shape
Set btnAlturaReactor = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonAlturaReactor.Left, rangoBotonAlturaReactor.Top, _
    rangoBotonAlturaReactor.Width, rangoBotonAlturaReactor.Height)

With btnAlturaReactor
     .Name = "btnNuevaAlturaReactor"
     
     ' Usamos un color distinto (Verde claro)
     .Fill.ForeColor.RGB = RGB(44, 232, 106)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "REACTOR"
           With .Font
             .Bold = msoTrue
             .Size = 14
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_AlturaReactor"
End With


'##############
'BOTÓN 13 VOLUMEN REAL EN CRUDO.
'##############

' Ajustamos el rango para que ocupe el espacio AU2:AV3
Dim rangoBotonVolumenReal  As Range
Set rangoBotonVolumenReal = wsProd.Range("AU2:AV3")

Dim btnVolumenReal As Shape
Set btnVolumenReal = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonVolumenReal.Left, rangoBotonVolumenReal.Top, _
    rangoBotonVolumenReal.Width, rangoBotonVolumenReal.Height)

With btnVolumenReal
     .Name = "btnNuevoVolumenReal"
     
     ' Usamos un color distinto (Lila flojito)
     .Fill.ForeColor.RGB = RGB(236, 242, 78)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "VOLUMEN REAL EN CRUDO"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_VolumenReal"
End With



'##############
'BOTÓN 14 VOLUMEN FACTURABLE DEL ERP.
'##############

' Ajustamos el rango para que ocupe el espacio AW2:AZ3
Dim rangoBotonVolumenERP  As Range
Set rangoBotonVolumenERP = wsProd.Range("AW2:AZ3")

Dim btnVolumenERP As Shape
Set btnVolumenERP = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonVolumenERP.Left, rangoBotonVolumenERP.Top, _
    rangoBotonVolumenERP.Width, rangoBotonVolumenERP.Height)

With btnVolumenERP
     .Name = "btnNuevoVolumenERP"
     
     ' Usamos un color distinto (Turquesa)
     .Fill.ForeColor.RGB = RGB(89, 209, 213)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "ERP BLOQUES"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_VolumenERP"
End With


'##############
'BOTÓN 15 ANCHURA MENOR AL OBJETIVO.
'##############

' Ajustamos el rango para que ocupe el espacio BA2:BB3
Dim rangoBotonDescuento  As Range
Set rangoBotonDescuento = wsProd.Range("BA2:BB3")

Dim btnDescuento As Shape
Set btnDescuento = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonDescuento.Left, rangoBotonDescuento.Top, _
    rangoBotonDescuento.Width, rangoBotonDescuento.Height)

With btnDescuento
     .Name = "btnNuevoDescuento"
     
     ' Usamos un color distinto (Rosa flojo)
     .Fill.ForeColor.RGB = RGB(252, 102, 142)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "ANCHURA CRÍTICA"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Descuento"
End With


'##############
'BOTÓN 16 MARGEN.
'##############

' Ajustamos el rango para que ocupe el espacio BC2:BC3
Dim rangoBotonMargen  As Range
Set rangoBotonMargen = wsProd.Range("BC2:BC3")

Dim btnMargen As Shape
Set btnMargen = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonMargen.Left, rangoBotonMargen.Top, _
    rangoBotonMargen.Width, rangoBotonMargen.Height)

With btnMargen
     .Name = "btnNuevoMargen"
     
     ' Usamos un color distinto (verde flojo)
     .Fill.ForeColor.RGB = RGB(151, 230, 185)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "MARGEN DE ANCHURA"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Margen"
End With

'##############
'BOTÓN 17 ERP LINEA_LAMINADO_C
'##############

' Ajustamos el rango para que ocupe el espacio BD2:BL3
Dim rangoBotonLaminado  As Range
Set rangoBotonLaminado = wsProd.Range("BD2:BL3")

Dim btnLaminado As Shape
Set btnLaminado = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonLaminado.Left, rangoBotonLaminado.Top, _
    rangoBotonLaminado.Width, rangoBotonLaminado.Height)

With btnLaminado
     .Name = "btnNuevaLaminado"
     
     ' Usamos un color distinto (verde amarillo)
     .Fill.ForeColor.RGB = RGB(217, 238, 161)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "ERP LINEA_LAMINADO_C"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Laminado"
End With

'#########################
'BOTÓN 18 SECCION DE CORTE
'#########################

' Ajustamos el rango para que ocupe el espacio BM2:BP3
Dim rangoBotonCorte  As Range
Set rangoBotonCorte = wsProd.Range("BM2:BR3")

Dim btnCorte As Shape
Set btnCorte = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonCorte.Left, rangoBotonCorte.Top, _
    rangoBotonCorte.Width, rangoBotonCorte.Height)

With btnCorte
     .Name = "btnNuevoCorte"
     
     ' Usamos un color distinto (salmón claro)
     .Fill.ForeColor.RGB = RGB(242, 151, 102)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "CORTE BLOQUES / ROLLOS"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Corte"
End With



'#########################
'BOTÓN 19 PENDIENTE
'#########################

' Ajustamos el rango para que ocupe el espacio BS2:BS3
Dim rangoBotonPendiente  As Range
Set rangoBotonPendiente = wsProd.Range("BS2:BS3")

Dim btnPendiente As Shape
Set btnPendiente = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonPendiente.Left, rangoBotonPendiente.Top, _
    rangoBotonPendiente.Width, rangoBotonPendiente.Height)

With btnPendiente
     .Name = "btnNuevoPendiente"
     
     ' Usamos un color distinto (Azul)
     .Fill.ForeColor.RGB = RGB(42, 103, 150)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "PENDIENTE"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Pendiente"
End With


'#########################
'BOTÓN 20 ORDEN CRONOLOGICO
'#########################

' Ajustamos el rango para que ocupe el espacio BT2:BT3
Dim rangoBotonOrden  As Range
Set rangoBotonOrden = wsProd.Range("BT2:BT3")

Dim btnOrden As Shape
Set btnOrden = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonOrden.Left, rangoBotonOrden.Top, _
    rangoBotonOrden.Width, rangoBotonOrden.Height)

With btnOrden
     .Name = "btnNuevoOrden"
     
     ' Usamos un color distinto (Verde claro)
     .Fill.ForeColor.RGB = RGB(184, 229, 125)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "ORDEN"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Orden"
End With



'#########################
'BOTÓN 21 ANALISIS
'#########################

' Ajustamos el rango para que ocupe el espacio BU2:CB3
Dim rangoBotonAnalisis  As Range
Set rangoBotonAnalisis = wsProd.Range("BU2:CB3")

Dim btnAnalisis As Shape
Set btnAnalisis = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonAnalisis.Left, rangoBotonAnalisis.Top, _
    rangoBotonAnalisis.Width, rangoBotonAnalisis.Height)

With btnAnalisis
     .Name = "btnNuevoAnalisis"
     
     ' Usamos un color distinto (Amarillo claro)
     .Fill.ForeColor.RGB = RGB(255, 255, 153)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "ANÁLISIS Y DESVIACIONES"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Analisis"
End With


'#################################
'BOTÓN 22. DESCRIPCIÓN INCIDENCIAS
'#################################

' Ajustamos el rango para que ocupe el espacio CC2:CD3
Dim rangoBotonDescripcion  As Range
Set rangoBotonDescripcion = wsProd.Range("CC2:CD3")

Dim btnDescripcion As Shape
Set btnDescripcion = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonDescripcion.Left, rangoBotonDescripcion.Top, _
    rangoBotonDescripcion.Width, rangoBotonDescripcion.Height)

With btnDescripcion
     .Name = "btnNuevaDescripcion"
     
     ' Usamos un color distinto (Violeta)
     .Fill.ForeColor.RGB = RGB(123, 29, 230)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "DESCRIPCIÓN INCIDENCIAS"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Descripcion"
End With


'#################################
'BOTÓN 23. REACTOR ANCHO
'#################################

' Ajustamos el rango para que ocupe el espacio CE2:CE3
Dim rangoBotonReactor1  As Range
Set rangoBotonReactor1 = wsProd.Range("CE2:CE3")

Dim btnReactor1 As Shape
Set btnReactor1 = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonReactor1.Left, rangoBotonReactor1.Top, _
    rangoBotonReactor1.Width, rangoBotonReactor1.Height)

With btnReactor1
     .Name = "btnNuevaReactor1"
     
     ' Usamos un color distinto (Verde claro)
     .Fill.ForeColor.RGB = RGB(44, 232, 106)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "REACTOR"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Reactor1"
End With


'#################################
'BOTÓN 24. SUB INCIDENCIAS
'#################################

' Ajustamos el rango para que ocupe el espacio CF2:CN3
Dim rangoBotonSubinc  As Range
Set rangoBotonSubinc = wsProd.Range("CF2:CN3")

Dim btnSubinc As Shape
Set btnSubinc = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonSubinc.Left, rangoBotonSubinc.Top, _
    rangoBotonSubinc.Width, rangoBotonSubinc.Height)

With btnSubinc
     .Name = "btnNuevaSubinc"
     
     ' Usamos un color distinto (Gris)
     .Fill.ForeColor.RGB = RGB(192, 192, 192)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "SUB_BLOQUES CON INCIDENCIAS"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Subinc"
End With


'#################################
'BOTÓN 25. SUB CAMBIOS
'#################################

' Ajustamos el rango para que ocupe el espacio CO2:CQ3
Dim rangoBotonSubcambios  As Range
Set rangoBotonSubcambios = wsProd.Range("CO2:CQ3")

Dim btnSubcambios As Shape
Set btnSubcambios = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonSubcambios.Left, rangoBotonSubcambios.Top, _
    rangoBotonSubcambios.Width, rangoBotonSubcambios.Height)

With btnSubcambios
     .Name = "btnNuevaSubcambios"
     
     ' Usamos un color distinto (Verde claro)
     .Fill.ForeColor.RGB = RGB(204, 255, 255)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "SUB CON CAMBIOS"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Subcambios"
End With


'#################################
'BOTÓN 26. SUB AUDITORIA CAMBIOS
'#################################

' Ajustamos el rango para que ocupe el espacio CR2:CT3
Dim rangoBotonSubanomalias  As Range
Set rangoBotonSubanomalias = wsProd.Range("CR2:CT3")

Dim btnSubanomalias As Shape
Set btnSubanomalias = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonSubanomalias.Left, rangoBotonSubanomalias.Top, _
    rangoBotonSubanomalias.Width, rangoBotonSubanomalias.Height)

With btnSubanomalias
     .Name = "btnNuevaSubanomalias"
     
     ' Usamos un color distinto (lila claro)
     .Fill.ForeColor.RGB = RGB(204, 204, 255)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "SUB AUDITORIA CAMBIOS"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Subanomalias"
End With

'#################################
'BOTÓN 27. SUB LONGITUD
'#################################

' Ajustamos el rango para que ocupe el espacio CU2:CX3
Dim rangoBotonSubl  As Range
Set rangoBotonSubl = wsProd.Range("CU2:CX3")

Dim btnSubl As Shape
Set btnSubl = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonSubl.Left, rangoBotonSubl.Top, _
    rangoBotonSubl.Width, rangoBotonSubl.Height)

With btnSubl
     .Name = "btnNuevaSubl"
     
     ' Usamos un color distinto (Verde claro)
     .Fill.ForeColor.RGB = RGB(153, 255, 204)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "LONGITUD SUB"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Subl"
End With


'#################################
'BOTÓN 28. SUB TOTAL
'#################################

' Ajustamos el rango para que ocupe el espacio CY2:CY3
Dim rangoBotonSubt  As Range
Set rangoBotonSubt = wsProd.Range("CY2:CY3")

Dim btnSubt As Shape
Set btnSubt = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonSubt.Left, rangoBotonSubt.Top, _
    rangoBotonSubt.Width, rangoBotonSubt.Height)

With btnSubt
     .Name = "btnNuevaSubt"
     
     ' Usamos un color distinto (amarillo oscuro)
     .Fill.ForeColor.RGB = RGB(102, 102, 0)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "NºSUB"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Subt"
End With

'#################################
'BOTÓN 28. LARGO TEÓRICO
'#################################

' Ajustamos el rango para que ocupe el espacio AE2:AE3
Dim rangoBotonLargot  As Range
Set rangoBotonLargot = wsProd.Range("AE2:AE3")

Dim btnLargot As Shape
Set btnLargot = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonLargot.Left, rangoBotonLargot.Top, _
    rangoBotonLargot.Width, rangoBotonLargot.Height)

With btnLargot
     .Name = "btnNuevoLargot"
     
     ' Usamos un color distinto (Vino)
     .Fill.ForeColor.RGB = RGB(153, 0, 76)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "LARGO"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Largot"
End With


'#################################
'BOTÓN 29. SUB ARRANQUE Y FINALIZACIÓN
'#################################

' Ajustamos el rango para que ocupe el espacio CZ2:DE3
Dim rangoBotonStart  As Range
Set rangoBotonStart = wsProd.Range("CZ2:DE3")

Dim btnStart As Shape
Set btnStart = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonStart.Left, rangoBotonStart.Top, _
    rangoBotonStart.Width, rangoBotonStart.Height)

With btnStart
     .Name = "btnNuevoStart"
     
     ' Usamos un color distinto (Violeta)
     .Fill.ForeColor.RGB = RGB(102, 0, 204)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "SUB START / STOP"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Start"
End With



'#################################
'BOTÓN 30. KG DE LAS MÉTRICAS
'#################################

' Ajustamos el rango para que ocupe el espacio DF2:DP3
Dim rangoBotonKG  As Range
Set rangoBotonKG = wsProd.Range("DF2:DP3")

Dim btnKG As Shape
Set btnKG = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonKG.Left, rangoBotonKG.Top, _
    rangoBotonKG.Width, rangoBotonKG.Height)

With btnKG
     .Name = "btnNuevoKG"
     
     ' Usamos un color distinto (azul)
     .Fill.ForeColor.RGB = RGB(153, 255, 255)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "KG"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_KG"
End With


'#################################
'BOTÓN 31. MADURACIÓN
'#################################

' Ajustamos el rango para que ocupe el espacio DQ2:DS3
Dim rangoBotonMaduracion  As Range
Set rangoBotonMaduracion = wsProd.Range("DQ2:DS3")

Dim btnMaduracion As Shape
Set btnMaduracion = wsProd.Shapes.AddShape(msoShapeRoundedRectangle, _
    rangoBotonMaduracion.Left, rangoBotonMaduracion.Top, _
    rangoBotonMaduracion.Width, rangoBotonMaduracion.Height)

With btnMaduracion
     .Name = "btnNuevoMaduracion"
     
     ' Usamos un color distinto (BEIGE)
     .Fill.ForeColor.RGB = RGB(255, 229, 204)
     .Fill.Solid
     .Line.ForeColor.RGB = RGB(0, 0, 0)
     .Line.Weight = 1.5
     
     With .TextFrame2
       .VerticalAnchor = msoAnchorMiddle
       .HorizontalAnchor = msoAnchorCenter
       
       With .TextRange
         .Text = "TIEMPO DE CURADO"
           With .Font
             .Bold = msoTrue
             .Size = 13
             .Fill.ForeColor.RGB = RGB(0, 0, 0)
             .Name = "Times New Roman"
           End With
       End With
       .WordWrap = msoFalse
    End With
     'Asignamos la macro
    .OnAction = "Interfaz_Maduracion"
End With


' Mensaje de confirmación
Debug.Print "Botones de interfaz creados correctamente."

End Sub



Sub Interfaz_Laminado()

MsgBox "Expresa los datos del ERP de laminado. Como vemos, se tratan de rollos y no de bloques. Por tanto el cáclulo de su volumen es diferente.", vbInformation, "RESUMEN COLUMNA"

End Sub

Sub Interfaz_Margen()

MsgBox "Expresa el margen de ancho que se le da a cada bloque Aparecen 9 elementos porque la matriz de anchos tiene 9 elementos, divididos en 3 secciones (3 medidas en cada sección).", vbInformation, "RESUMEN COLUMNA"

End Sub


Sub Interfaz_Descuento()

MsgBox "Por un lado BA te dice la posición donde hay un posible descuento de ancho, y BB te dice el margen de descuento que hay en esa posición.", vbInformation, "RESUMEN COLUMNAS"

End Sub


Sub Interfaz_VolumenERP()

MsgBox "Tenemos las dimensiones del bloque facturable. Expresa el volumen del bloque facturable (lo que se paga por ese volumen).", vbInformation, "RESUMEN COLUMNAS"


End Sub


Sub Interfaz_VolumenReal()

MsgBox "Expresan el volumen bruto del bloque (Simpson 1/3), y el volumen bruto estimado (Trapecio).", vbInformation, "RESUMEN COLUMNAS"

End Sub


Sub Interfaz_AlturaReactor()

MsgBox "Expresa la altura del bloque nada más salir del reactor.", vbInformation, "RESUMEN COLUMNA"

End Sub




Sub Interfaz_AlturaReal()

MsgBox "Expresa la altura real de los bloques en crudo, antes de proceder a cortar.", vbInformation, "RESUMEN COLUMNAS"

End Sub


Sub Interfaz_MatrizAnchos()

MsgBox "Expresa una matriz de anchos por secciones del Bloque, desde inicio a fin. Las medidas de estos anchos son en crudo antes de prodceder a cortar.", vbInformation, "RESUMEN COLUMNAS"

End Sub


Sub Interfaz_Auditoria()

' MsgBox de confirmación si se quiere lanzar la auditoría pesada
    If MsgBox("¿Deseas conectar con el archivo de respaldo y auditar los cortes?", vbYesNo + vbQuestion, "Auditoría") = vbYes Then
        Call EjecutarAuditoriaLineaA
    End If

End Sub

Sub Interfaz_POPUPINSTRUCCIONES()

MsgBox "Para añadir una incidencia: 1ºRellena los campos NºFab/Bloque/Tipo/Lado/Longitud." & vbNewLine & _
       "2ºPulsa el botón AÑADIR, se hará una lista. El NºFab y Bloque se bloquean para evitar guardar de manera errónea la incidencia." & vbNewLine & _
       "3ºSi hay más de una incidencia en ese mismo bloque, cambiar Tipo/Lado/Longitud, y pulsar AÑADIR." & vbNewLine & _
       "4ºCuando se tengan las incidencias completas, pulsar PRODUCCION (se avisará si se tiene que pulsar LINEA_CORTE_A)." & vbNewLine & _
       "Si nos hemos eqiuvocado al añadir una incidencia a la lista, seleccionar la incidencia de la lista y pulsar BORRAR." & vbNewLine & _
       "Si nos hemos equivocado añadiendo una incidencia en EXCEL. Podemos quitarla abriendo el formulario otra vez, rellenamos solo los campos NºFAB/Bloque, y pulsamos LINEA_CORTE_A." & vbNewLine & _
       "Si el código detecta que los campos NºFab/Bloque/Tipo/Lado/Longitud, están rellenos, pero la lista está vacía, y le damos a Produccion o LineaA, salta un aviso.", vbInformation, "RESUMEN COLUMNAS"
             
       
MsgBox "En cuanto añada una incidencia a la lista, los campos NºFab/Bloque quedan bloqueados. Si se desea desbloquear estos campos porque ha habido un error, se deberán quitar las incidencias de la lista hasta dejarla vacía." & vbNewLine & _
       "Incidencia color Negro: Incidencia registrada de la hoja de producción. Botón pulsado PRODUCCION." & vbNewLine & _
       "Incidencia color Rojo: Incidencia sobreescrita por un dato mal puesto, o porque se actualizó la incidencia con el dato de la hoja de LINEA_CORTE_A. Boton pulsado LINEA_CORTE_A." & vbNewLine & _
       "Incidencia color Azul: Incidencia no vista durante producción y reflejada en la hoja de LINEA_CORTE_A. Boton pulsado LINEA_CORTE_A." & vbNewLine & _
       "Para borrar una incidencia, poner Nºfab y Bloque y pulsar LINEA_CORTE_A. Luego hacer lo mismo, y pulsar Prod. Una vez hecho esto, meter incidencia normal" & vbNewLine & _
       "Si existen dos o más incidencias en el mismo sitio, poner la longitud de la que más metros tenga, y las demás inciencias 0 de longitud.", vbInformation, "RESUMEN COLUMNAS"

End Sub

Sub Interfaz_POPUPPRODUCCION()

MsgBox "Columnas desde A hasta H: Expresan la producción diaria. Los datos están importados mediante una consulta que lee el archivo 'AGENDA.xlsx'.", vbInformation, "RESUMEN COLUMNAS"

End Sub

Sub Interfaz_POPUPDELTAS()

MsgBox "Columnas desde I hasta L: Expresan la variación de los parámetros cuando se produce un cambio durante el proceso de producción. Es importante para clasificar el tipo de cambio producido y, según el delta, calcular el desperdicio.", vbInformation, "RESUMEN COLUMNAS"

End Sub


Sub Interfaz_POPUPPARAMETROS()

MsgBox "Columna AC: Expresa el promedio de la Densidad (zona inferior, zona media y zona superior). Si el valor supera el umbral [densidad teórica - 0.04 o - 0.01], dependiendo de si es densidad < 26 o si es densidad > 26, aparecerá en rojo." & vbNewLine & _
       "Columna AD: Expresa el promedio de la Dureza (zona inferior, zona media y zona superior). Si el valor supera el umbral [Dureza +- tolerancia] aparecerá en azul por debajo, y rojo por encima.", vbInformation, "RESUMEN COLUMNAS"

End Sub



Sub Interfaz_POPUPGRIETAS()

  MsgBox "Columna Q: Expresa los metros totales de incidencias que hay para una misma densidad fabricada." & vbNewLine & _
         "Columna R: Expresa el % de los metros totales de incidencias que hay para una misma densidad fabricada." & vbNewLine & _
         "Columna S: Expresa los metros totales de incidencias que hay en una producción diaria." & vbNewLine & _
         "Columna T: Expresa el % de los metros totales de incidencias que hay en una producción diaria.", vbInformation, "RESUMEN COLUMNAS"
  
   
End Sub


Sub Interfaz_POPUPDESPYCAMBIOS()

  MsgBox "Columna Y: Expresa los metros totales diarios desperdiciados debido a deltas de producción." & vbNewLine & _
         "Columna Z: Expresa el % de los metros totales diarios desperdiciados debido a deltas de producción." & vbNewLine & _
         "Columna AA: Expresa los cambios que existen en una producción diaria (sin considerar cambios simultáneos)." & vbNewLine & _
         "Columna AB: Expresa el % de los cambios que existen en una producción diaria (sin considerar cambios simultáneos).", vbInformation, "RESUMEN COLUMNAS"
  
   
End Sub


Sub Interfaz_RegistrarIncidencia()

  frmNuevaProduccion.Show
   
End Sub

Sub Interfaz_RegistrarParada()
    frmParadas.Show
End Sub

