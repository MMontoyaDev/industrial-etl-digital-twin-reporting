' ==============================================================================
' frmAnalisis_MotorBI V6.1 — Motor BI y Auditoría de Caja Blanca (36 cols en DEBUG_ENGINE)
' Arquitectura en 4 Capas Modulares sin argumentos (Inmune a 64KB y a límite '_')
' ==============================================================================
Option Explicit

' --- VARIABLES COMPARTIDAS A NIVEL DE MÓDULO ---
Private wsProd As Worksheet, wsERP As Worksheet, wsAnalisis As Worksheet, wsLaminado As Worksheet
Private wsStatic As Worksheet, wsEnsayos As Worksheet, wsDebug As Worksheet
Private fIni As Date, fFin As Date

Private dictHo As Object, dictLaminadoHist As Object, dictProdVoles As Object
Private dictLaminadoPrimerDia As Object, dictLongitudesERP As Object, dictIncProdP As Object
Private dictFactERP_DNI As Object, dictStaticDur As Object, dictEnsayosReales As Object
Private dictAlertasLaminado As Object, dictDNICortados As Object
Private dictBTotal As Object, dictBMalos As Object, dictBMalosCorte As Object
Private dictDNIPeaje As Object, dictDNIPeaje_C As Object
Private dictDebug_ERP As Object, dictDebug_Laminado As Object

Private mInyeccion As Double, vBrutoCaliente As Double, mParadas As Double, mCambios As Double
Private evParadas As Integer, evCambios As Integer, mIncidencias As Double, totalKgInyectados As Double
Private mProdAvanceTotal As Double, mCortadosAvance As Double, vBrutoAvance As Double, vFactAvance As Double
Private mTransf As Double, vBrutoERP As Double, vFactERP As Double, kgBrutoERP As Double, kgFactERP As Double
Private vBrutoLaminado As Double, vFactLaminado As Double, kgBrutoLaminado As Double, kgFactLaminado As Double
Private vBrutoTransf As Double, vFactTransf As Double, kgBrutoTransf As Double, kgFactTransf As Double
Private mIncidenciasCorte As Double, pctAvanceProd As Double

Private c_Freq(1 To 8) As Long, c_MtsRep(1 To 8) As Double
Private c_Freq_C(1 To 8) As Long, c_MtsRep_C(1 To 8) As Double
Private c_Lados As Object, c_LadosMts As Object, c_Lados_C As Object, c_LadosMts_C As Object

Private t_CI_Bruto As Double, t_CK_Bruto As Double, t_CM_Bruto As Double
Private t_DK_Kg As Double, t_DL_Kg As Double, t_DM_Kg As Double
Private t_CU As Double, t_CV As Double, t_CW_CX As Double

Private t_CI_Bruto_C As Double, t_CK_Bruto_C As Double, t_CM_Bruto_C As Double
Private t_DK_Kg_C As Double, t_DL_Kg_C As Double, t_DM_Kg_C As Double
Private t_CU_C As Double, t_CV_C As Double, t_CW_CX_C As Double

Private t_CP_Trans As Double, t_CQ_Trans As Double, kgTransiciones As Double
Private cntArrConv As Long, cntArrVisco As Long, cntFinConv As Long, cntFinVisco As Long, cntCambios As Long
Private rMtsArrConv As Double, rVolArrConv As Double, rMtsArrVisco As Double, rVolArrVisco As Double
Private rMtsFinConv As Double, rVolFinConv As Double, rMtsFinVisco As Double, rVolFinVisco As Double
Private kgArrConv As Double, kgArrVisco As Double, kgFinConv As Double, kgFinVisco As Double
Private freqColor As Long, mtsTeoColor As Double
Private freqVac0_50 As Long, mtsTeoVac0_50 As Double, freqVac50_100 As Long, mtsTeoVac50_100 As Double
Private freqVac100_200 As Long, mtsTeoVac100_200 As Double, freqVac200 As Long, mtsTeoVac200 As Double

Private t_CP_Trans_C As Double, t_CQ_Trans_C As Double, kgTransiciones_C As Double
Private cntArrConv_C As Long, cntArrVisco_C As Long, cntFinConv_C As Long, cntFinVisco_C As Long, cntCambios_C As Long
Private rMtsArrConv_C As Double, rVolArrConv_C As Double, rMtsArrVisco_C As Double, rVolArrVisco_C As Double
Private rMtsFinConv_C As Double, rVolFinConv_C As Double, rMtsFinVisco_C As Double, rVolFinVisco_C As Double
Private kgArrConv_C As Double, kgArrVisco_C As Double, kgFinConv_C As Double, kgFinVisco_C As Double
Private freqColor_C As Long, mtsTeoColor_C As Double
Private freqVac0_50_C As Long, mtsTeoVac0_50_C As Double, freqVac50_100_C As Long, mtsTeoVac50_100_C As Double
Private freqVac100_200_C As Long, mtsTeoVac100_200_C As Double, freqVac200_C As Long, mtsTeoVac200_C As Double
Private vSS_Corte As Double, kgSS_Corte As Double

Private colExcepcionesLab As Collection, colAlertasLaminado As Collection, colEstrechamiento As Collection
Private colDebugRows As Collection
Private totLotesAuditados As Long, cntLotesConformes As Long, cntLotesFalloDens As Long, cntLotesFalloDur As Long

Private arrSalida(1 To 8, 1 To 5) As Variant
Private arrSalidaB(1 To 4, 1 To 9) As Variant
Private arrAvance(1 To 7, 1 To 2) As Variant
Private arrConsolidado(1 To 4, 1 To 6) As Variant
Private arrT1(1 To 5, 1 To 5) As Variant
Private arrT2_Prod(1 To 13, 1 To 8) As Variant
Private arrT2_Corte(1 To 13, 1 To 8) As Variant
Private arrT3(1 To 6, 1 To 9) As Variant
Private arrD_Res(1 To 5, 1 To 5) As Variant
Private arrD1_Prod(1 To 6, 1 To 8) As Variant
Private arrD1_Corte(1 To 6, 1 To 9) As Variant
Private arrD2_Prod(1 To 8, 1 To 8) As Variant
Private arrD2_Corte(1 To 8, 1 To 8) As Variant
Private arrE_Res(1 To 5, 1 To 3) As Variant
Private arrE_Det() As Variant, arrF_Det() As Variant, arrD3_Est() As Variant
Private numExcLab As Long, nFilasE2 As Long, numAlertasN As Long, nFilasF As Long, numEstrech As Long, nFilasEst As Long
Private colAlertasCurado As Collection, colAlertasVIP As Collection
Private arrG_Curado() As Variant, arrH_VIP() As Variant
Private numCurado As Long, nFilasG As Long, numVIPTrans As Long, nFilasH As Long

Private sevC_n(1 To 8) As Long, sevC_MtsP(1 To 8) As Double, sevC_MtsCG(1 To 8) As Double, sevC_SinDano(1 To 8) As Long
Private sevC_Mixtos As Long, sevC_NoAudit3D As Long
Private sevL_n As Object, sevL_MtsP As Object, sevL_MtsCG As Object, sevL_SinDano As Object
Private sevL_Mixtos As Long
Private arrC41_Causas() As Variant, arrC42_Lados() As Variant
Private nFilasC41 As Long, nFilasC42 As Long



Private Sub UserForm_Initialize()
    txtFechaInicio.Value = Format(Date - 7, "dd/mm/yyyy")
    txtFechaFin.Value = Format(Date - 3, "dd/mm/yyyy")
End Sub

Private Sub ResetearVariablesModulo()
    mInyeccion = 0: vBrutoCaliente = 0: mParadas = 0: mCambios = 0
    evParadas = 0: evCambios = 0: mIncidencias = 0: totalKgInyectados = 0
    mProdAvanceTotal = 0: mCortadosAvance = 0: vBrutoAvance = 0: vFactAvance = 0
    mTransf = 0: vBrutoERP = 0: vFactERP = 0: kgBrutoERP = 0: kgFactERP = 0
    vBrutoLaminado = 0: vFactLaminado = 0: kgBrutoLaminado = 0: kgFactLaminado = 0
    vBrutoTransf = 0: vFactTransf = 0: kgBrutoTransf = 0: kgFactTransf = 0
    mIncidenciasCorte = 0: pctAvanceProd = 0
    Erase c_Freq: Erase c_MtsRep: Erase c_Freq_C: Erase c_MtsRep_C
    t_CI_Bruto = 0: t_CK_Bruto = 0: t_CM_Bruto = 0: t_DK_Kg = 0: t_DL_Kg = 0: t_DM_Kg = 0: t_CU = 0: t_CV = 0: t_CW_CX = 0
    t_CI_Bruto_C = 0: t_CK_Bruto_C = 0: t_CM_Bruto_C = 0: t_DK_Kg_C = 0: t_DL_Kg_C = 0: t_DM_Kg_C = 0: t_CU_C = 0: t_CV_C = 0: t_CW_CX_C = 0
    t_CP_Trans = 0: t_CQ_Trans = 0: kgTransiciones = 0
    cntArrConv = 0: cntArrVisco = 0: cntFinConv = 0: cntFinVisco = 0: cntCambios = 0
    rMtsArrConv = 0: rVolArrConv = 0: rMtsArrVisco = 0: rVolArrVisco = 0
    rMtsFinConv = 0: rVolFinConv = 0: rMtsFinVisco = 0: rVolFinVisco = 0
    kgArrConv = 0: kgArrVisco = 0: kgFinConv = 0: kgFinVisco = 0
    freqColor = 0: mtsTeoColor = 0: freqVac0_50 = 0: mtsTeoVac0_50 = 0: freqVac50_100 = 0: mtsTeoVac50_100 = 0
    freqVac100_200 = 0: mtsTeoVac100_200 = 0: freqVac200 = 0: mtsTeoVac200 = 0
    t_CP_Trans_C = 0: t_CQ_Trans_C = 0: kgTransiciones_C = 0
    cntArrConv_C = 0: cntArrVisco_C = 0: cntFinConv_C = 0: cntFinVisco_C = 0: cntCambios_C = 0
    rMtsArrConv_C = 0: rVolArrConv_C = 0: rMtsArrVisco_C = 0: rVolArrVisco_C = 0
    rMtsFinConv_C = 0: rVolFinConv_C = 0: rMtsFinVisco_C = 0: rVolFinVisco_C = 0
    kgArrConv_C = 0: kgArrVisco_C = 0: kgFinConv_C = 0: kgFinVisco_C = 0
    freqColor_C = 0: mtsTeoColor_C = 0: freqVac0_50_C = 0: mtsTeoVac0_50_C = 0: freqVac50_100_C = 0: mtsTeoVac50_100_C = 0
    freqVac100_200_C = 0: mtsTeoVac100_200_C = 0: freqVac200_C = 0: mtsTeoVac200_C = 0
    vSS_Corte = 0: kgSS_Corte = 0
    totLotesAuditados = 0: cntLotesConformes = 0: cntLotesFalloDens = 0: cntLotesFalloDur = 0
    
    Erase sevC_n: Erase sevC_MtsP: Erase sevC_MtsCG: Erase sevC_SinDano
    sevC_Mixtos = 0: sevC_NoAudit3D = 0: sevL_Mixtos = 0
End Sub

' ==============================================================================
' CAPA 1: MOTOR DE INGESTA, CÁLCULO FÍSICO Y REGISTRO DE LINAJE (FASES 0 A 2.5)
' ==============================================================================
Private Sub btnGenerar_Click()
    Dim arrPartes() As String, p As Integer, trozo As String
    Dim i As Long, rE As Long, rA As Long, rS As Long, rEn As Long
    Dim sDensidadProd As String, kDNI As String
    
    If Not NewIsDate(txtFechaInicio.Value) Or Not NewIsDate(txtFechaFin.Value) Then
        MsgBox "Por favor, introduce fechas válidas (dd/mm/yyyy).", vbExclamation, "Gemelo Digital"
        Exit Sub
    End If

    Call ResetearVariablesModulo
    fIni = ParsearFechaSegura(txtFechaInicio.Value)
    fFin = ParsearFechaSegura(txtFechaFin.Value)

    On Error Resume Next
    Set wsProd = ThisWorkbook.Sheets("PROD")
    Set wsERP = ThisWorkbook.Sheets("ERP")
    Set wsLaminado = ThisWorkbook.Sheets("ERP_LAMINADO")
    Set wsAnalisis = ThisWorkbook.Sheets("Analisis")
    Set wsStatic = ThisWorkbook.Sheets("STATIC")
    Set wsEnsayos = ThisWorkbook.Sheets("ENSAYOS")
    Set wsDebug = ThisWorkbook.Sheets("DEBUG_ENGINE")
    If wsDebug Is Nothing Then
        Set wsDebug = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.count))
        wsDebug.Name = "DEBUG_ENGINE"
    End If
    On Error GoTo 0

    If wsProd Is Nothing Or wsERP Is Nothing Or wsAnalisis Is Nothing Then
        MsgBox "Faltan hojas base (PROD, ERP, o Analisis).", vbCritical
        Exit Sub
    End If

    Set dictHo = CreateObject("Scripting.Dictionary"): dictHo.CompareMode = vbTextCompare
    Set dictLaminadoHist = CreateObject("Scripting.Dictionary"): dictLaminadoHist.CompareMode = vbTextCompare
    Set dictProdVoles = CreateObject("Scripting.Dictionary"): dictProdVoles.CompareMode = vbTextCompare
    Set dictLaminadoPrimerDia = CreateObject("Scripting.Dictionary"): dictLaminadoPrimerDia.CompareMode = vbTextCompare
    Set dictLongitudesERP = CreateObject("Scripting.Dictionary"): dictLongitudesERP.CompareMode = vbTextCompare
    Set dictIncProdP = CreateObject("Scripting.Dictionary"): dictIncProdP.CompareMode = vbTextCompare
    Set dictFactERP_DNI = CreateObject("Scripting.Dictionary"): dictFactERP_DNI.CompareMode = vbTextCompare
    Set dictStaticDur = CreateObject("Scripting.Dictionary"): dictStaticDur.CompareMode = vbTextCompare
    Set dictEnsayosReales = CreateObject("Scripting.Dictionary"): dictEnsayosReales.CompareMode = vbTextCompare
    Set dictAlertasLaminado = CreateObject("Scripting.Dictionary"): dictAlertasLaminado.CompareMode = vbTextCompare
    Set dictDNICortados = CreateObject("Scripting.Dictionary"): dictDNICortados.CompareMode = vbTextCompare
    Set dictDebug_ERP = CreateObject("Scripting.Dictionary"): dictDebug_ERP.CompareMode = vbTextCompare
    Set dictDebug_Laminado = CreateObject("Scripting.Dictionary"): dictDebug_Laminado.CompareMode = vbTextCompare

    If Not wsStatic Is Nothing Then
        Dim uFStat As Long: uFStat = wsStatic.Cells(wsStatic.Rows.count, "B").End(xlUp).Row
        If uFStat >= 5 Then
            Dim dStat As Variant: dStat = wsStatic.Range("B5:D" & uFStat).Value
            For rS = 1 To UBound(dStat, 1)
                If Trim(CStr(dStat(rS, 1) & "")) <> "" And IsNumeric(dStat(rS, 2)) And IsNumeric(dStat(rS, 3)) Then
                    dictStaticDur(UCase(Trim(CStr(dStat(rS, 1))))) = Array(SafeDbl(dStat(rS, 2)), SafeDbl(dStat(rS, 3)))
                End If
            Next rS
        End If
    End If

    If Not wsEnsayos Is Nothing Then
        Dim uFEns As Long: uFEns = wsEnsayos.Cells(wsEnsayos.Rows.count, "B").End(xlUp).Row
        If uFEns >= 2 Then
            Dim dens As Variant: dens = wsEnsayos.Range("B2:B" & uFEns).Value
            For rEn = 1 To UBound(dens, 1)
                If Trim(CStr(dens(rEn, 1) & "")) <> "" Then
                    dictEnsayosReales(Trim(CStr(dens(rEn, 1)))) = True
                End If
            Next rEn
        End If
    End If

    Dim ultFilaERP As Long: ultFilaERP = wsERP.Cells(wsERP.Rows.count, "C").End(xlUp).Row
    If ultFilaERP >= 2 Then
        Dim datosERP As Variant: datosERP = wsERP.Range("A2:M" & ultFilaERP).Value
        Dim kERP As String, kDNI_E As String, seccionM As String
        For rE = 1 To UBound(datosERP, 1)
            seccionM = UCase(Trim(CStr(datosERP(rE, 13) & "")))
            If InStr(seccionM, "AGLOMERADO") = 0 And InStr(seccionM, "AGL") = 0 And InStr(seccionM, "ALG") = 0 Then
                If Trim(CStr(datosERP(rE, 3) & "")) <> "" Then
                    kERP = Trim(CStr(datosERP(rE, 3))) & "|" & Trim(CStr(datosERP(rE, 4))) & "|" & Trim(CStr(datosERP(rE, 5)))
                    dictLongitudesERP(kERP) = SafeDbl(datosERP(rE, 7))
                    
                    kDNI_E = Trim(CStr(datosERP(rE, 3))) & "|" & Trim(CStr(datosERP(rE, 4)))
                    If Not dictFactERP_DNI.Exists(kDNI_E) Then
                        dictFactERP_DNI.Add kDNI_E, SafeDbl(datosERP(rE, 12))
                    Else
                        dictFactERP_DNI(kDNI_E) = dictFactERP_DNI(kDNI_E) + SafeDbl(datosERP(rE, 12))
                    End If
                End If
            End If
        Next rE
    End If

    If Not wsLaminado Is Nothing Then
        Dim uFN As Long: uFN = wsLaminado.Cells(wsLaminado.Rows.count, 1).End(xlUp).Row
        If uFN >= 2 Then
            Dim dNAll As Variant: dNAll = wsLaminado.Range("A2:C" & uFN).Value
            For rA = 1 To UBound(dNAll, 1)
                If NewIsDate(dNAll(rA, 1)) And Trim(CStr(dNAll(rA, 2))) <> "" Then
                    Dim kA As String: kA = Trim(CStr(dNAll(rA, 2))) & "|" & Trim(CStr(dNAll(rA, 3)))
                    Dim fecA As Date: fecA = ParsearFechaSegura(dNAll(rA, 1))
                    If Not dictLaminadoPrimerDia.Exists(kA) Then dictLaminadoPrimerDia.Add kA, fecA Else If fecA < dictLaminadoPrimerDia(kA) Then dictLaminadoPrimerDia(kA) = fecA
                End If
            Next rA
        End If
    End If

    Dim ultFilaProd As Long: ultFilaProd = wsProd.Cells(wsProd.Rows.count, "B").End(xlUp).Row
    If ultFilaProd < 5 Then Exit Sub
    Dim datosProd As Variant: datosProd = wsProd.Range("A1:DU" & ultFilaProd).Value

    ' --- FASE 0: INDEXACIÓN DE VOLÚMENES Y REGLAS JIT ---
    For i = 5 To ultFilaProd
        sDensidadProd = UCase(Trim(CStr(datosProd(i, 5))))
        kDNI = Trim(CStr(datosProd(i, 2))) & "|" & Trim(CStr(datosProd(i, 4)))

        If sDensidadProd <> "" Then
            Dim ho As Double: ho = SafeDbl(datosProd(i, 46))
            If ho > 0 Then
                If Not dictHo.Exists(sDensidadProd) Then dictHo(sDensidadProd) = Array(0#, 0)
                Dim arrH As Variant: arrH = dictHo(sDensidadProd)
                arrH(0) = arrH(0) + ho: arrH(1) = arrH(1) + 1: dictHo(sDensidadProd) = arrH
            End If
        End If

        If Trim(CStr(datosProd(i, 2))) <> "" Then
            Dim vBrutoCorte As Double: vBrutoCorte = SafeDbl(datosProd(i, 47))
            If vBrutoCorte = 0 Then vBrutoCorte = SafeDbl(datosProd(i, 48))
            Dim vNeto As Double: vNeto = SafeDbl(datosProd(i, 52))
            If vBrutoCorte > 0 And vBrutoCorte < vNeto Then vBrutoCorte = vNeto
            
            Dim valAE_0 As Double: valAE_0 = ParsearDerramesLocal(CStr(datosProd(i, 31)))
            If valAE_0 <= 0 Then valAE_0 = 55.5
            Dim valAY_0 As Double: valAY_0 = SafeDbl(datosProd(i, 51))
            Dim valBE_0 As Double: valBE_0 = SafeDbl(datosProd(i, 57))
            Dim vBH_0 As Double: vBH_0 = SafeDbl(datosProd(i, 60))
            Dim vBI_0 As Double: vBI_0 = SafeDbl(datosProd(i, 61))
            Dim vNetoLaminado0 As Double: vNetoLaminado0 = SafeDbl(datosProd(i, 62))
            Dim hERP_LAMINADO0 As Double: hERP_LAMINADO0 = SafeDbl(datosProd(i, 59))
            Dim hLam_N0 As Double: hLam_N0 = SafeDbl(datosProd(i, 63))
            
            Dim strEv0 As String: strEv0 = UCase(Trim(CStr(datosProd(i, 22) & "")))
            Dim isVisco0 As Boolean: isVisco0 = EsViscoelasticaPorDensidad(sDensidadProd) Or (InStr(strEv0, "VISCO") > 0)
            Dim ratioMin0 As Double: ratioMin0 = IIf(isVisco0, 0.4, 0.5)
            
            Dim vBrutoLaminado0 As Double: vBrutoLaminado0 = IIf(vBI_0 > 0, vBI_0, vBH_0)
            Dim maxBrutoFisicoN As Double: maxBrutoFisicoN = IIf(vBI_0 >= vBH_0, vBI_0, vBH_0)
            Dim factorMetrosLaminado As Double: factorMetrosLaminado = 1#
            
            Dim flagAlertaN As Integer: flagAlertaN = 0
            Dim sMetricaAlerta As String: sMetricaAlerta = ""
            Dim sTipoAnomalia As String: sTipoAnomalia = ""
            Dim sAccionJIT As String: sAccionJIT = ""
            
            If vNetoLaminado0 > 0 Then
                If valAY_0 >= 5# And (valAY_0 + valBE_0) > (valAE_0 + 2#) Then
                    Dim lRestoMix As Double
                    If valAE_0 >= 54# Then lRestoMix = 54# - valAY_0 Else lRestoMix = valAE_0 - valAY_0
                    If lRestoMix < 0 Then lRestoMix = 0
                    If valBE_0 > 0 Then factorMetrosLaminado = lRestoMix / valBE_0
                    
                    flagAlertaN = 2
                    sMetricaAlerta = "AY: " & Format(valAY_0, "0.0") & "m + BE: " & Format(valBE_0, "0.0") & "m"
                    sTipoAnomalia = "Largo Compartido en Mixto (>AE)"
                    sAccionJIT = "Tramo Laminado ajustado a " & Format(lRestoMix, "0.0") & " m"
                ElseIf valBE_0 > 0 And valBE_0 <= 37# And (valAE_0 - valAY_0) > (valBE_0 + 5#) And vBI_0 > (valBE_0 * 2.5 * 1.3) Then
                    flagAlertaN = 1
                    sMetricaAlerta = "BE: " & Format(valBE_0, "0.0") & "m vs AE: " & Format(valAE_0, "0.0") & "m"
                    sTipoAnomalia = "Largo Madre Mal Tecleado (<=37m)"
                    sAccionJIT = "Rescatado Largo Real (" & Format(valAE_0 - valAY_0, "0.0") & " m)"
                End If
                
                If vNetoLaminado0 > vBrutoLaminado0 Then
                    If vBH_0 >= vNetoLaminado0 Then
                        vBrutoLaminado0 = vBH_0
                    ElseIf maxBrutoFisicoN > 0 And vNetoLaminado0 <= (maxBrutoFisicoN * 1.12) Then
                        vBrutoLaminado0 = vNetoLaminado0
                        If vNetoLaminado0 > (maxBrutoFisicoN * 1.03) And flagAlertaN = 0 Then
                            flagAlertaN = 2
                            sMetricaAlerta = "Vlam: " & Format(vNetoLaminado0, "0.0") & " vs Bruto: " & Format(maxBrutoFisicoN, "0.0") & " m³"
                            sTipoAnomalia = "Elongación / Ajuste Piel (3%-12%)"
                            sAccionJIT = "Bruto igualado a Vlam (" & Format(vNetoLaminado0, "0.0") & " m³)"
                        End If
                    ElseIf maxBrutoFisicoN > 0 Then
                        vBrutoLaminado0 = maxBrutoFisicoN
                        flagAlertaN = 1
                        sMetricaAlerta = "Vlam: " & Format(vNetoLaminado0, "0.0") & " vs Bruto: " & Format(maxBrutoFisicoN, "0.0") & " m³"
                        sTipoAnomalia = "Sobreimputación Masiva (BJ >> BI/BH)"
                        sAccionJIT = "Tope Bruto Físico (" & Format(maxBrutoFisicoN, "0.0") & " m³)"
                    Else
                        vBrutoLaminado0 = vNetoLaminado0
                    End If
                ElseIf hERP_LAMINADO0 > 0 And hLam_N0 > 0 And hLam_N0 < (hERP_LAMINADO0 * ratioMin0) Then
                    vBrutoLaminado0 = vNetoLaminado0 / 0.92
                    factorMetrosLaminado = hLam_N0 / hERP_LAMINADO0
                    flagAlertaN = 2
                    sMetricaAlerta = "H_lam: " & Format(hLam_N0, "0.000") & " / " & Format(hERP_LAMINADO0, "0.000") & " m"
                    sTipoAnomalia = "Consumo Parcial / Rollo Suelto"
                    sAccionJIT = "Bruto y Mts escalados (" & Format(vBrutoLaminado0, "0.0") & " m³)"
                End If
                
                If flagAlertaN > 0 Then
                    Dim sFechaFab0 As String
                    If NewIsDate(datosProd(i, 1)) Then sFechaFab0 = Format(ParsearFechaSegura(datosProd(i, 1)), "dd/mm/yyyy") Else sFechaFab0 = "-"
                    Dim sFormula0 As String: sFormula0 = Trim(CStr(datosProd(i, 5) & "")) & " " & Trim(CStr(datosProd(i, 6) & ""))
                    Dim sSeccion0 As String: sSeccion0 = IIf(valAY_0 > 0, "BLOQUES / LINEA_LAMINADO_C", "LINEA_LAMINADO_C")
                    
                    dictAlertasLaminado(kDNI) = Array(sFechaFab0, Replace(kDNI, "|", " | "), sFormula0, sSeccion0, sMetricaAlerta, sTipoAnomalia, sAccionJIT, flagAlertaN)
                End If
            End If
            
            Dim pLen As Double: pLen = valAY_0
            If pLen = 0 Then pLen = valBE_0
            If pLen = 0 Then pLen = valAE_0
            If pLen <= 0 Then pLen = 55.5
            
            Dim ancObj As Double: ancObj = SafeDbl(datosProd(i, 7))
            Dim altCali As Double: altCali = SafeDbl(datosProd(i, 46))
            Dim dReal0 As Double: dReal0 = SafeDbl(datosProd(i, 29))
            Dim dTeo0 As Double: dTeo0 = val(Replace(Trim(CStr(datosProd(i, 5) & "")), ",", "."))
            Dim dApl0 As Double
            If dReal0 > 0 Then
                dApl0 = dReal0
            Else
                If dTeo0 >= 26 Then dApl0 = dTeo0 - 0.2 Else If dTeo0 > 0 Then dApl0 = dTeo0 - 0.4 Else dApl0 = 0
                If dApl0 < 0 Then dApl0 = 0
            End If
            
            Dim kgB_0 As Double: kgB_0 = SafeDbl(datosProd(i, 110))
            If kgB_0 = 0 Then kgB_0 = SafeDbl(datosProd(i, 111))
            If kgB_0 = 0 Then kgB_0 = SafeDbl(datosProd(i, 113))
            Dim kgF_0 As Double: kgF_0 = SafeDbl(datosProd(i, 112))
            If kgF_0 = 0 Then kgF_0 = SafeDbl(datosProd(i, 114))
            
            dictProdVoles(kDNI) = Array(vBrutoCorte, vNeto, pLen, ancObj, altCali, dApl0, kgB_0, kgF_0, vBrutoLaminado0, vNetoLaminado0, factorMetrosLaminado)
            
            Dim strTipos0 As String: strTipos0 = Trim(CStr(datosProd(i, 14)))
            Dim strMts0 As String: strMts0 = Trim(CStr(datosProd(i, 16)))
            Dim mIncP As Double: mIncP = 0
            
            If strTipos0 <> "" And UCase(strTipos0) <> "NO" And strTipos0 <> "0" Then
                If wsProd.Cells(i, 14).Font.ColorIndex <> xlAutomatic And wsProd.Cells(i, 14).Font.Color <> 0 _
                Or wsProd.Cells(i, 16).Font.ColorIndex <> xlAutomatic And wsProd.Cells(i, 16).Font.Color <> 0 Then
                    mIncP = ParsearSumaMetros(strMts0)
                End If
            End If
            
            If Not dictIncProdP.Exists(kDNI) Then dictIncProdP.Add kDNI, mIncP Else dictIncProdP(kDNI) = dictIncProdP(kDNI) + mIncP
        End If
    Next i

    ' --- FASE 1: INYECCIÓN / PRODUCCIÓN ---
    Dim dictDNI_Hoy As Object: Set dictDNI_Hoy = CreateObject("Scripting.Dictionary")

    For i = 5 To ultFilaProd
        If NewIsDate(datosProd(i, 1)) Then
            Dim fechaFila As Date: fechaFila = ParsearFechaSegura(datosProd(i, 1))
            If fechaFila >= fIni And fechaFila <= fFin Then

                Dim valU As Double: valU = SafeDbl(datosProd(i, 21))
                Dim strV As String: strV = UCase(Trim(CStr(datosProd(i, 22) & "")))
                Dim isViscoF1 As Boolean: isViscoF1 = EsViscoelasticaPorDensidad(CStr(datosProd(i, 5))) Or (InStr(strV, "VISCO") > 0)
                Dim tieneArrF1 As Boolean: tieneArrF1 = (InStr(strV, "ARRANQUE") > 0)
                Dim esParadaCola As Boolean: esParadaCola = (InStr(strV, "PARADA") > 0 Or InStr(strV, "FIN") > 0)
                Dim esPl As Boolean: esPl = False
                Dim mCambiosPurosFila As Double: mCambiosPurosFila = valU
                
                If strV <> "" And strV <> "SIN CAMBIO" Then
                    arrPartes = Split(strV, "/")
                    For p = LBound(arrPartes) To UBound(arrPartes)
                        trozo = Trim(arrPartes(p))
                        If trozo <> "" And InStr(trozo, "ARRANQUE") = 0 And InStr(trozo, "PARADA") = 0 And InStr(trozo, "FIN") = 0 And trozo <> "SIN CAMBIO" Then
                            If InStr(trozo, "ANCHO") = 0 Then esPl = True
                        End If
                    Next p
                End If

                If tieneArrF1 Then
                    evParadas = evParadas + 1
                    mParadas = mParadas + IIf(isViscoF1, 3#, 5#)
                    mCambiosPurosFila = mCambiosPurosFila - 5#
                End If
                If esParadaCola Then
                    evParadas = evParadas + 1
                    mParadas = mParadas + 5#
                    mCambiosPurosFila = mCambiosPurosFila - 5#
                End If
                If mCambiosPurosFila < 0 Then mCambiosPurosFila = 0
                If esPl Then evCambios = evCambios + 1: mCambios = mCambios + mCambiosPurosFila
                
                Dim strTipos1 As String: strTipos1 = Trim(CStr(datosProd(i, 14)))
                Dim strMts1 As String: strMts1 = Trim(CStr(datosProd(i, 16)))
                If strTipos1 <> "" And UCase(strTipos1) <> "NO" And strTipos1 <> "0" Then
                    If wsProd.Cells(i, 14).Font.ColorIndex <> xlAutomatic And wsProd.Cells(i, 14).Font.Color <> 0 _
                    Or wsProd.Cells(i, 16).Font.ColorIndex <> xlAutomatic And wsProd.Cells(i, 16).Font.Color <> 0 Then
                        mIncidencias = mIncidencias + ParsearSumaMetros(strMts1)
                    End If
                End If

                kDNI = Trim(CStr(datosProd(i, 2))) & "|" & Trim(CStr(datosProd(i, 4)))
                If Not dictDNI_Hoy.Exists(kDNI) And Trim(CStr(datosProd(i, 2))) <> "" Then
                    dictDNI_Hoy.Add kDNI, True
                    
                    Dim valAY As Double: valAY = SafeDbl(datosProd(i, 51))
                    Dim valBE As Double: valBE = SafeDbl(datosProd(i, 57))
                    Dim valAE As Double: valAE = ParsearDerramesLocal(CStr(datosProd(i, 31)))
                    Dim blockL As Double: blockL = 0
                    
                    If valAY > 0 And valBE > 0 Then
                        blockL = valAY + valBE
                        If valAE > 0 And blockL > valAE Then blockL = valAE
                    ElseIf valAY > 0 Then
                        If esParadaCola Then
                            blockL = valAY
                        ElseIf valAE > 0 And valAY < (valAE * 0.85) Then
                            blockL = valAE
                        Else
                            blockL = valAY
                        End If
                    ElseIf valBE > 0 Then
                        If valAE > 0 And valBE < (valAE * 0.85) Then blockL = valAE Else blockL = valBE
                    Else
                        blockL = valAE
                    End If
                    If blockL <= 0 Then blockL = 55.5
                    
                    mInyeccion = mInyeccion + blockL

                    Dim anchoReactor As Double: anchoReactor = SafeDbl(datosProd(i, 83))
                    If anchoReactor = 0 Then anchoReactor = SafeDbl(datosProd(i, 7))
                    If anchoReactor = 0 Then anchoReactor = 2.05
                    Dim altoReactor As Double: altoReactor = SafeDbl(datosProd(i, 46))
                    If altoReactor = 0 Then altoReactor = 1.05
                    
                    Dim volInyectadoBloque As Double: volInyectadoBloque = blockL * anchoReactor * altoReactor
                    vBrutoCaliente = vBrutoCaliente + volInyectadoBloque

                    Dim denReal As Double: denReal = SafeDbl(datosProd(i, 29))
                    Dim denTeoNum As Double: denTeoNum = val(Replace(Trim(CStr(datosProd(i, 5) & "")), ",", "."))
                    Dim densBloque As Double
                    If denReal > 0 Then
                        densBloque = denReal
                    Else
                        If denTeoNum >= 26 Then densBloque = denTeoNum - 0.2 Else densBloque = denTeoNum - 0.4
                        If densBloque < 0 Then densBloque = 0
                    End If
                    totalKgInyectados = totalKgInyectados + (volInyectadoBloque * densBloque)
                    
                    Dim esColaCorta As Boolean
                    esColaCorta = (esParadaCola And blockL < 15)
                    
                    If Not esColaCorta Then
                        mProdAvanceTotal = mProdAvanceTotal + blockL
                        
                        Dim hERP_Av As Double: hERP_Av = SafeDbl(datosProd(i, 59))
                        Dim hLam_Av As Double: hLam_Av = SafeDbl(datosProd(i, 63))
                        Dim isViscoAv As Boolean: isViscoAv = EsViscoelasticaPorDensidad(CStr(datosProd(i, 5))) Or (InStr(strV, "VISCO") > 0)
                        Dim ratioAv As Double: ratioAv = IIf(isViscoAv, 0.4, 0.5)
                        
                        Dim mEfectivosBE As Double: mEfectivosBE = valBE
                        If valBE > 0 And hERP_Av > 0 And hLam_Av < (hERP_Av * ratioAv) Then mEfectivosBE = 0
                        
                        Dim blqCompletado As Boolean: blqCompletado = False
                        If (valAY + mEfectivosBE) >= 42 Then
                            blqCompletado = True
                        ElseIf valAE > 0 And (valAY + mEfectivosBE) >= (valAE * 0.85) Then
                            blqCompletado = True
                        End If
                        
                        If blqCompletado Then
                            Dim mCutAv As Double: mCutAv = valAY + mEfectivosBE
                            If valAE > 0 And mCutAv > valAE Then mCutAv = valAE
                            mCortadosAvance = mCortadosAvance + mCutAv
                            
                            Dim vBrutoAvCorte As Double: vBrutoAvCorte = SafeDbl(datosProd(i, 47))
                            If vBrutoAvCorte = 0 Then vBrutoAvCorte = SafeDbl(datosProd(i, 48))
                            Dim vFactAvTemp As Double: vFactAvTemp = SafeDbl(datosProd(i, 52))
                            If vBrutoAvCorte > 0 And vBrutoAvCorte < vFactAvTemp Then vBrutoAvCorte = vFactAvTemp
                            
                            Dim vBrutoAvLaminado As Double: vBrutoAvLaminado = 0
                            If dictProdVoles.Exists(kDNI) Then
                                vBrutoAvLaminado = dictProdVoles(kDNI)(8)
                            Else
                                vBrutoAvLaminado = SafeDbl(datosProd(i, 61))
                                If vBrutoAvLaminado = 0 Then vBrutoAvLaminado = SafeDbl(datosProd(i, 60))
                            End If
                            
                            Dim vBrutoAvDNI As Double: vBrutoAvDNI = vBrutoAvCorte + vBrutoAvLaminado
                            If vBrutoAvDNI = 0 Then
                                Dim ancG_Av As Double: ancG_Av = SafeDbl(datosProd(i, 7)): If ancG_Av <= 0 Then ancG_Av = 2.03
                                Dim altAT_Av As Double: altAT_Av = SafeDbl(datosProd(i, 46)): If altAT_Av <= 0 Then altAT_Av = 1.05
                                vBrutoAvDNI = mCutAv * (ancG_Av + 0.02) * (altAT_Av - 0.05)
                                If vBrutoAvDNI < 0 Then vBrutoAvDNI = 0
                            End If
                            vBrutoAvance = vBrutoAvance + vBrutoAvDNI
                            
                            Dim vFactAvCorte As Double: vFactAvCorte = 0
                            If dictFactERP_DNI.Exists(kDNI) And valAY > 0 Then
                                vFactAvCorte = dictFactERP_DNI(kDNI)
                                If vFactAvCorte = 0 Then vFactAvCorte = SafeDbl(datosProd(i, 52))
                            End If
                            Dim vFactAvLaminado As Double: vFactAvLaminado = SafeDbl(datosProd(i, 62))
                            
                            vFactAvance = vFactAvance + vFactAvCorte + vFactAvLaminado
                        End If
                    End If
                End If
            End If
        End If
    Next i

    ' --- FASE 2: TRANSFORMACIÓN (CON CAPTURA DE TRAZABILIDAD POR DNI PARA DEBUG_ENGINE) ---
    If ultFilaERP >= 2 Then
        Dim datosERP2 As Variant: datosERP2 = wsERP.Range("A2:M" & ultFilaERP).Value
        Dim vB_Slab As Double, vF_Slab As Double, denSlab As Double
        For rE = 1 To UBound(datosERP2, 1)
            Dim seccionM2 As String: seccionM2 = UCase(Trim(CStr(datosERP2(rE, 13) & "")))
            
            If InStr(seccionM2, "AGLOMERADO") = 0 And InStr(seccionM2, "AGL") = 0 And InStr(seccionM2, "ALG") = 0 Then
                If NewIsDate(datosERP2(rE, 2)) Then
                    Dim fCorteRow As Date: fCorteRow = ParsearFechaSegura(datosERP2(rE, 2))
                    If fCorteRow >= fIni And fCorteRow <= fFin Then
                        Dim lenSlab As Double: lenSlab = SafeDbl(datosERP2(rE, 7))
                        mTransf = mTransf + lenSlab
                        
                        kDNI = Trim(CStr(datosERP2(rE, 3))) & "|" & Trim(CStr(datosERP2(rE, 4)))
                        If Trim(CStr(datosERP2(rE, 3))) <> "" Then dictDNICortados(kDNI) = True
                        
                        Dim fNetoERP As Double: fNetoERP = SafeDbl(datosERP2(rE, 12))
                        
                        If dictProdVoles.Exists(kDNI) Then
                            Dim aVoles As Variant: aVoles = dictProdVoles(kDNI)
                            Dim volSalva As Double
                            volSalva = lenSlab * (IIf(aVoles(3) > 0, aVoles(3), SafeDbl(datosERP2(rE, 8))) + 0.02) * (IIf(aVoles(4) > 0, aVoles(4), SafeDbl(datosERP2(rE, 9))) - 0.05)
                            If volSalva < 0 Then volSalva = 0
                            
                            If aVoles(0) > 0 Then vB_Slab = aVoles(0) * (lenSlab / aVoles(2)) Else vB_Slab = volSalva
                            If fNetoERP > 0 Then vF_Slab = fNetoERP Else vF_Slab = aVoles(1) * (lenSlab / aVoles(2))
                            If vB_Slab < vF_Slab Then vB_Slab = vF_Slab
                            denSlab = SafeDbl(aVoles(5))
                        Else
                            vB_Slab = lenSlab * (SafeDbl(datosERP2(rE, 8)) + 0.02) * (SafeDbl(datosERP2(rE, 9)) - 0.05)
                            If vB_Slab < 0 Then vB_Slab = 0
                            vF_Slab = fNetoERP
                            If vB_Slab < vF_Slab Then vB_Slab = vF_Slab
                            Dim dErpTeo As Double: dErpTeo = val(Replace(Trim(CStr(datosERP2(rE, 6) & "")), ",", "."))
                            If dErpTeo >= 26 Then denSlab = dErpTeo - 0.2 Else If dErpTeo > 0 Then denSlab = dErpTeo - 0.4 Else denSlab = 0
                        End If
                        
                        vBrutoERP = vBrutoERP + vB_Slab
                        vFactERP = vFactERP + vF_Slab
                        kgBrutoERP = kgBrutoERP + (vB_Slab * denSlab)
                        kgFactERP = kgFactERP + (vF_Slab * denSlab)
                        
                        If Not dictDebug_ERP.Exists(kDNI) Then
                            dictDebug_ERP(kDNI) = Array(lenSlab, vB_Slab, vF_Slab, vB_Slab * denSlab, vF_Slab * denSlab)
                        Else
                            Dim arrDbgE As Variant: arrDbgE = dictDebug_ERP(kDNI)
                            arrDbgE(0) = arrDbgE(0) + lenSlab
                            arrDbgE(1) = arrDbgE(1) + vB_Slab
                            arrDbgE(2) = arrDbgE(2) + vF_Slab
                            arrDbgE(3) = arrDbgE(3) + (vB_Slab * denSlab)
                            arrDbgE(4) = arrDbgE(4) + (vF_Slab * denSlab)
                            dictDebug_ERP(kDNI) = arrDbgE
                        End If
                    End If
                End If
            End If
        Next rE
    End If

    If Not wsLaminado Is Nothing Then
        Dim ultFilaLaminado As Long: ultFilaLaminado = wsLaminado.Cells(wsLaminado.Rows.count, 1).End(xlUp).Row
        If ultFilaLaminado >= 2 Then
            Dim datosLaminado As Variant: datosLaminado = wsLaminado.Range("A2:N" & ultFilaLaminado).Value
            Dim dictLaminadoHoy As Object: Set dictLaminadoHoy = CreateObject("Scripting.Dictionary")
            For rA = 1 To UBound(datosLaminado, 1)
                If NewIsDate(datosLaminado(rA, 1)) Then
                    Dim fLaminadoRow As Date: fLaminadoRow = ParsearFechaSegura(datosLaminado(rA, 1))
                    If fLaminadoRow >= fIni And fLaminadoRow <= fFin Then
                        kDNI = Trim(CStr(datosLaminado(rA, 2))) & "|" & Trim(CStr(datosLaminado(rA, 3)))
                        If Trim(CStr(datosLaminado(rA, 2))) <> "" Then dictDNICortados(kDNI) = True
                        
                        Dim vfRow As Double: vfRow = SafeDbl(datosLaminado(rA, 12))
                        Dim lenBlq As Double: lenBlq = SafeDbl(datosLaminado(rA, 13))
                        If Not dictLaminadoHoy.Exists(kDNI) Then
                            dictLaminadoHoy(kDNI) = Array(lenBlq, vfRow)
                        Else
                            Dim aNTemp As Variant: aNTemp = dictLaminadoHoy(kDNI)
                            aNTemp(1) = aNTemp(1) + vfRow: If lenBlq > 0 Then aNTemp(0) = lenBlq
                            dictLaminadoHoy(kDNI) = aNTemp
                        End If
                    End If
                End If
            Next rA
            
            Dim keyLaminado As Variant
            For Each keyLaminado In dictLaminadoHoy.keys
                kDNI = CStr(keyLaminado): Dim aN As Variant: aN = dictLaminadoHoy(kDNI)
                Dim mLaminadoImputado As Double: mLaminadoImputado = 0
                Dim factorEscN As Double: factorEscN = 1#
                If dictProdVoles.Exists(kDNI) Then factorEscN = SafeDbl(dictProdVoles(kDNI)(10))
                
                If dictLaminadoPrimerDia.Exists(kDNI) Then
                    If dictLaminadoPrimerDia(kDNI) >= fIni And dictLaminadoPrimerDia(kDNI) <= fFin Then
                        mLaminadoImputado = aN(0) * factorEscN
                        mTransf = mTransf + mLaminadoImputado
                    End If
                End If
                
                Dim factLaminado As Double: factLaminado = aN(1)
                Dim brutoLaminado As Double: brutoLaminado = 0
                Dim denLaminado As Double: denLaminado = 0
                Dim kgBLaminado As Double: kgBLaminado = 0
                Dim kgFLaminado As Double: kgFLaminado = 0
                
                If dictProdVoles.Exists(kDNI) Then
                    brutoLaminado = dictProdVoles(kDNI)(8)
                    If dictProdVoles(kDNI)(9) > 0 Then factLaminado = dictProdVoles(kDNI)(9)
                    denLaminado = SafeDbl(dictProdVoles(kDNI)(5))
                    kgBLaminado = brutoLaminado * denLaminado
                    kgFLaminado = factLaminado * denLaminado
                End If
                If brutoLaminado = 0 Then brutoLaminado = factLaminado / 0.9
                If kgBLaminado = 0 Then kgBLaminado = brutoLaminado * denLaminado
                If kgFLaminado = 0 Then kgFLaminado = factLaminado * denLaminado
                
                vBrutoLaminado = vBrutoLaminado + brutoLaminado
                vFactLaminado = vFactLaminado + factLaminado
                kgBrutoLaminado = kgBrutoLaminado + kgBLaminado
                kgFactLaminado = kgFactLaminado + kgFLaminado
                
                dictDebug_Laminado(kDNI) = Array(mLaminadoImputado, brutoLaminado, factLaminado, kgBLaminado, kgFLaminado, factorEscN)
            Next keyLaminado
        End If
    End If

    vBrutoTransf = vBrutoERP + vBrutoLaminado
    vFactTransf = vFactERP + vFactLaminado
    kgBrutoTransf = kgBrutoERP + kgBrutoLaminado
    kgFactTransf = kgFactERP + kgFactLaminado

    Dim keyCortado As Variant
    For Each keyCortado In dictDNICortados.keys
        If dictIncProdP.Exists(CStr(keyCortado)) Then
            mIncidenciasCorte = mIncidenciasCorte + dictIncProdP(CStr(keyCortado))
        End If
    Next keyCortado

    ' --- FASE 2.5: CALIDAD DUAL, LABORATORIO Y CONSTRUCCIÓN DE FILAS DEBUG_ENGINE ---
    Set dictBTotal = CreateObject("Scripting.Dictionary"): dictBTotal.CompareMode = vbTextCompare
    Set dictBMalos = CreateObject("Scripting.Dictionary"): dictBMalos.CompareMode = vbTextCompare
    Set dictBMalosCorte = CreateObject("Scripting.Dictionary"): dictBMalosCorte.CompareMode = vbTextCompare
    Set dictDNIPeaje = CreateObject("Scripting.Dictionary"): dictDNIPeaje.CompareMode = vbTextCompare
    Set dictDNIPeaje_C = CreateObject("Scripting.Dictionary"): dictDNIPeaje_C.CompareMode = vbTextCompare
    
    Set c_Lados = CreateObject("Scripting.Dictionary"): c_Lados.CompareMode = vbTextCompare
    Set c_LadosMts = CreateObject("Scripting.Dictionary"): c_LadosMts.CompareMode = vbTextCompare
    c_Lados.Add "IZQUIERDA", 0: c_Lados.Add "DERECHA", 0: c_Lados.Add "AMBOS", 0: c_Lados.Add "NO LOC.", 0
    c_LadosMts.Add "IZQUIERDA", 0#: c_LadosMts.Add "DERECHA", 0#: c_LadosMts.Add "AMBOS", 0#: c_LadosMts.Add "NO LOC.", 0#

    Set c_Lados_C = CreateObject("Scripting.Dictionary"): c_Lados_C.CompareMode = vbTextCompare
    Set c_LadosMts_C = CreateObject("Scripting.Dictionary"): c_LadosMts_C.CompareMode = vbTextCompare
    c_Lados_C.Add "IZQUIERDA", 0: c_Lados_C.Add "DERECHA", 0: c_Lados_C.Add "AMBOS", 0: c_Lados_C.Add "NO LOC.", 0
    c_LadosMts_C.Add "IZQUIERDA", 0#: c_LadosMts_C.Add "DERECHA", 0#: c_LadosMts_C.Add "AMBOS", 0#: c_LadosMts_C.Add "NO LOC.", 0#
    
    Dim dictLotesVistos As Object: Set dictLotesVistos = CreateObject("Scripting.Dictionary"): dictLotesVistos.CompareMode = vbTextCompare
    Dim dictAlertasVistas As Object: Set dictAlertasVistas = CreateObject("Scripting.Dictionary"): dictAlertasVistas.CompareMode = vbTextCompare
    Dim dictEstrechamientoVisto As Object: Set dictEstrechamientoVisto = CreateObject("Scripting.Dictionary"): dictEstrechamientoVisto.CompareMode = vbTextCompare
    Dim dictDNIDebugVisto As Object: Set dictDNIDebugVisto = CreateObject("Scripting.Dictionary"): dictDNIDebugVisto.CompareMode = vbTextCompare
    Set colExcepcionesLab = New Collection
    Set colAlertasLaminado = New Collection
    Set colEstrechamiento = New Collection
    Set colDebugRows = New Collection
    Dim dictCuradoVisto As Object: Set dictCuradoVisto = CreateObject("Scripting.Dictionary"): dictCuradoVisto.CompareMode = vbTextCompare
    Dim dictVIPTransVisto As Object: Set dictVIPTransVisto = CreateObject("Scripting.Dictionary"): dictVIPTransVisto.CompareMode = vbTextCompare
    Set colAlertasCurado = New Collection
    Set colAlertasVIP = New Collection
    
    Set sevL_n = CreateObject("Scripting.Dictionary"): sevL_n.CompareMode = vbTextCompare
    Set sevL_MtsP = CreateObject("Scripting.Dictionary"): sevL_MtsP.CompareMode = vbTextCompare
    Set sevL_MtsCG = CreateObject("Scripting.Dictionary"): sevL_MtsCG.CompareMode = vbTextCompare
    Set sevL_SinDano = CreateObject("Scripting.Dictionary"): sevL_SinDano.CompareMode = vbTextCompare
    Dim zInitKey As Variant
    For Each zInitKey In Array("IZQUIERDA", "DERECHA", "AMBOS", "NO LOC.")
        sevL_n.Add zInitKey, 0&: sevL_MtsP.Add zInitKey, 0#: sevL_MtsCG.Add zInitKey, 0#: sevL_SinDano.Add zInitKey, 0&
    Next zInitKey
    Dim dictSevVisto As Object: Set dictSevVisto = CreateObject("Scripting.Dictionary"): dictSevVisto.CompareMode = vbTextCompare
    
    Dim esProd As Boolean, esCorte As Boolean, fFila As Date
    
    For i = 5 To ultFilaProd
        esProd = False
        If NewIsDate(datosProd(i, 1)) Then
            fFila = ParsearFechaSegura(datosProd(i, 1))
            If fFila >= fIni And fFila <= fFin Then esProd = True
        End If
        
        kDNI = Trim(CStr(datosProd(i, 2))) & "|" & Trim(CStr(datosProd(i, 4)))
        esCorte = (Trim(CStr(datosProd(i, 2))) <> "" And dictDNICortados.Exists(kDNI))
        
        If esProd Or esCorte Then
            If dictAlertasLaminado.Exists(kDNI) Then
                If Not dictAlertasVistas.Exists(kDNI) Then
                    dictAlertasVistas.Add kDNI, True
                    colAlertasLaminado.Add dictAlertasLaminado(kDNI)
                End If
            End If
            
            
            
            ' --- AUDITORÍA TIEMPOS DE CURADO (BLOQUE G: DQ=121, DR=122, DS=123) ---
            Dim sAlertaDR As String: sAlertaDR = UCase(Trim(CStr(datosProd(i, 122) & "")))
            If Left(sAlertaDR, 5) = "NO OK" And Trim(CStr(datosProd(i, 2))) <> "" And NewIsDate(datosProd(i, 1)) Then
                Dim fFabCur As Date: fFabCur = ParsearFechaSegura(datosProd(i, 1))
                Dim fPrimerCorteCur As Date: fPrimerCorteCur = DateAdd("d", CLng(SafeDbl(datosProd(i, 121))), fFabCur)
                
                If fPrimerCorteCur >= fIni And fPrimerCorteCur <= fFin Then
                    If Not dictCuradoVisto.Exists(kDNI) Then
                        dictCuradoVisto.Add kDNI, True
                        Dim sFecCur As String: sFecCur = Format(fFabCur, "dd/mm/yyyy")
                        Dim sFormCur As String: sFormCur = Trim(CStr(datosProd(i, 5) & "")) & " " & Trim(CStr(datosProd(i, 6) & ""))
                        Dim wObjCur As Double: wObjCur = SafeDbl(datosProd(i, 7))
                        Dim sDiasCur As String: sDiasCur = Trim(CStr(datosProd(i, 121) & ""))
                        Dim sAlcanceDS As String: sAlcanceDS = Trim(CStr(datosProd(i, 123) & ""))
                        
                        colAlertasCurado.Add Array(sFecCur, Replace(kDNI, "|", " | "), sFormCur, Format(wObjCur, "0.00") & " m", _
                                                   IIf(sDiasCur = "", "-", sDiasCur), IIf(sAlcanceDS = "", "-", sAlcanceDS))
                    End If
                End If
            End If
            
            ' --- MONITORIZACIÓN COMERCIAL VIP EN TRANSICIÓN (BLOQUE H: DT=124, DU=125) ---
            Dim sSubsDT As String: sSubsDT = Trim(CStr(datosProd(i, 124) & ""))
            Dim sClisDU As String: sClisDU = Trim(CStr(datosProd(i, 125) & ""))
            If (sSubsDT <> "" Or sClisDU <> "") And Trim(CStr(datosProd(i, 2))) <> "" Then
                If Not dictVIPTransVisto.Exists(kDNI) Then
                    dictVIPTransVisto.Add kDNI, True
                    Dim sFecVIP As String
                    If NewIsDate(datosProd(i, 1)) Then sFecVIP = Format(ParsearFechaSegura(datosProd(i, 1)), "dd/mm/yyyy") Else sFecVIP = "-"
                    Dim sFormVIP As String: sFormVIP = Trim(CStr(datosProd(i, 5) & "")) & " " & Trim(CStr(datosProd(i, 6) & ""))
                    
                    ' Determinar evento real de transición (entrante en fila i y/o saliente hacia fila i+1)
                    Dim sEvAct As String: sEvAct = UCase(Trim(CStr(datosProd(i, 22) & "")))
                    Dim tieneEvEnt As Boolean: tieneEvEnt = (InStr(sEvAct, "VACIO") > 0 Or InStr(sEvAct, "COLOR") > 0 Or InStr(sEvAct, "DENSIDAD") > 0)
                    Dim sEvSig As String: sEvSig = ""
                    Dim tieneEvSal As Boolean: tieneEvSal = False
                    
                    If i < ultFilaProd Then
                        If NewIsDate(datosProd(i, 1)) And NewIsDate(datosProd(i + 1, 1)) Then
                            If ParsearFechaSegura(datosProd(i + 1, 1)) = ParsearFechaSegura(datosProd(i, 1)) Then
                                sEvSig = UCase(Trim(CStr(datosProd(i + 1, 22) & "")))
                                If InStr(sEvSig, "ARRANQUE") = 0 Then
                                    tieneEvSal = (InStr(sEvSig, "VACIO") > 0 Or InStr(sEvSig, "COLOR") > 0 Or InStr(sEvSig, "DENSIDAD") > 0)
                                End If
                            End If
                        End If
                    End If
                    
                    Dim sEvVIP As String
                    If tieneEvEnt And tieneEvSal Then
                        sEvVIP = "Ent: " & sEvAct & " | Sal: " & sEvSig
                    ElseIf tieneEvEnt Then
                        sEvVIP = sEvAct
                    ElseIf tieneEvSal Then
                        sEvVIP = "Salida -> " & sEvSig
                    Else
                        sEvVIP = IIf(sEvAct = "", "-", sEvAct)
                    End If
                    
                    colAlertasVIP.Add Array(sFecVIP, Replace(kDNI, "|", " | "), sFormVIP, sEvVIP, _
                                            IIf(sSubsDT = "", "-", sSubsDT), IIf(sClisDU = "", "-", sClisDU))
                End If
            End If
            
            Dim denReal2 As Double: denReal2 = SafeDbl(datosProd(i, 29))
            Dim denTeoStr As String: denTeoStr = Trim(CStr(datosProd(i, 5) & ""))
            Dim denAplicable As Double, sOrigenDens As String
            Dim dTeoNum2 As Double: dTeoNum2 = val(Replace(denTeoStr, ",", "."))
            If denReal2 > 0 Then
                denAplicable = denReal2
                sOrigenDens = "Real Lab [PROD!AC]"
            Else
                If dTeoNum2 >= 26 Then
                    denAplicable = dTeoNum2 - 0.2
                    sOrigenDens = "Teórica - 0,2 [PROD!E]"
                ElseIf dTeoNum2 > 0 Then
                    denAplicable = dTeoNum2 - 0.4
                    sOrigenDens = "Teórica - 0,4 [PROD!E]"
                Else
                    denAplicable = 0
                    sOrigenDens = "Sin Dato"
                End If
                If denAplicable < 0 Then denAplicable = 0
            End If

            ' --- LABORATORIO (BLOQUE E) ---
            Dim nFabLote As String: nFabLote = Trim(CStr(datosProd(i, 2) & ""))
            If nFabLote <> "" Then
                If Not dictLotesVistos.Exists(nFabLote) Then
                    dictLotesVistos.Add nFabLote, True
                    
                    Dim esEnsayoReal As Boolean: esEnsayoReal = False
                    If dictEnsayosReales.count > 0 Then
                        esEnsayoReal = dictEnsayosReales.Exists(nFabLote)
                    Else
                        If SafeDbl(datosProd(i, 73)) > 0 Then
                            esEnsayoReal = (wsProd.Cells(i, 73).Font.Italic = False)
                        ElseIf denReal2 > 0 Then
                            esEnsayoReal = (wsProd.Cells(i, 29).Font.Italic = False)
                        End If
                    End If
                    
                    If esEnsayoReal Then
                        totLotesAuditados = totLotesAuditados + 1
                        
                        Dim dTop As Double: dTop = SafeDbl(datosProd(i, 73))
                        Dim dMid As Double: dMid = SafeDbl(datosProd(i, 74))
                        Dim dBot As Double: dBot = SafeDbl(datosProd(i, 75))
                        Dim hTop As Double: hTop = SafeDbl(datosProd(i, 76))
                        Dim hMid As Double: hMid = SafeDbl(datosProd(i, 77))
                        Dim hBot As Double: hBot = SafeDbl(datosProd(i, 78))
                        Dim vResil As Double: vResil = SafeDbl(datosProd(i, 79))
                        Dim vPoro As Double: vPoro = SafeDbl(datosProd(i, 80))
                        Dim durMediaAD As Double: durMediaAD = SafeDbl(datosProd(i, 30))
                        
                        Dim dMediaCalc As Double: dMediaCalc = denReal2
                        If dMediaCalc = 0 And (dTop > 0 Or dMid > 0 Or dBot > 0) Then dMediaCalc = Round((dTop + dMid + dBot) / 3, 2)
                        Dim hMediaCalc As Double: hMediaCalc = durMediaAD
                        If hMediaCalc = 0 And (hTop > 0 Or hMid > 0 Or hBot > 0) Then hMediaCalc = Round((hTop + hMid + hBot) / 3, 2)
                        
                        Dim failDenMedia As Boolean: failDenMedia = False
                        Dim cntZonasDen As Integer: cntZonasDen = 0
                        Dim strZonasDen As String: strZonasDen = ""
                        
                        If dTeoNum2 > 0 Then
                            Dim umbDenAC As Double: umbDenAC = IIf(dTeoNum2 >= 26, dTeoNum2 - 0.2, dTeoNum2 - 0.4)
                            Dim umbDenZ As Double: umbDenZ = dTeoNum2 - 0.2
                            
                            If dMediaCalc > 0 And dMediaCalc > umbDenAC Then failDenMedia = True
                            If dTop > 0 And dTop >= umbDenZ Then cntZonasDen = cntZonasDen + 1: strZonasDen = strZonasDen & IIf(strZonasDen = "", "", "/") & "Top(" & Format(dTop, "0.00") & ")"
                            If dMid > 0 And dMid >= umbDenZ Then cntZonasDen = cntZonasDen + 1: strZonasDen = strZonasDen & IIf(strZonasDen = "", "", "/") & "Mid(" & Format(dMid, "0.00") & ")"
                            If dBot > 0 And dBot >= umbDenZ Then cntZonasDen = cntZonasDen + 1: strZonasDen = strZonasDen & IIf(strZonasDen = "", "", "/") & "Bot(" & Format(dBot, "0.00") & ")"
                        End If
                        Dim loteFalloDen As Boolean: loteFalloDen = (failDenMedia Or cntZonasDen >= 2)
                        
                        Dim estadoDurMedia As Integer: estadoDurMedia = 0
                        Dim cntZonasDurAlta As Integer: cntZonasDurAlta = 0
                        Dim cntZonasDurBaja As Integer: cntZonasDurBaja = 0
                        Dim strZonasDurAlta As String: strZonasDurAlta = ""
                        Dim strZonasDurBaja As String: strZonasDurBaja = ""
                        Dim sRefDurStatic As String: sRefDurStatic = "-"
                        
                        Dim keyDenStatic As String: keyDenStatic = UCase(denTeoStr)
                               If Not dictStaticDur.Exists(keyDenStatic) Then
                               If InStr(keyDenStatic, "VISCO_") > 0 Then
                               Dim keyAltStatic As String: keyAltStatic = Replace(keyDenStatic, "VISCO_", "V_")
                                    If dictStaticDur.Exists(keyAltStatic) Then keyDenStatic = keyAltStatic
                                 End If
                                 End If
                            If dictStaticDur.Exists(keyDenStatic) Then
                            Dim objS As Double: objS = dictStaticDur(keyDenStatic)(0)
                            Dim tolS As Double: tolS = dictStaticDur(keyDenStatic)(1)
                            sRefDurStatic = Format(objS, "0.00") & " / ±" & Format(tolS, "0.00") & " kPa"
                            
                            Dim minDurS As Double: minDurS = objS - tolS
                            Dim maxDurS As Double: maxDurS = objS + tolS
                            
                            If hMediaCalc > 0 Then
                             If Round(hMediaCalc, 2) > Round(maxDurS, 2) Then
                             estadoDurMedia = 1
                             ElseIf Round(hMediaCalc, 2) < Round(minDurS, 2) Then
                                estadoDurMedia = -1
                             End If
                            End If
                            If hTop > 0 Then
                                If hTop > maxDurS Then cntZonasDurAlta = cntZonasDurAlta + 1: strZonasDurAlta = strZonasDurAlta & IIf(strZonasDurAlta = "", "", "/") & "Top(" & Format(hTop, "0.00") & ")" Else If hTop < minDurS Then cntZonasDurBaja = cntZonasDurBaja + 1: strZonasDurBaja = strZonasDurBaja & IIf(strZonasDurBaja = "", "", "/") & "Top(" & Format(hTop, "0.00") & ")"
                            End If
                            If hMid > 0 Then
                                If hMid > maxDurS Then cntZonasDurAlta = cntZonasDurAlta + 1: strZonasDurAlta = strZonasDurAlta & IIf(strZonasDurAlta = "", "", "/") & "Mid(" & Format(hMid, "0.00") & ")" Else If hMid < minDurS Then cntZonasDurBaja = cntZonasDurBaja + 1: strZonasDurBaja = strZonasDurBaja & IIf(strZonasDurBaja = "", "", "/") & "Mid(" & Format(hMid, "0.00") & ")"
                            End If
                            If hBot > 0 Then
                                If hBot > maxDurS Then cntZonasDurAlta = cntZonasDurAlta + 1: strZonasDurAlta = strZonasDurAlta & IIf(strZonasDurAlta = "", "", "/") & "Bot(" & Format(hBot, "0.00") & ")" Else If hBot < minDurS Then cntZonasDurBaja = cntZonasDurBaja + 1: strZonasDurBaja = strZonasDurBaja & IIf(strZonasDurBaja = "", "", "/") & "Bot(" & Format(hBot, "0.00") & ")"
                            End If
                        End If
                        
                        Dim loteFalloDur As Boolean: loteFalloDur = (estadoDurMedia <> 0)
                        If loteFalloDen Then cntLotesFalloDens = cntLotesFalloDens + 1
                        If loteFalloDur Then cntLotesFalloDur = cntLotesFalloDur + 1
                        
                        If Not loteFalloDen And Not loteFalloDur Then
                            cntLotesConformes = cntLotesConformes + 1
                        Else
                            Dim sDiagLab As String: sDiagLab = ""
                            If loteFalloDen Or cntZonasDen > 0 Then
                                If strZonasDen <> "" Then sDiagLab = "Dens. Alta: " & strZonasDen Else If failDenMedia Then sDiagLab = "Dens. Media Alta (" & Format(dMediaCalc, "0.00") & ")"
                            End If
                           If loteFalloDur Then
                            Dim sDurPart As String: sDurPart = ""
                            If estadoDurMedia = 1 Then
                                  sDurPart = IIf(strZonasDurAlta <> "", "Dura: " & strZonasDurAlta, "Dureza Media Alta")
                            ElseIf estadoDurMedia = -1 Then
                                  sDurPart = IIf(strZonasDurBaja <> "", "Blanda: " & strZonasDurBaja, "Dureza Media Blanda")
                            End If
                                  If sDurPart <> "" Then sDiagLab = sDiagLab & IIf(sDiagLab = "", "", " | ") & sDurPart
                            End If
                            
                            Dim sResPoro As String
                            If vResil > 0 Or vPoro > 0 Then sResPoro = Format(vResil, "0.00") & " / " & Format(vPoro, "0.00") Else sResPoro = "-"
                            
                            Dim colorFlagDur As Integer: colorFlagDur = estadoDurMedia
                            If colorFlagDur = 0 And loteFalloDur Then
                                If cntZonasDurAlta >= cntZonasDurBaja Then colorFlagDur = 1 Else colorFlagDur = -1
                            End If
                            
                            colExcepcionesLab.Add Array(nFabLote, denTeoStr, IIf(dMediaCalc > 0, Format(dMediaCalc, "0.00") & " kg/m³", "-"), IIf(hMediaCalc > 0, Format(hMediaCalc, "0.00") & " kPa", "-"), sRefDurStatic, sResPoro, sDiagLab, loteFalloDen, colorFlagDur)
                        End If
                    End If
                End If
            End If

            ' --- EVENTOS DE PLANIFICACIÓN Y START/STOP ---
            Dim strEvento As String: strEvento = UCase(Trim(CStr(datosProd(i, 22) & "")))
            Dim isEventoVisco As Boolean: isEventoVisco = EsViscoelasticaPorDensidad(CStr(datosProd(i, 5))) Or (InStr(strEvento, "VISCO") > 0)
            Dim esArr As Boolean: esArr = (InStr(strEvento, "ARRANQUE") > 0)
            Dim esFin As Boolean: esFin = (InStr(strEvento, "PARADA") > 0 Or InStr(strEvento, "FIN") > 0)
            Dim esCambio As Boolean: esCambio = False
            Dim isColor As Boolean: isColor = False
            Dim isVacio As Boolean: isVacio = False
            
            ' --- DETECTOR PREDICTIVO ("ARRANQUE DIA") ---
            If InStr(strEvento, "ARRANQUE DIA") > 0 And Trim(CStr(datosProd(i, 2))) <> "" Then
                If Not dictEstrechamientoVisto.Exists(kDNI) Then
                    dictEstrechamientoVisto.Add kDNI, True
                    
                    Dim sFecArrDia As String
                    If NewIsDate(datosProd(i, 1)) Then sFecArrDia = Format(ParsearFechaSegura(datosProd(i, 1)), "dd/mm/yyyy") Else sFecArrDia = "-"
                    Dim sFormArrDia As String: sFormArrDia = Trim(CStr(datosProd(i, 5) & "")) & " " & Trim(CStr(datosProd(i, 6) & ""))
                    Dim wObjArrDia As Double: wObjArrDia = SafeDbl(datosProd(i, 7))
                    
                    Dim sSecArr As String: sSecArr = UCase(Trim(CStr(datosProd(i, 65) & "")))
                    If sSecArr = "" Then sSecArr = "EN STOCK"
                    
                    Dim mCritArr As Double: mCritArr = SafeDbl(datosProd(i, 101)) + SafeDbl(datosProd(i, 102))
                    Dim vCritArr As Double: vCritArr = SafeDbl(datosProd(i, 91))
                    
                    Dim sEstadoAncho As String
                    If mCritArr > 0 Or vCritArr > 0 Then
                        sEstadoAncho = "Descuento Ancho: " & Format(mCritArr, "0.0") & " m (" & Format(vCritArr, "0.00") & " m³)"
                    ElseIf sSecArr = "EN STOCK" Then
                        sEstadoAncho = "Pendiente de Corte"
                    Else
                        sEstadoAncho = "Corte OK (Vigilar saneado interno)"
                    End If
                    
                    colEstrechamiento.Add Array(sFecArrDia, Replace(kDNI, "|", " | "), sFormArrDia, Format(wObjArrDia, "0.00") & " m", sSecArr, "POSIBLE ESTRECHAMIENTO", sEstadoAncho)
                End If
            End If
            
            If strEvento <> "" And strEvento <> "SIN CAMBIO" Then
                arrPartes = Split(strEvento, "/")
                For p = LBound(arrPartes) To UBound(arrPartes)
                    trozo = Trim(arrPartes(p))
                    If trozo <> "" And InStr(trozo, "ARRANQUE") = 0 And InStr(trozo, "PARADA") = 0 And InStr(trozo, "FIN") = 0 And trozo <> "SIN CAMBIO" Then
                        If InStr(trozo, "ANCHO") = 0 Then
                            If InStr(trozo, "COLOR") > 0 Then
                                isColor = True: esCambio = True
                            ElseIf InStr(trozo, "VACIO") > 0 Or InStr(trozo, "DENSIDAD") > 0 Then
                                isVacio = True: esCambio = True
                            End If
                        End If
                    End If
                Next p
            End If
            
            Dim mTeoCambio As Double: mTeoCambio = SafeDbl(datosProd(i, 21))
            If esArr Then mTeoCambio = mTeoCambio - 5#
            If esFin Then mTeoCambio = mTeoCambio - 5#
            If mTeoCambio < 0 Then mTeoCambio = 0
            Dim deltaVacio As Double: deltaVacio = Abs(SafeDbl(datosProd(i, 10)))
            
            If esProd Then
                If esArr Then
                    If isEventoVisco Then cntArrVisco = cntArrVisco + 1 Else cntArrConv = cntArrConv + 1
                End If
                If esFin Then
                    If isEventoVisco Then cntFinVisco = cntFinVisco + 1 Else cntFinConv = cntFinConv + 1
                End If
                If esCambio Then
                    cntCambios = cntCambios + 1
                    If isVacio Then
                        If deltaVacio <= 50 Then
                            freqVac0_50 = freqVac0_50 + 1: mtsTeoVac0_50 = mtsTeoVac0_50 + mTeoCambio
                        ElseIf deltaVacio <= 100 Then
                            freqVac50_100 = freqVac50_100 + 1: mtsTeoVac50_100 = mtsTeoVac50_100 + mTeoCambio
                        ElseIf deltaVacio <= 200 Then
                            freqVac100_200 = freqVac100_200 + 1: mtsTeoVac100_200 = mtsTeoVac100_200 + mTeoCambio
                        Else
                            freqVac200 = freqVac200 + 1: mtsTeoVac200 = mtsTeoVac200 + mTeoCambio
                        End If
                    ElseIf isColor Then
                        freqColor = freqColor + 1: mtsTeoColor = mtsTeoColor + mTeoCambio
                    End If
                End If
                If Trim(CStr(datosProd(i, 2))) <> "" And (esArr Or esFin Or esCambio) Then dictDNIPeaje(kDNI) = True
            End If
            
            If esCorte Then
                If esArr Then
                    If isEventoVisco Then cntArrVisco_C = cntArrVisco_C + 1 Else cntArrConv_C = cntArrConv_C + 1
                End If
                If esFin Then
                    If isEventoVisco Then cntFinVisco_C = cntFinVisco_C + 1 Else cntFinConv_C = cntFinConv_C + 1
                End If
                If esCambio Then
                    cntCambios_C = cntCambios_C + 1
                    If isVacio Then
                        If deltaVacio <= 50 Then
                            freqVac0_50_C = freqVac0_50_C + 1: mtsTeoVac0_50_C = mtsTeoVac0_50_C + mTeoCambio
                        ElseIf deltaVacio <= 100 Then
                            freqVac50_100_C = freqVac50_100_C + 1: mtsTeoVac50_100_C = mtsTeoVac50_100_C + mTeoCambio
                        ElseIf deltaVacio <= 200 Then
                            freqVac100_200_C = freqVac100_200_C + 1: mtsTeoVac100_200_C = mtsTeoVac100_200_C + mTeoCambio
                        Else
                            freqVac200_C = freqVac200_C + 1: mtsTeoVac200_C = mtsTeoVac200_C + mTeoCambio
                        End If
                    ElseIf isColor Then
                        freqColor_C = freqColor_C + 1: mtsTeoColor_C = mtsTeoColor_C + mTeoCambio
                    End If
                End If
                If Trim(CStr(datosProd(i, 2))) <> "" And (esArr Or esFin Or esCambio) Then dictDNIPeaje_C(kDNI) = True
            End If
            
            ' --- CALIDAD ---
            If Trim(CStr(datosProd(i, 2))) <> "" Then
                If esProd Then dictBTotal(kDNI) = True
                Dim isBad As Boolean: isBad = False
                
                Dim vCU As Double: vCU = SafeDbl(datosProd(i, 99))
                Dim vCI As Double: vCI = SafeDbl(datosProd(i, 87))
                Dim vDK As Double: vDK = SafeDbl(datosProd(i, 115))
                If vDK = 0 And vCI > 0 Then vDK = vCI * denAplicable
                
                Dim vCV As Double: vCV = SafeDbl(datosProd(i, 100))
                Dim vCK As Double: vCK = SafeDbl(datosProd(i, 89))
                Dim vDL As Double: vDL = SafeDbl(datosProd(i, 116))
                If vDL = 0 And vCK > 0 Then vDL = vCK * denAplicable
                
                Dim vCW As Double: vCW = SafeDbl(datosProd(i, 101)): Dim vCX As Double: vCX = SafeDbl(datosProd(i, 102))
                Dim vCM As Double: vCM = SafeDbl(datosProd(i, 91))
                Dim vDM As Double: vDM = SafeDbl(datosProd(i, 117))
                If vDM = 0 And vCM > 0 Then vDM = vCM * denAplicable
                
                Dim vCP As Double: vCP = SafeDbl(datosProd(i, 94))
                Dim vCQ As Double: vCQ = SafeDbl(datosProd(i, 95))
                Dim vDN As Double: vDN = SafeDbl(datosProd(i, 118))
                If vDN = 0 And vCQ > 0 Then vDN = vCQ * denAplicable
                
                Dim vDA As Double: vDA = SafeDbl(datosProd(i, 105))
                Dim vDB As Double: vDB = SafeDbl(datosProd(i, 106))
                Dim vDO As Double: vDO = SafeDbl(datosProd(i, 119))
                If vDO = 0 And vDB > 0 Then vDO = vDB * denAplicable
                
                Dim vDD As Double: vDD = SafeDbl(datosProd(i, 108))
                Dim vDE As Double: vDE = SafeDbl(datosProd(i, 109))
                Dim vDP As Double: vDP = SafeDbl(datosProd(i, 120))
                If vDP = 0 And vDE > 0 Then vDP = vDE * denAplicable
                
                If esProd Then
                    t_CU = t_CU + vCU: t_CI_Bruto = t_CI_Bruto + vCI: t_DK_Kg = t_DK_Kg + vDK
                    t_CV = t_CV + vCV: t_CK_Bruto = t_CK_Bruto + vCK: t_DL_Kg = t_DL_Kg + vDL
                    t_CW_CX = t_CW_CX + vCW + vCX: t_CM_Bruto = t_CM_Bruto + vCM: t_DM_Kg = t_DM_Kg + vDM
                    t_CP_Trans = t_CP_Trans + vCP: t_CQ_Trans = t_CQ_Trans + vCQ: kgTransiciones = kgTransiciones + vDN
                    
                    If esArr Then
                        If isEventoVisco Then
                            rMtsArrVisco = rMtsArrVisco + vDA: rVolArrVisco = rVolArrVisco + vDB: kgArrVisco = kgArrVisco + vDO
                        Else
                            rMtsArrConv = rMtsArrConv + vDA: rVolArrConv = rVolArrConv + vDB: kgArrConv = kgArrConv + vDO
                        End If
                    End If
                    If esFin Then
                        If isEventoVisco Then
                            rMtsFinVisco = rMtsFinVisco + vDD: rVolFinVisco = rVolFinVisco + vDE: kgFinVisco = kgFinVisco + vDP
                        Else
                            rMtsFinConv = rMtsFinConv + vDD: rVolFinConv = rVolFinConv + vDE: kgFinConv = kgFinConv + vDP
                        End If
                    End If
                End If
                
                If esCorte Then
                    t_CU_C = t_CU_C + vCU: t_CI_Bruto_C = t_CI_Bruto_C + vCI: t_DK_Kg_C = t_DK_Kg_C + vDK
                    t_CV_C = t_CV_C + vCV: t_CK_Bruto_C = t_CK_Bruto_C + vCK: t_DL_Kg_C = t_DL_Kg_C + vDL
                    t_CW_CX_C = t_CW_CX_C + vCW + vCX: t_CM_Bruto_C = t_CM_Bruto_C + vCM: t_DM_Kg_C = t_DM_Kg_C + vDM
                    t_CP_Trans_C = t_CP_Trans_C + vCP: t_CQ_Trans_C = t_CQ_Trans_C + vCQ: kgTransiciones_C = kgTransiciones_C + vDN
                    
                    If esArr Then
                        vSS_Corte = vSS_Corte + vDB: kgSS_Corte = kgSS_Corte + vDO
                        If isEventoVisco Then
                            rMtsArrVisco_C = rMtsArrVisco_C + vDA: rVolArrVisco_C = rVolArrVisco_C + vDB: kgArrVisco_C = kgArrVisco_C + vDO
                        Else
                            rMtsArrConv_C = rMtsArrConv_C + vDA: rVolArrConv_C = rVolArrConv_C + vDB: kgArrConv_C = kgArrConv_C + vDO
                        End If
                    End If
                    If esFin Then
                        vSS_Corte = vSS_Corte + vDE: kgSS_Corte = kgSS_Corte + vDP
                        If isEventoVisco Then
                            rMtsFinVisco_C = rMtsFinVisco_C + vDD: rVolFinVisco_C = rVolFinVisco_C + vDE: kgFinVisco_C = kgFinVisco_C + vDP
                        Else
                            rMtsFinConv_C = rMtsFinConv_C + vDD: rVolFinConv_C = rVolFinConv_C + vDE: kgFinConv_C = kgFinConv_C + vDP
                        End If
                    End If
                End If
                
                Dim vCF As String: vCF = Trim(CStr(datosProd(i, 84) & ""))
                If vCI > 0 Or vCK > 0 Or vCM > 0 Or vCF <> "" Then isBad = True
                
                Dim strTipos As String: strTipos = Trim(CStr(datosProd(i, 14) & ""))
                Dim strLados As String: strLados = UCase(Trim(CStr(datosProd(i, 15) & "")))
                Dim strMts As String: strMts = Trim(CStr(datosProd(i, 16) & ""))
                
                Dim esIncidenciaValidaColor As Boolean: esIncidenciaValidaColor = False
                If strTipos <> "" And UCase(strTipos) <> "NO" And strTipos <> "0" Then
                    If wsProd.Cells(i, 14).Font.ColorIndex <> xlAutomatic And wsProd.Cells(i, 14).Font.Color <> 0 Then esIncidenciaValidaColor = True
                    If wsProd.Cells(i, 16).Font.ColorIndex <> xlAutomatic And wsProd.Cells(i, 16).Font.Color <> 0 Then esIncidenciaValidaColor = True
                End If
                
                If esIncidenciaValidaColor Then
                    Dim arrTipos() As String: arrTipos = Split(strTipos, "/")
                    Dim arrLados() As String: arrLados = Split(strLados, "/")
                    Dim arrMts() As String: arrMts = Split(strMts, "/")
                    
                    Dim idxT As Integer, sTipoItem As String, idxInc As Integer
                    Dim mIncItem As Double, ladoItem As String, kZona As String
                    
                    Dim evaluarSev As Boolean: evaluarSev = (esCorte And Not dictSevVisto.Exists(kDNI))
                    Dim dictCausasDNI As Object, dictLadosDNI As Object
                    If evaluarSev Then
                        Set dictCausasDNI = CreateObject("Scripting.Dictionary")
                        Set dictLadosDNI = CreateObject("Scripting.Dictionary"): dictLadosDNI.CompareMode = vbTextCompare
                    End If
                    
                    For idxT = LBound(arrTipos) To UBound(arrTipos)
                        sTipoItem = Trim(arrTipos(idxT))
                        If IsNumeric(sTipoItem) And sTipoItem <> "" Then
                            idxInc = CInt(val(sTipoItem))
                            If idxInc >= 1 And idxInc <= 8 Then
                                isBad = True
                                If idxT <= UBound(arrMts) Then mIncItem = SafeDbl(arrMts(idxT)) Else mIncItem = 0
                                If idxT <= UBound(arrLados) Then
                                    ladoItem = UCase(Trim(arrLados(idxT)))
                                ElseIf UBound(arrLados) >= 0 Then
                                    ladoItem = UCase(Trim(arrLados(0)))
                                Else
                                    ladoItem = ""
                                End If
                                
                                kZona = ""
                                If InStr(ladoItem, "IZQ") > 0 Then
                                    kZona = "IZQUIERDA"
                                ElseIf InStr(ladoItem, "DER") > 0 Then
                                    kZona = "DERECHA"
                                ElseIf InStr(ladoItem, "AMB") > 0 Then
                                    kZona = "AMBOS"
                                ElseIf InStr(ladoItem, "NO LOC") > 0 Then
                                    kZona = "NO LOC."
                                End If
                                
                                If evaluarSev Then
                                    dictCausasDNI(idxInc) = True
                                    If kZona <> "" Then dictLadosDNI(kZona) = True
                                End If
                                
                                If esProd Then
                                    c_Freq(idxInc) = c_Freq(idxInc) + 1: c_MtsRep(idxInc) = c_MtsRep(idxInc) + mIncItem
                                    If kZona <> "" Then c_Lados(kZona) = c_Lados(kZona) + 1: c_LadosMts(kZona) = c_LadosMts(kZona) + mIncItem
                                End If
                                If esCorte Then
                                    c_Freq_C(idxInc) = c_Freq_C(idxInc) + 1: c_MtsRep_C(idxInc) = c_MtsRep_C(idxInc) + mIncItem
                                    If kZona <> "" Then c_Lados_C(kZona) = c_Lados_C(kZona) + 1: c_LadosMts_C(kZona) = c_LadosMts_C(kZona) + mIncItem
                                End If
                            End If
                        End If
                    Next idxT
                    
                    ' --- MUESTRA PURA DE SEVERIDAD EN CORTE (C.4.1 CAUSAS Y C.4.2 LADOS) ---
                    If evaluarSev And dictCausasDNI.count > 0 Then
                        dictSevVisto.Add kDNI, True
                        ' Auditabilidad 3D estricta: excluye LINEA_LAMINADO_C (BE>0 o BM="LINEA_LAMINADO_C") y Ruta 2 parcial (CY=0)
                        Dim esAudit3D As Boolean
                        esAudit3D = (SafeDbl(datosProd(i, 103)) > 0 And SafeDbl(datosProd(i, 51)) > 0 And _
                                     SafeDbl(datosProd(i, 57)) = 0 And InStr(UCase(Trim(CStr(datosProd(i, 65) & ""))), "LINEA_LAMINADO_C") = 0)
                        
                        If Not esAudit3D Then
                            sevC_NoAudit3D = sevC_NoAudit3D + 1
                        Else
                            Dim sumMtsP_DNI As Double: sumMtsP_DNI = ParsearSumaMetros(strMts)
                            Dim vCG_Sev As Double: vCG_Sev = SafeDbl(datosProd(i, 85))
                            Dim sinDanoCF As Boolean: sinDanoCF = (vCF = "" And vCG_Sev <= 0)
                            
                            ' C.4.1: Causa Raíz única
                            If dictCausasDNI.count = 1 Then
                                Dim arrKeysC As Variant: arrKeysC = dictCausasDNI.keys
                                Dim causaUnica As Integer: causaUnica = CInt(arrKeysC(0))
                                sevC_n(causaUnica) = sevC_n(causaUnica) + 1
                                sevC_MtsP(causaUnica) = sevC_MtsP(causaUnica) + sumMtsP_DNI
                                sevC_MtsCG(causaUnica) = sevC_MtsCG(causaUnica) + vCG_Sev
                                If sinDanoCF Then sevC_SinDano(causaUnica) = sevC_SinDano(causaUnica) + 1
                            Else
                                sevC_Mixtos = sevC_Mixtos + 1
                            End If
                            
                            ' C.4.2: Localización única (independiente de si la causa fue mixta)
                            If dictLadosDNI.count = 1 Then
                                Dim arrKeysL As Variant: arrKeysL = dictLadosDNI.keys
                                Dim ladoUnico As String: ladoUnico = CStr(arrKeysL(0))
                                sevL_n(ladoUnico) = sevL_n(ladoUnico) + 1
                                sevL_MtsP(ladoUnico) = sevL_MtsP(ladoUnico) + sumMtsP_DNI
                                sevL_MtsCG(ladoUnico) = sevL_MtsCG(ladoUnico) + vCG_Sev
                                If sinDanoCF Then sevL_SinDano(ladoUnico) = sevL_SinDano(ladoUnico) + 1
                            ElseIf dictLadosDNI.count > 1 Then
                                sevL_Mixtos = sevL_Mixtos + 1
                            End If
                        End If
                    End If
                End If
                
                If isBad Then
                    If esProd Then dictBMalos(kDNI) = True
                    If esCorte Then dictBMalosCorte(kDNI) = True
                End If
                
                ' ==============================================================
                ' CONSTRUCCIÓN DE LA FILA UNIFICADA DE LINAJE PARA DEBUG_ENGINE
                ' ==============================================================
                If Not dictDNIDebugVisto.Exists(kDNI) Then
                    dictDNIDebugVisto.Add kDNI, True
                    
                    Dim dAE As Double: dAE = ParsearDerramesLocal(CStr(datosProd(i, 31)))
                    Dim dAY As Double: dAY = SafeDbl(datosProd(i, 51))
                    Dim dBE As Double: dBE = SafeDbl(datosProd(i, 57))
                    Dim dBlockL As Double, sReglaL As String
                    
                    If dAY > 0 And dBE > 0 Then
                        dBlockL = dAY + dBE
                        sReglaL = "Mixto: AY + BE"
                        If dAE > 0 And dBlockL > dAE Then dBlockL = dAE: sReglaL = "Mixto topado a AE"
                    ElseIf dAY > 0 Then
                        If esFin Then
                            dBlockL = dAY: sReglaL = "Cola Cortada: Usa AY [PROD!AY]"
                        ElseIf dAE > 0 And dAY < (dAE * 0.85) Then
                            dBlockL = dAE: sReglaL = "Corte Parcial (<85% AE): Usa AE [PROD!AE]"
                        Else
                            dBlockL = dAY: sReglaL = "Bloque Cortado (>=85% AE): Usa AY [PROD!AY]"
                        End If
                    ElseIf dBE > 0 Then
                        If dAE > 0 And dBE < (dAE * 0.85) Then
                            dBlockL = dAE: sReglaL = "Laminado Parcial (<85% AE): Usa AE [PROD!AE]"
                        Else
                            dBlockL = dBE: sReglaL = "Bloque LINEA_LAMINADO_C (>=85% AE): Usa BE [PROD!BE]"
                        End If
                    Else
                        dBlockL = IIf(dAE > 0, dAE, 55.5)
                        sReglaL = "En Stock: Usa AE [PROD!AE]"
                    End If
                    If dBlockL <= 0 Then dBlockL = 55.5
                    
                    Dim dAnchoR As Double: dAnchoR = SafeDbl(datosProd(i, 83))
                    Dim sReglaW As String: sReglaW = "[PROD!CE]"
                    If dAnchoR = 0 Then dAnchoR = SafeDbl(datosProd(i, 7)): sReglaW = "[PROD!G]"
                    If dAnchoR = 0 Then dAnchoR = 2.05: sReglaW = "Default 2,05"
                    
                    Dim dAltoR As Double: dAltoR = SafeDbl(datosProd(i, 46))
                    If dAltoR = 0 Then dAltoR = 1.05
                    
                    Dim dVolCali As Double: dVolCali = IIf(esProd, dBlockL * dAnchoR * dAltoR, 0)
                    Dim dKgCali As Double: dKgCali = dVolCali * denAplicable
                    
                    Dim sOrigTransf As String: sOrigTransf = "EN STOCK (0 en Periodo)"
                    Dim dPLenRef As Double: dPLenRef = 55.5
                    Dim dVBrutoBaseP As Double: dVBrutoBaseP = 0
                    Dim dVBrutoBaseN As Double: dVBrutoBaseN = 0
                    If dictProdVoles.Exists(kDNI) Then
                        dVBrutoBaseP = SafeDbl(dictProdVoles(kDNI)(0))
                        dPLenRef = SafeDbl(dictProdVoles(kDNI)(2))
                        dVBrutoBaseN = SafeDbl(dictProdVoles(kDNI)(8))
                    End If
                    
                    Dim dMtsPerERP As Double: dMtsPerERP = 0
                    Dim dVB_ERP_D As Double: dVB_ERP_D = 0
                    Dim dVF_ERP_D As Double: dVF_ERP_D = 0
                    Dim dKgB_ERP_D As Double: dKgB_ERP_D = 0
                    Dim dKgF_ERP_D As Double: dKgF_ERP_D = 0
                    If dictDebug_ERP.Exists(kDNI) Then
                        Dim aDE As Variant: aDE = dictDebug_ERP(kDNI)
                        dMtsPerERP = aDE(0): dVB_ERP_D = aDE(1): dVF_ERP_D = aDE(2): dKgB_ERP_D = aDE(3): dKgF_ERP_D = aDE(4)
                    End If
                    
                    Dim dMtsPerLaminado As Double: dMtsPerLaminado = 0
                    Dim dVB_Nor_D As Double: dVB_Nor_D = 0
                    Dim dVF_Nor_D As Double: dVF_Nor_D = 0
                    Dim dKgB_Nor_D As Double: dKgB_Nor_D = 0
                    Dim dKgF_Nor_D As Double: dKgF_Nor_D = 0
                    Dim dFacEsc_D As Double: dFacEsc_D = 1#
                    If dictDebug_Laminado.Exists(kDNI) Then
                        Dim aDN As Variant: aDN = dictDebug_Laminado(kDNI)
                        dMtsPerLaminado = aDN(0): dVB_Nor_D = aDN(1): dVF_Nor_D = aDN(2): dKgB_Nor_D = aDN(3): dKgF_Nor_D = aDN(4): dFacEsc_D = aDN(5)
                    End If
                    
                    If dictDebug_ERP.Exists(kDNI) And dictDebug_Laminado.Exists(kDNI) Then
                        sOrigTransf = "MIXTO (ERP + ERP_LAMINADO)"
                    ElseIf dictDebug_ERP.Exists(kDNI) Then
                        sOrigTransf = "CORTE [Hoja ERP]"
                    ElseIf dictDebug_Laminado.Exists(kDNI) Then
                        sOrigTransf = "LAMINADO [Hoja ERP_LAMINADO]"
                    End If
                    
                    Dim dRatioEscD As Double: dRatioEscD = 0
                    If dMtsPerERP > 0 And dPLenRef > 0 Then
                        dRatioEscD = dMtsPerERP / dPLenRef
                    ElseIf dictDebug_Laminado.Exists(kDNI) Then
                        dRatioEscD = dFacEsc_D
                    End If
                    
                    Dim dVB_Tot_D As Double: dVB_Tot_D = dVB_ERP_D + dVB_Nor_D
                    Dim dVF_Tot_D As Double: dVF_Tot_D = dVF_ERP_D + dVF_Nor_D
                    Dim dKgB_Tot_D As Double: dKgB_Tot_D = dKgB_ERP_D + dKgB_Nor_D
                    Dim dKgF_Tot_D As Double: dKgF_Tot_D = dKgF_ERP_D + dKgF_Nor_D
                    
                    Dim dMtsTeoSS_D As Double: dMtsTeoSS_D = 0
                    If esArr Then dMtsTeoSS_D = dMtsTeoSS_D + IIf(isEventoVisco, 3#, 5#)
                    If esFin Then dMtsTeoSS_D = dMtsTeoSS_D + 5#
                    
                    Dim dMtsIncP_D As Double: dMtsIncP_D = 0
                    If dictIncProdP.Exists(kDNI) Then dMtsIncP_D = dictIncProdP(kDNI)
                    
                    Dim sFecFabD As String
                    If NewIsDate(datosProd(i, 1)) Then sFecFabD = Format(ParsearFechaSegura(datosProd(i, 1)), "dd/mm/yyyy") Else sFecFabD = "-"
                    
                    ' Compactado en 5 líneas (solo 4 '_') para respetar el límite de continuaciones de VBA
                    colDebugRows.Add Array(kDNI, sFecFabD, Trim(CStr(datosProd(i, 5) & "")) & " " & Trim(CStr(datosProd(i, 6) & "")), IIf(esProd, "SÍ", "NO"), IIf(esCorte, "SÍ", "NO"), dAE, dAY, dBE, IIf(esProd, dBlockL, 0), sReglaL, _
                        dAnchoR, sReglaW, dAltoR, dVolCali, denAplicable, sOrigenDens, dKgCali, sOrigTransf, dVBrutoBaseP + dVBrutoBaseN, dPLenRef, _
                        dMtsPerERP + dMtsPerLaminado, dRatioEscD, dVB_Tot_D, dVF_Tot_D, dVB_Tot_D - dVF_Tot_D, dKgB_Tot_D, dKgF_Tot_D, dKgB_Tot_D - dKgF_Tot_D, _
                        IIf(strEvento = "", "SIN CAMBIO", strEvento), dMtsTeoSS_D, vDA + vDD, vDB + vDE, vDO + vDP, vCQ, dMtsIncP_D, vCI + vCK + vCM)
                End If
            End If
        End If
    Next i

    Call ConstruirMatricesInforme
    Call RenderizarHojaAnalisis
    Call RenderizarDebugEngine

    Unload Me
    MsgBox "Generación completada con éxito." & vbCrLf & "- Informe ejecutivo en hoja 'Analisis'" & vbCrLf & "- Radiografía completa (36 cols) en hoja 'DEBUG_ENGINE'", vbInformation, "Gemelo Digital V6.1"
End Sub

' ==============================================================================
' CAPA 2: CONSTRUCCIÓN DE MATRICES EN RAM (0 PARÁMETROS)
' ==============================================================================
Private Sub ConstruirMatricesInforme()
    Dim iter As Integer
    Dim mTotalRep As Double: mTotalRep = 0
    Dim fTotalTipos As Long: fTotalTipos = 0
    Dim mTotalRep_C As Double: mTotalRep_C = 0
    Dim fTotalTipos_C As Long: fTotalTipos_C = 0
    
    For iter = 1 To 8
        mTotalRep = mTotalRep + c_MtsRep(iter)
        fTotalTipos = fTotalTipos + c_Freq(iter)
        mTotalRep_C = mTotalRep_C + c_MtsRep_C(iter)
        fTotalTipos_C = fTotalTipos_C + c_Freq_C(iter)
    Next iter
    
    Dim t_VolGemelo3D As Double: t_VolGemelo3D = t_CI_Bruto + t_CK_Bruto + t_CM_Bruto
    Dim kgIncidenciasGemelo As Double: kgIncidenciasGemelo = t_DK_Kg + t_DL_Kg + t_DM_Kg
    Dim t_VolGemelo3D_C As Double: t_VolGemelo3D_C = t_CI_Bruto_C + t_CK_Bruto_C + t_CM_Bruto_C
    Dim kgIncidenciasGemelo_C As Double: kgIncidenciasGemelo_C = t_DK_Kg_C + t_DL_Kg_C + t_DM_Kg_C
    
    Dim totalLados As Long: totalLados = c_Lados("IZQUIERDA") + c_Lados("DERECHA") + c_Lados("AMBOS") + c_Lados("NO LOC.")
    Dim totalLados_C As Long: totalLados_C = c_Lados_C("IZQUIERDA") + c_Lados_C("DERECHA") + c_Lados_C("AMBOS") + c_Lados_C("NO LOC.")
    Dim totalLadosMts As Double: totalLadosMts = c_LadosMts("IZQUIERDA") + c_LadosMts("DERECHA") + c_LadosMts("AMBOS") + c_LadosMts("NO LOC.")
    Dim totalLadosMts_C As Double: totalLadosMts_C = c_LadosMts_C("IZQUIERDA") + c_LadosMts_C("DERECHA") + c_LadosMts_C("AMBOS") + c_LadosMts_C("NO LOC.")

    Dim pVolCali As Double: pVolCali = IIf(vBrutoCaliente = 0, 1, vBrutoCaliente)
    Dim pVolTransf As Double: pVolTransf = IIf(vBrutoTransf = 0, 1, vBrutoTransf)
    Dim pKgTransf As Double: pKgTransf = IIf(kgBrutoTransf = 0, 1, kgBrutoTransf)
    Dim divMtsProd As Double: divMtsProd = IIf(mInyeccion = 0, 1, mInyeccion)
    Dim divMtsCorte As Double: divMtsCorte = IIf(mTransf = 0, 1, mTransf)
    Dim cntBTotal As Long: cntBTotal = dictBTotal.count
    Dim cntBMalos As Long: cntBMalos = dictBMalos.count
    Dim cntDNICortados As Long: cntDNICortados = dictDNICortados.count
    Dim cntBMalosCorte As Long: cntBMalosCorte = dictBMalosCorte.count
    Dim divTotalDNIs As Double: divTotalDNIs = IIf(cntBTotal = 0, 1, cntBTotal)
    Dim divTotalDNIs_C As Double: divTotalDNIs_C = IIf(cntDNICortados = 0, 1, cntDNICortados)
    
    arrSalida(1, 1) = "MÉTRICA GLOBAL": arrSalida(1, 2) = "PRODUCCIÓN TEÓRICA": arrSalida(1, 3) = "": arrSalida(1, 4) = "MÉTRICA GLOBAL": arrSalida(1, 5) = "CORTE/LAMINADO"
    arrSalida(2, 1) = "Metros Lineales Totales": arrSalida(2, 2) = Format(mInyeccion, "#,##0.0") & " m": arrSalida(2, 3) = "": arrSalida(2, 4) = "Metros Lineales Totales": arrSalida(2, 5) = Format(mTransf, "#,##0.0") & " m"
    arrSalida(3, 1) = "Volumen Bruto (en caliente)": arrSalida(3, 2) = Format(vBrutoCaliente, "#,##0.0") & " m³": arrSalida(3, 3) = "": arrSalida(3, 4) = "Volumen Bruto Transformado": arrSalida(3, 5) = Format(vBrutoTransf, "#,##0.0") & " m³"
    arrSalida(4, 1) = "Merma Incidencias": arrSalida(4, 2) = Format(mIncidencias, "#,##0.0") & " m": arrSalida(4, 3) = "": arrSalida(4, 4) = "Volumen Facturado (Neto)": arrSalida(4, 5) = Format(vFactTransf, "#,##0.0") & " m³"
    arrSalida(5, 1) = "Merma Start/Stop Teórica": arrSalida(5, 2) = Format(mParadas, "#,##0.0") & " m": arrSalida(5, 3) = "": arrSalida(5, 4) = "Merma Incidencias (Corte)": arrSalida(5, 5) = Format(mIncidenciasCorte, "#,##0.0") & " m"
    arrSalida(6, 1) = "Merma Cambios Teórica": arrSalida(6, 2) = Format(mCambios, "#,##0.0") & " m": arrSalida(6, 3) = "": arrSalida(6, 4) = "Yield Volumétrico": arrSalida(6, 5) = Format(vFactTransf / pVolTransf, "0.00%")
    arrSalida(7, 1) = "Tasa de Incidencias Teórica": arrSalida(7, 2) = Format(1 - (mIncidencias / divMtsProd), "0.00%"): arrSalida(7, 3) = "": arrSalida(7, 4) = "Tasa Incidencias (Corte)": arrSalida(7, 5) = Format(1 - (mIncidenciasCorte / divMtsCorte), "0.00%")
    arrSalida(8, 1) = "Tasa Start/Stop / Cambios Teórica": arrSalida(8, 2) = Format(1 - (mParadas / divMtsProd), "0.00%") & " / " & Format(1 - (mCambios / divMtsProd), "0.00%"): arrSalida(8, 3) = "": arrSalida(8, 4) = "-": arrSalida(8, 5) = "-"
    
    arrSalidaB(1, 1) = "SECCIÓN": arrSalidaB(1, 2) = "V. BRUTO (m³)": arrSalidaB(1, 3) = "V. FACTURADO (m³)"
    arrSalidaB(1, 4) = "MERMA V (m³)": arrSalidaB(1, 5) = "% MERMA V": arrSalidaB(1, 6) = "KG BRUTOS"
    arrSalidaB(1, 7) = "KG FACTURADOS": arrSalidaB(1, 8) = "MERMA KG": arrSalidaB(1, 9) = "% MERMA KG"
    
    Dim mermaV_ERP As Double: mermaV_ERP = vBrutoERP - vFactERP
    Dim mermaKg_ERP As Double: mermaKg_ERP = kgBrutoERP - kgFactERP
    Dim mermaV_Laminado As Double: mermaV_Laminado = vBrutoLaminado - vFactLaminado
    Dim mermaKg_Laminado As Double: mermaKg_Laminado = kgBrutoLaminado - kgFactLaminado
    Dim mermaV_Tot As Double: mermaV_Tot = vBrutoTransf - vFactTransf
    Dim mermaKg_Tot As Double: mermaKg_Tot = kgBrutoTransf - kgFactTransf
    
    arrSalidaB(2, 1) = "Corte (ERP)"
    arrSalidaB(2, 2) = Format(vBrutoERP, "#,##0.0") & " m³": arrSalidaB(2, 3) = Format(vFactERP, "#,##0.0") & " m³"
    arrSalidaB(2, 4) = Format(mermaV_ERP, "#,##0.0") & " m³": arrSalidaB(2, 5) = Format(mermaV_ERP / IIf(vBrutoERP = 0, 1, vBrutoERP), "0.00%")
    arrSalidaB(2, 6) = Format(kgBrutoERP, "#,##0.0") & " kg": arrSalidaB(2, 7) = Format(kgFactERP, "#,##0.0") & " kg"
    arrSalidaB(2, 8) = Format(mermaKg_ERP, "#,##0.0") & " kg": arrSalidaB(2, 9) = Format(mermaKg_ERP / IIf(kgBrutoERP = 0, 1, kgBrutoERP), "0.00%")
    
    arrSalidaB(3, 1) = "Laminado (LINEA_LAMINADO_C)"
    arrSalidaB(3, 2) = Format(vBrutoLaminado, "#,##0.0") & " m³": arrSalidaB(3, 3) = Format(vFactLaminado, "#,##0.0") & " m³"
    arrSalidaB(3, 4) = Format(mermaV_Laminado, "#,##0.0") & " m³": arrSalidaB(3, 5) = Format(mermaV_Laminado / IIf(vBrutoLaminado = 0, 1, vBrutoLaminado), "0.00%")
    arrSalidaB(3, 6) = Format(kgBrutoLaminado, "#,##0.0") & " kg": arrSalidaB(3, 7) = Format(kgFactLaminado, "#,##0.0") & " kg"
    arrSalidaB(3, 8) = Format(mermaKg_Laminado, "#,##0.0") & " kg": arrSalidaB(3, 9) = Format(mermaKg_Laminado / IIf(kgBrutoLaminado = 0, 1, kgBrutoLaminado), "0.00%")
    
    arrSalidaB(4, 1) = "TOTALES"
    arrSalidaB(4, 2) = Format(vBrutoTransf, "#,##0.0") & " m³": arrSalidaB(4, 3) = Format(vFactTransf, "#,##0.0") & " m³"
    arrSalidaB(4, 4) = Format(mermaV_Tot, "#,##0.0") & " m³": arrSalidaB(4, 5) = Format(mermaV_Tot / pVolTransf, "0.00%")
    arrSalidaB(4, 6) = Format(kgBrutoTransf, "#,##0.0") & " kg": arrSalidaB(4, 7) = Format(kgFactTransf, "#,##0.0") & " kg"
    arrSalidaB(4, 8) = Format(mermaKg_Tot, "#,##0.0") & " kg": arrSalidaB(4, 9) = Format(mermaKg_Tot / pKgTransf, "0.00%")

    pctAvanceProd = mCortadosAvance / IIf(mProdAvanceTotal = 0, 1, mProdAvanceTotal)
    Dim mIncAuditF35 As Double: mIncAuditF35 = t_CU + t_CV + t_CW_CX
    Dim tasaIncAvance As Double
    If mCortadosAvance > 0 Then tasaIncAvance = 1 - (mIncAuditF35 / mCortadosAvance) Else tasaIncAvance = 0
    
    arrAvance(1, 1) = "MÉTRICA (SIN COLAS < 15m)": arrAvance(1, 2) = "VALOR ACTUALIZADO"
    arrAvance(2, 1) = "Metros Producidos Totales": arrAvance(2, 2) = Format(mProdAvanceTotal, "#,##0.0") & " m"
    arrAvance(3, 1) = "Metros Cortados/Laminados": arrAvance(3, 2) = Format(mCortadosAvance, "#,##0.0") & " m"
    arrAvance(4, 1) = "Volumen Bruto": arrAvance(4, 2) = Format(vBrutoAvance, "#,##0.0") & " m³"
    arrAvance(5, 1) = "Volumen Facturado": arrAvance(5, 2) = Format(vFactAvance, "#,##0.0") & " m³"
    arrAvance(6, 1) = "Yield Volumétrico": arrAvance(6, 2) = Format(vFactAvance / IIf(vBrutoAvance = 0, 1, vBrutoAvance), "0.00%")
    arrAvance(7, 1) = "Tasa de Incidencias": arrAvance(7, 2) = Format(tasaIncAvance, "0.00%")

    Dim vTotalProceso As Double: vTotalProceso = mermaV_Tot + vSS_Corte + t_CQ_Trans_C
    Dim kgTotalProceso As Double: kgTotalProceso = mermaKg_Tot + kgSS_Corte + kgTransiciones_C
    
    arrConsolidado(1, 1) = "CONCEPTO": arrConsolidado(1, 2) = "MERMA CORTE / LAM.": arrConsolidado(1, 3) = "MERMA START / STOP"
    arrConsolidado(1, 4) = "MERMA TRANSICIONES": arrConsolidado(1, 5) = "TOTAL MERMA PROCESO": arrConsolidado(1, 6) = "DOWNGRADE CLIENTES"
    arrConsolidado(2, 1) = "Volumen (m³)"
    arrConsolidado(2, 2) = Format(mermaV_Tot, "#,##0.0") & " m³": arrConsolidado(2, 3) = Format(vSS_Corte, "#,##0.0") & " m³"
    arrConsolidado(2, 4) = Format(t_CQ_Trans_C, "#,##0.0") & " m³": arrConsolidado(2, 5) = Format(vTotalProceso, "#,##0.0") & " m³"
    arrConsolidado(2, 6) = Format(t_CK_Bruto_C, "#,##0.0") & " m³"
    arrConsolidado(3, 1) = "Masa (kg)"
    arrConsolidado(3, 2) = Format(mermaKg_Tot, "#,##0.0") & " kg": arrConsolidado(3, 3) = Format(kgSS_Corte, "#,##0.0") & " kg"
    arrConsolidado(3, 4) = Format(kgTransiciones_C, "#,##0.0") & " kg": arrConsolidado(3, 5) = Format(kgTotalProceso, "#,##0.0") & " kg"
    arrConsolidado(3, 6) = Format(t_DL_Kg_C, "#,##0.0") & " kg"
    arrConsolidado(4, 1) = "% Impacto (KG)"
    arrConsolidado(4, 2) = Format(mermaKg_Tot / pKgTransf, "0.00%"): arrConsolidado(4, 3) = Format(kgSS_Corte / pKgTransf, "0.00%")
    arrConsolidado(4, 4) = Format(kgTransiciones_C / pKgTransf, "0.00%"): arrConsolidado(4, 5) = Format(kgTotalProceso / pKgTransf, "0.00%")
    arrConsolidado(4, 6) = Format(t_DL_Kg_C / pKgTransf, "0.00%")

    arrT1(1, 1) = "CONCEPTO": arrT1(1, 2) = "PRODUCCIÓN": arrT1(1, 3) = "% PROD": arrT1(1, 4) = "CORTE / LAMINADO": arrT1(1, 5) = "% CORTE"
    arrT1(2, 1) = "Total Bloques (DNIs)": arrT1(2, 2) = cntBTotal: arrT1(2, 3) = IIf(cntBTotal > 0, "100,00%", "0,00%"): arrT1(2, 4) = cntDNICortados: arrT1(2, 5) = IIf(cntDNICortados > 0, "100,00%", "0,00%")
    arrT1(3, 1) = "Bloques con Anomalías (NO OK)": arrT1(3, 2) = cntBMalos: arrT1(3, 3) = Format(cntBMalos / divTotalDNIs, "0.00%"): arrT1(3, 4) = cntBMalosCorte: arrT1(3, 5) = Format(cntBMalosCorte / divTotalDNIs_C, "0.00%")
    arrT1(4, 1) = "Total Metros Lineales": arrT1(4, 2) = Format(mInyeccion, "#,##0.0") & " m": arrT1(4, 3) = IIf(mInyeccion > 0, "100,00%", "0,00%"): arrT1(4, 4) = Format(mTransf, "#,##0.0") & " m": arrT1(4, 5) = IIf(mTransf > 0, "100,00%", "0,00%")
    arrT1(5, 1) = "Metros con Incidencias (NO OK)": arrT1(5, 2) = Format(mIncidencias, "#,##0.0") & " m": arrT1(5, 3) = Format(mIncidencias / divMtsProd, "0.00%"): arrT1(5, 4) = Format(mIncidenciasCorte, "#,##0.0") & " m": arrT1(5, 5) = Format(mIncidenciasCorte / divMtsCorte, "0.00%")
    
    ' RECORDATORIO FUTURO: Si se quiere hacer % impacto en KG en Producción/Espumación, se debe usar la masa en caliente (totalKgInyectados) para aquellos bloques que no están procesados.
    arrT2_Prod(1, 1) = "CAUSA RAÍZ (TIPO)": arrT2_Prod(1, 2) = "FREQ": arrT2_Prod(1, 3) = "% FREQ": arrT2_Prod(1, 4) = "MTS REPORTADOS"
    arrT2_Prod(1, 5) = "MTS REALES (ERP)": arrT2_Prod(1, 6) = "VOL. REAL (m³)": arrT2_Prod(1, 7) = "KG REALES": arrT2_Prod(1, 8) = "% IMPACTO VOL"
    arrT2_Corte(1, 1) = "CAUSA RAÍZ (TIPO)": arrT2_Corte(1, 2) = "FREQ": arrT2_Corte(1, 3) = "% FREQ": arrT2_Corte(1, 4) = "MTS REPORTADOS"
    arrT2_Corte(1, 5) = "MTS REALES (ERP)": arrT2_Corte(1, 6) = "VOL. REAL (m³)": arrT2_Corte(1, 7) = "KG REALES": arrT2_Corte(1, 8) = "% IMPACTO VOL"
    
    Dim nomC As String
    For iter = 1 To 8
        Select Case iter
            Case 1: nomC = "1. Chimeneas": Case 2: nomC = "2. Cold Flow": Case 3: nomC = "3. Color": Case 4: nomC = "4. Explosión"
            Case 5: nomC = "5. Crecimiento": Case 6: nomC = "6. Bolsillo": Case 7: nomC = "7. RS": Case 8: nomC = "8. Weak Foam"
        End Select
        arrT2_Prod(iter + 1, 1) = nomC: arrT2_Prod(iter + 1, 2) = c_Freq(iter): arrT2_Prod(iter + 1, 3) = Format(c_Freq(iter) / IIf(fTotalTipos = 0, 1, fTotalTipos), "0.00%")
        arrT2_Prod(iter + 1, 4) = Format(c_MtsRep(iter), "#,##0.0") & " m": arrT2_Prod(iter + 1, 5) = "-": arrT2_Prod(iter + 1, 6) = "-": arrT2_Prod(iter + 1, 7) = "-": arrT2_Prod(iter + 1, 8) = "-"
        arrT2_Corte(iter + 1, 1) = nomC: arrT2_Corte(iter + 1, 2) = c_Freq_C(iter): arrT2_Corte(iter + 1, 3) = Format(c_Freq_C(iter) / IIf(fTotalTipos_C = 0, 1, fTotalTipos_C), "0.00%")
        arrT2_Corte(iter + 1, 4) = Format(c_MtsRep_C(iter), "#,##0.0") & " m": arrT2_Corte(iter + 1, 5) = "-": arrT2_Corte(iter + 1, 6) = "-": arrT2_Corte(iter + 1, 7) = "-": arrT2_Corte(iter + 1, 8) = "-"
    Next iter
    
    arrT2_Prod(10, 1) = "Merma Descuento Altura": arrT2_Prod(10, 2) = "-": arrT2_Prod(10, 3) = "-": arrT2_Prod(10, 4) = "-"
    arrT2_Prod(10, 5) = Format(t_CU, "#,##0.0") & " m": arrT2_Prod(10, 6) = Format(t_CI_Bruto, "#,##0.0") & " m³": arrT2_Prod(10, 7) = Format(t_DK_Kg, "#,##0.0") & " kg": arrT2_Prod(10, 8) = Format(t_CI_Bruto / pVolCali, "0.00%")
    arrT2_Prod(11, 1) = "Degradación Clientes": arrT2_Prod(11, 2) = "-": arrT2_Prod(11, 3) = "-": arrT2_Prod(11, 4) = "-"
    arrT2_Prod(11, 5) = Format(t_CV, "#,##0.0") & " m": arrT2_Prod(11, 6) = Format(t_CK_Bruto, "#,##0.0") & " m³": arrT2_Prod(11, 7) = Format(t_DL_Kg, "#,##0.0") & " kg": arrT2_Prod(11, 8) = Format(t_CK_Bruto / pVolCali, "0.00%")
    arrT2_Prod(12, 1) = "Ancho Crítico (Global)": arrT2_Prod(12, 2) = "-": arrT2_Prod(12, 3) = "-": arrT2_Prod(12, 4) = "-"
    arrT2_Prod(12, 5) = Format(t_CW_CX, "#,##0.0") & " m": arrT2_Prod(12, 6) = Format(t_CM_Bruto, "#,##0.0") & " m³": arrT2_Prod(12, 7) = Format(t_DM_Kg, "#,##0.0") & " kg": arrT2_Prod(12, 8) = Format(t_CM_Bruto / pVolCali, "0.00%")
    arrT2_Prod(13, 1) = "TOTALES": arrT2_Prod(13, 2) = fTotalTipos: arrT2_Prod(13, 3) = IIf(fTotalTipos > 0, "100,00%", "0,00%")
    arrT2_Prod(13, 4) = Format(mTotalRep, "#,##0.0") & " m": arrT2_Prod(13, 5) = Format(t_CU + t_CV + t_CW_CX, "#,##0.0") & " m"
    arrT2_Prod(13, 6) = Format(t_VolGemelo3D, "#,##0.0") & " m³": arrT2_Prod(13, 7) = Format(kgIncidenciasGemelo, "#,##0.0") & " kg": arrT2_Prod(13, 8) = Format(t_VolGemelo3D / pVolCali, "0.00%")

    arrT2_Corte(10, 1) = "Merma Descuento Altura": arrT2_Corte(10, 2) = "-": arrT2_Corte(10, 3) = "-": arrT2_Corte(10, 4) = "-"
    arrT2_Corte(10, 5) = Format(t_CU_C, "#,##0.0") & " m": arrT2_Corte(10, 6) = Format(t_CI_Bruto_C, "#,##0.0") & " m³": arrT2_Corte(10, 7) = Format(t_DK_Kg_C, "#,##0.0") & " kg": arrT2_Corte(10, 8) = Format(t_CI_Bruto_C / pVolTransf, "0.00%")
    arrT2_Corte(11, 1) = "Degradación Clientes": arrT2_Corte(11, 2) = "-": arrT2_Corte(11, 3) = "-": arrT2_Corte(11, 4) = "-"
    arrT2_Corte(11, 5) = Format(t_CV_C, "#,##0.0") & " m": arrT2_Corte(11, 6) = Format(t_CK_Bruto_C, "#,##0.0") & " m³": arrT2_Corte(11, 7) = Format(t_DL_Kg_C, "#,##0.0") & " kg": arrT2_Corte(11, 8) = Format(t_CK_Bruto_C / pVolTransf, "0.00%")
    arrT2_Corte(12, 1) = "Ancho Crítico (Global)": arrT2_Corte(12, 2) = "-": arrT2_Corte(12, 3) = "-": arrT2_Corte(12, 4) = "-"
    arrT2_Corte(12, 5) = Format(t_CW_CX_C, "#,##0.0") & " m": arrT2_Corte(12, 6) = Format(t_CM_Bruto_C, "#,##0.0") & " m³": arrT2_Corte(12, 7) = Format(t_DM_Kg_C, "#,##0.0") & " kg": arrT2_Corte(12, 8) = Format(t_CM_Bruto_C / pVolTransf, "0.00%")
    arrT2_Corte(13, 1) = "TOTALES": arrT2_Corte(13, 2) = fTotalTipos_C: arrT2_Corte(13, 3) = IIf(fTotalTipos_C > 0, "100,00%", "0,00%")
    arrT2_Corte(13, 4) = Format(mTotalRep_C, "#,##0.0") & " m": arrT2_Corte(13, 5) = Format(t_CU_C + t_CV_C + t_CW_CX_C, "#,##0.0") & " m"
    arrT2_Corte(13, 6) = Format(t_VolGemelo3D_C, "#,##0.0") & " m³": arrT2_Corte(13, 7) = Format(kgIncidenciasGemelo_C, "#,##0.0") & " kg": arrT2_Corte(13, 8) = Format(t_VolGemelo3D_C / pVolTransf, "0.00%")

    arrT3(1, 1) = "ZONA (LADO)": arrT3(1, 2) = "FREQ PROD": arrT3(1, 3) = "% FREQ PROD": arrT3(1, 4) = "MTS PROD": arrT3(1, 5) = "% IMPACTO PROD"
    arrT3(1, 6) = "FREQ CORTE": arrT3(1, 7) = "% FREQ CORTE": arrT3(1, 8) = "MTS CORTE": arrT3(1, 9) = "% IMPACTO CORTE"
    
    Dim zKeys As Variant: zKeys = Array("IZQUIERDA", "DERECHA", "AMBOS", "NO LOC.")
    Dim zLabels As Variant: zLabels = Array("Izquierda", "Derecha", "Ambos Lados", "No Localizada")
    Dim idxZ As Integer, kZ As String
    For idxZ = 0 To 3
        kZ = CStr(zKeys(idxZ))
        arrT3(idxZ + 2, 1) = CStr(zLabels(idxZ))
        arrT3(idxZ + 2, 2) = c_Lados(kZ)
        arrT3(idxZ + 2, 3) = Format(c_Lados(kZ) / IIf(totalLados = 0, 1, totalLados), "0.00%")
        arrT3(idxZ + 2, 4) = Format(c_LadosMts(kZ), "#,##0.0") & " m"
        arrT3(idxZ + 2, 5) = Format(c_LadosMts(kZ) / divMtsProd, "0.00%")
        arrT3(idxZ + 2, 6) = c_Lados_C(kZ)
        arrT3(idxZ + 2, 7) = Format(c_Lados_C(kZ) / IIf(totalLados_C = 0, 1, totalLados_C), "0.00%")
        arrT3(idxZ + 2, 8) = Format(c_LadosMts_C(kZ), "#,##0.0") & " m"
        arrT3(idxZ + 2, 9) = Format(c_LadosMts_C(kZ) / divMtsCorte, "0.00%")
    Next idxZ
    arrT3(6, 1) = "TOTALES": arrT3(6, 2) = totalLados: arrT3(6, 3) = IIf(totalLados > 0, "100,00%", "0,00%")
    arrT3(6, 4) = Format(totalLadosMts, "#,##0.0") & " m": arrT3(6, 5) = Format(totalLadosMts / divMtsProd, "0.00%")
    arrT3(6, 6) = totalLados_C: arrT3(6, 7) = IIf(totalLados_C > 0, "100,00%", "0,00%")
    arrT3(6, 8) = Format(totalLadosMts_C, "#,##0.0") & " m": arrT3(6, 9) = Format(totalLadosMts_C / divMtsCorte, "0.00%")

    Dim tFreqSS As Long: tFreqSS = cntArrConv + cntArrVisco + cntFinConv + cntFinVisco
    Dim cntBloquesRegimen As Long: cntBloquesRegimen = cntBTotal - dictDNIPeaje.count
    If cntBloquesRegimen < 0 Then cntBloquesRegimen = 0
    Dim kgSS As Double: kgSS = kgArrConv + kgArrVisco + kgFinConv + kgFinVisco
    
    Dim tFreqSS_C As Long: tFreqSS_C = cntArrConv_C + cntArrVisco_C + cntFinConv_C + cntFinVisco_C
    Dim cntBloquesRegimen_C As Long: cntBloquesRegimen_C = cntDNICortados - dictDNIPeaje_C.count
    If cntBloquesRegimen_C < 0 Then cntBloquesRegimen_C = 0
    
    arrD_Res(1, 1) = "EVENTO / ESTADO DE TIRADA": arrD_Res(1, 2) = "PRODUCCIÓN": arrD_Res(1, 3) = "% PROD": arrD_Res(1, 4) = "CORTE / LAMINADO": arrD_Res(1, 5) = "% CORTE"
    arrD_Res(2, 1) = "Total Eventos / Bloques (DNIs)": arrD_Res(2, 2) = cntBTotal: arrD_Res(2, 3) = IIf(cntBTotal > 0, "100,00%", "0,00%"): arrD_Res(2, 4) = cntDNICortados: arrD_Res(2, 5) = IIf(cntDNICortados > 0, "100,00%", "0,00%")
    arrD_Res(3, 1) = "Bloques en Régimen (Sin Peaje)": arrD_Res(3, 2) = cntBloquesRegimen: arrD_Res(3, 3) = Format(cntBloquesRegimen / divTotalDNIs, "0.00%"): arrD_Res(3, 4) = cntBloquesRegimen_C: arrD_Res(3, 5) = Format(cntBloquesRegimen_C / divTotalDNIs_C, "0.00%")
    arrD_Res(4, 1) = "Eventos Start / Stop": arrD_Res(4, 2) = tFreqSS: arrD_Res(4, 3) = Format(tFreqSS / divTotalDNIs, "0.00%"): arrD_Res(4, 4) = tFreqSS_C: arrD_Res(4, 5) = Format(tFreqSS_C / divTotalDNIs_C, "0.00%")
    arrD_Res(5, 1) = "Eventos Transiciones (Cambios)": arrD_Res(5, 2) = cntCambios: arrD_Res(5, 3) = Format(cntCambios / divTotalDNIs, "0.00%"): arrD_Res(5, 4) = cntCambios_C: arrD_Res(5, 5) = Format(cntCambios_C / divTotalDNIs_C, "0.00%")

    ' RECORDATORIO FUTURO: Si se quiere hacer % impacto en KG en Producción/Espumación, se debe usar la masa en caliente (totalKgInyectados) para aquellos bloques que no están procesados.
    Dim totalVolStartStop As Double: totalVolStartStop = rVolArrConv + rVolArrVisco + rVolFinConv + rVolFinVisco
    arrD1_Prod(1, 1) = "TIPO DE EVENTO": arrD1_Prod(1, 2) = "FREQ": arrD1_Prod(1, 3) = "% FREQ": arrD1_Prod(1, 4) = "MTS TEÓRICOS"
    arrD1_Prod(1, 5) = "MTS REALES (ERP/3D)": arrD1_Prod(1, 6) = "VOLUMEN BRUTO (m³)": arrD1_Prod(1, 7) = "KG (DO/DP)": arrD1_Prod(1, 8) = "% IMPACTO VOL"
    arrD1_Prod(2, 1) = "Arranque Convencional": arrD1_Prod(2, 2) = cntArrConv: arrD1_Prod(2, 3) = Format(cntArrConv / divTotalDNIs, "0.00%")
    arrD1_Prod(2, 4) = Format(cntArrConv * 5, "#,##0.0") & " m": arrD1_Prod(2, 5) = Format(rMtsArrConv, "#,##0.0") & " m"
    arrD1_Prod(2, 6) = Format(rVolArrConv, "#,##0.0") & " m³": arrD1_Prod(2, 7) = Format(kgArrConv, "#,##0.0") & " kg": arrD1_Prod(2, 8) = Format(rVolArrConv / pVolCali, "0.00%")
    arrD1_Prod(3, 1) = "Arranque Viscoelástica": arrD1_Prod(3, 2) = cntArrVisco: arrD1_Prod(3, 3) = Format(cntArrVisco / divTotalDNIs, "0.00%")
    arrD1_Prod(3, 4) = Format(cntArrVisco * 3, "#,##0.0") & " m": arrD1_Prod(3, 5) = Format(rMtsArrVisco, "#,##0.0") & " m"
    arrD1_Prod(3, 6) = Format(rVolArrVisco, "#,##0.0") & " m³": arrD1_Prod(3, 7) = Format(kgArrVisco, "#,##0.0") & " kg": arrD1_Prod(3, 8) = Format(rVolArrVisco / pVolCali, "0.00%")
    arrD1_Prod(4, 1) = "Finalización Convencional": arrD1_Prod(4, 2) = cntFinConv: arrD1_Prod(4, 3) = Format(cntFinConv / divTotalDNIs, "0.00%")
    arrD1_Prod(4, 4) = Format(cntFinConv * 5, "#,##0.0") & " m": arrD1_Prod(4, 5) = Format(rMtsFinConv, "#,##0.0") & " m"
    arrD1_Prod(4, 6) = Format(rVolFinConv, "#,##0.0") & " m³": arrD1_Prod(4, 7) = Format(kgFinConv, "#,##0.0") & " kg": arrD1_Prod(4, 8) = Format(rVolFinConv / pVolCali, "0.00%")
    arrD1_Prod(5, 1) = "Finalización Viscoelástica": arrD1_Prod(5, 2) = cntFinVisco: arrD1_Prod(5, 3) = Format(cntFinVisco / divTotalDNIs, "0.00%")
    arrD1_Prod(5, 4) = Format(cntFinVisco * 5, "#,##0.0") & " m": arrD1_Prod(5, 5) = Format(rMtsFinVisco, "#,##0.0") & " m"
    arrD1_Prod(5, 6) = Format(rVolFinVisco, "#,##0.0") & " m³": arrD1_Prod(5, 7) = Format(kgFinVisco, "#,##0.0") & " kg": arrD1_Prod(5, 8) = Format(rVolFinVisco / pVolCali, "0.00%")
    arrD1_Prod(6, 1) = "TOTAL OPERATIVO": arrD1_Prod(6, 2) = tFreqSS: arrD1_Prod(6, 3) = Format(tFreqSS / divTotalDNIs, "0.00%")
    arrD1_Prod(6, 4) = Format((cntArrConv * 5) + (cntArrVisco * 3) + (cntFinConv * 5) + (cntFinVisco * 5), "#,##0.0") & " m": arrD1_Prod(6, 5) = Format(rMtsArrConv + rMtsArrVisco + rMtsFinConv + rMtsFinVisco, "#,##0.0") & " m"
    arrD1_Prod(6, 6) = Format(totalVolStartStop, "#,##0.0") & " m³": arrD1_Prod(6, 7) = Format(kgSS, "#,##0.0") & " kg": arrD1_Prod(6, 8) = Format(totalVolStartStop / pVolCali, "0.00%")

    Dim totalVolStartStop_C As Double: totalVolStartStop_C = rVolArrConv_C + rVolArrVisco_C + rVolFinConv_C + rVolFinVisco_C
    Dim kgSS_C_Tot As Double: kgSS_C_Tot = kgArrConv_C + kgArrVisco_C + kgFinConv_C + kgFinVisco_C
    arrD1_Corte(1, 1) = "TIPO DE EVENTO": arrD1_Corte(1, 2) = "FREQ": arrD1_Corte(1, 3) = "% FREQ": arrD1_Corte(1, 4) = "MTS TEÓRICOS"
    arrD1_Corte(1, 5) = "MTS REALES (ERP/3D)": arrD1_Corte(1, 6) = "VOLUMEN BRUTO (m³)": arrD1_Corte(1, 7) = "KG (DO/DP)": arrD1_Corte(1, 8) = "% IMPACTO KG"
    arrD1_Corte(2, 1) = "Arranque Convencional": arrD1_Corte(2, 2) = cntArrConv_C: arrD1_Corte(2, 3) = Format(cntArrConv_C / divTotalDNIs_C, "0.00%")
    arrD1_Corte(2, 4) = Format(cntArrConv_C * 5, "#,##0.0") & " m": arrD1_Corte(2, 5) = Format(rMtsArrConv_C, "#,##0.0") & " m"
    arrD1_Corte(2, 6) = Format(rVolArrConv_C, "#,##0.0") & " m³": arrD1_Corte(2, 7) = Format(kgArrConv_C, "#,##0.0") & " kg": arrD1_Corte(2, 8) = Format(kgArrConv_C / pKgTransf, "0.00%")
    arrD1_Corte(3, 1) = "Arranque Viscoelástica": arrD1_Corte(3, 2) = cntArrVisco_C: arrD1_Corte(3, 3) = Format(cntArrVisco_C / divTotalDNIs_C, "0.00%")
    arrD1_Corte(3, 4) = Format(cntArrVisco_C * 3, "#,##0.0") & " m": arrD1_Corte(3, 5) = Format(rMtsArrVisco_C, "#,##0.0") & " m"
    arrD1_Corte(3, 6) = Format(rVolArrVisco_C, "#,##0.0") & " m³": arrD1_Corte(3, 7) = Format(kgArrVisco_C, "#,##0.0") & " kg": arrD1_Corte(3, 8) = Format(kgArrVisco_C / pKgTransf, "0.00%")
    arrD1_Corte(4, 1) = "Finalización Convencional": arrD1_Corte(4, 2) = cntFinConv_C: arrD1_Corte(4, 3) = Format(cntFinConv_C / divTotalDNIs_C, "0.00%")
    arrD1_Corte(4, 4) = Format(cntFinConv_C * 5, "#,##0.0") & " m": arrD1_Corte(4, 5) = Format(rMtsFinConv_C, "#,##0.0") & " m"
    arrD1_Corte(4, 6) = Format(rVolFinConv_C, "#,##0.0") & " m³": arrD1_Corte(4, 7) = Format(kgFinConv_C, "#,##0.0") & " kg": arrD1_Corte(4, 8) = Format(kgFinConv_C / pKgTransf, "0.00%")
    arrD1_Corte(5, 1) = "Finalización Viscoelástica": arrD1_Corte(5, 2) = cntFinVisco_C: arrD1_Corte(5, 3) = Format(cntFinVisco_C / divTotalDNIs_C, "0.00%")
    arrD1_Corte(5, 4) = Format(cntFinVisco_C * 5, "#,##0.0") & " m": arrD1_Corte(5, 5) = Format(rMtsFinVisco_C, "#,##0.0") & " m"
    arrD1_Corte(5, 6) = Format(rVolFinVisco_C, "#,##0.0") & " m³": arrD1_Corte(5, 7) = Format(kgFinVisco_C, "#,##0.0") & " kg": arrD1_Corte(5, 8) = Format(kgFinVisco_C / pKgTransf, "0.00%")
    arrD1_Corte(6, 1) = "TOTAL OPERATIVO": arrD1_Corte(6, 2) = tFreqSS_C: arrD1_Corte(6, 3) = Format(tFreqSS_C / divTotalDNIs_C, "0.00%")
    arrD1_Corte(6, 4) = Format((cntArrConv_C * 5) + (cntArrVisco_C * 3) + (cntFinConv_C * 5) + (cntFinVisco_C * 5), "#,##0.0") & " m": arrD1_Corte(6, 5) = Format(rMtsArrConv_C + rMtsArrVisco_C + rMtsFinConv_C + rMtsFinVisco_C, "#,##0.0") & " m"
    arrD1_Corte(6, 6) = Format(totalVolStartStop_C, "#,##0.0") & " m³": arrD1_Corte(6, 7) = Format(kgSS_C_Tot, "#,##0.0") & " kg": arrD1_Corte(6, 8) = Format(kgSS_C_Tot / pKgTransf, "0.00%")
    arrD1_Corte(1, 9) = "Ø KG / EVENTO"
    arrD1_Corte(2, 9) = IIf(cntArrConv_C > 0, Format(kgArrConv_C / IIf(cntArrConv_C = 0, 1, cntArrConv_C), "#,##0.0") & " kg", "-")
    arrD1_Corte(3, 9) = IIf(cntArrVisco_C > 0, Format(kgArrVisco_C / IIf(cntArrVisco_C = 0, 1, cntArrVisco_C), "#,##0.0") & " kg", "-")
    arrD1_Corte(4, 9) = IIf(cntFinConv_C > 0, Format(kgFinConv_C / IIf(cntFinConv_C = 0, 1, cntFinConv_C), "#,##0.0") & " kg", "-")
    arrD1_Corte(5, 9) = IIf(cntFinVisco_C > 0, Format(kgFinVisco_C / IIf(cntFinVisco_C = 0, 1, cntFinVisco_C), "#,##0.0") & " kg", "-")
    arrD1_Corte(6, 9) = IIf(tFreqSS_C > 0, Format(kgSS_C_Tot / IIf(tFreqSS_C = 0, 1, tFreqSS_C), "#,##0.0") & " kg", "-")
    
    ' RECORDATORIO FUTURO: Si se quiere hacer % impacto en KG en Producción/Espumación, se debe usar la masa en caliente (totalKgInyectados) para aquellos bloques que no están procesados.
    Dim tFreqTipos As Long: tFreqTipos = freqColor + freqVac0_50 + freqVac50_100 + freqVac100_200 + freqVac200
    Dim tMtsTeoTipos As Double: tMtsTeoTipos = mtsTeoColor + mtsTeoVac0_50 + mtsTeoVac50_100 + mtsTeoVac100_200 + mtsTeoVac200
    arrD2_Prod(1, 1) = "TIPO DE TRANSICIÓN": arrD2_Prod(1, 2) = "FREQ": arrD2_Prod(1, 3) = "% FREQ": arrD2_Prod(1, 4) = "MTS TEÓRICOS"
    arrD2_Prod(1, 5) = "MTS REALES 3D (CP)": arrD2_Prod(1, 6) = "VOL. BRUTO 3D (CQ)": arrD2_Prod(1, 7) = "KG 3D (DN)": arrD2_Prod(1, 8) = "% IMPACTO VOL"
    arrD2_Prod(2, 1) = "Color": arrD2_Prod(2, 2) = freqColor: arrD2_Prod(2, 3) = Format(freqColor / divTotalDNIs, "0.00%"): arrD2_Prod(2, 4) = Format(mtsTeoColor, "#,##0.0") & " m": arrD2_Prod(2, 5) = "-": arrD2_Prod(2, 6) = "-": arrD2_Prod(2, 7) = "-": arrD2_Prod(2, 8) = "-"
    arrD2_Prod(3, 1) = "Vacío [0, 50]": arrD2_Prod(3, 2) = freqVac0_50: arrD2_Prod(3, 3) = Format(freqVac0_50 / divTotalDNIs, "0.00%"): arrD2_Prod(3, 4) = Format(mtsTeoVac0_50, "#,##0.0") & " m": arrD2_Prod(3, 5) = "-": arrD2_Prod(3, 6) = "-": arrD2_Prod(3, 7) = "-": arrD2_Prod(3, 8) = "-"
    arrD2_Prod(4, 1) = "Vacío [50, 100]": arrD2_Prod(4, 2) = freqVac50_100: arrD2_Prod(4, 3) = Format(freqVac50_100 / divTotalDNIs, "0.00%"): arrD2_Prod(4, 4) = Format(mtsTeoVac50_100, "#,##0.0") & " m": arrD2_Prod(4, 5) = "-": arrD2_Prod(4, 6) = "-": arrD2_Prod(4, 7) = "-": arrD2_Prod(4, 8) = "-"
    arrD2_Prod(5, 1) = "Vacío [100, 200]": arrD2_Prod(5, 2) = freqVac100_200: arrD2_Prod(5, 3) = Format(freqVac100_200 / divTotalDNIs, "0.00%"): arrD2_Prod(5, 4) = Format(mtsTeoVac100_200, "#,##0.0") & " m": arrD2_Prod(5, 5) = "-": arrD2_Prod(5, 6) = "-": arrD2_Prod(5, 7) = "-": arrD2_Prod(5, 8) = "-"
    arrD2_Prod(6, 1) = "Vacío > 200": arrD2_Prod(6, 2) = freqVac200: arrD2_Prod(6, 3) = Format(freqVac200 / divTotalDNIs, "0.00%"): arrD2_Prod(6, 4) = Format(mtsTeoVac200, "#,##0.0") & " m": arrD2_Prod(6, 5) = "-": arrD2_Prod(6, 6) = "-": arrD2_Prod(6, 7) = "-": arrD2_Prod(6, 8) = "-"
    arrD2_Prod(7, 1) = "Impacto Real (Gemelo 3D)": arrD2_Prod(7, 2) = "-": arrD2_Prod(7, 3) = "-": arrD2_Prod(7, 4) = "-"
    arrD2_Prod(7, 5) = Format(t_CP_Trans, "#,##0.0") & " m": arrD2_Prod(7, 6) = Format(t_CQ_Trans, "#,##0.0") & " m³"
    arrD2_Prod(7, 7) = Format(kgTransiciones, "#,##0.0") & " kg": arrD2_Prod(7, 8) = Format(t_CQ_Trans / pVolCali, "0.00%")
    arrD2_Prod(8, 1) = "TOTALES": arrD2_Prod(8, 2) = tFreqTipos: arrD2_Prod(8, 3) = Format(tFreqTipos / divTotalDNIs, "0.00%")
    arrD2_Prod(8, 4) = Format(tMtsTeoTipos, "#,##0.0") & " m": arrD2_Prod(8, 5) = Format(t_CP_Trans, "#,##0.0") & " m"
    arrD2_Prod(8, 6) = Format(t_CQ_Trans, "#,##0.0") & " m³": arrD2_Prod(8, 7) = Format(kgTransiciones, "#,##0.0") & " kg"
    arrD2_Prod(8, 8) = Format(t_CQ_Trans / pVolCali, "0.00%")

    Dim tFreqTipos_C As Long: tFreqTipos_C = freqColor_C + freqVac0_50_C + freqVac50_100_C + freqVac100_200_C + freqVac200_C
    Dim tMtsTeoTipos_C As Double: tMtsTeoTipos_C = mtsTeoColor_C + mtsTeoVac0_50_C + mtsTeoVac50_100_C + mtsTeoVac100_200_C + mtsTeoVac200_C
    arrD2_Corte(1, 1) = "TIPO DE TRANSICIÓN": arrD2_Corte(1, 2) = "FREQ": arrD2_Corte(1, 3) = "% FREQ": arrD2_Corte(1, 4) = "MTS TEÓRICOS"
    arrD2_Corte(1, 5) = "MTS REALES 3D (CP)": arrD2_Corte(1, 6) = "VOL. BRUTO 3D (CQ)": arrD2_Corte(1, 7) = "KG 3D (DN)": arrD2_Corte(1, 8) = "% IMPACTO KG"
    arrD2_Corte(2, 1) = "Color": arrD2_Corte(2, 2) = freqColor_C: arrD2_Corte(2, 3) = Format(freqColor_C / divTotalDNIs_C, "0.00%"): arrD2_Corte(2, 4) = Format(mtsTeoColor_C, "#,##0.0") & " m": arrD2_Corte(2, 5) = "-": arrD2_Corte(2, 6) = "-": arrD2_Corte(2, 7) = "-": arrD2_Corte(2, 8) = "-"
    arrD2_Corte(3, 1) = "Vacío [0, 50]": arrD2_Corte(3, 2) = freqVac0_50_C: arrD2_Corte(3, 3) = Format(freqVac0_50_C / divTotalDNIs_C, "0.00%"): arrD2_Corte(3, 4) = Format(mtsTeoVac0_50_C, "#,##0.0") & " m": arrD2_Corte(3, 5) = "-": arrD2_Corte(3, 6) = "-": arrD2_Corte(3, 7) = "-": arrD2_Corte(3, 8) = "-"
    arrD2_Corte(4, 1) = "Vacío [50, 100]": arrD2_Corte(4, 2) = freqVac50_100_C: arrD2_Corte(4, 3) = Format(freqVac50_100_C / divTotalDNIs_C, "0.00%"): arrD2_Corte(4, 4) = Format(mtsTeoVac50_100_C, "#,##0.0") & " m": arrD2_Corte(4, 5) = "-": arrD2_Corte(4, 6) = "-": arrD2_Corte(4, 7) = "-": arrD2_Corte(4, 8) = "-"
    arrD2_Corte(5, 1) = "Vacío [100, 200]": arrD2_Corte(5, 2) = freqVac100_200_C: arrD2_Corte(5, 3) = Format(freqVac100_200_C / divTotalDNIs_C, "0.00%"): arrD2_Corte(5, 4) = Format(mtsTeoVac100_200_C, "#,##0.0") & " m": arrD2_Corte(5, 5) = "-": arrD2_Corte(5, 6) = "-": arrD2_Corte(5, 7) = "-": arrD2_Corte(5, 8) = "-"
    arrD2_Corte(6, 1) = "Vacío > 200": arrD2_Corte(6, 2) = freqVac200_C: arrD2_Corte(6, 3) = Format(freqVac200_C / divTotalDNIs_C, "0.00%"): arrD2_Corte(6, 4) = Format(mtsTeoVac200_C, "#,##0.0") & " m": arrD2_Corte(6, 5) = "-": arrD2_Corte(6, 6) = "-": arrD2_Corte(6, 7) = "-": arrD2_Corte(6, 8) = "-"
    arrD2_Corte(7, 1) = "Impacto Real (Gemelo 3D)": arrD2_Corte(7, 2) = "-": arrD2_Corte(7, 3) = "-": arrD2_Corte(7, 4) = "-"
    arrD2_Corte(7, 5) = Format(t_CP_Trans_C, "#,##0.0") & " m": arrD2_Corte(7, 6) = Format(t_CQ_Trans_C, "#,##0.0") & " m³"
    arrD2_Corte(7, 7) = Format(kgTransiciones_C, "#,##0.0") & " kg": arrD2_Corte(7, 8) = Format(kgTransiciones_C / pKgTransf, "0.00%")
    arrD2_Corte(8, 1) = "TOTALES": arrD2_Corte(8, 2) = tFreqTipos_C: arrD2_Corte(8, 3) = Format(tFreqTipos_C / divTotalDNIs_C, "0.00%")
    arrD2_Corte(8, 4) = Format(tMtsTeoTipos_C, "#,##0.0") & " m": arrD2_Corte(8, 5) = Format(t_CP_Trans_C, "#,##0.0") & " m"
    arrD2_Corte(8, 6) = Format(t_CQ_Trans_C, "#,##0.0") & " m³": arrD2_Corte(8, 7) = Format(kgTransiciones_C, "#,##0.0") & " kg"
    arrD2_Corte(8, 8) = Format(kgTransiciones_C / pKgTransf, "0.00%")

    Dim divLotesLab As Double: divLotesLab = IIf(totLotesAuditados = 0, 1, totLotesAuditados)
    arrE_Res(1, 1) = "CONCEPTO (ENSAYOS REALES DE LOTE)": arrE_Res(1, 2) = "LOTES (Nº FAB)": arrE_Res(1, 3) = "% SOBRE AUDITADOS"
    arrE_Res(2, 1) = "Total Lotes Ensayados en Laboratorio": arrE_Res(2, 2) = totLotesAuditados: arrE_Res(2, 3) = IIf(totLotesAuditados > 0, "100,00%", "0,00%")
    arrE_Res(3, 1) = "Lotes Conformes (100% en Rango Financiero)": arrE_Res(3, 2) = cntLotesConformes: arrE_Res(3, 3) = Format(cntLotesConformes / divLotesLab, "0.00%")
    arrE_Res(4, 1) = "Lotes con Sobrecoste de Densidad (Media o >= 2 Zonas)": arrE_Res(4, 2) = cntLotesFalloDens: arrE_Res(4, 3) = Format(cntLotesFalloDens / divLotesLab, "0.00%")
    arrE_Res(5, 1) = "Lotes con Desviación de Dureza (Media fuera de tolerancia)": arrE_Res(5, 2) = cntLotesFalloDur: arrE_Res(5, 3) = Format(cntLotesFalloDur / divLotesLab, "0.00%")

    numExcLab = colExcepcionesLab.count
    nFilasE2 = IIf(numExcLab > 0, numExcLab + 1, 2)
    ReDim arrE_Det(1 To nFilasE2, 1 To 7)
    arrE_Det(1, 1) = "Nº FAB (LOTE)": arrE_Det(1, 2) = "FÓRMULA (COL E)": arrE_Det(1, 3) = "DENS. MEDIA (AC)"
    arrE_Det(1, 4) = "DUREZA MEDIA (AD)": arrE_Det(1, 5) = "OBJ. DUREZA / TOL.": arrE_Det(1, 6) = "RESIL. / PORO (CA/CB)": arrE_Det(1, 7) = "DIAGNÓSTICO ZONAL (BU:BZ)"
    
    Dim idxL As Long, itemLab As Variant
    If numExcLab = 0 Then
        arrE_Det(2, 1) = "-": arrE_Det(2, 2) = "-": arrE_Det(2, 3) = "-": arrE_Det(2, 4) = "-": arrE_Det(2, 5) = "-": arrE_Det(2, 6) = "-"
        arrE_Det(2, 7) = "100% de lotes ensayados dentro de rango financiero y mecánico"
    Else
        For idxL = 1 To numExcLab
            itemLab = colExcepcionesLab(idxL)
            arrE_Det(idxL + 1, 1) = itemLab(0): arrE_Det(idxL + 1, 2) = itemLab(1): arrE_Det(idxL + 1, 3) = itemLab(2)
            arrE_Det(idxL + 1, 4) = itemLab(3): arrE_Det(idxL + 1, 5) = itemLab(4): arrE_Det(idxL + 1, 6) = itemLab(5)
            arrE_Det(idxL + 1, 7) = itemLab(6)
        Next idxL
    End If

    numAlertasN = colAlertasLaminado.count
    nFilasF = IIf(numAlertasN > 0, numAlertasN + 1, 2)
    ReDim arrF_Det(1 To nFilasF, 1 To 7)
    arrF_Det(1, 1) = "FECHA FAB.": arrF_Det(1, 2) = "DNI (FAB | BLQ)": arrF_Det(1, 3) = "FÓRMULA"
    arrF_Det(1, 4) = "SECCIÓN": arrF_Det(1, 5) = "MÉTRICA EN ALERTA": arrF_Det(1, 6) = "TIPO DE ANOMALÍA": arrF_Det(1, 7) = "ACCIÓN EN INFORME (JIT)"
    
    Dim idxF As Long, itemF As Variant
    If numAlertasN = 0 Then
        arrF_Det(2, 1) = "-": arrF_Det(2, 2) = "-": arrF_Det(2, 3) = "-": arrF_Det(2, 4) = "-": arrF_Det(2, 5) = "-": arrF_Det(2, 6) = "-"
        arrF_Det(2, 7) = "Sin anomalías de imputación o volumen en Laminado durante el periodo"
    Else
        For idxF = 1 To numAlertasN
            itemF = colAlertasLaminado(idxF)
            arrF_Det(idxF + 1, 1) = itemF(0): arrF_Det(idxF + 1, 2) = itemF(1): arrF_Det(idxF + 1, 3) = itemF(2)
            arrF_Det(idxF + 1, 4) = itemF(3): arrF_Det(idxF + 1, 5) = itemF(4): arrF_Det(idxF + 1, 6) = itemF(5)
            arrF_Det(idxF + 1, 7) = itemF(6)
        Next idxF
    End If

    numEstrech = colEstrechamiento.count
    nFilasEst = IIf(numEstrech > 0, numEstrech + 1, 2)
    ReDim arrD3_Est(1 To nFilasEst, 1 To 7)
    arrD3_Est(1, 1) = "FECHA FAB.": arrD3_Est(1, 2) = "DNI (FAB | BLQ)": arrD3_Est(1, 3) = "FÓRMULA"
    arrD3_Est(1, 4) = "ANCHO OBJ.": arrD3_Est(1, 5) = "SECCIÓN": arrD3_Est(1, 6) = "ALERTA PREDICTIVA": arrD3_Est(1, 7) = "AUDITORÍA DE ANCHO EN CORTE"
    
    Dim idxEst As Long, itemEst As Variant
    If numEstrech = 0 Then
        arrD3_Est(2, 1) = "-": arrD3_Est(2, 2) = "-": arrD3_Est(2, 3) = "-": arrD3_Est(2, 4) = "-": arrD3_Est(2, 5) = "-": arrD3_Est(2, 6) = "-"
        arrD3_Est(2, 7) = "Sin bloques de Arranque Día registrados en este periodo"
    Else
        For idxEst = 1 To numEstrech
            itemEst = colEstrechamiento(idxEst)
            arrD3_Est(idxEst + 1, 1) = itemEst(0): arrD3_Est(idxEst + 1, 2) = itemEst(1): arrD3_Est(idxEst + 1, 3) = itemEst(2)
            arrD3_Est(idxEst + 1, 4) = itemEst(3): arrD3_Est(idxEst + 1, 5) = itemEst(4): arrD3_Est(idxEst + 1, 6) = itemEst(5)
            arrD3_Est(idxEst + 1, 7) = itemEst(6)
        Next idxEst
    End If
    
    ' --- MATRIZ BLOQUE G: TIEMPOS DE CURADO (6 COLUMNAS) ---
    numCurado = colAlertasCurado.count
    nFilasG = IIf(numCurado > 0, numCurado + 1, 2)
    ReDim arrG_Curado(1 To nFilasG, 1 To 6)
    arrG_Curado(1, 1) = "FECHA FAB.": arrG_Curado(1, 2) = "DNI (FAB | BLQ)": arrG_Curado(1, 3) = "FÓRMULA"
    arrG_Curado(1, 4) = "ANCHO OBJ.": arrG_Curado(1, 5) = "CURADO (DÍAS)": arrG_Curado(1, 6) = "ALCANCE PRIMER CORTE"
    
    Dim idxG As Long, itemG As Variant
    If numCurado = 0 Then
        arrG_Curado(2, 1) = "-": arrG_Curado(2, 2) = "-": arrG_Curado(2, 3) = "-": arrG_Curado(2, 4) = "-": arrG_Curado(2, 5) = "-"
        arrG_Curado(2, 6) = "100% de bloques cortados respetando el tiempo mínimo de curado"
    Else
        For idxG = 1 To numCurado
            itemG = colAlertasCurado(idxG)
            arrG_Curado(idxG + 1, 1) = itemG(0): arrG_Curado(idxG + 1, 2) = itemG(1): arrG_Curado(idxG + 1, 3) = itemG(2)
            arrG_Curado(idxG + 1, 4) = itemG(3): arrG_Curado(idxG + 1, 5) = itemG(4): arrG_Curado(idxG + 1, 6) = itemG(5)
        Next idxG
    End If
    
    ' --- MATRIZ BLOQUE H: MONITORIZACIÓN COMERCIAL VIP EN TRANSICIÓN (6 COLUMNAS) ---
    numVIPTrans = colAlertasVIP.count
    nFilasH = IIf(numVIPTrans > 0, numVIPTrans + 1, 2)
    ReDim arrH_VIP(1 To nFilasH, 1 To 6)
    arrH_VIP(1, 1) = "FECHA FAB.": arrH_VIP(1, 2) = "DNI (FAB | BLQ)": arrH_VIP(1, 3) = "FÓRMULA"
    arrH_VIP(1, 4) = "EVENTO / CAMBIO": arrH_VIP(1, 5) = "SUBS VIP EN CAMBIO (DT)": arrH_VIP(1, 6) = "CLIENTES VIP IMPLICADOS (DU)"
    
    Dim idxH As Long, itemH As Variant
    If numVIPTrans = 0 Then
        arrH_VIP(2, 1) = "-": arrH_VIP(2, 2) = "-": arrH_VIP(2, 3) = "-": arrH_VIP(2, 4) = "-": arrH_VIP(2, 5) = "-"
        arrH_VIP(2, 6) = "Sin sub-bloques en zona de transición enviados a clientes VIP durante el periodo"
    Else
        For idxH = 1 To numVIPTrans
            itemH = colAlertasVIP(idxH)
            arrH_VIP(idxH + 1, 1) = itemH(0): arrH_VIP(idxH + 1, 2) = itemH(1): arrH_VIP(idxH + 1, 3) = itemH(2)
            arrH_VIP(idxH + 1, 4) = itemH(3): arrH_VIP(idxH + 1, 5) = itemH(4): arrH_VIP(idxH + 1, 6) = itemH(5)
        Next idxH
    End If
    
    
    
    ' --- MATRIZ C.4.1: SEVERIDAD REAL POR CAUSA RAÍZ (MUESTRA PURA - CORTE 3D) ---
    Dim cntActC41 As Long: cntActC41 = 0
    For iter = 1 To 8
        If sevC_n(iter) > 0 Then cntActC41 = cntActC41 + 1
    Next iter
    
    nFilasC41 = IIf(cntActC41 > 0, cntActC41 + 2, 3)
    ReDim arrC41_Causas(1 To nFilasC41, 1 To 5)
    arrC41_Causas(1, 1) = "CAUSA RAÍZ (MUESTRA PURA)": arrC41_Causas(1, 2) = "DNIs PUROS (n)"
    arrC41_Causas(1, 3) = "Ø MTS REP. (P)": arrC41_Causas(1, 4) = "Ø MTS CORTE (CG)": arrC41_Causas(1, 5) = "% SIN DAÑO (CF VACÍO)"
    
    If cntActC41 = 0 Then
        arrC41_Causas(2, 1) = "Sin incidencias puras auditables en Corte durante el periodo"
        arrC41_Causas(2, 2) = "-": arrC41_Causas(2, 3) = "-": arrC41_Causas(2, 4) = "-": arrC41_Causas(2, 5) = "-"
    Else
        Dim filaC41 As Long: filaC41 = 2
        Dim nomC41 As String
        For iter = 1 To 8
            If sevC_n(iter) > 0 Then
                Select Case iter
                    Case 1: nomC41 = "1. Chimeneas": Case 2: nomC41 = "2. Cold Flow": Case 3: nomC41 = "3. Color": Case 4: nomC41 = "4. Explosión"
                    Case 5: nomC41 = "5. Crecimiento": Case 6: nomC41 = "6. Bolsillo": Case 7: nomC41 = "7. RS": Case 8: nomC41 = "8. Weak Foam"
                End Select
                arrC41_Causas(filaC41, 1) = nomC41
                arrC41_Causas(filaC41, 2) = sevC_n(iter)
                arrC41_Causas(filaC41, 3) = Format(sevC_MtsP(iter) / sevC_n(iter), "#,##0.0") & " m"
                arrC41_Causas(filaC41, 4) = Format(sevC_MtsCG(iter) / sevC_n(iter), "#,##0.0") & " m"
                arrC41_Causas(filaC41, 5) = Format(sevC_SinDano(iter) / sevC_n(iter), "0.00%")
                filaC41 = filaC41 + 1
            End If
        Next iter
    End If
    arrC41_Causas(nFilasC41, 1) = "Muestra excluida -> Mixtos (>1 causa): " & sevC_Mixtos & " DNIs | LINEA_LAMINADO_C / Corte parcial no auditable 3D: " & sevC_NoAudit3D & " DNIs"
    
    ' --- MATRIZ C.4.2: SEVERIDAD REAL POR LOCALIZACIÓN (MUESTRA PURA - CORTE 3D) ---
    Dim cntActC42 As Long: cntActC42 = 0
    Dim idxZ42 As Integer, kZ42 As String
    For idxZ42 = 0 To 3
        If sevL_n(CStr(zKeys(idxZ42))) > 0 Then cntActC42 = cntActC42 + 1
    Next idxZ42
    
    nFilasC42 = IIf(cntActC42 > 0, cntActC42 + 2, 3)
    ReDim arrC42_Lados(1 To nFilasC42, 1 To 5)
    arrC42_Lados(1, 1) = "LOCALIZACIÓN (MUESTRA PURA)": arrC42_Lados(1, 2) = "DNIs PUROS (n)"
    arrC42_Lados(1, 3) = "Ø MTS REP. (P)": arrC42_Lados(1, 4) = "Ø MTS CORTE (CG)": arrC42_Lados(1, 5) = "% SIN DAÑO (CF VACÍO)"
    
    If cntActC42 = 0 Then
        arrC42_Lados(2, 1) = "Sin localizaciones puras auditables en Corte durante el periodo"
        arrC42_Lados(2, 2) = "-": arrC42_Lados(2, 3) = "-": arrC42_Lados(2, 4) = "-": arrC42_Lados(2, 5) = "-"
    Else
        Dim filaC42 As Long: filaC42 = 2
        For idxZ42 = 0 To 3
            kZ42 = CStr(zKeys(idxZ42))
            If sevL_n(kZ42) > 0 Then
                arrC42_Lados(filaC42, 1) = CStr(zLabels(idxZ42))
                arrC42_Lados(filaC42, 2) = sevL_n(kZ42)
                arrC42_Lados(filaC42, 3) = Format(sevL_MtsP(kZ42) / sevL_n(kZ42), "#,##0.0") & " m"
                arrC42_Lados(filaC42, 4) = Format(sevL_MtsCG(kZ42) / sevL_n(kZ42), "#,##0.0") & " m"
                arrC42_Lados(filaC42, 5) = Format(sevL_SinDano(kZ42) / sevL_n(kZ42), "0.00%")
                filaC42 = filaC42 + 1
            End If
        Next idxZ42
    End If
    arrC42_Lados(nFilasC42, 1) = "Muestra excluida -> Mixtos (>1 lado): " & sevL_Mixtos & " DNIs | LINEA_LAMINADO_C / Parcial: " & sevC_NoAudit3D & " DNIs"
    
End Sub

' ==============================================================================
' CAPA 3: MOTOR DE RENDERIZADO VISUAL EN HOJA ANALISIS (0 PARÁMETROS)
' ==============================================================================
Private Sub RenderizarHojaAnalisis()
    Dim r As Long, idxEst As Long, idxL As Long, idxF As Long
    Dim itemLab As Variant, itemF As Variant

    Application.ScreenUpdating = False
    wsAnalisis.Cells.Clear

    With wsAnalisis
        .Range("B3:F3").Merge: .Range("B3").Value = "BLOQUE A: EXECUTIVE SUMMARY (CROSS-FLOW PERIODO: " & Format(fIni, "dd/mm/yyyy") & " - " & Format(fFin, "dd/mm/yyyy") & ")"
        .Range("B4:F11").Value = arrSalida: Call FormatearKPI(.Range("B3:F11"))
        .Range("E11:F11").Interior.Color = RGB(245, 245, 245)
        
        .Range("I3:Q3").Merge: .Range("I3").Value = "BLOQUE B: BALANCE DE MERMAS (TRANSFORMACIÓN)"
        .Range("I4:Q7").Value = arrSalidaB: Call FormatearKPI(.Range("I3:Q7"))
        
        .Range("I9:J9").Merge: .Range("I9").Value = "AVANCE DE PRODUCCIÓN - Completado: " & Format(pctAvanceProd, "0.00%")
        .Range("I10:J16").Value = arrAvance: Call FormatearKPI(.Range("I9:J16"))
        
        .Range("L9:Q9").Merge: .Range("L9").Value = "CONSOLIDADO GLOBAL DE MERMAS Y DEGRADACIÓN (IMPACTO PLANTA)"
        .Range("L10:Q13").Value = arrConsolidado: Call FormatearKPI(.Range("L9:Q13"))
        .Range("P11:P13").Font.Bold = True
        
        Dim fC As Long: fC = 13
        .Range("B" & fC & ":G" & fC).Merge: .Range("B" & fC).Value = "BLOQUE C: INFORME DE CALIDAD Y PROCESO"
        .Range("B" & fC).Font.Bold = True: .Range("B" & fC).Font.Color = RGB(47, 85, 151): .Range("B" & fC).Font.Size = 14
        
        .Range("B" & fC + 2).Value = "ESTADO GLOBAL (PRODUCCIÓN VS CORTE/LAMINADO)": .Range("B" & fC + 2).Font.Bold = True
        .Range("B" & fC + 3 & ":F" & fC + 7).Value = arrT1: Call FormatearKPI(.Range("B" & fC + 3 & ":F" & fC + 7))
        
        
        ' RECORDATORIO: Si se quiere hacer % impacto en KG en Producción/Espumación (Bloque C), se debe usar la masa en caliente (totalKgInyectados) para aquellos bloques que no están procesados.
        Dim fT2P As Long: fT2P = fC + 9
        .Range("B" & fT2P).Value = "1. DETALLE DE CAUSAS RAÍZ Y MERMA ESPACIAL (PRODUCCIÓN / ESPUMACIÓN)": .Range("B" & fT2P).Font.Bold = True
        .Range("B" & fT2P + 1 & ":I" & fT2P + 13).Value = arrT2_Prod: Call FormatearKPI(.Range("B" & fT2P + 1 & ":I" & fT2P + 13))
        
        For r = 2 To 9
            .Range("F" & fT2P + r & ":I" & fT2P + r).Interior.Color = RGB(245, 245, 245)
        Next r
        For r = 10 To 12
            .Range("C" & fT2P + r & ":E" & fT2P + r).Interior.Color = RGB(245, 245, 245)
        Next r
        
        Dim fT2C As Long: fT2C = fC + 24
        .Range("B" & fT2C).Value = "2. DETALLE DE CAUSAS RAÍZ Y MERMA ESPACIAL (CORTE / LAMINADO - AUDITADO)": .Range("B" & fT2C).Font.Bold = True
        .Range("B" & fT2C + 1 & ":I" & fT2C + 13).Value = arrT2_Corte: Call FormatearKPI(.Range("B" & fT2C + 1 & ":I" & fT2C + 13))
        
        For r = 2 To 9
            .Range("F" & fT2C + r & ":I" & fT2C + r).Interior.Color = RGB(245, 245, 245)
        Next r
        For r = 10 To 12
            .Range("C" & fT2C + r & ":E" & fT2C + r).Interior.Color = RGB(245, 245, 245)
        Next r
        
        Dim fT3 As Long: fT3 = fC + 39
        .Range("B" & fT3).Value = "LOCALIZACIÓN DEL DEFECTO (PRODUCCIÓN VS CORTE/LAMINADO)": .Range("B" & fT3).Font.Bold = True
        .Range("B" & fT3 + 1 & ":J" & fT3 + 6).Value = arrT3: Call FormatearKPI(.Range("B" & fT3 + 1 & ":J" & fT3 + 6))
        
        ' --- BLOQUE D DUAL ---
        Dim fD As Long: fD = fC + 48 ' Fila 61
        .Range("B" & fD & ":I" & fD).Merge: .Range("B" & fD).Value = "BLOQUE D: PLANIFICACIÓN Y PEAJES OPERATIVOS"
        .Range("B" & fD).Font.Bold = True: .Range("B" & fD).Font.Color = RGB(47, 85, 151): .Range("B" & fD).Font.Size = 14
        
        .Range("B" & fD + 2).Value = "RESUMEN DE EVENTOS (PRODUCCIÓN VS CORTE/LAMINADO)": .Range("B" & fD + 2).Font.Bold = True
        .Range("B" & fD + 3 & ":F" & fD + 7).Value = arrD_Res: Call FormatearKPI(.Range("B" & fD + 3 & ":F" & fD + 7))
        
        
        ' RECORDATORIO: Si se quiere hacer % impacto en KG en Producción/Espumación (Bloque D Start/Stop y Transiciones), se debe usar la masa en caliente (totalKgInyectados) para aquellos bloques que no están procesados.
        Dim fD1P As Long: fD1P = fD + 9 ' Fila 70
        .Range("B" & fD1P).Value = "1. DETALLE DE PEAJES OPERATIVOS - START / STOP (PRODUCCIÓN / ESPUMACIÓN)": .Range("B" & fD1P).Font.Bold = True
        .Range("B" & fD1P + 1 & ":I" & fD1P + 6).Value = arrD1_Prod: Call FormatearKPI(.Range("B" & fD1P + 1 & ":I" & fD1P + 6))
        
        Dim fD1C As Long: fD1C = fD1P + 8 ' Fila 78
        .Range("B" & fD1C).Value = "2. DETALLE DE PEAJES OPERATIVOS - START / STOP (CORTE / LAMINADO - AUDITADO)": .Range("B" & fD1C).Font.Bold = True
        .Range("B" & fD1C + 1 & ":J" & fD1C + 6).Value = arrD1_Corte: Call FormatearKPI(.Range("B" & fD1C + 1 & ":J" & fD1C + 6))
        
        Dim fD2P As Long: fD2P = fD1C + 8 ' Fila 86
        .Range("B" & fD2P).Value = "1. DETALLE DE PENALIZACIONES DE PLANIFICACIÓN - TRANSICIONES (PRODUCCIÓN / ESPUMACIÓN)"
        .Range("B" & fD2P).Font.Bold = True
        .Range("B" & fD2P + 1 & ":I" & fD2P + 8).Value = arrD2_Prod
        Call FormatearKPI(.Range("B" & fD2P + 1 & ":I" & fD2P + 8))
        
        For r = 2 To 6
            .Range("F" & fD2P + r & ":I" & fD2P + r).Interior.Color = RGB(245, 245, 245)
        Next r
        .Range("C" & fD2P + 7 & ":E" & fD2P + 7).Interior.Color = RGB(245, 245, 245)
        
        Dim fD2C As Long: fD2C = fD2P + 10 ' Fila 96
        .Range("B" & fD2C).Value = "2. DETALLE DE PENALIZACIONES DE PLANIFICACIÓN - TRANSICIONES (CORTE / LAMINADO - AUDITADO)"
        .Range("B" & fD2C).Font.Bold = True
        .Range("B" & fD2C + 1 & ":I" & fD2C + 8).Value = arrD2_Corte
        Call FormatearKPI(.Range("B" & fD2C + 1 & ":I" & fD2C + 8))
        
        For r = 2 To 6
            .Range("F" & fD2C + r & ":I" & fD2C + r).Interior.Color = RGB(245, 245, 245)
        Next r
        .Range("C" & fD2C + 7 & ":E" & fD2C + 7).Interior.Color = RGB(245, 245, 245)
        
        Dim fD3 As Long: fD3 = fD2C + 10 ' Fila 106
        .Range("B" & fD3).Value = "CONTROL PREDICTIVO DE PRIMEROS BLOQUES (ARRANQUE DÍA - POSIBLE ESTRECHAMIENTO)"
        .Range("B" & fD3).Font.Bold = True
        .Range("B" & (fD3 + 2) & ":B" & (fD3 + nFilasEst)).NumberFormat = "@"
        .Range("B" & fD3 + 1 & ":H" & (fD3 + nFilasEst)).Value = arrD3_Est
        Call FormatearKPI(.Range("B" & fD3 + 1 & ":H" & (fD3 + nFilasEst)))
        .Range("B" & fD3 + 2 & ":F" & (fD3 + nFilasEst)).HorizontalAlignment = xlCenter
        .Range("G" & fD3 + 2 & ":G" & (fD3 + nFilasEst)).HorizontalAlignment = xlCenter
        .Range("H" & fD3 + 2 & ":H" & (fD3 + nFilasEst)).HorizontalAlignment = xlLeft
        
        If numEstrech > 0 Then
            For idxEst = 1 To numEstrech
                If Left(CStr(arrD3_Est(idxEst + 1, 7)), 15) = "Descuento Ancho" Then
                    With .Range("G" & (fD3 + 1 + idxEst) & ":H" & (fD3 + 1 + idxEst)).Font
                        .Color = RGB(255, 0, 0)
                        .Bold = True
                    End With
                Else
                    With .Cells(fD3 + 1 + idxEst, 7).Font
                        .Color = RGB(255, 140, 0)
                        .Bold = True
                    End With
                End If
            Next idxEst
        End If
        
        
        ' --- BLOQUE C.4.1: SEVERIDAD REAL POR CAUSA RAÍZ (APILADO BAJO fD3 EN B:F) ---
        Dim fC41 As Long: fC41 = fD3 + nFilasEst + 3
        .Range("B" & fC41).Value = "C.4.1. SEVERIDAD REAL POR CAUSA RAÍZ (MUESTRA PURA - CORTE AUDITADO 3D)"
        .Range("B" & fC41).Font.Bold = True
        .Range("B" & fC41 + 1 & ":F" & (fC41 + nFilasC41)).Value = arrC41_Causas
        Call FormatearKPI(.Range("B" & fC41 + 1 & ":F" & (fC41 + nFilasC41)))
        .Range("C" & fC41 + 2 & ":C" & (fC41 + nFilasC41 - 1)).HorizontalAlignment = xlCenter
        .Range("B" & (fC41 + nFilasC41) & ":F" & (fC41 + nFilasC41)).Merge
        With .Range("B" & (fC41 + nFilasC41) & ":F" & (fC41 + nFilasC41))
            .Interior.Color = RGB(245, 245, 245)
            .Font.Italic = True
            .HorizontalAlignment = xlLeft
        End With
        
        ' --- BLOQUE C.4.2: SEVERIDAD REAL POR LOCALIZACIÓN (APILADO BAJO C.4.1 EN B:F) ---
        Dim fC42 As Long: fC42 = fC41 + nFilasC41 + 3
        .Range("B" & fC42).Value = "C.4.2. SEVERIDAD REAL POR LOCALIZACIÓN (MUESTRA PURA - CORTE AUDITADO 3D)"
        .Range("B" & fC42).Font.Bold = True
        .Range("B" & fC42 + 1 & ":F" & (fC42 + nFilasC42)).Value = arrC42_Lados
        Call FormatearKPI(.Range("B" & fC42 + 1 & ":F" & (fC42 + nFilasC42)))
        .Range("C" & fC42 + 2 & ":C" & (fC42 + nFilasC42 - 1)).HorizontalAlignment = xlCenter
        .Range("B" & (fC42 + nFilasC42) & ":F" & (fC42 + nFilasC42)).Merge
        With .Range("B" & (fC42 + nFilasC42) & ":F" & (fC42 + nFilasC42))
            .Interior.Color = RGB(245, 245, 245)
            .Font.Italic = True
            .HorizontalAlignment = xlLeft
        End With
        

        ' --- BLOQUE E ---
        Dim fE As Long: fE = 22
        .Range("N" & fE & ":T" & fE).Merge: .Range("N" & fE).Value = "BLOQUE E: AUDITORÍA FÍSICO-FINANCIERA (LABORATORIO)"
        .Range("N" & fE).Font.Bold = True: .Range("N" & fE).Font.Color = RGB(47, 85, 151): .Range("N" & fE).Font.Size = 14
        
        .Range("N" & fE + 2).Value = "RESUMEN DE CUMPLIMIENTO FÍSICO Y FINANCIERO (POR LOTE)": .Range("N" & fE + 2).Font.Bold = True
        .Range("N" & fE + 3 & ":P" & fE + 7).Value = arrE_Res: Call FormatearKPI(.Range("N" & fE + 3 & ":P" & fE + 7))
        
        Dim fE2 As Long: fE2 = fE + 9
        .Range("N" & fE2).Value = "DETALLE DE LOTES FUERA DE ESPECIFICACIÓN (DENSIDAD / DUREZA)": .Range("N" & fE2).Font.Bold = True
        .Range("N" & fE2 + 1 & ":T" & (fE2 + nFilasE2)).Value = arrE_Det
        Call FormatearKPI(.Range("N" & fE2 + 1 & ":T" & (fE2 + nFilasE2)))
        .Range("N" & fE2 + 2 & ":R" & (fE2 + nFilasE2)).HorizontalAlignment = xlCenter
        .Range("S" & fE2 + 2 & ":S" & (fE2 + nFilasE2)).HorizontalAlignment = xlCenter
        .Range("T" & fE2 + 2 & ":T" & (fE2 + nFilasE2)).HorizontalAlignment = xlLeft
        
        If numExcLab > 0 Then
            For idxL = 1 To numExcLab
                itemLab = colExcepcionesLab(idxL)
                If CBool(itemLab(7)) Then
                    With .Cells(fE2 + 1 + idxL, 16).Font
                        .Color = RGB(255, 0, 0): .Bold = True
                    End With
                End If
                If CInt(itemLab(8)) = 1 Then
                    With .Cells(fE2 + 1 + idxL, 17).Font
                        .Color = RGB(255, 0, 0): .Bold = True
                    End With
                ElseIf CInt(itemLab(8)) = -1 Then
                    With .Cells(fE2 + 1 + idxL, 17).Font
                        .Color = RGB(0, 0, 255): .Bold = True
                    End With
                End If
            Next idxL
        End If
        
        ' --- BLOQUE F ---
        Dim fF As Long: fF = 22
        .Range("V" & fF & ":AB" & fF).Merge: .Range("V" & fF).Value = "BLOQUE F: AUDITORÍA DE TELEMETRÍA Y TRAZABILIDAD (LINEA_LAMINADO_C / MIXTOS)"
        .Range("V" & fF).Font.Bold = True: .Range("V" & fF).Font.Color = RGB(47, 85, 151): .Range("V" & fF).Font.Size = 14
        
        .Range("V" & fF + 2).Value = "EXCEPCIONES OPERATIVAS DETECTADAS Y CORREGIDAS EN RAM (" & numAlertasN & " DNIs)": .Range("V" & fF + 2).Font.Bold = True
        .Range("V" & (fF + 4) & ":V" & (fF + 2 + nFilasF)).NumberFormat = "@"
        .Range("V" & fF + 3 & ":AB" & (fF + 2 + nFilasF)).Value = arrF_Det
        Call FormatearKPI(.Range("V" & fF + 3 & ":AB" & (fF + 2 + nFilasF)))
        .Range("V" & fF + 4 & ":Y" & (fF + 2 + nFilasF)).HorizontalAlignment = xlCenter
        .Range("Z" & fF + 4 & ":Z" & (fF + 2 + nFilasF)).HorizontalAlignment = xlRight
        .Range("AA" & fF + 4 & ":AB" & (fF + 2 + nFilasF)).HorizontalAlignment = xlLeft
        
        If numAlertasN > 0 Then
            For idxF = 1 To numAlertasN
                itemF = colAlertasLaminado(idxF)
                If CInt(itemF(7)) = 1 Then
                    With .Range("Z" & (fF + 3 + idxF) & ":AA" & (fF + 3 + idxF)).Font
                        .Color = RGB(255, 0, 0): .Bold = True
                    End With
                ElseIf CInt(itemF(7)) = 2 Then
                    With .Range("Z" & (fF + 3 + idxF) & ":AA" & (fF + 3 + idxF)).Font
                        .Color = RGB(255, 140, 0): .Bold = True
                    End With
                End If
            Next idxF
        End If
        
        
        
        ' --- BLOQUE G: TIEMPOS DE CURADO (APILADO DINÁMICO BAJO BLOQUE E EN N:S) ---
        Dim fG As Long: fG = fE2 + nFilasE2 + 3
        .Range("N" & fG & ":S" & fG).Merge: .Range("N" & fG).Value = "BLOQUE G: AUDITORÍA DE TIEMPOS DE CURADO (CORTE PREMATURO)"
        .Range("N" & fG).Font.Bold = True: .Range("N" & fG).Font.Color = RGB(47, 85, 151): .Range("N" & fG).Font.Size = 14
        
        .Range("N" & fG + 2).Value = "BLOQUES CON INCUMPLIMIENTO DE CURADO (" & numCurado & " DNIs)": .Range("N" & fG + 2).Font.Bold = True
        .Range("S" & (fG + 4) & ":S" & (fG + 2 + nFilasG)).NumberFormat = "@"
        .Range("N" & (fG + 4) & ":N" & (fG + 2 + nFilasG)).NumberFormat = "@"
        .Range("N" & fG + 3 & ":S" & (fG + 2 + nFilasG)).Value = arrG_Curado
        Call FormatearKPI(.Range("N" & fG + 3 & ":S" & (fG + 2 + nFilasG)))
        .Range("N" & fG + 4 & ":R" & (fG + 2 + nFilasG)).HorizontalAlignment = xlCenter
        .Range("S" & fG + 4 & ":S" & (fG + 2 + nFilasG)).HorizontalAlignment = xlLeft
        
        If numCurado > 0 Then
            With .Range("R" & (fG + 4) & ":S" & (fG + 3 + numCurado)).Font
                .Color = RGB(255, 0, 0)
                .Bold = True
            End With
        End If
        
        ' --- BLOQUE H: CLIENTES VIP EN TRANSICIÓN (APILADO DINÁMICO BAJO BLOQUE F EN V:AA) ---
        Dim fH As Long: fH = fF + 2 + nFilasF + 3
        .Range("V" & fH & ":AA" & fH).Merge: .Range("V" & fH).Value = "BLOQUE H: MONITORIZACIÓN COMERCIAL (CLIENTES VIP EN TRANSICIÓN)"
        .Range("V" & fH).Font.Bold = True: .Range("V" & fH).Font.Color = RGB(47, 85, 151): .Range("V" & fH).Font.Size = 14
        
        .Range("V" & fH + 2).Value = "SUB-BLOQUES EN ZONA DE CAMBIO ENVIADOS A CLIENTES VIP (" & numVIPTrans & " DNIs)": .Range("V" & fH + 2).Font.Bold = True
        .Range("Z" & (fH + 4) & ":Z" & (fH + 2 + nFilasH)).NumberFormat = "@"
        .Range("V" & (fH + 4) & ":V" & (fH + 2 + nFilasH)).NumberFormat = "@"
        .Range("V" & fH + 3 & ":AA" & (fH + 2 + nFilasH)).Value = arrH_VIP
        Call FormatearKPI(.Range("V" & fH + 3 & ":AA" & (fH + 2 + nFilasH)))
        .Range("V" & fH + 4 & ":Z" & (fH + 2 + nFilasH)).HorizontalAlignment = xlCenter
        .Range("AA" & fH + 4 & ":AA" & (fH + 2 + nFilasH)).HorizontalAlignment = xlLeft
        
        If numVIPTrans > 0 Then
            With .Range("Z" & (fH + 4) & ":AA" & (fH + 3 + numVIPTrans)).Font
                .Color = RGB(255, 140, 0)
                .Bold = True
            End With
        End If
        
        .Columns("B:AB").AutoFit
        
        Dim shp As Shape
        For Each shp In wsAnalisis.Shapes
            If shp.Name = "btnBorrarTemp" Or shp.Name Like "btnBorrarTemp*" Then shp.Delete
        Next shp
        
        Dim btnBorrar As Button
        Set btnBorrar = wsAnalisis.Buttons.Add(wsAnalisis.Range("F13").Left, wsAnalisis.Range("F13").Top, 120, 30)
        With btnBorrar
            .Name = "btnBorrarTemp"
            .Caption = "Borrar Informe"
            .OnAction = "BorrarInformeAnalisis"
        End With
    End With
    
    Application.ScreenUpdating = True
End Sub

' ==============================================================================
' CAPA 4: RADIOGRAFÍA DE CAJA BLANCA EN DEBUG_ENGINE (36 COLS + AUTOFIT)
' ==============================================================================
Private Sub RenderizarDebugEngine()
    If wsDebug Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    wsDebug.Cells.Clear

    Dim nRows As Long: nRows = colDebugRows.count
    Dim arrDbg() As Variant
    ReDim arrDbg(1 To nRows + 2, 1 To 36)

    arrDbg(1, 1) = "BLOQUE 1: IDENTIFICACIÓN Y ELECCIÓN DE METROS LINEALES (ORIGEN: HOJA PROD)"
    arrDbg(1, 11) = "BLOQUE 2: VOLUMEN Y MASA EN CALIENTE - PRODUCCIÓN (ORIGEN: HOJA PROD)"
    arrDbg(1, 18) = "BLOQUE 3: TRANSFORMACIÓN REAL EN PERIODO (CRUCE: PROD vs ERP / ERP_LAMINADO)"
    arrDbg(1, 29) = "BLOQUE 4: PEAJES OPERATIVOS, TRANSICIONES Y CALIDAD 3D (ORIGEN: GEMELO DIGITAL EN PROD)"

    arrDbg(2, 1) = "DNI [PROD!B|D]"
    arrDbg(2, 2) = "Fecha Fab. [PROD!A]"
    arrDbg(2, 3) = "Fórmula [PROD!E+F]"
    arrDbg(2, 4) = "¿Es Prod?"
    arrDbg(2, 5) = "¿Es Corte?"
    arrDbg(2, 6) = "L_Teórico [PROD!AE] (m)"
    arrDbg(2, 7) = "L_Corte [PROD!AY] (m)"
    arrDbg(2, 8) = "L_Laminado [PROD!BE] (m)"
    arrDbg(2, 9) = "blockL Imputado Prod (m)"
    arrDbg(2, 10) = "Regla Elección blockL"
    
    arrDbg(2, 11) = "Ancho Reactor [PROD!CE ó G] (m)"
    arrDbg(2, 12) = "Columna Ancho Usada"
    arrDbg(2, 13) = "Alto H0 [PROD!AT] (m)"
    arrDbg(2, 14) = "V. Bruto Caliente (=I*K*M) (m³)"
    arrDbg(2, 15) = "Densidad Aplicada (kg/m³)"
    arrDbg(2, 16) = "Regla / Origen Densidad"
    arrDbg(2, 17) = "Kg Inyectados (=N*O) (kg)"
    
    arrDbg(2, 18) = "Origen Transformación"
    arrDbg(2, 19) = "V. Bruto Base DNI [AU/AV ó BI/BH] (m³)"
    arrDbg(2, 20) = "pLen Base DNI [AY->BE->AE] (m)"
    arrDbg(2, 21) = "Mts Cortados Periodo [ERP!G + LINEA_LAMINADO_C!M] (m)"
    arrDbg(2, 22) = "Ratio Escalado (=U/T ó FacLaminado)"
    arrDbg(2, 23) = "V. Bruto Transf. (=S*V) (m³)"
    arrDbg(2, 24) = "V. Facturado Transf. [ERP!L + LINEA_LAMINADO_C!L] (m³)"
    arrDbg(2, 25) = "Merma Vol. (=W-X) (m³)"
    arrDbg(2, 26) = "Kg Brutos Transf. (=W*O) (kg)"
    arrDbg(2, 27) = "Kg Facturados Transf. (=X*O) (kg)"
    arrDbg(2, 28) = "Merma Kg (=Z-AA) (kg)"
    
    arrDbg(2, 29) = "Evento [PROD!V]"
    arrDbg(2, 30) = "Mts S/S Teóricos (5m Conv / 3m Visco)"
    arrDbg(2, 31) = "Mts S/S 3D [PROD!DA+DD] (m)"
    arrDbg(2, 32) = "Vol S/S 3D [PROD!DB+DE] (m³)"
    arrDbg(2, 33) = "Kg S/S 3D [PROD!DO+DP] (kg)"
    arrDbg(2, 34) = "Vol Transición 3D [PROD!CQ] (m³)"
    arrDbg(2, 35) = "Mts Incid. Reportados [PROD!P] (m)"
    arrDbg(2, 36) = "Vol Incid. 3D [PROD!CI+CK+CM] (m³)"

    Dim r As Long, c As Integer, itemD As Variant
    For r = 1 To nRows
        itemD = colDebugRows(r)
        For c = 0 To 35
            arrDbg(r + 2, c + 1) = itemD(c)
        Next c
    Next r

    With wsDebug
    If nRows > 0 Then .Range("B3:B" & (nRows + 2)).NumberFormat = "@"
        .Range("A1").Resize(nRows + 2, 36).Value = arrDbg
        
        .Range("A1:J1").Merge: .Range("A1:J1").Interior.Color = RGB(31, 78, 120)
        .Range("K1:Q1").Merge: .Range("K1:Q1").Interior.Color = RGB(55, 86, 35)
        .Range("R1:AB1").Merge: .Range("R1:AB1").Interior.Color = RGB(131, 60, 12)
        .Range("AC1:AJ1").Merge: .Range("AC1:AJ1").Interior.Color = RGB(89, 89, 89)
        With .Range("A1:AJ1")
            .Font.Color = vbWhite: .Font.Bold = True: .Font.Size = 11
            .HorizontalAlignment = xlCenter
        End With
        
        With .Range("A2:AJ2")
            .Interior.Color = RGB(217, 225, 242)
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
        End With
        
        If nRows > 0 Then
            Dim fTot As Long: fTot = nRows + 3
            .Cells(fTot, 1).Value = "SUMATORIO DE CONTROL (CUADRE DIRECTO CON HOJA ANALISIS)"
            .Range("A" & fTot & ":E" & fTot).Merge
            
            Dim colsSuma As Variant
            colsSuma = Array(6, 7, 8, 9, 14, 17, 19, 21, 23, 24, 25, 26, 27, 28, 30, 31, 32, 33, 34, 35, 36)
            Dim idxS As Integer, colNum As Integer, colLetra As String
            For idxS = LBound(colsSuma) To UBound(colsSuma)
                colNum = colsSuma(idxS)
                colLetra = Split(.Cells(1, colNum).Address, "$")(1)
                .Cells(fTot, colNum).Formula = "=SUM(" & colLetra & "3:" & colLetra & (nRows + 2) & ")"
            Next idxS
            
            With .Range("A" & fTot & ":AJ" & fTot)
                .Interior.Color = RGB(255, 242, 204)
                .Font.Bold = True
            End With
            
            .Range("F3:I" & fTot).NumberFormat = "#,##0.00"
            .Range("K3:K" & fTot).NumberFormat = "0.00"
            .Range("M3:O" & fTot).NumberFormat = "#,##0.00"
            .Range("Q3:Q" & fTot).NumberFormat = "#,##0.0"
            .Range("S3:AB" & fTot).NumberFormat = "#,##0.00"
            .Range("AD3:AJ" & fTot).NumberFormat = "#,##0.00"
            
            .Range("A1:AJ" & fTot).Borders.LineStyle = xlContinuous
            .Range("A1:AJ" & fTot).Borders.Color = RGB(180, 180, 180)
        End If
        
        .Columns("A:AJ").AutoFit
    End With

    Application.ScreenUpdating = True
End Sub

Private Function ParsearFechaSegura(v As Variant) As Date
    If IsDate(v) Then
        If VarType(v) = vbDate Then
            ParsearFechaSegura = DateSerial(Year(v), Month(v), dAY(v))
        Else
            Dim s As String: s = Trim(CStr(v))
            Dim p() As String: p = Split(s, "/")
            If UBound(p) = 2 Then
                ParsearFechaSegura = DateSerial(CInt(val(p(2))), CInt(val(p(1))), CInt(val(p(0))))
            Else
                ParsearFechaSegura = DateValue(s)
            End If
        End If
    Else
        ParsearFechaSegura = Date
    End If
End Function

Private Function SafeDbl(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        SafeDbl = val(Replace(CStr(v), ",", "."))
    Else
        SafeDbl = 0
    End If
End Function

Private Function NewIsDate(v As Variant) As Boolean
    NewIsDate = IsDate(v) And Trim(CStr(v & "")) <> ""
End Function

Private Function ParsearDerramesLocal(ByVal strVal As String) As Double
    Dim sum As Double: sum = 0
    Dim arr() As String, i As Integer
    If Trim(strVal) <> "" And Trim(strVal) <> "0" Then
        arr = Split(strVal, "/")
        For i = LBound(arr) To UBound(arr)
            sum = sum + SafeDbl(arr(i))
        Next i
    End If
    ParsearDerramesLocal = sum
End Function

Private Function ParsearSumaMetros(ByVal strVal As String) As Double
    Dim sum As Double: sum = 0
    Dim arr() As String, i As Integer
    If Trim(strVal) <> "" And Trim(strVal) <> "0" Then
        arr = Split(strVal, "/")
        For i = LBound(arr) To UBound(arr)
            sum = sum + SafeDbl(arr(i))
        Next i
    End If
    ParsearSumaMetros = sum
End Function

Private Sub FormatearKPI(ByVal rng As Range)
    With rng
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(180, 180, 180)
        .Borders.Weight = xlThin

        With .Rows(1)
            .Interior.Color = RGB(47, 85, 151)
            .Font.Color = vbWhite
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
        End With

        If .Cells(1, 1).MergeCells Then
            With .Rows(2)
                .Interior.Color = RGB(225, 228, 235)
                .Font.Bold = True
                .HorizontalAlignment = xlCenter
            End With
        End If

        Dim c As Integer
        For c = 2 To .Columns.count
            .Columns(c).HorizontalAlignment = xlRight
        Next c
    End With
End Sub

Public Function EsViscoelasticaPorDensidad(densidadTexto As String) As Boolean
    On Error GoTo ErrorHandler
    If Trim(densidadTexto) = "" Then EsViscoelasticaPorDensidad = False: Exit Function
    Dim densidadLimpia As String: densidadLimpia = UCase(Trim(densidadTexto))
    Static codigosVisco As Variant
    If IsEmpty(codigosVisco) Then
        codigosVisco = Array("VISCO_35", "VISCO_44", "VISCO_80", "HR_35")
    End If
    Dim i As Integer
    For i = LBound(codigosVisco) To UBound(codigosVisco)
        If InStr(1, densidadLimpia, codigosVisco(i)) > 0 Then EsViscoelasticaPorDensidad = True: Exit Function
    Next i
    EsViscoelasticaPorDensidad = False: Exit Function
ErrorHandler:
    EsViscoelasticaPorDensidad = False
End Function











