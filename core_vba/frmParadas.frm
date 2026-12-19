' ==============================================================================
' frmParadas.frm — Formulario de Registro y Eliminación de Paradas Forzadas
' Capa Silver -> Gold | Anonimizado y refactorizado (fix: ultimaFilaTotal)
' ==============================================================================

Private Sub UserForm_Activate()

MsgBox "SI SE HA AÑADIDO UN BLOQUE ADICIONAL DURANTE LA PRODUCCION, MODIFICAR EL ARCHIVO AGENDA.xls. ANTES DE INTRODUCIR UNA PARADA FORZADA. ES MEJOR ESPERAR A QUE SE TERMINE LA PRODUCCION, MODIFICAR AGENDA (POR SI SE HA AÑADIDO ALGUN BLOQUE), Y DESPUES INTRODUCIR LA PARADA FORZADA." & vbNewLine & "ESTO EVITA PROBLEMAS DE DESLIZAMIENTO.", vbExclamation, "IMPORTANTE"
    txtNumeroFabricacion.SetFocus
    
End Sub


Private Sub btnEliminarParada_Click()
    ' ==========================================================================
    ' ELIMINAR PARADA MANUAL V2.0 (RAM Optimizada y Desacoplada)
    ' ==========================================================================
    
    ' 1. VALIDACIÓN BÁSICA
    If txtNumeroFabricacion.Value = "" Or txtBloqueActual.Value = "" Then
        MsgBox "Introduce Nº Fab y Bloque para localizar la parada.", vbExclamation
        Exit Sub
    End If
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("PROD")
    
    ' 2. INVOCACIÓN AL MOTOR DE BÚSQUEDA CONSOLIDADO
    Dim filaEncontradafinal As Long
    filaEncontradafinal = BuscarFilaBloque(ws, Trim(txtNumeroFabricacion.Value), Trim(txtBloqueActual.Value))
    
    ' Si el motor devuelve 0, el bloque no existe en la base de datos
    If filaEncontradafinal = 0 Then
        MsgBox "No se encontró el bloque especificado." & vbNewLine & _
               "Verifica el Nº Fabricación y el Bloque.", vbCritical
        Exit Sub
    End If
    
    ' 3. VERIFICACIÓN DE CONTENIDO EN LA COLUMNA X (Columna 24)
    Dim valorActual As Double
    If IsNumeric(ws.Cells(filaEncontradafinal, 24).Value) And Not IsEmpty(ws.Cells(filaEncontradafinal, 24).Value) Then
        valorActual = CDbl(ws.Cells(filaEncontradafinal, 24).Value)
    Else
        valorActual = 0
    End If
    
    ' Enfoque de cámara preventivo (Intacto)
    Call HacerScrollYSeleccionarParadas(ws, filaEncontradafinal)
    
    If valorActual = 0 Then
        MsgBox "El bloque seleccionado (Fila " & filaEncontradafinal & ") NO TIENE ninguna parada registrada." & vbNewLine & vbNewLine & _
               "No se ha realizado ninguna acción.", vbExclamation
        Exit Sub
    End If
    
    ' 4. CONFIRMACIÓN VISUAL (Garantía de control del operario)
    Dim respuesta As VbMsgBoxResult
    respuesta = MsgBox("Se ha localizado una Parada de " & valorActual & "m en la fila " & filaEncontradafinal & "." & vbNewLine & vbNewLine & _
                       "¿Estás seguro de que quieres ELIMINARLA?", _
                       vbYesNo + vbQuestion, "Confirmar Eliminación")
    
    If respuesta = vbNo Then Exit Sub
    
    ' 5. ACCIÓN DE BORRADO (Inmutabilidad Estética Asegurada)
    With ws.Cells(filaEncontradafinal, 24)
        .Value = 0
        .Font.Bold = False
        .Font.Color = RGB(0, 0, 0) ' Estado base original
    End With
    
    ' 6. RECALCULO SINCRONIZADO DEL ECOSISTEMA DE DESPERDICIOS
    Dim ultimaFilaTotal As Long
    ultimaFilaTotal = ws.Cells(ws.Rows.count, 1).End(xlUp).Row ' Basado en fecha (Col A)
    
    Call CalcularDeltasOptimizado(ws, ultimaFilaTotal)
    
    ' Forzamos la llamada al nuevo motor unificado V3.1
    Call CalcularEcosistemaDesperdicios(ws, ultimaFilaTotal)
    Call ConvertirEnTablasExcel
    
    ' Reajuste de enfoque de cámara post-cálculo
    Call HacerScrollYSeleccionarParadas(ws, filaEncontradafinal)
    
    MsgBox "Parada eliminada correctamente y ecosistema actualizado.", vbInformation
    Unload Me
End Sub



Private Sub btnParada_Click()
    ' ==========================================================================
    ' GUARDAR PARADA MANUAL (Valor Fijo 5m) V2.0
    ' ==========================================================================
    
    ' 1. VALIDACIÓN DE ENTRADA
    If Not ValidarFormularioParada Then Exit Sub
    
    Dim metros As Double
    metros = 5 ' Constante física del estándar de planta por parada de reactor
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("PROD")
    
    ' 2. INVOCACIÓN AL MOTOR DE BÚSQUEDA CONSOLIDADO
    Dim filaEncontradafinal As Long
    filaEncontradafinal = BuscarFilaBloque(ws, Trim(txtNumeroFabricacion.Value), Trim(txtBloqueActual.Value))
    
    If filaEncontradafinal = 0 Then
        MsgBox "No se encontró el bloque especificado.", vbCritical
        Exit Sub
    End If
    
    ' 3. INYECCIÓN EN COLUMNA X NATIVA
    With ws.Cells(filaEncontradafinal, 24)
        .Value = metros
        .Font.Color = RGB(0, 0, 0)
        .Font.Bold = True ' Formato destacado nativo
    End With
    
    ' 4. RECALCULO DEL ECO-SISTEMA COMPLETO DE DESPERDICIOS
    Dim ultimaFilaTotal As Long
    ultimaFilaTotal = ws.Cells(ws.Rows.count, 1).End(xlUp).Row
    
    Call CalcularDeltasOptimizado(ws, ultimaFilaTotal)
    
    ' Forzamos la ejecución síncrona del nuevo motor unificado
    Call CalcularEcosistemaDesperdicios(ws, ultimaFilaTotal)
    Call ConvertirEnTablasExcel
    
    ' Ajuste lateral de visualización automática
    Call HacerScrollYSeleccionarParadas(ws, filaEncontradafinal)
    
    MsgBox "Parada registrada (5m) y ecosistema de desperdicios recalculado.", vbInformation
    
    ' 5. CONTROL DE FLUJO INTERACTIVO
    If MsgBox("¿Desea registrar otra Parada?", vbYesNo + vbQuestion) = vbYes Then
        LimpiarFormularioParadas
    Else
        Unload Me
    End If
End Sub

' ==============================================================================
' FUNCIONES AUXILIARES
' ==============================================================================

Private Sub HacerScrollYSeleccionarParadas(ws As Worksheet, fila As Long)
    ' Protección básica
    If fila < 5 Then Exit Sub
    
    ' 1. Preparar el terreno
    ws.Activate
    Application.ScreenUpdating = True ' Forzamos que la pantalla se "despierte"
    
    ' 2. LA CLAVE: Imitar a "EnfocarUltimoDiaProduccion"
    ' Hacemos el Goto a la COLUMNA 1 (A). Esto es lo que sabemos que funciona.
    ' Esto garantiza que la FILA correcta suba hasta arriba.
    Application.GoTo Reference:=ws.Cells(fila, 1), Scroll:=True
    
    ' 3. AJUSTE LATERAL
    ' Ahora que la fila ya está arriba, movemos la cámara a la derecha
    ' para ver la columna de desperdicios (Columna 20/T aprox).
    ActiveWindow.ScrollColumn = 20
    
    ' 4. SELECCIÓN TIPO ESCÁNER
    ws.Rows(fila).Select
    
    ' 5. FOCO EN LA CELDA X
    ws.Cells(fila, 24).Activate
    
End Sub


Private Sub btnLimpiarParadas_Click()
    LimpiarFormularioParadas
End Sub

Private Sub LimpiarFormularioParadas()
    txtNumeroFabricacion.Value = ""
    txtBloqueActual.Value = ""
    
    
    txtNumeroFabricacion.SetFocus
End Sub

Private Sub btnCancelarParadas_Click()
    If MsgBox("¿Está seguro de que desea cancelar? Se perderán los datos no guardados.", vbYesNo + vbQuestion) = vbYes Then
        Unload Me
    End If
End Sub


Private Function ValidarFormularioParada() As Boolean
    ' ==============================================================================
    ' VALIDA QUE TODOS LOS CAMPOS DE LA PARADA ESTÉN CORRECTOS
    ' ==============================================================================
    
    Dim mensajeError As String
    Dim ctrlFoco As Control ' Variable para recordar dónde poner el foco
    Set ctrlFoco = Nothing
    
    ' 1. Validar Nº Fabricación
    If Trim(txtNumeroFabricacion.Value) = "" Then
        mensajeError = mensajeError & "• Debe introducir Nº Fabricación." & vbNewLine
        ' Si es el primer error, guardamos este control para el foco
        If ctrlFoco Is Nothing Then Set ctrlFoco = txtNumeroFabricacion
    End If
    
    ' 2. Validar Bloque
    If Trim(txtBloqueActual.Value) = "" Then
        mensajeError = mensajeError & "• Debe introducir el Nº de Bloque." & vbNewLine
        If ctrlFoco Is Nothing Then Set ctrlFoco = txtBloqueActual
    End If
    

    ' 4. Evaluación Final
    If mensajeError <> "" Then
        ' Mostrar todos los errores juntos
        MsgBox "Por favor, revise los siguientes datos:" & vbNewLine & vbNewLine & mensajeError, vbExclamation, "Datos Incompletos"
        
        ' Poner el foco en el primer control que falló
        If Not ctrlFoco Is Nothing Then ctrlFoco.SetFocus
        
        ValidarFormularioParada = False
    Else
        ValidarFormularioParada = True
    End If
    
End Function


' ==============================================================================
' LOGICA DE ARQUITECTURA: SUB-MOTOR DE BÚSQUEDA DE INDICES EN RAM (NUEVO)
' Consólida las dos lógicas repetidas en una única función matemática blindada
' ==============================================================================
Private Function BuscarFilaBloque(ws As Worksheet, inputFab As String, inputBloque As String) As Long
    Dim ultimaFila As Long
    ultimaFila = ws.Cells(ws.Rows.count, 2).End(xlUp).Row ' Col B (NºFab)
    If ultimaFila < 5 Then
        BuscarFilaBloque = 0
        Exit Function
    End If
    
    Dim datosBusqueda As Variant
    datosBusqueda = ws.Range("B5:D" & ultimaFila).Value ' B=1 (NºFab), C=2 (Bloques), D=3 (Bloque)
    
    Dim i As Long, j As Long
    Dim numBloques As Integer
    Dim limite As Long
    
    For i = 1 To UBound(datosBusqueda)
        ' BLINDAJE DE CADENAS CONTRA NULLS SINTÁCTICOS
        If Trim(CStr(datosBusqueda(i, 1) & "")) = inputFab Then
            
            ' Freno si el total de bloques es ilegible o vacío
            If Trim(CStr(datosBusqueda(i, 2) & "")) = "" Or Not IsNumeric(datosBusqueda(i, 2)) Then GoTo Siguiente
            numBloques = Application.WorksheetFunction.RoundUp(CDbl(datosBusqueda(i, 2)), 0)
            
            If numBloques <= 1 Then
                ' Caso Bloque Estructural Único
                BuscarFilaBloque = i + 4
                Exit Function
            Else
                ' Caso Multi-Bloque Compuesto
                limite = i + numBloques - 1
                If limite > UBound(datosBusqueda) Then limite = UBound(datosBusqueda)
                
                For j = i To limite
                    ' Comparación ciega de texto blindado para evitar Error 13
                    If Trim(CStr(datosBusqueda(j, 3) & "")) = inputBloque Then
                        BuscarFilaBloque = j + 4
                        Exit Function
                    End If
                Next j
                
                If BuscarFilaBloque <> 0 Then Exit Function
            End If
        End If
Siguiente:
    Next i
    
    ' Si el barrido finaliza sin coincidencias, el apuntador retorna 0 de forma segura
    BuscarFilaBloque = 0
End Function
