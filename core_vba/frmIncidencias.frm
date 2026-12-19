' ==============================================================================
' frmIncidencias.frm — Formulario de Registro Dual de Incidencias (Prod / Corte)
' Capa Silver -> Gold | Motor Map-Reduce para bloques cortados en varios días
' ==============================================================================

Private Sub UserForm_Activate()

    MsgBox "SI SE HA AÑADIDO UN BLOQUE ADICIONAL DURANTE LA PRODUCCION, MODIFICAR EL ARCHIVO AGENDA.xls ANTES DE INTRODUCIR LAS INCIDENCIAS. SI SE HA PRODUCIDO ALGUNA PARADA FORZADA ESPERAR A QUE SE TERMINE LA PRODUCCION, MODIFICAR AGENDA (SI SE HA AÑADIDO ALGUN BLOQUE), Y DESPUES INTRODUCIR LAS INCIDENCIAS." & vbNewLine & "ESTO EVITA PROBLEMAS DE DESLIZAMIENTO.", vbExclamation, "IMPORTANTE"
    
    ' Configuración visual de la Lista de Incidencias
    With lstIncidencias
        .ColumnCount = 3
        .ColumnWidths = "30 pt;60 pt;40 pt" '
         'Columna 0: Tipo
         'Columna 1: Lado
         'Columna 2: Longitud
    End With
    
    'Iniciamos los comboBox
    InicializarComboBox
    
    txtNumeroFabricacion.SetFocus
End Sub

Private Sub btnAñadir_Click()
    ' ==========================================================================
    ' AGREGA LA INCIDENCIA A LA LISTA CONVERTIDA A NÚMERO (1-8) Y APLICA REGLAS
    ' ==========================================================================
    
    ' 1. Validar que se haya seleccionado un tipo
    If cmbTipoGrieta.Value = "" Then
        MsgBox "Por favor, selecciona un Tipo de incidencia.", vbExclamation
        cmbTipoGrieta.SetFocus
        Exit Sub
    End If
    
    Dim nombreTipo As String
    Dim idTipo As String
    Dim ladoFinal As String
    Dim longitudFinal As Double
    
    nombreTipo = cmbTipoGrieta.Value
    
    ' 2. MAPEO DE NOMBRE -> NÚMERO Y APLICACIÓN DE REGLAS (EXCEPCIONES)
    Select Case nombreTipo
        
        Case "CHIMENEAS" ' Tipo 1
            idTipo = "1"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case "COLD FLOW" ' Tipo 2
            idTipo = "2"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case "COLOR" ' Tipo 3
            idTipo = "3"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case "EXPLOSION" ' Tipo 4
            idTipo = "4"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case "CRECIMIENTO" ' Tipo 5
            idTipo = "5"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case "BOLSILLO" ' Tipo 6
            idTipo = "6"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case "RS" ' Tipo 7
            idTipo = "7"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case "WEAK FOAM" ' Tipo 8
            idTipo = "8"
            If Not EsLadoValido() Then Exit Sub
            If Not EsLongitudValida() Then Exit Sub
            ladoFinal = cmbLadoGrieta.Value
            longitudFinal = CDbl(txtLongitudGrieta.Value)
            
        Case Else
            MsgBox "Error: Tipo de grieta no reconocido.", vbCritical
            Exit Sub
    End Select
    
    ' 3. AÑADIR A LISTBOX (GUARDAMOS EL NÚMERO, NO EL NOMBRE)
    With lstIncidencias
        .AddItem
        .List(.ListCount - 1, 0) = idTipo       ' Columna 1: El número (ej: "7")
        .List(.ListCount - 1, 1) = ladoFinal    ' Columna 2: El lado (o "NO")
        .List(.ListCount - 1, 2) = longitudFinal ' Columna 3: La longitud
    End With
    
    ' Una vez hay datos en la lista, prohibimos cambiar el destino
    If lstIncidencias.ListCount > 0 Then
        txtNumeroFabricacion.Enabled = False
        txtNumeroFabricacion.BackColor = RGB(220, 220, 220) ' Gris visual
        
        txtBloqueActual.Enabled = False
        txtBloqueActual.BackColor = RGB(220, 220, 220) ' Gris visual
    End If
    
    
    ' 4. LIMPIEZA VISUAL
    ' Limpiamos los controles para la siguiente entrada
    cmbTipoGrieta.Value = ""
    cmbLadoGrieta.Value = ""
    txtLongitudGrieta.Value = ""
    
    ' Restauramos controles por si estaban deshabilitados
    cmbLadoGrieta.Enabled = True
    txtLongitudGrieta.Enabled = True
    
    cmbTipoGrieta.SetFocus

End Sub

Private Sub btnBorrar_Click()
    ' Verifica si hay algo seleccionado en la lista
    If lstIncidencias.ListIndex = -1 Then
        MsgBox "Selecciona una incidencia de la lista para borrarla.", vbExclamation
        Exit Sub
    End If
    
    ' Borra la línea seleccionada
    lstIncidencias.RemoveItem lstIncidencias.ListIndex
    
    ' --- NUEVO: SI LA LISTA QUEDA VACÍA, LIBERAR CABECERA ---
    If lstIncidencias.ListCount = 0 Then
        txtNumeroFabricacion.Enabled = True
        txtNumeroFabricacion.BackColor = vbWhite
        
        txtBloqueActual.Enabled = True
        txtBloqueActual.BackColor = vbWhite
    End If
    
End Sub


' ==============================================================================
' FUNCIONES AUXILIARES DE VALIDACIÓN (Para no repetir código)
' ==============================================================================

Private Function EsLadoValido() As Boolean
    If cmbLadoGrieta.Value = "" Then
        MsgBox "Para este tipo de incidencia debes seleccionar un LADO.", vbExclamation
        cmbLadoGrieta.SetFocus
        EsLadoValido = False
    Else
        EsLadoValido = True
    End If
End Function


Private Function EsLongitudValida() As Boolean
    If txtLongitudGrieta.Value = "" Or Not IsNumeric(txtLongitudGrieta.Value) Then
        MsgBox "Para este tipo de incidencia debes introducir una LONGITUD numérica válida.", vbExclamation
        txtLongitudGrieta.SetFocus
        EsLongitudValida = False
    Else
        EsLongitudValida = True
    End If
End Function


Private Sub InicializarComboBox()


'Inicializar ComboBox de TipoGrietas
cmbTipoGrieta.Clear
cmbTipoGrieta.AddItem "RS"
cmbTipoGrieta.AddItem "EXPLOSION"
cmbTipoGrieta.AddItem "CRECIMIENTO"
cmbTipoGrieta.AddItem "BOLSILLO"
cmbTipoGrieta.AddItem "COLOR"
cmbTipoGrieta.AddItem "CHIMENEAS"
cmbTipoGrieta.AddItem "COLD FLOW"
cmbTipoGrieta.AddItem "WEAK FOAM"
cmbTipoGrieta.Value = "" 'Valor por defecto

'Inicializar ComboBox de LadoGrietas
cmbLadoGrieta.Clear
cmbLadoGrieta.AddItem "IZQUIERDA"
cmbLadoGrieta.AddItem "DERECHA"
cmbLadoGrieta.AddItem "AMBOS"
cmbLadoGrieta.AddItem "NO LOC."
cmbLadoGrieta.Value = "" 'Valor por defecto



End Sub


' ==============================================================================
' EVENTOS DE BOTONES (AHORA SON SIMPLES LLAMADAS)
' ==============================================================================
Private Sub btnGuardar_Click()
    ' Modo Normal (Producción): False
    Call ProcesarGuardado(False)
End Sub

Private Sub btnLineaCorteA_Click()
    ' Modo LineaA (Corrección/Corte): True
    Call ProcesarGuardado(True)
End Sub

' ==============================================================================
' Recordar que si queremos modificar una incidencia que hemos añadido por error en un sitio donde no iba nada, debemos escribir Nºfab, y Bloque, y dejar lo demas vacío.
' Y pulsar el botón de LineaA directamente sin darle al botón de Añadir.
' ==============================================================================

' ==============================================================================
' LÓGICA DE NEGOCIO Y GUARDADO
' ==============================================================================

' ==============================================================================
' LÓGICA DE NEGOCIO Y GUARDADO (MOTOR DE INYECCIÓN V2.0)
' OPTIMIZACIÓN: I/O Blasting Reducido y Blindaje de MapReduce
' ==============================================================================
Private Sub ProcesarGuardado(esModoLineaCorteA As Boolean)
    
    ' 1. VALIDACIÓN Y FRENO
    If Not ValidarFormulario Then Exit Sub
    
    If lstIncidencias.ListCount = 0 Then
        If cmbTipoGrieta.Value <> "" Then
            MsgBox "Atención: Has seleccionado una incidencia ('" & cmbTipoGrieta.Value & "') " & _
                   "pero NO has pulsado el botón Añadir (+)." & vbNewLine & vbNewLine & _
                   "• Si quieres GUARDAR esa incidencia, pulsa el botón (+)." & vbNewLine & _
                   "• Si quieres BORRAR el bloque, borra el campo Tipo.", vbExclamation
            Exit Sub
        End If
    End If
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("PROD")
    
    ' =========================================================
    ' PASO 1: CONSTRUIR STRINGS DESDE LA LISTA
    ' =========================================================
    Dim strGrietas As String, strTipos As String
    Dim strLados As String, strLongitudes As String
    Dim i As Integer

    If lstIncidencias.ListCount = 0 Then
        strGrietas = "NO"
        strTipos = "NO"
        strLados = "NO"
        strLongitudes = "0"
    Else
        strGrietas = "SI"
        strTipos = lstIncidencias.List(0, 0)
        strLados = lstIncidencias.List(0, 1)
        strLongitudes = Replace(CStr(lstIncidencias.List(0, 2)), ",", ".") ' Normalizamos el primer elemento
        
        If lstIncidencias.ListCount > 1 Then
            For i = 1 To lstIncidencias.ListCount - 1
                strTipos = strTipos & " / " & lstIncidencias.List(i, 0)
                strLados = strLados & " / " & lstIncidencias.List(i, 1)
                strLongitudes = strLongitudes & " / " & Replace(CStr(lstIncidencias.List(i, 2)), ",", ".")
            Next i
        End If
    End If
    
    ' =========================================================
    ' PASO 2: OBTENER DNI (IDENTIFICADORES)
    ' =========================================================
    Dim numeroFabricacion As String
    Dim bloque As String ' Lo tratamos como string para evitar colapsos numéricos
    
    numeroFabricacion = Trim(txtNumeroFabricacion.Value)
    bloque = Trim(txtBloqueActual.Value)
    
    ' =========================================================
    ' PASO 3: BÚSQUEDA OPTIMIZADA EN RAM
    ' =========================================================
    Dim ultimaFila As Long
    ultimaFila = ws.Cells(ws.Rows.count, 2).End(xlUp).Row
    
    If ultimaFila < 5 Then
        MsgBox "No hay datos en la tabla para buscar.", vbExclamation
        Exit Sub
    End If
    
    Dim datosBusqueda As Variant
    datosBusqueda = ws.Range("B5:D" & ultimaFila).Value
    
    Dim filaEncontradafinal As Long: filaEncontradafinal = 0
    Dim bloqueEncontrado As Boolean: bloqueEncontrado = False
    Dim j As Long
    Dim cellNumeroFab As String
    Dim numBloquesEntero As Integer
    
    For i = 1 To UBound(datosBusqueda)
        cellNumeroFab = Trim(CStr(datosBusqueda(i, 1) & ""))
        
        If cellNumeroFab = numeroFabricacion Then
            ' Blindaje de celda de número de bloques
            If Trim(CStr(datosBusqueda(i, 2) & "")) = "" Or Not IsNumeric(datosBusqueda(i, 2)) Then
                 MsgBox "El Nº de Bloques está vacío o es inválido en la fila " & (i + 4), vbExclamation
                 Exit Sub
            End If
            
            numBloquesEntero = Application.WorksheetFunction.RoundUp(CDbl(datosBusqueda(i, 2)), 0)
            
            If numBloquesEntero <= 1 Then
                filaEncontradafinal = i + 4
                bloqueEncontrado = True
                Exit For
            Else
                Dim limiteSubgrupo As Long
                limiteSubgrupo = i + numBloquesEntero - 1
                If limiteSubgrupo > UBound(datosBusqueda) Then limiteSubgrupo = UBound(datosBusqueda)
                
                For j = i To limiteSubgrupo
                    ' Buscamos la coincidencia exacta de bloque (como texto blindado)
                    If Trim(CStr(datosBusqueda(j, 3) & "")) = bloque Then
                        filaEncontradafinal = j + 4
                        bloqueEncontrado = True
                        Exit For
                    End If
                Next j
                
                If Not bloqueEncontrado Then
                    MsgBox "No se encontró el bloque " & bloque & " para este NºFab.", vbExclamation
                    Exit Sub
                End If
                Exit For
            End If
        End If
    Next i
    
    If filaEncontradafinal = 0 Then
        MsgBox "No se encontró el NºFab. " & numeroFabricacion & " con Bloque " & bloque & ".", vbExclamation
        Exit Sub
    End If
    
    ' =========================================================
    ' PASO 4: MÁQUINA DE ESTADOS LÓGICA Y COLOR
    ' =========================================================
    Dim valorActualGrietas As String
    valorActualGrietas = Trim(UCase(CStr(ws.Cells(filaEncontradafinal, 13).Value & "")))
    
    Dim estaLibre As Boolean
    estaLibre = (valorActualGrietas = "" Or valorActualGrietas = "NO")
    
    Dim colorTexto As Long
    Dim mensajeUsuario As String
    Dim colorActual As Long
    Dim respuesta As VbMsgBoxResult
    
    If Not esModoLineaCorteA Then
        ' --- MODO PRODUCCIÓN (FALSO) ---
        If estaLibre Then
            colorTexto = RGB(0, 0, 0)
            mensajeUsuario = "Incidencia de Producción registrada correctamente."
        Else
            Call HacerScrollYSeleccionar(ws, filaEncontradafinal)
            MsgBox "Ya existe una incidencia registrada aquí (" & valorActualGrietas & ")." & vbNewLine & _
                   "Si desea corregirla o añadir datos de corte, use el botón LINEA_CORTE_A.", vbExclamation
            Exit Sub
        End If
    Else
        ' --- MODO CORTE (LINEA_CORTE_A - TRUE) ---
        If estaLibre Then
            colorTexto = RGB(68, 134, 252) ' Azul
            mensajeUsuario = "Incidencia NO contemplada durante producción (LineaA)."
        Else
            colorActual = ws.Cells(filaEncontradafinal, 14).Font.Color
            
            If colorActual = RGB(0, 0, 0) Then
               colorTexto = RGB(255, 0, 0) ' Rojo
               mensajeUsuario = "Incidencia de Producción SOBRESCRITA (LineaA)."
            Else
               Call HacerScrollYSeleccionar(ws, filaEncontradafinal)
               
               respuesta = MsgBox("Ya existe una incidencia de CORTE registrada aquí: [" & CStr(ws.Cells(filaEncontradafinal, 14).Value) & "]." & vbNewLine & vbNewLine & _
                                  "¿El bloque se ha cortado en varios días ?" & vbNewLine & vbNewLine & _
                                  "- Pulsa SÍ para Añadir (Se sumarán)." & vbNewLine & _
                                  "- Pulsa NO para Sobrescribir (Se borrará lo viejo).", _
                                  vbYesNoCancel + vbQuestion, "Confirmar acción de Corte")
              
              If respuesta = vbYes Then
                  
                  ' --- ALGORITMO MAP-REDUCE EN VBA (BLINDADO) ---
                  Dim dictMerge As Object
                  Set dictMerge = CreateObject("Scripting.Dictionary")
                  
                  Dim arrExTipos() As String, arrExLados() As String, arrExLongs() As String
                  Dim exTipo As String, exLado As String, exLong As Double
                  Dim mergeKey As String
                  Dim kIdx As Integer
                  
                  ' 1. Desempaquetado de celda
                  arrExTipos = Split(Trim(CStr(ws.Cells(filaEncontradafinal, 14).Value & "")), "/")
                  arrExLados = Split(Trim(CStr(ws.Cells(filaEncontradafinal, 15).Value & "")), "/")
                  arrExLongs = Split(Trim(CStr(ws.Cells(filaEncontradafinal, 16).Value & "")), "/")
                  
                  For kIdx = LBound(arrExTipos) To UBound(arrExTipos)
                      exTipo = Trim(arrExTipos(kIdx))
                      exLado = ""
                      If kIdx <= UBound(arrExLados) Then exLado = Trim(arrExLados(kIdx))
                      
                      exLong = 0
                      If kIdx <= UBound(arrExLongs) Then exLong = SafeDbl(Trim(arrExLongs(kIdx)))
                      
                      mergeKey = exTipo & "|" & exLado
                      
                      If dictMerge.Exists(mergeKey) Then
                          dictMerge(mergeKey) = dictMerge(mergeKey) + exLong
                      Else
                          dictMerge.Add mergeKey, exLong
                      End If
                  Next kIdx
                  
                  ' 2. Integración de la Pila (Listbox)
                  Dim newTipo As String, newLado As String, newLong As Double
                  For kIdx = 0 To lstIncidencias.ListCount - 1
                      newTipo = Trim(lstIncidencias.List(kIdx, 0))
                      newLado = Trim(lstIncidencias.List(kIdx, 1))
                      newLong = SafeDbl(lstIncidencias.List(kIdx, 2))
                      
                      mergeKey = newTipo & "|" & newLado
                      
                      If dictMerge.Exists(mergeKey) Then
                          dictMerge(mergeKey) = dictMerge(mergeKey) + newLong
                      Else
                          dictMerge.Add mergeKey, newLong
                      End If
                  Next kIdx
                  
                  ' 3. Reensamblaje
                  strTipos = ""
                  strLados = ""
                  strLongitudes = ""
                  
                  Dim keyVar As Variant
                  Dim isFirstItem As Boolean: isFirstItem = True
                  
                  For Each keyVar In dictMerge.keys
                      Dim parts() As String
                      parts = Split(keyVar, "|")
                      
                      If isFirstItem Then
                          strTipos = parts(0)
                          strLados = parts(1)
                          strLongitudes = Replace(CStr(dictMerge(keyVar)), ",", ".")
                          isFirstItem = False
                      Else
                          strTipos = strTipos & " / " & parts(0)
                          strLados = strLados & " / " & parts(1)
                          strLongitudes = strLongitudes & " / " & Replace(CStr(dictMerge(keyVar)), ",", ".")
                      End If
                  Next keyVar
                  
                  strGrietas = "SI"
                  colorTexto = colorActual
                  mensajeUsuario = "Incidencia añadida a la anterior (Corte en varios días)."
                  
              ElseIf respuesta = vbNo Then
                    colorTexto = colorActual
                    mensajeUsuario = "Incidencia previa de corte o modificación SOBRESCRITA."
              Else
                    Exit Sub
              End If
           End If
        End If
    End If
    
    ' =========================================================
    ' PASO 5: VOLCADO SÍNCRONO A EXCEL (I/O Reducido)
    ' =========================================================
    Application.ScreenUpdating = False
    
    ' Creamos un vector de 4 dimensiones y lo inyectamos en M:P
    Dim vectorInyeccion(1 To 1, 1 To 4) As Variant
    vectorInyeccion(1, 1) = strGrietas
    vectorInyeccion(1, 2) = strTipos
    vectorInyeccion(1, 3) = strLados
    vectorInyeccion(1, 4) = strLongitudes
    
    With ws.Range("M" & filaEncontradafinal & ":P" & filaEncontradafinal)
        .Value = vectorInyeccion
        .Font.Color = colorTexto
        .Font.Bold = True
    End With
    
    Application.ScreenUpdating = True
    
    ' =========================================================
    ' PASO 6: FINALIZACIÓN Y RESET
    ' =========================================================
    Call ConvertirEnTablasExcel
    Call HacerScrollYSeleccionar(ws, filaEncontradafinal)
    
    MsgBox mensajeUsuario, vbInformation
    
    If MsgBox("¿Desea registrar otra Incidencia?", vbYesNo + vbQuestion) = vbYes Then
        LimpiarFormulario
    Else
        Unload Me
    End If
End Sub

' ==============================================================================
' FUNCIÓN DE SEGURIDAD (Incluir en el mismo módulo del UserForm)
' ==============================================================================
Private Function SafeDbl(v As Variant) As Double
    If IsNumeric(v) And Not IsEmpty(v) And Trim(CStr(v & "")) <> "" Then
        SafeDbl = val(Replace(CStr(v), ",", "."))
    Else
        SafeDbl = 0
    End If
End Function

' ==============================================================================
' FUNCIONES AUXILIARES
' ==============================================================================

Private Sub HacerScrollYSeleccionar(ws As Worksheet, fila As Long)
    ' Rutina para enfocar la fila
    ws.Activate
    Application.GoTo Reference:=ws.Range("A" & fila & ":P" & fila), Scroll:=True
    ws.Range("A" & fila & ":P" & fila).Select
End Sub


Private Function ValidarFormulario() As Boolean
    ' Esta función AHORA solo valida la cabecera (ID del bloque)
    ' No valida las grietas, porque la lista puede estar vacía (caso "Borrar/Limpiar")
    
    Dim mensajeError As String
    
    If txtNumeroFabricacion = "" Then
        mensajeError = mensajeError & "• Debe introducir Nº Fabricacion." & vbNewLine
    End If
    
    If txtBloqueActual = "" Then
        mensajeError = mensajeError & "• Debe introducir el Nº de Bloque." & vbNewLine
    End If
    
    ' YA NO comprobamos cmbTipoGrieta aquí.
    ' Esa comprobación vive solo en el botón "btnAgregar".

    If mensajeError <> "" Then
        MsgBox "Por favor, corrija los siguientes errores:" & vbNewLine & mensajeError, vbExclamation
        ValidarFormulario = False
        txtNumeroFabricacion.SetFocus
    Else
        ValidarFormulario = True
    End If
End Function

Private Sub btnLimpiar_Click()
    LimpiarFormulario
End Sub

Private Sub LimpiarFormulario()
    txtNumeroFabricacion.Value = ""
    txtBloqueActual.Value = ""
    cmbTipoGrieta.Value = ""
    cmbLadoGrieta.Value = ""
    txtLongitudGrieta.Value = ""
    
    'Limpiar la lista de incidencias acumuladas
    lstIncidencias.Clear
    
    
    ' --DESBLOQUEAR CABECERA ---
    txtNumeroFabricacion.Enabled = True
    txtNumeroFabricacion.BackColor = vbWhite ' Blanco normal
    
    txtBloqueActual.Enabled = True
    txtBloqueActual.BackColor = vbWhite
    
    'Reestablecemos el estado de los controles
    cmbTipoGrieta.Enabled = True
    cmbLadoGrieta.Enabled = True
    txtLongitudGrieta.Enabled = True
    
    txtNumeroFabricacion.SetFocus
End Sub

Private Sub btnCancelar_Click()
    If MsgBox("¿Está seguro de que desea cancelar? Se perderán los datos no guardados.", vbYesNo + vbQuestion) = vbYes Then
        Unload Me
    End If
End Sub


