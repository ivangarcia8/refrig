VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRefrigSpecs 
   Caption         =   "Refrigeration Form"
   ClientHeight    =   12825
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19575
   OleObjectBlob   =   "frmRefrigSpecs.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmRefrigSpecs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Variables locales para el manejo de los compartimentos
Private cond As tUnit
Private evap As tUnit
Private unitSets() As tRefrigSet
Private unitSetCount As Long
Private accessoriesList As Collection
Private historyRows() As Long ' Mapeo entre el ComboBox y la fila real de Excel
Private m_DisableEvents As Boolean ' <--- NUEVA VARIABLE: Evita bucles infinitos en eventos


Private Sub btnImportarIA_Click()
    Dim http As Object, response As String, url As String, i As Long, userWindows As String
    Dim baseURL As String
    
    userWindows = UCase(Environ("USERNAME"))
    baseURL = GetConfig("WEBHOOK_URL", "https://hook.eu2.make.com/wqutrxgio679lgyu8e9e4huv8yylbx3j")
    url = baseURL & "?user=" & userWindows & "&t=" & Format(Now, "hhmmss")
    
    Set http = CreateObject("MSXML2.XMLHTTP")
    On Error GoTo ErrorHandler
    With http
        .Open "GET", url, False
        .setRequestHeader "Cache-Control", "no-cache"
        .Send
        response = .responseText
    End With

    response = Replace(response, vbCrLf, "")
    response = Replace(response, vbLf, "")
    
    Dim equipos() As String
    equipos = Split(response, """nombre"":")
    Dim importados As Long: importados = 0
    
    For i = 1 To UBound(equipos)
        Dim bloque As String: bloque = """nombre"":" & equipos(i)
        Dim nom As String, refType As String, temp As String, btu As String, hp As String
        Dim mCond As String, qCond As String, mcaCond As String
        Dim mEvap As String, qEvap As String, mcaEvap As String, voltsEvap As String ' <--- NUEVA VARIABLE PARA VOLTAJE
        Dim accList As String
        
        nom = ExtraerValorJSON(bloque, "nombre")
        refType = ExtraerValorJSON(bloque, "refrig_type")
        temp = ExtraerValorJSON(bloque, "holding_temp")
        btu = ExtraerValorJSON(bloque, "btuh")
        hp = ExtraerValorJSON(bloque, "hp")
        
        mCond = ExtraerValorJSON(bloque, "cond_mod")
        qCond = ExtraerValorJSON(bloque, "cond_qty")
        mcaCond = ExtraerValorJSON(bloque, "cond_mca")
        
        mEvap = ExtraerValorJSON(bloque, "evap_mod")
        qEvap = ExtraerValorJSON(bloque, "evap_qty")
        mcaEvap = ExtraerValorJSON(bloque, "evap_mca")
        voltsEvap = ExtraerValorJSON(bloque, "evap_volts") ' <--- EXTRAEMOS EL VOLTAJE
        
        accList = ExtraerListaAccesorios(bloque)
        
        If mCond <> "" Or mEvap <> "" Then
            ' Actualizamos la llamada para incluir el nuevo campo voltsEvap
            Call ActualizarTablaDesdeIA(nom, refType, temp, btu, hp, mCond, qCond, mcaCond, mEvap, qEvap, mcaEvap, voltsEvap, accList)
            importados = importados + 1
        End If
    Next i

    If importados > 0 Then MsgBox "¡Se han importado " & importados & " sistemas a la tabla!", vbInformation
    Set http = Nothing
    Exit Sub
ErrorHandler:
    MsgBox "Error en conexión con IA: " & Err.Description
End Sub
Private Sub cboCondType_Change()
    ' Muestra el ComboBox de Cutout solo si el tipo de unidad es SELF CONTAINED
    If InStr(1, UCase(cboCondType.Text), "SELF CONTAINED") > 0 Then
        cboCutout.Visible = True
        lblCutout.Visible = True
    Else
        cboCutout.Visible = False
        lblCutout.Visible = False
        cboCutout.Value = "-"
    End If
End Sub

'=========================================================
' BOTÓN DE CONFIGURACIÓN GLOBAL (Panel de Control)
'=========================================================
Private Sub cmdConfig_Click()
    ' 1. Ocultamos el formulario principal para limpiar la pantalla
    Me.Hide
    
    ' 2. Abre el panel de configuración de forma Modal de manera segura
    frmConfig.show vbModal
    
    ' 3. CORRECCIÓN VITAL: Recargamos todo de Excel AQUÍ, justo después de cerrar
    ' el panel de configuración y ANTES de volver a mostrar la pantalla principal.
    On Error Resume Next
    CargarConfiguracionInicial
    LoadCondenserData
    LoadEvaporatorData
    LoadAccessoryData
    On Error GoTo 0
    
    ' 4. Ahora sí, volvemos a mostrar el formulario principal completamente actualizado
    Me.show vbModal
End Sub


'=========================================================
' 1. INICIALIZACIÓN
'=========================================================
Private Sub UserForm_Initialize()
    unitSetCount = 0
    ReDim unitSets(1 To 1)
    Set accessoriesList = New Collection

    ' Forzar visualización correcta del ListBox de accesorios
    With lstAccessories
        .ColumnCount = 1
        .ColumnWidths = ""
        .ColumnHeads = False
    End With

    ' Cargar combos básicos estáticos
    CargarConfiguracionInicial
    
    ' Forzamos la carga de Excel
    OpenDB
    LoadCondenserData
    LoadEvaporatorData
    LoadAccessoryData
    
    ' Iniciar el WebBrowser en blanco
   ' On Error Resume Next
   ' webPreview.Navigate "about:blank"
   ' On Error GoTo 0
    
    ' Cargar historial filtrado por Dibujo y autoseleccionar
    LoadHistoryList
End Sub

Private Sub CargarConfiguracionInicial()
    Dim ws As Object, c As Long, r As Long, lastRow As Long
    Dim colName As String, cellVal As String

    ' Valores por defecto de items
    txtCondItem.Text = "1": txtCondQty.Text = "1"
    txtEvapItem.Text = "2": txtEvapQty.Text = "1"

    ' Estado por defecto del Cutout
    cboCutout.Visible = False
    lblCutout.Visible = False

    ' Limpiar todos los menús antes de cargar
    cboSystem.Clear: cboCondType.Clear: cboCoolingMethod.Clear
    cboLocation.Clear: cboTemperature.Clear: cboCondRefrig.Clear
    txtEvapVPH.Clear: cboCutout.Clear
    cboCondManuf.Clear: cboEvapManuf.Clear ' <-- AHORA USAMOS LOS COMBOBOXES

    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("MENUS"): On Error GoTo 0
    
    If Not ws Is Nothing Then
        lastRow = ws.UsedRange.Rows.Count
        If lastRow >= 2 Then
            ' Escanear las columnas dinámicamente y llenar las listas
            For c = 1 To ws.UsedRange.Columns.Count
                colName = UCase(Trim(CStr(ws.Cells(1, c).Value)))
                If colName <> "" Then
                    For r = 2 To lastRow
                        cellVal = Trim(CStr(ws.Cells(r, c).Value))
                        If cellVal <> "" Then
                            ' === MAPEO EXACTO DE TUS 8 COLUMNAS ===
                            Select Case colName
                                Case "REFRIG": cboCondRefrig.AddItem cellVal
                                Case "COND_MANUFACTURE": cboCondManuf.AddItem cellVal
                                Case "EVAP_MANUFACTURE": cboEvapManuf.AddItem cellVal
                                Case "VOLTS": txtEvapVPH.AddItem cellVal
                                Case "SYSTEM": cboSystem.AddItem cellVal
                                Case "COND_TYPE": cboCondType.AddItem cellVal
                                Case "TEMP": cboTemperature.AddItem cellVal
                                Case "COOLING": cboCoolingMethod.AddItem cellVal
                            End Select
                        End If
                    Next r
                End If
            Next c
        End If
    Else
        MsgBox "No se encontró la hoja 'MENUS'. Verifique su Base de Datos.", vbExclamation
    End If

    ' --- VALORES DE RESPALDO (Para las opciones que no están en la hoja MENUS) ---
    If cboLocation.ListCount = 0 Then
        cboLocation.AddItem "OUTDOOR"
        cboLocation.AddItem "INDOOR"
    End If
    
    If cboCutout.ListCount = 0 Then
        cboCutout.AddItem "SMALL GAB"
        cboCutout.AddItem "MED GAB"
        cboCutout.AddItem "LARGE GAB"
    End If
    cboCutout.AddItem "-" ' Requerido por la lógica
    cboCutout.Value = "-"

    ' Autoseleccionar el primer elemento de cada lista
    If cboSystem.ListCount > 0 Then cboSystem.ListIndex = 0
    If cboCondType.ListCount > 0 Then cboCondType.ListIndex = 0
    If cboCoolingMethod.ListCount > 0 Then cboCoolingMethod.ListIndex = 0
    If cboLocation.ListCount > 0 Then cboLocation.ListIndex = 0
    If cboTemperature.ListCount > 0 Then cboTemperature.ListIndex = 0
    If cboCondRefrig.ListCount > 0 Then cboCondRefrig.ListIndex = 0
    If txtEvapVPH.ListCount > 0 Then txtEvapVPH.ListIndex = 0
    If cboCondManuf.ListCount > 0 Then cboCondManuf.ListIndex = 0
    If cboEvapManuf.ListCount > 0 Then cboEvapManuf.ListIndex = 0
End Sub
Private Function SafeTextLocal(ByVal v As String) As String
    If Trim(v) = "" Then SafeTextLocal = "-" Else SafeTextLocal = Trim(v)
End Function

'=========================================================
' CONVERSOR DECIMAL A FRACCIÓN (1.5 -> 1 1/2)
'=========================================================
Private Function FormatDecToFrac(ByVal val As String) As String
    Dim d As Double, whole As Long, frac As Double
    Dim num As Long, den As Long
    val = Replace(val, ",", ".") ' Compatibilidad internacional
    
    If Trim(val) = "" Or Trim(val) = "-" Then
        FormatDecToFrac = val
        Exit Function
    End If
    
    If IsNumeric(val) Then
        d = CDbl(val)
        whole = Int(d)
        frac = Abs(d - whole)
        
        If frac < 0.01 Then
            FormatDecToFrac = CStr(whole)
        Else
            num = Round(frac * 16) ' Aproximar a 1/16
            den = 16
            If num = 0 Then
                FormatDecToFrac = CStr(whole)
            ElseIf num = 16 Then
                FormatDecToFrac = CStr(whole + 1)
            Else
                ' Simplificar fracción
                Do While num Mod 2 = 0 And den Mod 2 = 0
                    num = num / 2: den = den / 2
                Loop
                If whole = 0 Then FormatDecToFrac = num & "/" & den Else FormatDecToFrac = whole & " " & num & "/" & den
            End If
        End If
    Else
        FormatDecToFrac = val ' Si ya es fracción (ej: "1 1/2"), lo respeta.
    End If
End Function

'=========================================================
' 2. CARGA DE DESPLEGABLES DESDE EXCEL
'=========================================================
'=========================================================
' 2. CARGA DE DESPLEGABLES DESDE EXCEL (Optimizado con Arrays en RAM)
'=========================================================
Public Sub LoadCondenserData()
    Dim ws As Object, lastRow As Long
    Dim dataArr As Variant, i As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("COND_UNITS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    cboCondModel.Clear
    If lastRow < 2 Then Exit Sub
    
    ' Copiar rango a la memoria RAM para hiper-velocidad
    dataArr = ws.Range("A2:A" & lastRow).Value
    
    If IsArray(dataArr) Then
        For i = 1 To UBound(dataArr, 1)
            If Trim(CStr(dataArr(i, 1))) <> "" Then cboCondModel.AddItem CStr(dataArr(i, 1))
        Next i
    Else
        If Trim(CStr(dataArr)) <> "" Then cboCondModel.AddItem CStr(dataArr)
    End If
    OrdenarComboBox cboCondModel
End Sub

Public Sub LoadEvaporatorData()
    Dim ws As Object, lastRow As Long
    Dim dataArr As Variant, i As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("EVAP_UNITS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    cboEvapModel.Clear
    If lastRow < 2 Then Exit Sub
    
    ' Copiar rango a la memoria RAM
    dataArr = ws.Range("A2:A" & lastRow).Value
    
    If IsArray(dataArr) Then
        For i = 1 To UBound(dataArr, 1)
            If Trim(CStr(dataArr(i, 1))) <> "" Then cboEvapModel.AddItem CStr(dataArr(i, 1))
        Next i
    Else
        If Trim(CStr(dataArr)) <> "" Then cboEvapModel.AddItem CStr(dataArr)
    End If
    OrdenarComboBox cboEvapModel ' Error corregido: Antes ordenaba cboCondModel aquí
End Sub

Public Sub LoadAccessoryData()
    Dim ws As Object, lastRow As Long
    Dim dataArr As Variant, i As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("ACCESSORIES"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    cboAccName.Clear
    If lastRow < 2 Then Exit Sub
    
    ' Copiar rango a la memoria RAM
    dataArr = ws.Range("A2:A" & lastRow).Value
    
    If IsArray(dataArr) Then
        For i = 1 To UBound(dataArr, 1)
            If Trim(CStr(dataArr(i, 1))) <> "" Then cboAccName.AddItem CStr(dataArr(i, 1))
        Next i
    Else
        If Trim(CStr(dataArr)) <> "" Then cboAccName.AddItem CStr(dataArr)
    End If
End Sub

'=========================================================
' 3. HISTORIAL (PROJECT_LOGS) - FILTRADO POR DIBUJO
'=========================================================
Public Sub LoadHistoryList()
    Dim ws As Object, r As Long, lastRow As Long, idx As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next
    Set ws = gWB.Worksheets("PROJECT_LOGS")
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    cboHistory.Clear
    ReDim historyRows(0 To lastRow)
    idx = 0
    
    For r = 2 To lastRow
        ' === FILTRO EXCLUSIVO POR NOMBRE DE DIBUJO ===
        If UCase(Trim(ws.Cells(r, 1).Value)) = UCase(Trim(ThisDrawing.Name)) Then
            If Trim(ws.Cells(r, 2).Value) <> "" Then
                cboHistory.AddItem ws.Cells(r, 2).Value ' Mostrar solo Timestamp
                historyRows(idx) = r
                idx = idx + 1
            End If
        End If
    Next r
    
    ' Autoseleccionar la versión más reciente si existe
    If cboHistory.ListCount > 0 Then
        cboHistory.ListIndex = cboHistory.ListCount - 1
    Else
        ' Si es un dibujo nuevo, arrancar en limpio
        unitSetCount = 0
        ReDim unitSets(1 To 1)
        UpdateVisualPreview
    End If
    On Error GoTo 0
End Sub

Private Sub cboHistory_Change()
    If cboHistory.ListIndex < 0 Then Exit Sub
    Dim ws As Object, r As Long, blob As String
    Set ws = gWB.Worksheets("PROJECT_LOGS")
    
    ' Obtener la fila real de Excel guardada en nuestro mapeo
    r = historyRows(cboHistory.ListIndex)
    blob = CStr(ws.Cells(r, 4).Value)
    ReconstructFromBlob blob
End Sub

Private Sub ReconstructFromBlob(ByVal blob As String)
    Dim setsData() As String, parts() As String, i As Long
    Dim compDelim As String, fieldDelim As String
    If Trim(blob) = "" Then Exit Sub
    
    ' Detección automática para evitar romper logs muy viejos (que usan |)
    If InStr(blob, "<#>") > 0 Then
        compDelim = "<|>"
        fieldDelim = "<#>"
    Else
        compDelim = "||"
        fieldDelim = "|"
    End If
    
    setsData = Split(blob, compDelim)
    unitSetCount = UBound(setsData) + 1
    ReDim unitSets(1 To unitSetCount)
    
    For i = 0 To UBound(setsData)
        parts = Split(setsData(i), fieldDelim)
        Dim tempCond As tUnit, tempEvap As tUnit
        
        If UBound(parts) >= 33 Then
            ' === NUEVO FORMATO DE BLOB (Carga el 100% de lo editado) ===
            unitSets(i + 1).headerLine = parts(0)
            
            tempCond.Item = parts(1): tempCond.qty = parts(2): tempCond.hp = parts(3): tempCond.Manufacture = parts(4)
            tempCond.Model = parts(5): tempCond.Refrig = parts(6): tempCond.VPH = parts(7): tempCond.MCA = parts(8)
            tempCond.Fans = parts(9): tempCond.LL = parts(10): tempCond.SL = parts(11): tempCond.Width = parts(12)
            tempCond.length = parts(13): tempCond.Height = parts(14): tempCond.Weight = parts(15): tempCond.BTUH = parts(16)
            
            tempEvap.Item = parts(17): tempEvap.qty = parts(18): tempEvap.hp = parts(19): tempEvap.Manufacture = parts(20)
            tempEvap.Model = parts(21): tempEvap.Refrig = parts(22): tempEvap.VPH = parts(23): tempEvap.MCA = parts(24)
            tempEvap.Fans = parts(25): tempEvap.LL = parts(26): tempEvap.SL = parts(27): tempEvap.Width = parts(28)
            tempEvap.length = parts(29): tempEvap.Height = parts(30): tempEvap.Weight = parts(31): tempEvap.BTUH = parts(32)
            
            If UBound(parts) >= 33 Then unitSets(i + 1).Accessories = parts(33)
            
            unitSets(i + 1).cond = tempCond
            unitSets(i + 1).evap = tempEvap
        Else
            ' === FORMATO VIEJO (Por si seleccionas un log creado ayer) ===
            tempCond.Item = CStr((i * 2) + 1): tempEvap.Item = CStr((i * 2) + 2)
            tempCond.qty = "1": tempEvap.qty = "1"
            tempEvap.Refrig = "-": tempEvap.BTUH = "-": tempEvap.hp = "-"
            If UBound(parts) >= 0 Then unitSets(i + 1).headerLine = parts(0)
            ' Asignar temporalmente si la lectura es deficiente por la vieja corrupción
            unitSets(i + 1).cond = tempCond
            unitSets(i + 1).evap = tempEvap
        End If
    Next i
    
    UpdateVisualPreview
End Sub

Private Sub SilentFetchCond(ByVal modelo As String, ByRef u As tUnit, ByVal headerLine As String)
    Dim ws As Object, r As Long, lastRow As Long, colM As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("COND_UNITS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    colM = modRefrigForm.GetCol(ws, "MODEL")
    If colM = 0 Then colM = 1
    
    For r = 2 To lastRow
        Dim celdaTexto As String, modeloTexto As String
        celdaTexto = UCase(Trim(CStr(ws.Cells(r, colM).Value)))
        modeloTexto = UCase(Trim(modelo))
        If celdaTexto Like "*" & modeloTexto & "*" Or modeloTexto Like "*" & celdaTexto & "*" Or Left(celdaTexto, 8) = Left(modeloTexto, 8) Then
            u.Model = SafeTextLocal(CStr(ws.Cells(r, colM).Value))
            ' AHORA BUSCAMOS POR EL NOMBRE EXACTO DE LA COLUMNA, NO POR NÚMERO
            u.Manufacture = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "MANUFACTURE"))
            u.hp = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "HP")))
            u.Refrig = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "REFRIG"))
            u.VPH = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "VOLTS"))
            u.Width = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "W")))
            u.length = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "L")))
            u.Height = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "H")))
            u.SL = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "SS")))
            u.LL = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "LL")))
            u.Weight = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "WEIGHT")))
            u.BTUH = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "BTUH"))
            
            Dim airMCA As String, elecMCA As String
            airMCA = modRefrigForm.LeerTexto(ws, r, "air defrost")
            elecMCA = modRefrigForm.LeerTexto(ws, r, "electric defrost")
            If airMCA = "" Then airMCA = modRefrigForm.LeerTexto(ws, r, "AMP")
            If elecMCA = "" Then elecMCA = modRefrigForm.LeerTexto(ws, r, "AMP")
            
            If InStr(headerLine, "35") > 0 Then u.MCA = SafeTextLocal(airMCA) Else u.MCA = SafeTextLocal(elecMCA)
            Exit For
        End If
    Next
End Sub
Private Sub SilentFetchEvap(ByVal modelo As String, ByRef u As tUnit)
    Dim ws As Object, r As Long, lastRow As Long, colM As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("EVAP_UNITS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    colM = modRefrigForm.GetCol(ws, "MODEL")
    If colM = 0 Then colM = 1
    
    For r = 2 To lastRow
        Dim celdaTextoEvap As String, modeloTextoEvap As String
        celdaTextoEvap = UCase(Trim(CStr(ws.Cells(r, colM).Value)))
        modeloTextoEvap = UCase(Trim(modelo))
        If celdaTextoEvap Like "*" & modeloTextoEvap & "*" Or modeloTextoEvap Like "*" & celdaTextoEvap & "*" Or Left(celdaTextoEvap, 8) = Left(modeloTextoEvap, 8) Then
            u.Model = SafeTextLocal(CStr(ws.Cells(r, colM).Value))
            u.Manufacture = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "MANUFACTURE"))
            u.Fans = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "FANS"))
            u.LL = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "LL")))
            u.SL = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "SL")))
            u.Width = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "W")))
            u.length = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "L")))
            u.Height = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "H")))
            u.Weight = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "LBS")))
            
            ' Buscar MCA basado en el VPH asignado o usar default
            Dim mcaVal As String
            If u.VPH <> "" And u.VPH <> "-" Then mcaVal = modRefrigForm.LeerTexto(ws, r, u.VPH)
            If mcaVal = "" Then mcaVal = modRefrigForm.LeerTexto(ws, r, "208/230/1/60 EC")
            u.MCA = SafeTextLocal(mcaVal)
            Exit For
        End If
    Next
End Sub
Private Sub FetchCondenserFromExcel(ByVal modelo As String)
    Dim ws As Object, r As Long, lastRow As Long, colM As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("COND_UNITS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    colM = modRefrigForm.GetCol(ws, "MODEL")
    If colM = 0 Then colM = 1
    
    For r = 2 To lastRow
        If UCase(Trim(CStr(ws.Cells(r, colM).Value))) = UCase(Trim(modelo)) Then
            cboCondManuf.Text = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "MANUFACTURE"))
            txtCondHP.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "HP")))
            cboCondRefrig.Value = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "REFRIG"))
            txtCondVPH.Text = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "VOLTS"))
            txtCondWidth.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "W")))
            txtCondLength.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "L")))
            txtCondHeight.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "H")))
            txtCondSL.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "SS")))
            txtCondLL.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "LL")))
            txtCondWeight.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "WEIGHT")))
            txtCondBTUH.Text = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "BTUH"))
            
            Dim airMCA As String, elecMCA As String
            airMCA = modRefrigForm.LeerTexto(ws, r, "air defrost")
            elecMCA = modRefrigForm.LeerTexto(ws, r, "electric defrost")
            If airMCA = "" Then airMCA = modRefrigForm.LeerTexto(ws, r, "AMP")
            If elecMCA = "" Then elecMCA = modRefrigForm.LeerTexto(ws, r, "AMP")
            
            If InStr(cboTemperature.Value, "35") > 0 Then txtCondMCA.Text = SafeTextLocal(airMCA) Else txtCondMCA.Text = SafeTextLocal(elecMCA)
            
            ' --- LÓGICA DE CUTOUT DINÁMICA ---
            Dim Cover As String: Cover = UCase(Trim(modRefrigForm.LeerTexto(ws, r, "COVER")))
            If Cover = "SMALL GAB" Or Cover = "MED GAB" Or Cover = "LARGE GAB" Then
                cboCondType.Value = "SELF CONTAINED"
                cboCutout.Value = Cover
                If Cover = "SMALL GAB" Then cboEvapModel.Value = "CEILING CUTOUT  S/G"
                If Cover = "MED GAB" Then cboEvapModel.Value = "CEILING CUTOUT M/G"
                If Cover = "LARGE GAB" Then cboEvapModel.Value = "CEILING CUTOUT  L/G"
            Else
                cboCutout.Value = "-"
            End If
            Exit For
        End If
    Next
End Sub
Private Sub FetchEvaporatorFromExcel(ByVal modelo As String)
    Dim ws As Object, r As Long, lastRow As Long, colM As Long
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("EVAP_UNITS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    lastRow = ws.UsedRange.Rows.Count
    colM = modRefrigForm.GetCol(ws, "MODEL")
    If colM = 0 Then colM = 1
    
    For r = 2 To lastRow
        If UCase(Trim(CStr(ws.Cells(r, colM).Value))) = UCase(Trim(modelo)) Then
            cboEvapManuf.Text = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "MANUFACTURE"))
            txtEvapFans.Text = SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "FANS"))
            txtEvapLL.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "LL")))
            txtEvapSL.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "SL")))
            txtEvapWidth.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "W")))
            txtEvapLength.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "L")))
            txtEvapHeight.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "H")))
            txtEvapWeight.Text = FormatDecToFrac(SafeTextLocal(modRefrigForm.LeerTexto(ws, r, "LBS")))
            
            Dim vphVal As String
            vphVal = modRefrigForm.LeerTexto(ws, r, Trim(txtEvapVPH.Value))
            If vphVal = "" Then vphVal = modRefrigForm.LeerTexto(ws, r, "208/230/1/60 EC")
            If vphVal <> "" Then txtEvapMCA.Text = SafeTextLocal(vphVal)
            Exit For
        End If
    Next
End Sub
'=========================================================
' 5. EVENTOS DE CAMBIO UI (Triggers automáticos)
'=========================================================
Private Sub cboCondModel_Change()
    If m_DisableEvents Then Exit Sub
    On Error GoTo Cleanup
    m_DisableEvents = True
    If Trim(cboCondModel.Value) <> "" Then FetchCondenserFromExcel cboCondModel.Value
Cleanup:
    m_DisableEvents = False
End Sub

Private Sub cboTemperature_Change()
    If m_DisableEvents Then Exit Sub
    On Error GoTo Cleanup
    m_DisableEvents = True
    ' Si el usuario selecciona o escribe -10, forzamos el voltaje del evaporador
    If InStr(1, cboTemperature.Value, "-10") > 0 Then
        txtEvapVPH.Text = "208/230/1/60 EC"
    End If
Cleanup:
    m_DisableEvents = False
End Sub

Private Sub cboEvapModel_Change()
    If m_DisableEvents Then Exit Sub
    On Error GoTo Cleanup
    m_DisableEvents = True
    If Trim(cboEvapModel.Value) <> "" Then FetchEvaporatorFromExcel cboEvapModel.Value
Cleanup:
    m_DisableEvents = False
End Sub

Private Sub txtEvapVPH_Change()
    If m_DisableEvents Then Exit Sub
    On Error GoTo Cleanup
    m_DisableEvents = True
    If Trim(cboEvapModel.Value) <> "" Then FetchEvaporatorFromExcel cboEvapModel.Value
Cleanup:
    m_DisableEvents = False
End Sub

'=========================================================
' 6. GESTIÓN DE COMPARTIMENTOS (ADD TO LIST)
'=========================================================
Private Sub cmdAddMoreUnits_Click()
    Dim s As tRefrigSet, i As Long, accLine As String
    accLine = ""
    For i = 1 To accessoriesList.Count
        If accLine <> "" Then accLine = accLine & " / "
        accLine = accLine & accessoriesList(i)
    Next i

    LlenarSetActual s, accLine
    unitSetCount = unitSetCount + 1
    ReDim Preserve unitSets(1 To unitSetCount)
    unitSets(unitSetCount) = s

    UpdateVisualPreview
    ResetFormParaNuevoSet
End Sub

Private Sub LlenarSetActual(ByRef s As tRefrigSet, ByVal acc As String)
    With s.cond
        .Item = SafeTextLocal(txtCondItem.Text): .qty = SafeTextLocal(txtCondQty.Text)
        .Model = SafeTextLocal(cboCondModel.Text): .hp = FormatDecToFrac(SafeTextLocal(txtCondHP.Text))
        .Manufacture = SafeTextLocal(cboCondManuf.Text) ' <-- AHORA USA EL COMBO
        .BTUH = SafeTextLocal(txtCondBTUH.Text)
        .MCA = SafeTextLocal(txtCondMCA.Text): .VPH = SafeTextLocal(txtCondVPH.Text)
        .Refrig = SafeTextLocal(cboCondRefrig.Text): .Width = FormatDecToFrac(SafeTextLocal(txtCondWidth.Text))
        .length = FormatDecToFrac(SafeTextLocal(txtCondLength.Text)): .Height = FormatDecToFrac(SafeTextLocal(txtCondHeight.Text))
        .Weight = FormatDecToFrac(SafeTextLocal(txtCondWeight.Text)): .LL = FormatDecToFrac(SafeTextLocal(txtCondLL.Text))
        .SL = FormatDecToFrac(SafeTextLocal(txtCondSL.Text)): .Fans = "-"
    End With
    With s.evap
        .Item = SafeTextLocal(txtEvapItem.Text): .qty = SafeTextLocal(txtEvapQty.Text)
        .Model = SafeTextLocal(cboEvapModel.Text)
        .Manufacture = SafeTextLocal(cboEvapManuf.Text) ' <-- AHORA USA EL COMBO
        .Fans = SafeTextLocal(txtEvapFans.Text): .MCA = SafeTextLocal(txtEvapMCA.Text)
        .VPH = SafeTextLocal(txtEvapVPH.Text): .Width = FormatDecToFrac(SafeTextLocal(txtEvapWidth.Text))
        .length = FormatDecToFrac(SafeTextLocal(txtEvapLength.Text)): .Height = FormatDecToFrac(SafeTextLocal(txtEvapHeight.Text))
        .Weight = FormatDecToFrac(SafeTextLocal(txtEvapWeight.Text)): .LL = FormatDecToFrac(SafeTextLocal(txtEvapLL.Text))
        .SL = FormatDecToFrac(SafeTextLocal(txtEvapSL.Text)): .Refrig = "-"
        .BTUH = "-": .hp = "-"
    End With
    s.Accessories = acc
    s.headerLine = UCase(SafeTextLocal(cboSystem.Text) & " | " & SafeTextLocal(cboCondType.Text) & " | " & SafeTextLocal(cboCoolingMethod.Text) & " | " & SafeTextLocal(cboTemperature.Text) & " | " & SafeTextLocal(cboLocation.Text))
End Sub
'=========================================================
' 7. PREVIEW INTELIGENTE (HTML) Y SINCRONIZACIÓN
'=========================================================
Private Function EscapeHTML(ByVal txt As String) As String
    Dim s As String
    s = Replace(txt, "&", "&amp;"): s = Replace(s, "<", "&lt;"): s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;"): s = Replace(s, "'", "&#39;"): EscapeHTML = s
End Function

Private Function MakeInput(ByVal id As String, ByVal val As String, Optional alignLeft As Boolean = False) As String
    Dim align As String
    If alignLeft Then align = "left" Else align = "center"
    MakeInput = "<input type='text' id='" & id & "' value='" & EscapeHTML(val) & "' style='text-align:" & align & ";'>"
End Function

Private Function MakeCombo(ByVal id As String, ByVal currentVal As String, ByVal isCond As Boolean, ByVal idx As Long) As String
    Dim html As String, optionsHtml As String
    Dim j As Long, cb As MSForms.ComboBox
    Dim onChangeAction As String
    Dim found As Boolean
    Dim bgColor As String
    
    If isCond Then
        Set cb = cboCondModel
        onChangeAction = "vba:updatecond:" & CStr(idx)
    Else
        Set cb = cboEvapModel
        onChangeAction = "vba:updateevap:" & CStr(idx)
    End If
    
    found = False
    optionsHtml = "<option value=''>-</option>"
    
    ' Construimos la lista de opciones y verificamos si existe
    For j = 0 To cb.ListCount - 1
        If UCase(Trim(cb.List(j))) = UCase(Trim(currentVal)) Then
            optionsHtml = optionsHtml & "<option value='" & EscapeHTML(cb.List(j)) & "' selected>" & EscapeHTML(cb.List(j)) & "</option>"
            found = True
        Else
            optionsHtml = optionsHtml & "<option value='" & EscapeHTML(cb.List(j)) & "'>" & EscapeHTML(cb.List(j)) & "</option>"
        End If
    Next j
    
    ' LÓGICA DE ALERTA VISUAL
    If Not found And Trim(currentVal) <> "" And Trim(currentVal) <> "-" Then
        ' Lo añade para que no se pierda el dato de la IA, pero lo marca
        optionsHtml = optionsHtml & "<option value='" & EscapeHTML(currentVal) & "' selected>" & EscapeHTML(currentVal) & "</option>"
        bgColor = "#FFCCCC" ' Rojo clarito (Alerta: No existe en Excel)
    Else
        bgColor = "transparent" ' Todo OK
    End If
    
    ' Unimos el selector HTML con su color de fondo correspondiente
    html = "<select id='" & id & "' onchange=""window.location.href='" & onChangeAction & "'"" style='width:100%; box-sizing:border-box; font-family:Segoe UI; font-size:10pt; border:1px solid transparent; background:" & bgColor & ";'>"
    html = html & optionsHtml & "</select>"
    
    MakeCombo = html
End Function
Private Sub UpdateVisualPreview()
    Dim html As String, i As Long
    
    html = "<!DOCTYPE html><html><head><meta http-equiv='X-UA-Compatible' content='IE=edge'><style>" & _
           "body { background: #F0F0F0; color: #000000; font-family: 'Segoe UI', sans-serif; font-size: 10pt; margin: 0; padding: 2px; }" & _
           "table { width: 100%; border-collapse: collapse; table-layout: fixed; background: #FFFFFF; border: 1px solid #A0A0A0; }" & _
           "th { background: #E0E0E0; color: #333333; text-align: center; padding: 4px; border: 1px solid #A0A0A0; font-weight: normal; font-size: 9pt; }" & _
           "td { padding: 1px; border: 1px solid #C0C0C0; text-align: center; }" & _
           ".header-row td { background: #D9E1F2; font-weight: bold; color: #000000; border-bottom: 2px solid #A0A0A0; }" & _
           ".lbl-col { background: #F5F5F5; font-weight: bold; font-size: 9pt; color: #555555; }" & _
           "input, select { width: 100%; height: 100%; box-sizing: border-box; font-family: 'Segoe UI', sans-serif; font-size: 10pt; border: 1px solid transparent; background: transparent; padding: 2px; text-align: center; }" & _
           "input:hover, select:hover { border: 1px solid #CCCCCC; background: #FAFAFA; } input:focus, select:focus { border: 1px solid #0078D7; background: #FFFFFF; outline: none; }" & _
           ".btn-del { cursor: pointer; background: #E04343; color: white; border: none; border-radius: 3px; padding: 3px 6px; font-weight: bold; width: 100%; }" & _
           ".btn-del:hover { background: #C03030; }</style></head><body><table>" & _
           "<tr><th width='4%'>DEL</th><th width='5%'>TYPE</th><th width='4%'>ITEM</th><th width='4%'>QTY</th><th width='5%'>HP</th><th width='12%'>MANUFACTURE</th>" & _
           "<th width='16%'>MODEL</th><th width='6%'>REFRIG</th><th width='8%'>V/P/H</th><th width='5%'>MCA</th><th width='4%'>FANS</th><th width='5%'>INLET</th>" & _
           "<th width='5%'>SUCT</th><th width='4%'>W</th><th width='4%'>L</th><th width='4%'>H</th><th width='5%'>LBS</th><th width='6%'>BTUH</th></tr>"

    For i = 1 To unitSetCount
        html = html & "<tr class='header-row'><td style='padding:2px;'><button class='btn-del' onclick=""window.location.href='vba:delete:" & i & "'"" type='button'>DEL</button></td>" & _
                "<td colspan='17'>" & MakeInput("head_" & i, unitSets(i).headerLine, True) & "</td></tr>"
        
        ' Condensadora
        html = html & "<tr><td class='lbl-col' colspan='2'>COND</td>" & _
            "<td>" & MakeInput("c_item_" & i, unitSets(i).cond.Item) & "</td><td>" & MakeInput("c_qty_" & i, unitSets(i).cond.qty) & "</td>" & _
            "<td>" & MakeInput("c_hp_" & i, unitSets(i).cond.hp) & "</td><td>" & MakeInput("c_man_" & i, unitSets(i).cond.Manufacture) & "</td>" & _
            "<td>" & MakeCombo("c_mod_" & i, unitSets(i).cond.Model, True, i) & "</td><td>" & MakeInput("c_ref_" & i, unitSets(i).cond.Refrig) & "</td>" & _
            "<td>" & MakeInput("c_vph_" & i, unitSets(i).cond.VPH) & "</td><td>" & MakeInput("c_mca_" & i, unitSets(i).cond.MCA) & "</td>" & _
            "<td>" & MakeInput("c_fan_" & i, unitSets(i).cond.Fans) & "</td><td>" & MakeInput("c_ll_" & i, unitSets(i).cond.LL) & "</td>" & _
            "<td>" & MakeInput("c_sl_" & i, unitSets(i).cond.SL) & "</td><td>" & MakeInput("c_w_" & i, unitSets(i).cond.Width) & "</td>" & _
            "<td>" & MakeInput("c_l_" & i, unitSets(i).cond.length) & "</td><td>" & MakeInput("c_h_" & i, unitSets(i).cond.Height) & "</td>" & _
            "<td>" & MakeInput("c_lbs_" & i, unitSets(i).cond.Weight) & "</td><td>" & MakeInput("c_btuh_" & i, unitSets(i).cond.BTUH) & "</td></tr>"
            
        ' Evaporadora
        html = html & "<tr><td class='lbl-col' colspan='2'>EVAP</td>" & _
            "<td>" & MakeInput("e_item_" & i, unitSets(i).evap.Item) & "</td><td>" & MakeInput("e_qty_" & i, unitSets(i).evap.qty) & "</td>" & _
            "<td>" & MakeInput("e_hp_" & i, unitSets(i).evap.hp) & "</td><td>" & MakeInput("e_man_" & i, unitSets(i).evap.Manufacture) & "</td>" & _
            "<td>" & MakeCombo("e_mod_" & i, unitSets(i).evap.Model, False, i) & "</td><td>" & MakeInput("e_ref_" & i, unitSets(i).evap.Refrig) & "</td>" & _
            "<td>" & MakeInput("e_vph_" & i, unitSets(i).evap.VPH) & "</td><td>" & MakeInput("e_mca_" & i, unitSets(i).evap.MCA) & "</td>" & _
            "<td>" & MakeInput("e_fan_" & i, unitSets(i).evap.Fans) & "</td><td>" & MakeInput("e_ll_" & i, unitSets(i).evap.LL) & "</td>" & _
            "<td>" & MakeInput("e_sl_" & i, unitSets(i).evap.SL) & "</td><td>" & MakeInput("e_w_" & i, unitSets(i).evap.Width) & "</td>" & _
            "<td>" & MakeInput("e_l_" & i, unitSets(i).evap.length) & "</td><td>" & MakeInput("e_h_" & i, unitSets(i).evap.Height) & "</td>" & _
            "<td>" & MakeInput("e_lbs_" & i, unitSets(i).evap.Weight) & "</td><td>" & MakeInput("e_btuh_" & i, unitSets(i).evap.BTUH) & "</td></tr>"
            
        html = html & "<tr class='acc-row'><td class='lbl-col' colspan='2'>ACC</td><td colspan='16'>" & MakeInput("acc_" & i, unitSets(i).Accessories, True) & "</td></tr>"
    Next i

    html = html & "</table></body></html>"
    ' On Error Resume Next: webPreview.Navigate "about:blank": DoEvents: webPreview.Document.write html: On Error GoTo 0
End Sub
Private Sub SyncWebData()
    Dim i As Long, doc As Object
    On Error Resume Next
    Set doc = frmRefrigSpecs.webPreview.Document
    If Err.Number <> 0 Or doc Is Nothing Then
        Err.Clear
        Exit Sub
    End If
    On Error GoTo 0
    
    For i = 1 To unitSetCount
        unitSets(i).headerLine = doc.getElementById("head_" & i).Value
        
        unitSets(i).cond.Item = doc.getElementById("c_item_" & i).Value
        unitSets(i).cond.qty = doc.getElementById("c_qty_" & i).Value
        unitSets(i).cond.hp = FormatDecToFrac(doc.getElementById("c_hp_" & i).Value)
        unitSets(i).cond.Manufacture = doc.getElementById("c_man_" & i).Value
        unitSets(i).cond.Model = doc.getElementById("c_mod_" & i).Value
        unitSets(i).cond.Refrig = doc.getElementById("c_ref_" & i).Value
        unitSets(i).cond.VPH = doc.getElementById("c_vph_" & i).Value
        unitSets(i).cond.MCA = doc.getElementById("c_mca_" & i).Value
        unitSets(i).cond.Fans = doc.getElementById("c_fan_" & i).Value
        unitSets(i).cond.LL = FormatDecToFrac(doc.getElementById("c_ll_" & i).Value)
        unitSets(i).cond.SL = FormatDecToFrac(doc.getElementById("c_sl_" & i).Value)
        unitSets(i).cond.Width = FormatDecToFrac(doc.getElementById("c_w_" & i).Value)
        unitSets(i).cond.length = FormatDecToFrac(doc.getElementById("c_l_" & i).Value)
        unitSets(i).cond.Height = FormatDecToFrac(doc.getElementById("c_h_" & i).Value)
        unitSets(i).cond.Weight = FormatDecToFrac(doc.getElementById("c_lbs_" & i).Value)
        unitSets(i).cond.BTUH = doc.getElementById("c_btuh_" & i).Value
        
        unitSets(i).evap.Item = doc.getElementById("e_item_" & i).Value
        unitSets(i).evap.qty = doc.getElementById("e_qty_" & i).Value
        unitSets(i).evap.hp = FormatDecToFrac(doc.getElementById("e_hp_" & i).Value)
        unitSets(i).evap.Manufacture = doc.getElementById("e_man_" & i).Value
        unitSets(i).evap.Model = doc.getElementById("e_mod_" & i).Value
        unitSets(i).evap.Refrig = doc.getElementById("e_ref_" & i).Value
        unitSets(i).evap.VPH = doc.getElementById("e_vph_" & i).Value
        unitSets(i).evap.MCA = doc.getElementById("e_mca_" & i).Value
        unitSets(i).evap.Fans = doc.getElementById("e_fan_" & i).Value
        unitSets(i).evap.LL = FormatDecToFrac(doc.getElementById("e_ll_" & i).Value)
        unitSets(i).evap.SL = FormatDecToFrac(doc.getElementById("e_sl_" & i).Value)
        unitSets(i).evap.Width = FormatDecToFrac(doc.getElementById("e_w_" & i).Value)
        unitSets(i).evap.length = FormatDecToFrac(doc.getElementById("e_l_" & i).Value)
        unitSets(i).evap.Height = FormatDecToFrac(doc.getElementById("e_h_" & i).Value)
        unitSets(i).evap.Weight = FormatDecToFrac(doc.getElementById("e_lbs_" & i).Value)
        unitSets(i).evap.BTUH = doc.getElementById("e_btuh_" & i).Value

        unitSets(i).Accessories = doc.getElementById("acc_" & i).Value
    Next i
    On Error GoTo 0
End Sub

Private Sub webPreview_BeforeNavigate2(ByVal pDisp As Object, url As Variant, Flags As Variant, TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)
    Dim u As String: u = UCase(url)
    
    If InStr(1, u, "VBA:DELETE:") > 0 Then
        Cancel = True
        Dim idx As Long: idx = val(Mid(url, InStr(1, u, "VBA:DELETE:") + 11))
        
        If idx > 0 And idx <= unitSetCount Then
            SyncWebData
            If MsgBox("¿Desea eliminar este compartimento de la lista?", vbYesNo + vbQuestion, "Eliminar Par") = vbYes Then EliminarCompartimento idx
        End If
        
    ' === NUEVAS CONDICIONES PARA ACTUALIZAR MODELOS DESDE EL WEB BROWSER ===
    ElseIf InStr(1, u, "VBA:UPDATECOND:") > 0 Then
        Cancel = True
        Dim idxCond As Long: idxCond = val(Mid(url, InStr(1, u, "VBA:UPDATECOND:") + 15))
        If idxCond > 0 And idxCond <= unitSetCount Then
            SyncWebData ' Guardar todos los otros datos que hayas editado
            ' Buscar los valores nuevos del modelo seleccionado
            SilentFetchCond unitSets(idxCond).cond.Model, unitSets(idxCond).cond, unitSets(idxCond).headerLine
            UpdateVisualPreview ' Refrescar el WebBrowser
        End If
        
    ElseIf InStr(1, u, "VBA:UPDATEEVAP:") > 0 Then
        Cancel = True
        Dim idxEvap As Long: idxEvap = val(Mid(url, InStr(1, u, "VBA:UPDATEEVAP:") + 15))
        If idxEvap > 0 And idxEvap <= unitSetCount Then
            SyncWebData ' Guardar todos los otros datos que hayas editado
            ' Buscar los valores nuevos del modelo seleccionado
            SilentFetchEvap unitSets(idxEvap).evap.Model, unitSets(idxEvap).evap
            UpdateVisualPreview ' Refrescar el WebBrowser
        End If
    End If
End Sub

Private Sub EliminarCompartimento(ByVal idx As Long)
    Dim i As Long
    For i = idx To unitSetCount - 1
        unitSets(i) = unitSets(i + 1)
    Next i
    unitSetCount = unitSetCount - 1
    If unitSetCount > 0 Then ReDim Preserve unitSets(1 To unitSetCount) Else ReDim unitSets(1 To 1)
    UpdateVisualPreview
End Sub

'=========================================================
' 8. GESTIÓN DE VERSIONES (NEW / DELETE)
'=========================================================
Private Sub cmdNewVersion_Click()
    If MsgBox("¿Desea limpiar la tabla y comenzar una nueva versión desde cero?", vbYesNo + vbQuestion, "Nueva Versión") = vbYes Then
        cboHistory.ListIndex = -1 ' Deseleccionar historial
        unitSetCount = 0
        ReDim unitSets(1 To 1)
        UpdateVisualPreview
        ResetFormParaNuevoSet
        txtCondItem.Text = "1"
        txtEvapItem.Text = "2"
    End If
End Sub

Private Sub cmdDeleteVersion_Click()
    If cboHistory.ListIndex < 0 Then
        MsgBox "No hay ninguna versión guardada seleccionada para eliminar.", vbExclamation
        Exit Sub
    End If
    
    If MsgBox("¿Está seguro de eliminar permanentemente esta versión de la Base de Datos de Historial?", vbYesNo + vbCritical, "Eliminar Versión") = vbYes Then
        Dim ws As Object, r As Long
        Set ws = gWB.Worksheets("PROJECT_LOGS")
        r = historyRows(cboHistory.ListIndex)
        
        ws.Rows(r).Delete
        gWB.Save
        
        MsgBox "Versión eliminada con éxito.", vbInformation
        LoadHistoryList
    End If
End Sub

'=========================================================
' 9. ACCIONES DE BOTONES PRINCIPALES
'=========================================================
Private Sub cmdInsertTable_Click()
    If unitSetCount = 0 Then MsgBox "La lista está vacía.", vbExclamation: Exit Sub
    
    SyncWebData
    SaveProjectRevision unitSets, unitSetCount
    InsertRefrigTableMulti unitSets, unitSetCount
    
    On Error Resume Next
    If chkInsertEvap.Value = True Then
        If MsgBox("¿Desea colocar los bloques de evaporadores ahora?", vbYesNo + vbQuestion) = vbYes Then
            Me.Hide: InsertEvapBlocks unitSets, unitSetCount
        End If
    End If
    On Error GoTo 0
    Unload Me
End Sub

Private Sub cmdAddAcc_Click()
    If Trim(cboAccName.Value) = "" Then Exit Sub
    Dim qty As String: qty = Trim(txtAccQty.Text): If qty = "" Then qty = "1"
    Dim t As String: t = "(" & qty & ") " & cboAccName.Value
    accessoriesList.Add t: lstAccessories.AddItem t
    cboAccName.Value = "": txtAccQty.Text = "1"
End Sub

Private Sub ResetFormParaNuevoSet()
    Dim nextIdx As Long
    If IsNumeric(txtEvapItem.Text) Then nextIdx = CLng(txtEvapItem.Text) + 1 Else nextIdx = unitSetCount * 2 + 1
    
    cboCondModel.Value = "": cboCondManuf.Value = "": txtCondHP.Text = "" ' <-- COMBO
    txtCondMCA.Text = "": txtCondLL.Text = "": txtCondSL.Text = ""
    txtCondWidth.Text = "": txtCondLength.Text = "": txtCondHeight.Text = ""
    txtCondWeight.Text = "": txtCondBTUH.Text = "": txtCondVPH.Text = ""
    cboEvapModel.Value = "": cboEvapManuf.Value = "": txtEvapMCA.Text = "" ' <-- COMBO
    txtEvapLL.Text = "": txtEvapSL.Text = "": txtEvapWidth.Text = ""
    txtEvapLength.Text = "": txtEvapHeight.Text = "": txtEvapWeight.Text = ""
    txtEvapFans.Text = ""

    txtCondItem.Text = CStr(nextIdx): txtEvapItem.Text = CStr(nextIdx + 1)
    Set accessoriesList = New Collection: lstAccessories.Clear
End Sub
Private Sub cmdCancel_Click()
    Unload Me
End Sub

'=========================================================
' 10. MANTENIMIENTO DE BASE DE DATOS (ADD/UPDATE)
'=========================================================
Private Sub cmdAddCondToDB_Click()
    Dim u As tUnit, tmp As tUnit
    If Trim(cboCondModel.Text) = "" Then MsgBox "Debe indicar un MODEL para la unidad condensadora.", vbExclamation: Exit Sub
    If GetCondUnitFromDB(cboCondModel.Text, tmp) Then MsgBox "Ese MODEL ya existe en la base de datos.", vbExclamation: Exit Sub

    u.Model = SafeTextLocal(cboCondModel.Text): u.Manufacture = SafeTextLocal(cboCondManuf.Text) ' <-- COMBO
    u.hp = SafeTextLocal(txtCondHP.Text): u.Refrig = SafeTextLocal(cboCondRefrig.Text)
    u.VPH = SafeTextLocal(txtCondVPH.Text): u.MCA = SafeTextLocal(txtCondMCA.Text)
    u.LL = SafeTextLocal(txtCondLL.Text): u.SL = SafeTextLocal(txtCondSL.Text)
    u.Width = SafeTextLocal(txtCondWidth.Text): u.length = SafeTextLocal(txtCondLength.Text)
    u.Height = SafeTextLocal(txtCondHeight.Text): u.Weight = SafeTextLocal(txtCondWeight.Text)
    u.BTUH = SafeTextLocal(txtCondBTUH.Text): u.Fans = ""
    u.Cover = SafeTextLocal(cboCutout.Text)

    On Error GoTo Cleanup
    m_DisableEvents = True
    AddCondUnitToDB u
    LoadCondenserData
    cboCondModel.Value = u.Model
Cleanup:
    m_DisableEvents = False
End Sub

Private Sub cmdUpdCondToDB_Click()
    Dim u As tUnit, tmp As tUnit
    If Trim(cboCondModel.Text) = "" Then MsgBox "Debe seleccionar un MODEL para actualizar.", vbExclamation: Exit Sub
    If Not GetCondUnitFromDB(cboCondModel.Text, tmp) Then MsgBox "El MODEL no existe en la BD.", vbExclamation: Exit Sub
    If MsgBox("¿Actualizar condensadora " & cboCondModel.Text & "?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub

    u.Model = SafeTextLocal(cboCondModel.Text): u.Manufacture = SafeTextLocal(cboCondManuf.Text) ' <-- COMBO
    u.hp = SafeTextLocal(txtCondHP.Text): u.Refrig = SafeTextLocal(cboCondRefrig.Text)
    u.VPH = SafeTextLocal(txtCondVPH.Text): u.MCA = SafeTextLocal(txtCondMCA.Text)
    u.LL = SafeTextLocal(txtCondLL.Text): u.SL = SafeTextLocal(txtCondSL.Text)
    u.Width = SafeTextLocal(txtCondWidth.Text): u.length = SafeTextLocal(txtCondLength.Text)
    u.Height = SafeTextLocal(txtCondHeight.Text): u.Weight = SafeTextLocal(txtCondWeight.Text)
    u.BTUH = SafeTextLocal(txtCondBTUH.Text): u.Fans = ""
    u.Cover = SafeTextLocal(cboCutout.Text)

    On Error GoTo Cleanup
    m_DisableEvents = True
    UpdateCondUnitInDB u
Cleanup:
    m_DisableEvents = False
End Sub

Private Sub cmdAddEvapToDB_Click()
    Dim u As tUnit, tmp As tUnit
    If Trim(cboEvapModel.Text) = "" Then MsgBox "Debe indicar un MODEL para la evaporadora.", vbExclamation: Exit Sub
    If GetEvapUnitFromDB(cboEvapModel.Text, tmp) Then MsgBox "Ese MODEL ya existe en la base de datos.", vbExclamation: Exit Sub

    u.Model = SafeTextLocal(cboEvapModel.Text): u.Manufacture = SafeTextLocal(cboEvapManuf.Text) ' <-- COMBO
    u.Fans = SafeTextLocal(txtEvapFans.Text): u.MCA = SafeTextLocal(txtEvapMCA.Text)
    u.VPH = SafeTextLocal(txtEvapVPH.Text): u.LL = SafeTextLocal(txtEvapLL.Text)
    u.SL = SafeTextLocal(txtEvapSL.Text): u.Width = SafeTextLocal(txtEvapWidth.Text)
    u.length = SafeTextLocal(txtEvapLength.Text): u.Height = SafeTextLocal(txtEvapHeight.Text)
    u.Weight = SafeTextLocal(txtEvapWeight.Text)

    On Error GoTo Cleanup
    m_DisableEvents = True
    AddEvapUnitToDB u
    LoadEvaporatorData
    cboEvapModel.Value = u.Model
Cleanup:
    m_DisableEvents = False
End Sub
Private Sub cmdUpdEvapToDB_Click()
    Dim u As tUnit, tmp As tUnit
    If Trim(cboEvapModel.Text) = "" Then MsgBox "Debe seleccionar un MODEL para actualizar.", vbExclamation: Exit Sub
    If Not GetEvapUnitFromDB(cboEvapModel.Text, tmp) Then MsgBox "El MODEL no existe en la BD.", vbExclamation: Exit Sub
    If MsgBox("¿Actualizar evaporadora " & cboEvapModel.Text & "?", vbYesNo + vbQuestion) <> vbYes Then Exit Sub

    u.Model = SafeTextLocal(cboEvapModel.Text): u.Manufacture = SafeTextLocal(cboEvapManuf.Text) ' <-- COMBO
    u.Fans = SafeTextLocal(txtEvapFans.Text): u.MCA = SafeTextLocal(txtEvapMCA.Text)
    u.VPH = SafeTextLocal(txtEvapVPH.Text): u.LL = SafeTextLocal(txtEvapLL.Text)
    u.SL = SafeTextLocal(txtEvapSL.Text): u.Width = SafeTextLocal(txtEvapWidth.Text)
    u.length = SafeTextLocal(txtEvapLength.Text): u.Height = SafeTextLocal(txtEvapHeight.Text)
    u.Weight = SafeTextLocal(txtEvapWeight.Text)

    On Error GoTo Cleanup
    m_DisableEvents = True
    UpdateEvapUnitInDB u
Cleanup:
    m_DisableEvents = False
End Sub
Private Sub cmdUpdAcceToDB_Click()
    Dim accName As String
    accName = Trim(cboAccName.Value)
    If accName = "" Then MsgBox "Seleccione un accesorio para actualizar.", vbExclamation: Exit Sub
    If MsgBox("¿Actualizar accesorio " & accName & "?", vbYesNo + vbQuestion) = vbYes Then
        UpdateAccessoryInDB accName
        LoadAccessoryData
        cboAccName.Value = accName
    End If
End Sub

'=========================================================
' 11. LIMPIEZA AL CERRAR EL FORMULARIO
'=========================================================
Private Sub UserForm_Terminate()
    ' Cierra el proceso de Excel oculto para evitar bloqueos
    CloseDB
End Sub

'=========================================================
' 12. INTEGRACIÓN CON MÓDULO JSON INTELIGENTE
'=========================================================
Public Sub AgregarSetImportado(ByRef s As tRefrigSet)
    ' 1. Generar Items automáticos para AutoCAD (1, 2, 3, 4...)
    s.cond.Item = CStr((unitSetCount * 2) + 1)
    s.evap.Item = CStr((unitSetCount * 2) + 2)
    
    ' 2. Valores base por si no existen
    s.evap.Refrig = "-"
    s.evap.BTUH = "-"
    s.evap.hp = "-"
    
    ' 3. MAGIA: Búsqueda silenciosa en Excel.
    ' Si el modelo existe, llenará el MCA, HP, LBS, Dimensiones, etc.
    ' Si no existe, conservará el nombre del modelo que le mandó la IA.
    SilentFetchCond s.cond.Model, s.cond, s.headerLine
    SilentFetchEvap s.evap.Model, s.evap
    
    ' Rellenos visuales básicos si la BD no los encontró
    If s.cond.Manufacture = "" Then s.cond.Manufacture = "-"
    If s.evap.Manufacture = "" Then s.evap.Manufacture = "-"
    
    ' 4. Añadirlo a la memoria
    unitSetCount = unitSetCount + 1
    ReDim Preserve unitSets(1 To unitSetCount)
    unitSets(unitSetCount) = s
End Sub

Public Sub FinalizarImportacionMasiva()
    ' Re-dibuja el WebBrowser con todos los nuevos datos
    UpdateVisualPreview
    ResetFormParaNuevoSet
End Sub

' === EVENTO DEL BOTÓN DE IMPORTACIÓN ===
Private Sub cmdImportJSON_Click()
    ' Llama al motor del módulo separado
    modJSONImport.ProcesarCotizacionJSON
End Sub

Private Function ExtraerValorJSON(ByVal jsonBloque As String, ByVal clave As String) As String
    Dim regex As Object, matches As Object
    
    On Error Resume Next
    Set regex = CreateObject("VBScript.RegExp")
    regex.IgnoreCase = True
    
    ' Intento 1: Busca valores con comillas (ej. "cond_mod": "RFON280")
    regex.Pattern = """" & clave & """\s*:\s*""([^""]+)"""
    Set matches = regex.Execute(jsonBloque)
    
    If matches.Count > 0 Then
        ExtraerValorJSON = Trim(matches(0).SubMatches(0))
    Else
        ' Intento 2: Busca valores numéricos SIN comillas (ej. "cond_qty": 1)
        regex.Pattern = """" & clave & """\s*:\s*([^"",}]+)"
        Set matches = regex.Execute(jsonBloque)
        If matches.Count > 0 Then
            ExtraerValorJSON = Trim(matches(0).SubMatches(0))
        End If
    End If
End Function
Private Sub ActualizarTablaDesdeModelo(ByVal modeloC As String, ByVal modeloE As String)
    Dim s As tRefrigSet
    
    ' 1. Inicializar con los ítems calculados según el conteo actual
    ' Esto permite que si ya tienes 2 sistemas, el nuevo sea el 3 (Item 5 y 6)
    s.cond.Item = CStr((unitSetCount * 2) + 1)
    s.evap.Item = CStr((unitSetCount * 2) + 2)
    s.cond.qty = "1"
    s.evap.qty = "1"
    
    ' Valores por defecto para el encabezado
    s.headerLine = UCase(cboSystem.Value & " | " & cboCondType.Value & " | " & cboTemperature.Value)
    
    ' 2. Búsqueda en Excel con TUS funciones (llenan dimensiones, MCA, etc.)
    If modeloC <> "" Then
        s.cond.Model = modeloC
        Call SilentFetchCond(modeloC, s.cond, s.headerLine)
    End If
    
    If modeloE <> "" Then
        s.evap.Model = modeloE
        Call SilentFetchEvap(modeloE, s.evap)
    End If
    
    ' 3. Meter en el array global
    unitSetCount = unitSetCount + 1
    ReDim Preserve unitSets(1 To unitSetCount)
    unitSets(unitSetCount) = s
    
    ' 4. Actualizar el WebBrowser
    UpdateVisualPreview
End Sub


' REEMPLAZA TU FUNCIÓN ANTERIOR CON ESTA VERSIÓN BLINDADA
Function ExtraerListaAccesorios(ByVal jsonBloque As String) As String
    Dim regex As Object, matches As Object, match As Object
    Dim cant As String, desc As String, resultado As String

    On Error Resume Next
    ' Inicializamos el motor Regex de Windows
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = True

    ' PATRÓN: Busca "cant": "X", "desc": "Y" (Sin importar cuántos espacios haya)
    regex.Pattern = """cant""\s*:\s*""?([^"",}]+)""?\s*,\s*""desc""\s*:\s*""([^""]+)"""
    Set matches = regex.Execute(jsonBloque)

    For Each match In matches
        cant = Trim(match.SubMatches(0))
        desc = Trim(match.SubMatches(1))
        If resultado <> "" Then resultado = resultado & " / "
        resultado = resultado & "(" & cant & ") " & UCase(desc)
    Next match

    ' PATRÓN ALTERNATIVO: Por si la IA invierte el orden ("desc" primero, "cant" después)
    If resultado = "" Then
        regex.Pattern = """desc""\s*:\s*""([^""]+)""\s*,\s*""cant""\s*:\s*""?([^"",}]+)""?"
        Set matches = regex.Execute(jsonBloque)
        For Each match In matches
            desc = Trim(match.SubMatches(0))
            cant = Trim(match.SubMatches(1))
            If resultado <> "" Then resultado = resultado & " / "
            resultado = resultado & "(" & cant & ") " & UCase(desc)
        Next match
    End If

    ' Si de verdad no encontró nada, envía un aviso para que lo veas
    If resultado = "" Then resultado = "-"
    
    ExtraerListaAccesorios = resultado
End Function

' === NUEVA VERSIÓN DE LA FUNCIÓN QUE RECIBE LOS MCA ===
Private Sub ActualizarTablaDesdeIA(nombre As String, refType As String, temp As String, btu As String, hp As String, modCond As String, qtyCond As String, mcaCond As String, modEvap As String, qtyEvap As String, mcaEvap As String, voltsEvap As String, accList As String)
    Dim s As tRefrigSet
    
    s.cond.Item = CStr((unitSetCount * 2) + 1)
    s.evap.Item = CStr((unitSetCount * 2) + 2)
    
    If Trim(qtyCond) <> "" Then s.cond.qty = Trim(qtyCond) Else s.cond.qty = "1"
    If Trim(qtyEvap) <> "" Then s.evap.qty = Trim(qtyEvap) Else s.evap.qty = "1"
    
    s.headerLine = UCase(nombre & " | " & refType & " | " & cboCoolingMethod.Value & " | " & temp & " | " & cboLocation.Value)
    
    ' ===================================
    ' DATOS DE LA CONDENSADORA
    ' ===================================
    If modCond <> "" Then
        s.cond.Model = modCond
        Call SilentFetchCond(modCond, s.cond, s.headerLine)
        
        If btu <> "" Then s.cond.BTUH = btu
        If hp <> "" Then s.cond.hp = hp
        If mcaCond <> "" And mcaCond <> "-" Then s.cond.MCA = mcaCond
        
        ' 1. APLICAR REFRIGERANTE DE LA IA DIRECTO A LA TABLA
        If refType <> "" And refType <> "-" Then s.cond.Refrig = refType
    End If
    
    ' ===================================
    ' DATOS DE LA EVAPORADORA
    ' ===================================
    If modEvap <> "" Then
        s.evap.Model = modEvap
        Call SilentFetchEvap(modEvap, s.evap)
        
        If mcaEvap <> "" And mcaEvap <> "-" Then s.evap.MCA = mcaEvap
        
        ' 2. APLICAR VOLTAJE (Prioridad: IA -> Regla del Freezer -> Default de Excel)
        If voltsEvap <> "" And voltsEvap <> "-" Then
            s.evap.VPH = voltsEvap
        ElseIf InStr(1, temp, "-10") > 0 Or InStr(1, UCase(nombre), "FREEZER") > 0 Then
            s.evap.VPH = "208/230/1/60 EC"
        End If
    End If
    
    s.Accessories = accList
    
    unitSetCount = unitSetCount + 1
    ReDim Preserve unitSets(1 To unitSetCount)
    unitSets(unitSetCount) = s
    
    Call UpdateVisualPreview
End Sub
' Función para ordenar alfabéticamente cualquier ComboBox
Private Sub OrdenarComboBox(cb As MSForms.ComboBox)
    Dim i As Long, j As Long
    Dim temp As String
    
    If cb.ListCount <= 1 Then Exit Sub
    
    For i = 0 To cb.ListCount - 2
        For j = i + 1 To cb.ListCount - 1
            If UCase(cb.List(i)) > UCase(cb.List(j)) Then
                ' Intercambiar valores
                temp = cb.List(i)
                cb.List(i) = cb.List(j)
                cb.List(j) = temp
            End If
        Next j
    Next i
End Sub
