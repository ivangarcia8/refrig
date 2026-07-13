VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmConfig 
   Caption         =   "Configuration"
   ClientHeight    =   7590
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   19575
   OleObjectBlob   =   "frmConfig.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmConfig"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'=========================================================
' CAPTURA VISUAL DE COORDENADAS DESDE AUTOCAD
'=========================================================
'=========================================================
' CAPTURA VISUAL DE COORDENADAS DESDE AUTOCAD
'=========================================================
Private Sub btnSelectTable_Click()
    Dim pt As Variant
    
    ' Ocultamos este formulario temporalmente (el principal ya está oculto)
    Me.Hide
    
    On Error Resume Next
    Err.Clear
    
    ' Solicitar punto en pantalla al usuario con el espacio de CAD totalmente limpio
    pt = ThisDrawing.Utility.GetPoint(, "Seleccione el punto de inserción para la tabla de refrigeración: ")
    
    ' Si el usuario no presionó ESC y el punto es válido, asignamos las coordenadas
    If Err.Number = 0 Then
        txtInsX.Text = CStr(pt(0))
        txtInsY.Text = CStr(pt(1))
    End If
    On Error GoTo 0
    
    ' Volvemos a mostrar el formulario de configuración de forma Modal
    Me.show vbModal
End Sub

Private Sub cmdBrowseTemplate_Click()
    Dim xlApp As Object, file As Variant, fileName As String
    On Error Resume Next: Set xlApp = GetObject(, "Excel.Application")
    If xlApp Is Nothing Then Set xlApp = CreateObject("Excel.Application")
    
    file = xlApp.GetOpenFilename("AutoCAD Blocks (*.dwg), *.dwg", , "Seleccione la Plantilla de Estilo")
    If file <> False Then
        fileName = CStr(file)
        ' Igual que con los bloques, nos quedamos solo con el nombre del archivo
        If InStr(1, fileName, "\") > 0 Then fileName = Mid$(fileName, InStrRev(fileName, "\") + 1)
        txtTemplateDWG.Text = fileName
    End If
End Sub

' =========================================================
' 1. INICIALIZACIÓN (CARGA DE DATOS)
' =========================================================
Private Sub UserForm_Initialize()
    Dim ws As Object, r As Long, c As Long
    Dim evapMenus As New Collection
    Dim mapVal As String, manuf As String
    
    ' --- PESTAÑA 1: RUTAS, COORDENADAS Y NUEVOS PARÁMETROS ---
    Dim f As Integer, dbPath As String
    Dim cfgPath As String: cfgPath = Environ$("USERPROFILE") & "\Documents\RefrigDBPath.txt"
    If Dir(cfgPath) <> "" Then
        f = FreeFile: Open cfgPath For Input As #f
        If Not EOF(f) Then Line Input #f, dbPath
        Close #f
        txtDBPath.Text = Trim(dbPath)
    End If
    
    ' Coordenadas y Estilo
    txtInsX.Text = GetConfig("INS_X", "-9.125")
    txtInsY.Text = GetConfig("INS_Y", "-1116.4375")
    txtTableStyle.Text = GetConfig("TABLE_STYLE", "Arctic Style")
    
    ' NUEVO: Webhook, Textos y Plantilla
    txtWebhook.Text = GetConfig("WEBHOOK_URL", "https://hook.eu2.make.com/wqutrxgio679lgyu8e9e4huv8yylbx3j")
    txtTableTitle.Text = GetConfig("TABLE_TITLE", "REFRIGERATION SPECIFICATIONS")
    txtTableNote.Text = GetConfig("TABLE_NOTE", "NOTE: A LICENSED REFRIGERATION INSTALLER MUST DECIDE PLACEMENT OF EVAPORATOR(S) BASE ON SITE CONDITIONS /  EVAPORATOR PLACEMENT ON DRAWING SHOULD BE USED FOR REFERENCE ONLY / DETAILED REFRIGERATION SPECIFICATIONS ARE AVAILABLE UPON REQUEST")
    txtTemplateDWG.Text = GetConfig("TABLE_TEMPLATE", "TableStyle.dwg")
    
    ' --- PESTAÑA 3: CATEGORÍAS DE MENÚS ---
    cboMenuCategory.Clear
    cboMenuCategory.AddItem "SYSTEM": cboMenuCategory.AddItem "COND_TYPE"
    cboMenuCategory.AddItem "COOLING": cboMenuCategory.AddItem "TEMP"
    cboMenuCategory.AddItem "REFRIG": cboMenuCategory.AddItem "VOLTS"
    cboMenuCategory.AddItem "COND_MANUFACTURE": cboMenuCategory.AddItem "EVAP_MANUFACTURE"
    cboMenuCategory.ListIndex = 0 ' Autoseleccionar para disparar carga
    
    ' --- PESTAÑA 2: LÓGICA DE MAPEO DE BLOQUES ---
    lstBlockMap.Clear
    cboMapManuf.Clear
    Call OpenDB
    If Not gWB Is Nothing Then
        On Error Resume Next
        Set ws = gWB.Worksheets("MENUS")
        If Not ws Is Nothing Then
            For c = 1 To ws.UsedRange.Columns.Count
                If UCase(Trim(ws.Cells(1, c).Value)) = "EVAP_MANUFACTURE" Then
                    For r = 2 To ws.UsedRange.Rows.Count
                        mapVal = Trim(CStr(ws.Cells(r, c).Value))
                        If mapVal <> "" Then evapMenus.Add mapVal, mapVal
                    Next r
                    Exit For
                End If
            Next c
        End If
        
        Set ws = gWB.Worksheets("BLOCK_MAP")
        If Not ws Is Nothing Then
            For r = 2 To ws.UsedRange.Rows.Count
                manuf = Trim(CStr(ws.Cells(r, 1).Value))
                mapVal = Trim(CStr(ws.Cells(r, 2).Value))
                If manuf <> "" Then
                    lstBlockMap.AddItem manuf
                    lstBlockMap.List(lstBlockMap.ListCount - 1, 1) = mapVal
                    evapMenus.Remove manuf
                End If
            Next r
        End If
        On Error GoTo 0
        
        Dim v As Variant
        For Each v In evapMenus
            cboMapManuf.AddItem v
        Next v
    End If
End Sub

' =========================================================
' 2. BOTONES DE EXPLORACIÓN (BROWSE)
' =========================================================
Private Sub cmdBrowseDB_Click()
    Dim xlApp As Object, file As Variant
    On Error Resume Next: Set xlApp = GetObject(, "Excel.Application")
    If xlApp Is Nothing Then Set xlApp = CreateObject("Excel.Application")
    file = xlApp.GetOpenFilename("Excel Files (*.xlsx;*.xlsm;*.xls), *.xlsx;*.xlsm;*.xls", , "Seleccione la Base de Datos")
    If file <> False Then txtDBPath.Text = CStr(file)
End Sub

Private Sub cmdBrowsePath_Click()
    Dim xlApp As Object, file As Variant
    Dim fileName As String
    
    ' 1. OCULTAMOS EL FORMULARIO (Esto obliga a Windows a traer el cuadro al frente)
    Me.Hide
    DoEvents
    
    On Error Resume Next: Set xlApp = GetObject(, "Excel.Application")
    If xlApp Is Nothing Then Set xlApp = CreateObject("Excel.Application")
    
    file = xlApp.GetOpenFilename("AutoCAD Blocks (*.dwg), *.dwg", , "Seleccione el Bloque DWG")
    If file <> False Then
        fileName = CStr(file)
        ' Extraer SOLAMENTE el nombre del archivo descartando toda la ruta de carpetas
        If InStr(1, fileName, "\") > 0 Then
            fileName = Mid$(fileName, InStrRev(fileName, "\") + 1)
        End If
        txtMapPath.Text = fileName
    End If
    
    ' 2. VOLVEMOS A MOSTRAR EL FORMULARIO
    Me.show
End Sub

' =========================================================
' 3. PESTAÑA DE MAPEO DE BLOQUES (ASIGNAR/ELIMINAR)
' =========================================================
Private Sub cmdAddMap_Click()
    If cboMapManuf.Text = "" Or txtMapPath.Text = "" Then
        MsgBox "Debe seleccionar una marca y un archivo DWG.", vbExclamation
        Exit Sub
    End If
    
    Dim fileName As String: fileName = txtMapPath.Text
    
    ' Forzar extracción del nombre del archivo por si el usuario lo tecleó a mano con barras
    If InStr(1, fileName, "\") > 0 Then
        fileName = Mid$(fileName, InStrRev(fileName, "\") + 1)
    End If
    
    ' Añadir a la lista visual de asociaciones
    lstBlockMap.AddItem cboMapManuf.Text
    lstBlockMap.List(lstBlockMap.ListCount - 1, 1) = fileName
    
    ' Remover del combo y limpiar campo de texto
    cboMapManuf.RemoveItem cboMapManuf.ListIndex
    txtMapPath.Text = ""
End Sub

Private Sub lstBlockMap_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If lstBlockMap.ListIndex = -1 Then Exit Sub
    If MsgBox("¿Desea eliminar la asignación de este bloque?", vbYesNo + vbQuestion, "Eliminar Asociación") = vbYes Then
        ' Devolver al ComboBox para que pueda re-asignarse en el futuro
        cboMapManuf.AddItem lstBlockMap.List(lstBlockMap.ListIndex, 0)
        lstBlockMap.RemoveItem lstBlockMap.ListIndex
    End If
End Sub

' =========================================================
' 4. PESTAÑA DE EDICIÓN DE MENÚS (TIEMPO REAL)
' =========================================================
Private Sub cboMenuCategory_Change()
    lstMenuItems.Clear
    If cboMenuCategory.Text = "" Then Exit Sub
    Dim ws As Object, c As Long, r As Long
    Call OpenDB
    If gWB Is Nothing Then Exit Sub
    
    On Error Resume Next: Set ws = gWB.Worksheets("MENUS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    For c = 1 To ws.UsedRange.Columns.Count
        If UCase(Trim(ws.Cells(1, c).Value)) = UCase(cboMenuCategory.Text) Then
            For r = 2 To ws.UsedRange.Rows.Count
                If Trim(CStr(ws.Cells(r, c).Value)) <> "" Then lstMenuItems.AddItem Trim(CStr(ws.Cells(r, c).Value))
            Next r
            Exit For
        End If
    Next c
End Sub

Private Sub cmdAddMenuItem_Click()
    If cboMenuCategory.Text = "" Or txtNewMenuItem.Text = "" Then Exit Sub
    lstMenuItems.AddItem UCase(Trim(txtNewMenuItem.Text))
    txtNewMenuItem.Text = ""
    SaveMenusToExcel ' Reflejar cambio en Excel inmediatamente
End Sub

Private Sub lstMenuItems_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If lstMenuItems.ListIndex = -1 Then Exit Sub
    If MsgBox("¿Eliminar '" & lstMenuItems.Text & "' permanentemente del menú?", vbYesNo + vbQuestion) = vbYes Then
        lstMenuItems.RemoveItem lstMenuItems.ListIndex
        SaveMenusToExcel ' Reflejar cambio en Excel
    End If
End Sub

Private Sub SaveMenusToExcel()
    Dim ws As Object, c As Long, r As Long
    Call OpenDB
    If gWB Is Nothing Then Exit Sub
    On Error Resume Next: Set ws = gWB.Worksheets("MENUS"): On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    
    For c = 1 To ws.UsedRange.Columns.Count
        If UCase(Trim(ws.Cells(1, c).Value)) = UCase(cboMenuCategory.Text) Then
            ws.Range(ws.Cells(2, c), ws.Cells(ws.UsedRange.Rows.Count + 10, c)).ClearContents
            For r = 0 To lstMenuItems.ListCount - 1
                ws.Cells(r + 2, c).Value = lstMenuItems.List(r)
            Next r
            gWB.Save
            Exit For
        End If
    Next c
End Sub

' =========================================================
' 5. GUARDADO FINAL GLOBALES Y MAPEO (SAVE & APPLY)
' =========================================================
Private Sub cmdSaveConfig_Click()
    If txtDBPath.Text <> "" Then
        Dim f As Integer: f = FreeFile
        Open Environ$("USERPROFILE") & "\Documents\RefrigDBPath.txt" For Output As #f
        Print #f, txtDBPath.Text
        Close #f
    End If
    
    ' Guardar variables de CAD
    SaveConfig "INS_X", txtInsX.Text
    SaveConfig "INS_Y", txtInsY.Text
    SaveConfig "TABLE_STYLE", txtTableStyle.Text
    
    ' NUEVO: Guardar Webhook, Textos y Plantilla
    SaveConfig "WEBHOOK_URL", txtWebhook.Text
    SaveConfig "TABLE_TITLE", txtTableTitle.Text
    SaveConfig "TABLE_NOTE", txtTableNote.Text
    SaveConfig "TABLE_TEMPLATE", txtTemplateDWG.Text
    
    Dim ws As Object, r As Long
    Call OpenDB
    If Not gWB Is Nothing Then
        On Error Resume Next
        Set ws = gWB.Worksheets("BLOCK_MAP")
        If ws Is Nothing Then
            Set ws = gWB.Worksheets.Add(After:=gWB.Worksheets(gWB.Worksheets.Count))
            ws.Name = "BLOCK_MAP"
        End If
        On Error GoTo 0
        
        ws.Cells.ClearContents
        ws.Cells(1, 1).Value = "MANUFACTURE"
        ws.Cells(1, 2).Value = "DWG_PATH"
        ws.Rows(1).Font.Bold = True
        
        For r = 0 To lstBlockMap.ListCount - 1
            ws.Cells(r + 2, 1).Value = lstBlockMap.List(r, 0)
            ws.Cells(r + 2, 2).Value = lstBlockMap.List(r, 1)
        Next r
        gWB.Save
    End If
    
    MsgBox "Configuración guardada y aplicada correctamente.", vbInformation, "Éxito"
    Unload Me
End Sub

Private Sub cmdCancelConfig_Click()
    Unload Me
End Sub
