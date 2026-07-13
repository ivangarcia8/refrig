Attribute VB_Name = "modRefrigForm"
Option Explicit

' =========================================================
' 1. ESTRUCTURAS DE DATOS GLOBALES
' =========================================================
Public Type tUnit
    Item As String
    qty As String
    hp As String
    Manufacture As String
    Model As String
    Refrig As String
    VPH As String
    MCA As String
    Fans As String
    LL As String
    SL As String
    Width As String
    length As String
    Height As String
    Weight As String
    BTUH As String
    Cover As String ' <--- ESTO ES VITAL PARA QUE NO DE ERROR
End Type

Public Type tRefrigSet
    cond As tUnit
    evap As tUnit
    Accessories As String
    headerLine As String
End Type

' =========================================================
' 2. VARIABLES GLOBALES Y CONSTANTES
' =========================================================
Public gXL As Object
Public gWB As Object
Public gConnOpen As Boolean

' Constantes para mapeo de columnas en AutoCAD
Public Const NUM_COLS As Long = 16
Public Const COL_ITEM As Long = 0
Public Const COL_QTY As Long = 1
Public Const COL_HP As Long = 2
Public Const COL_MANUF As Long = 3
Public Const COL_MODEL As Long = 4
Public Const COL_REFRIG As Long = 5
Public Const COL_VPH    As Long = 6
Public Const COL_MCA    As Long = 7
Public Const COL_FANS   As Long = 8
Public Const COL_LL     As Long = 9
Public Const COL_SL     As Long = 10
Public Const COL_WIDTH  As Long = 11
Public Const COL_LENGTH As Long = 12
Public Const COL_HEIGHT As Long = 13
Public Const COL_WEIGHT As Long = 14
Public Const COL_BTUH   As Long = 15
Public Const COL_ACC    As Long = 16 ' <--- NUEVA CONSTANTE PARA ACCESORIOS

' =========================================================
' 3. GESTIÓN DE EXCEL (CONEXIÓN PERSISTENTE)
' =========================================================

Public Sub OpenDB()
    On Error GoTo ErrHandler
    If Not gWB Is Nothing Then Exit Sub
    
    Dim dbPath As String: dbPath = GetDBPath()
    If dbPath = "" Then Exit Sub
    
    If gXL Is Nothing Then
        Set gXL = CreateObject("Excel.Application")
        gXL.Visible = False
        gXL.DisplayAlerts = False ' <-- NUEVO: Evita que Excel se congele por advertencias ocultas
    End If
    
    On Error Resume Next
    Set gWB = gXL.Workbooks(Dir(dbPath))
    On Error GoTo ErrHandler
    
    If gWB Is Nothing Then
        Set gWB = gXL.Workbooks.Open(dbPath, False, False)
    End If
    
    gConnOpen = True
    Exit Sub
ErrHandler:
    MsgBox "Error al conectar con la base de datos Excel: " & Err.Description, vbCritical
    CloseDB ' <-- NUEVO: Si falla a medias, forzamos la limpieza de la memoria RAM
End Sub
Public Sub CloseDB()
    On Error Resume Next
    If Not gWB Is Nothing Then
        gWB.Close False
        Set gWB = Nothing
    End If
    
    If Not gXL Is Nothing Then
        gXL.DisplayAlerts = True ' <-- Restauramos el comportamiento normal
        gXL.Quit
        Set gXL = Nothing
    End If
    gConnOpen = False
End Sub
Private Function GetDBPath() As String
    Dim cfgPath As String, dbPath As String, f As Integer
    cfgPath = Environ$("USERPROFILE") & "\Documents\RefrigDBPath.txt"
    
    If Dir(cfgPath) <> "" Then
        f = FreeFile: Open cfgPath For Input As #f
        If Not EOF(f) Then Line Input #f, dbPath
        Close #f
        dbPath = Trim(dbPath)
        If dbPath <> "" And Dir(dbPath) <> "" Then GetDBPath = dbPath: Exit Function
    End If
    
    On Error Resume Next
    dbPath = ThisDrawing.Utility.GetFileNameForOpen("Seleccione la Base de Datos de Refrigeración")
    If dbPath <> "" Then
        f = FreeFile: Open cfgPath For Output As #f: Print #f, dbPath: Close #f
    End If
    GetDBPath = dbPath
End Function

' =========================================================
' 4. SISTEMA DE HISTORIAL (PROJECT_LOGS) - SEPARADORES SEGUROS
' =========================================================

Public Sub SaveProjectRevision(ByRef sets() As tRefrigSet, ByVal nCount As Long)
    Dim dbText As String, i As Long, ws As Object, nextRow As Long
    
    ' Usamos <|> para separar compartimentos y <#> para separar campos
    ' Así evitamos que los | en tu headerLine rompan el algoritmo
    For i = 1 To nCount
        If i > 1 Then dbText = dbText & "<|>"
        With sets(i)
            dbText = dbText & .headerLine & "<#>" & _
                     .cond.Item & "<#>" & .cond.qty & "<#>" & .cond.hp & "<#>" & .cond.Manufacture & "<#>" & .cond.Model & "<#>" & .cond.Refrig & "<#>" & .cond.VPH & "<#>" & .cond.MCA & "<#>" & .cond.Fans & "<#>" & .cond.LL & "<#>" & .cond.SL & "<#>" & .cond.Width & "<#>" & .cond.length & "<#>" & .cond.Height & "<#>" & .cond.Weight & "<#>" & .cond.BTUH & "<#>" & _
                     .evap.Item & "<#>" & .evap.qty & "<#>" & .evap.hp & "<#>" & .evap.Manufacture & "<#>" & .evap.Model & "<#>" & .evap.Refrig & "<#>" & .evap.VPH & "<#>" & .evap.MCA & "<#>" & .evap.Fans & "<#>" & .evap.LL & "<#>" & .evap.SL & "<#>" & .evap.Width & "<#>" & .evap.length & "<#>" & .evap.Height & "<#>" & .evap.Weight & "<#>" & .evap.BTUH & "<#>" & _
                     .Accessories
        End With
    Next i
    
    OpenDB
    If gWB Is Nothing Then Exit Sub
    
    On Error Resume Next
    Set ws = gWB.Worksheets("PROJECT_LOGS")
    If ws Is Nothing Then
        Set ws = gWB.Worksheets.Add(After:=gWB.Worksheets(gWB.Worksheets.Count))
        ws.Name = "PROJECT_LOGS"
        ws.Range("A1:D1").Value = Array("DWG_NAME", "TIMESTAMP", "COMP_COUNT", "DATA_BLOB")
    End If
    On Error GoTo 0
    
    nextRow = ws.UsedRange.Rows.Count + 1
    ws.Cells(nextRow, 1).Value = ThisDrawing.Name
    ws.Cells(nextRow, 2).Value = Now
    ws.Cells(nextRow, 3).Value = nCount
    ws.Cells(nextRow, 4).Value = dbText
    gWB.Save
End Sub

' =========================================================
' 5. UTILIDADES DE BÚSQUEDA Y DATOS
' =========================================================

Public Function GetCol(ws As Object, colName As String) As Long
    Dim c As Long
    For c = 1 To 50
        If UCase(Trim(ws.Cells(1, c).Value)) = UCase(Trim(colName)) Then
            GetCol = c: Exit Function
        End If
    Next
    GetCol = 0
End Function

Public Function LeerTexto(ws As Object, r As Long, colName As String) As String
    Dim c As Long: c = GetCol(ws, colName)
    If c > 0 Then LeerTexto = Trim(CStr(ws.Cells(r, c).Text)) Else LeerTexto = ""
End Function

Public Function SafeText(ByVal v As String) As String
    If Trim(v & "") = "" Then SafeText = "-" Else SafeText = CStr(v)
End Function

' =========================================================
' 6. FUNCIONES DE LECTURA DE UNIDADES
' =========================================================
Public Function GetCondUnitFromDB(modelo As String, ByRef u As tUnit) As Boolean
    Dim ws As Object, r As Long, colM As Long, lastR As Long
    Call OpenDB
    If gWB Is Nothing Then Exit Function
    Set ws = gWB.Worksheets("COND_UNITS"): colM = GetCol(ws, "MODEL")
    If colM = 0 Then Exit Function
    
    lastR = ws.UsedRange.Rows.Count
    For r = 2 To lastR
        If UCase(Trim(ws.Cells(r, colM).Value)) = UCase(Trim(modelo)) Then
            u.Model = LeerTexto(ws, r, "MODEL")
            u.Refrig = LeerTexto(ws, r, "REFRIG")
            u.Manufacture = LeerTexto(ws, r, "MANUFACTURE")
            u.MCA = LeerTexto(ws, r, "MCA")
            u.VPH = LeerTexto(ws, r, "VOLTS")
            u.hp = LeerTexto(ws, r, "HP")
            u.Width = LeerTexto(ws, r, "W")
            u.length = LeerTexto(ws, r, "L")
            u.Height = LeerTexto(ws, r, "H")
            u.SL = LeerTexto(ws, r, "SS") ' Succión mapeada a SS
            u.LL = LeerTexto(ws, r, "LL")
            u.Cover = LeerTexto(ws, r, "COVER")
            u.Weight = LeerTexto(ws, r, "WEIGHT")
            u.BTUH = "-" ' Ya no existe en la BD
            GetCondUnitFromDB = True: Exit Function
        End If
    Next
End Function

Public Function GetCondMCAByDefrost(modelo As String, tempText As String) As String
    Dim ws As Object, r As Long, colM As Long, lastR As Long
    Dim airVal As String, elecVal As String
OpenDB:     If gWB Is Nothing Then Exit Function
    Set ws = gWB.Worksheets("COND_UNITS"): colM = GetCol(ws, "MODEL")
    
    lastR = ws.UsedRange.Rows.Count
    For r = 2 To lastR
        If UCase(Trim(ws.Cells(r, colM).Value)) = UCase(Trim(modelo)) Then
            airVal = LeerTexto(ws, r, "air defrost")
            elecVal = LeerTexto(ws, r, "electric defrost")
            
            If InStr(UCase(tempText), "35") > 0 Then
                GetCondMCAByDefrost = airVal
            Else
                GetCondMCAByDefrost = elecVal
            End If
            Exit Function
        End If
    Next
End Function

Public Function GetCondCoverFromDB(modelo As String) As String
    Dim ws As Object, colModel As Long, r As Long, lastRow As Long
OpenDB:     If gWB Is Nothing Then Exit Function
    Set ws = gWB.Worksheets("COND_UNITS")
    colModel = GetCol(ws, "MODEL"): If colModel = 0 Then Exit Function
    lastRow = ws.UsedRange.Rows.Count
    For r = 2 To lastRow
        If Trim(UCase(CStr(ws.Cells(r, colModel).Value))) = Trim(UCase(modelo)) Then
            GetCondCoverFromDB = LeerTexto(ws, r, "COVER")
            Exit Function
        End If
    Next r
End Function

Public Function GetEvapUnitFromDB(modelo As String, ByRef u As tUnit) As Boolean
    Dim ws As Object, r As Long, colM As Long, lastR As Long
    Call OpenDB
    If gWB Is Nothing Then Exit Function
    Set ws = gWB.Worksheets("EVAP_UNITS"): colM = GetCol(ws, "MODEL")
    If colM = 0 Then Exit Function
    
    lastR = ws.UsedRange.Rows.Count
    For r = 2 To lastR
        If UCase(Trim(ws.Cells(r, colM).Value)) = UCase(Trim(modelo)) Then
            u.Model = LeerTexto(ws, r, "MODEL")
            u.Manufacture = LeerTexto(ws, r, "MANUFACTURE")
            u.Fans = LeerTexto(ws, r, "FANS")
            u.MCA = LeerTexto(ws, r, "MCA")
            u.LL = LeerTexto(ws, r, "LL")
            u.SL = LeerTexto(ws, r, "SL")
            u.Width = LeerTexto(ws, r, "W")
            u.length = LeerTexto(ws, r, "L")
            u.Height = LeerTexto(ws, r, "H")
            u.Weight = LeerTexto(ws, r, "LBS") ' Peso evaporadora mapeado a LBS
            GetEvapUnitFromDB = True: Exit Function
        End If
    Next
End Function

' =========================================================
' 7. FUNCIONES DE ACTUALIZACIÓN EN EXCEL (ADD/UPDATE)
' =========================================================

Public Sub AddCondUnitToDB(ByRef u As tUnit)
    Dim ws As Object, newRow As Long
    Call OpenDB
    If gWB Is Nothing Then Exit Sub
    Set ws = gWB.Worksheets("COND_UNITS")
    newRow = ws.UsedRange.Rows.Count + 1
    With ws
        If GetCol(ws, "MODEL") > 0 Then .Cells(newRow, GetCol(ws, "MODEL")).Value = u.Model
        If GetCol(ws, "REFRIG") > 0 Then .Cells(newRow, GetCol(ws, "REFRIG")).Value = u.Refrig
        If GetCol(ws, "MANUFACTURE") > 0 Then .Cells(newRow, GetCol(ws, "MANUFACTURE")).Value = u.Manufacture
        If GetCol(ws, "MCA") > 0 Then .Cells(newRow, GetCol(ws, "MCA")).Value = u.MCA
        If GetCol(ws, "VOLTS") > 0 Then .Cells(newRow, GetCol(ws, "VOLTS")).Value = u.VPH
        If GetCol(ws, "HP") > 0 Then .Cells(newRow, GetCol(ws, "HP")).Value = u.hp
        If GetCol(ws, "W") > 0 Then .Cells(newRow, GetCol(ws, "W")).Value = u.Width
        If GetCol(ws, "L") > 0 Then .Cells(newRow, GetCol(ws, "L")).Value = u.length
        If GetCol(ws, "H") > 0 Then .Cells(newRow, GetCol(ws, "H")).Value = u.Height
        If GetCol(ws, "SS") > 0 Then .Cells(newRow, GetCol(ws, "SS")).Value = u.SL
        If GetCol(ws, "LL") > 0 Then .Cells(newRow, GetCol(ws, "LL")).Value = u.LL
        If GetCol(ws, "COVER") > 0 Then .Cells(newRow, GetCol(ws, "COVER")).Value = u.Cover
        If GetCol(ws, "WEIGHT") > 0 Then .Cells(newRow, GetCol(ws, "WEIGHT")).Value = u.Weight
    End With
    gWB.Save: MsgBox "Condensing unit added to DB.", vbInformation
End Sub

Public Sub UpdateCondUnitInDB(ByRef u As tUnit)
    Dim ws As Object, colModel As Long, r As Long, found As Boolean
    Call OpenDB
    If gWB Is Nothing Then Exit Sub
    Set ws = gWB.Worksheets("COND_UNITS"): colModel = GetCol(ws, "MODEL")
    If colModel = 0 Then Exit Sub
    found = False
    For r = 2 To ws.UsedRange.Rows.Count
        If Trim(UCase(CStr(ws.Cells(r, colModel).Value))) = Trim(UCase(u.Model)) Then
            found = True
            With ws
                If GetCol(ws, "REFRIG") > 0 Then .Cells(r, GetCol(ws, "REFRIG")).Value = u.Refrig
                If GetCol(ws, "MANUFACTURE") > 0 Then .Cells(r, GetCol(ws, "MANUFACTURE")).Value = u.Manufacture
                If GetCol(ws, "MCA") > 0 Then .Cells(r, GetCol(ws, "MCA")).Value = u.MCA
                If GetCol(ws, "VOLTS") > 0 Then .Cells(r, GetCol(ws, "VOLTS")).Value = u.VPH
                If GetCol(ws, "HP") > 0 Then .Cells(r, GetCol(ws, "HP")).Value = u.hp
                If GetCol(ws, "W") > 0 Then .Cells(r, GetCol(ws, "W")).Value = u.Width
                If GetCol(ws, "L") > 0 Then .Cells(r, GetCol(ws, "L")).Value = u.length
                If GetCol(ws, "H") > 0 Then .Cells(r, GetCol(ws, "H")).Value = u.Height
                If GetCol(ws, "SS") > 0 Then .Cells(r, GetCol(ws, "SS")).Value = u.SL
                If GetCol(ws, "LL") > 0 Then .Cells(r, GetCol(ws, "LL")).Value = u.LL
                If GetCol(ws, "COVER") > 0 Then .Cells(r, GetCol(ws, "COVER")).Value = u.Cover
                If GetCol(ws, "WEIGHT") > 0 Then .Cells(r, GetCol(ws, "WEIGHT")).Value = u.Weight
            End With
            Exit For
        End If
    Next r
    If found Then gWB.Save: MsgBox "Condensing unit updated.", vbInformation
End Sub

Public Sub AddEvapUnitToDB(ByRef u As tUnit)
    Dim ws As Object, newRow As Long
    Call OpenDB
    If gWB Is Nothing Then Exit Sub
    Set ws = gWB.Worksheets("EVAP_UNITS"): newRow = ws.UsedRange.Rows.Count + 1
    With ws
        If GetCol(ws, "MODEL") > 0 Then .Cells(newRow, GetCol(ws, "MODEL")).Value = u.Model
        If GetCol(ws, "MANUFACTURE") > 0 Then .Cells(newRow, GetCol(ws, "MANUFACTURE")).Value = u.Manufacture
        If GetCol(ws, "FANS") > 0 Then .Cells(newRow, GetCol(ws, "FANS")).Value = u.Fans
        If GetCol(ws, "MCA") > 0 Then .Cells(newRow, GetCol(ws, "MCA")).Value = u.MCA
        If GetCol(ws, "LL") > 0 Then .Cells(newRow, GetCol(ws, "LL")).Value = u.LL
        If GetCol(ws, "SL") > 0 Then .Cells(newRow, GetCol(ws, "SL")).Value = u.SL
        If GetCol(ws, "W") > 0 Then .Cells(newRow, GetCol(ws, "W")).Value = u.Width
        If GetCol(ws, "L") > 0 Then .Cells(newRow, GetCol(ws, "L")).Value = u.length
        If GetCol(ws, "H") > 0 Then .Cells(newRow, GetCol(ws, "H")).Value = u.Height
        If GetCol(ws, "LBS") > 0 Then .Cells(newRow, GetCol(ws, "LBS")).Value = u.Weight
    End With
    gWB.Save: MsgBox "Evaporator unit added to DB.", vbInformation
End Sub

Public Sub UpdateEvapUnitInDB(ByRef u As tUnit)
    Dim ws As Object, colModel As Long, r As Long, found As Boolean
    Call OpenDB
    If gWB Is Nothing Then Exit Sub
    Set ws = gWB.Worksheets("EVAP_UNITS"): colModel = GetCol(ws, "MODEL")
    If colModel = 0 Then Exit Sub
    found = False
    For r = 2 To ws.UsedRange.Rows.Count
        If Trim(UCase(CStr(ws.Cells(r, colModel).Value))) = Trim(UCase(u.Model)) Then
            found = True
            With ws
                If GetCol(ws, "MANUFACTURE") > 0 Then .Cells(r, GetCol(ws, "MANUFACTURE")).Value = u.Manufacture
                If GetCol(ws, "FANS") > 0 Then .Cells(r, GetCol(ws, "FANS")).Value = u.Fans
                If GetCol(ws, "MCA") > 0 Then .Cells(r, GetCol(ws, "MCA")).Value = u.MCA
                If GetCol(ws, "LL") > 0 Then .Cells(r, GetCol(ws, "LL")).Value = u.LL
                If GetCol(ws, "SL") > 0 Then .Cells(r, GetCol(ws, "SL")).Value = u.SL
                If GetCol(ws, "W") > 0 Then .Cells(r, GetCol(ws, "W")).Value = u.Width
                If GetCol(ws, "L") > 0 Then .Cells(r, GetCol(ws, "L")).Value = u.length
                If GetCol(ws, "H") > 0 Then .Cells(r, GetCol(ws, "H")).Value = u.Height
                If GetCol(ws, "LBS") > 0 Then .Cells(r, GetCol(ws, "LBS")).Value = u.Weight
            End With
            Exit For
        End If
    Next r
    If found Then gWB.Save: MsgBox "Evaporator unit updated.", vbInformation
End Sub

Public Sub AddAccessoryToDB(ByVal accName As String)
    Dim ws As Object, r As Long, lastRow As Long, nameNorm As String
    accName = Trim(accName): If accName = "" Then Exit Sub
OpenDB:     If gWB Is Nothing Then Exit Sub
    Set ws = gWB.Worksheets("ACCESSORIES")
    lastRow = ws.UsedRange.Rows.Count: nameNorm = UCase(accName)
    For r = 2 To lastRow
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = nameNorm Then
            MsgBox "Accesorio ya existe.", vbInformation: Exit Sub
        End If
    Next r
    If lastRow < 2 Then lastRow = 1
    ws.Cells(lastRow + 1, 1).Value = accName
    gWB.Save: MsgBox "Accesorio agregado.", vbInformation
End Sub

Public Sub UpdateAccessoryInDB(ByVal accName As String)
    Dim ws As Object, r As Long, lastRow As Long, nameNorm As String, found As Boolean
    accName = Trim(accName): If accName = "" Then Exit Sub
OpenDB:     If gWB Is Nothing Then Exit Sub
    Set ws = gWB.Worksheets("ACCESSORIES")
    lastRow = ws.UsedRange.Rows.Count: nameNorm = UCase(accName): found = False
    For r = 2 To lastRow
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = nameNorm Then found = True: Exit For
    Next r
    If found Then
        ws.Cells(r, 1).Value = accName: gWB.Save: MsgBox "Accesorio actualizado.", vbInformation
    End If
End Sub

' =========================================================
' 8. INSERCIÓN DE TABLAS EN AUTOCAD
' =========================================================
Public Sub EnsureArcticTableStyle()
    Dim dbPath As String, folderPath As String, templatePath As String
    Dim insPt(0 To 2) As Double, blkRef As AcadEntity, blkRefName As String
    Dim templateFile As String
 
    dbPath = GetDBPath(): If dbPath = "" Then Exit Sub
    folderPath = Left$(dbPath, InStrRev(dbPath, "\") - 1)
    
    ' NUEVO: Lee el nombre del archivo de plantilla (Ej: TableStyle.dwg)
    templateFile = GetConfig("TABLE_TEMPLATE", "TableStyle.dwg")
    
    templatePath = folderPath & "\" & templateFile
    If Dir(templatePath) = "" Then Exit Sub ' Si no existe, dibuja en formato Standard
    
    insPt(0) = 0#: insPt(1) = 0#: insPt(2) = 0#
    On Error Resume Next
    Set blkRef = ThisDrawing.ModelSpace.InsertBlock(insPt, templatePath, 1#, 1#, 1#, 0#)
    If blkRef Is Nothing Then GoTo Cleanup
    blkRefName = blkRef.Name
    blkRef.Delete
    If blkRefName <> "" Then ThisDrawing.Blocks.Item(blkRefName).Delete
Cleanup:
    On Error GoTo 0
End Sub

Private Sub LlenarFilaUnidad(ByRef tbl As AcadTable, ByVal row As Long, ByRef u As tUnit)
    Dim maxCol As Long: maxCol = tbl.Columns - 1
    If row < 0 Or row > tbl.Rows - 1 Then Exit Sub
    If COL_ITEM <= maxCol Then tbl.SetText row, COL_ITEM, SafeText(u.Item)
    If COL_QTY <= maxCol Then tbl.SetText row, COL_QTY, SafeText(u.qty)
    If COL_HP <= maxCol Then tbl.SetText row, COL_HP, SafeText(u.hp)
    If COL_MANUF <= maxCol Then tbl.SetText row, COL_MANUF, SafeText(u.Manufacture)
    If COL_MODEL <= maxCol Then tbl.SetText row, COL_MODEL, SafeText(u.Model)
    If COL_REFRIG <= maxCol Then tbl.SetText row, COL_REFRIG, SafeText(u.Refrig)
    If COL_VPH <= maxCol Then tbl.SetText row, COL_VPH, SafeText(u.VPH)
    If COL_MCA <= maxCol Then tbl.SetText row, COL_MCA, SafeText(u.MCA)
    If COL_FANS <= maxCol Then tbl.SetText row, COL_FANS, SafeText(u.Fans)
    If COL_LL <= maxCol Then tbl.SetText row, COL_LL, SafeText(u.LL)
    If COL_SL <= maxCol Then tbl.SetText row, COL_SL, SafeText(u.SL)
    If COL_WIDTH <= maxCol Then tbl.SetText row, COL_WIDTH, SafeText(u.Width)
    If COL_LENGTH <= maxCol Then tbl.SetText row, COL_LENGTH, SafeText(u.length)
    If COL_HEIGHT <= maxCol Then tbl.SetText row, COL_HEIGHT, SafeText(u.Height)
    If COL_WEIGHT <= maxCol Then tbl.SetText row, COL_WEIGHT, SafeText(u.Weight)
    If COL_BTUH <= maxCol Then tbl.SetText row, COL_BTUH, SafeText(u.BTUH)
End Sub
Public Sub InsertRefrigTableMulti(ByRef sets() As tRefrigSet, ByVal n As Long)
    Dim doc As AcadDocument, insPt(0 To 2) As Double, tbl As AcadTable
    Dim nRows As Long, nCols As Long, rowH As Double, colW As Double
    Dim lastCol As Long, noteText As String, r As Long, i As Long, baseRow As Long, noteRow As Long
    Dim sTitle As String

    If n <= 0 Then Exit Sub
    Set doc = ThisDrawing
    EnsureArcticTableStyle
    
    nRows = 3 + 4 * n
    nCols = NUM_COLS
    rowH = 6#: colW = 12#
    
    ' --- Coordenadas Dinámicas ---
    insPt(0) = val(GetConfig("INS_X", "-9.125"))
    insPt(1) = val(GetConfig("INS_Y", "-1116.4375"))
    insPt(2) = 0#

    Set tbl = doc.ModelSpace.AddTable(insPt, nRows, nCols, rowH, colW)
    
    ' --- Estilo Dinámico ---
    Dim sStyle As String: sStyle = GetConfig("TABLE_STYLE", "Arctic Style")
    On Error Resume Next: tbl.StyleName = sStyle: On Error GoTo 0
    
    lastCol = tbl.Columns - 1

    tbl.SetColumnWidth 0, 10#: tbl.SetColumnWidth 1, 10#: tbl.SetColumnWidth 2, 10#
    tbl.SetColumnWidth 3, 72#: tbl.SetColumnWidth 4, 54#: tbl.SetColumnWidth 5, 30#
    tbl.SetColumnWidth 6, 30#: tbl.SetColumnWidth 7, 12#: tbl.SetColumnWidth 8, 12#
    tbl.SetColumnWidth 9, 18#: tbl.SetColumnWidth 10, 18#: tbl.SetColumnWidth 11, 18#
    tbl.SetColumnWidth 12, 18#: tbl.SetColumnWidth 13, 18#: tbl.SetColumnWidth 14, 18#
    tbl.SetColumnWidth 15, 18#
    On Error Resume Next: tbl.StyleName = sStyle: On Error GoTo 0

    ' --- Título Dinámico ---
    sTitle = GetConfig("TABLE_TITLE", "REFRIGERATION SPECIFICATIONS")
    tbl.SetText 0, 0, sTitle
    tbl.MergeCells 0, 0, 0, lastCol

    tbl.SetText 1, COL_ITEM, "ITEM": tbl.SetText 1, COL_QTY, "QTY": tbl.SetText 1, COL_HP, "HP"
    tbl.SetText 1, COL_MANUF, "MANUFACTURE": tbl.SetText 1, COL_MODEL, "MODEL"
    tbl.SetText 1, COL_REFRIG, "REFRIG": tbl.SetText 1, COL_VPH, "V/P/H"
    tbl.SetText 1, COL_MCA, "MCA": tbl.SetText 1, COL_FANS, "FANS"
    tbl.SetText 1, COL_LL, "INLET": tbl.SetText 1, COL_SL, "SUCTION"
    tbl.SetText 1, COL_WIDTH, "WIDTH": tbl.SetText 1, COL_LENGTH, "LENGTH"
    tbl.SetText 1, COL_HEIGHT, "HEIGHT": tbl.SetText 1, COL_WEIGHT, "WEIGHT LBS"
    tbl.SetText 1, COL_BTUH, "BTUH"

    For i = 1 To n
        baseRow = 2 + (i - 1) * 4
        tbl.SetText baseRow, 0, SafeText(sets(i).headerLine)
        tbl.MergeCells baseRow, baseRow, 0, lastCol
        On Error Resume Next: tbl.SetCellAlignment baseRow, 0, acMiddleLeft: On Error GoTo 0
        
        ' Llenado usando tu función segura original
        LlenarFilaUnidad tbl, baseRow + 1, sets(i).cond
        LlenarFilaUnidad tbl, baseRow + 2, sets(i).evap
        
        tbl.SetText baseRow + 3, 0, SafeText(sets(i).Accessories)
        tbl.MergeCells baseRow + 3, baseRow + 3, 0, lastCol
        On Error Resume Next: tbl.SetCellAlignment baseRow + 3, 0, acMiddleLeft: On Error GoTo 0
    Next i

    ' --- Nota Dinámica ---
    noteText = GetConfig("TABLE_NOTE", "NOTE: A LICENSED REFRIGERATION INSTALLER MUST DECIDE PLACEMENT OF EVAPORATOR(S) BASE ON SITE CONDITIONS /  EVAPORATOR PLACEMENT ON DRAWING SHOULD BE USED FOR REFERENCE ONLY / DETAILED REFRIGERATION SPECIFICATIONS ARE AVAILABLE UPON REQUEST")
    noteRow = 2 + 4 * n
    tbl.SetText noteRow, 0, noteText
    tbl.MergeCells noteRow, noteRow, 0, lastCol
    On Error Resume Next: tbl.SetCellAlignment noteRow, 0, acMiddleLeft: On Error GoTo 0

    For r = 0 To tbl.Rows - 1
        tbl.SetRowHeight r, 6#
    Next r
    tbl.SetRowHeight noteRow, 11.75
    tbl.Update
End Sub
Private Function ParseDimension(ByVal txt As String) As Double
    Dim cleanTxt As String, parts() As String, whole As Double, fraction As Double
    Dim fracParts() As String, i As Integer
    cleanTxt = Replace(Trim(txt), """", "")
    If cleanTxt = "" Then ParseDimension = 0: Exit Function
    parts = Split(cleanTxt, " ")
    For i = LBound(parts) To UBound(parts)
        If InStr(parts(i), "/") > 0 Then
            fracParts = Split(parts(i), "/")
            If UBound(fracParts) >= 1 Then
                If IsNumeric(fracParts(0)) And IsNumeric(fracParts(1)) Then
                    If val(fracParts(1)) <> 0 Then fraction = val(fracParts(0)) / val(fracParts(1))
                End If
            End If
        Else
            If IsNumeric(parts(i)) Then whole = whole + val(parts(i))
        End If
    Next i
    ParseDimension = whole + fraction
End Function

Private Sub EnsureBlockLoaded(ByVal blkName As String)
    Dim dbPath As String, folderPath As String, dwgPath As String
    Dim blkRef As AcadBlockReference, insPt(0 To 2) As Double, testBlk As AcadBlock
    On Error Resume Next: Set testBlk = ThisDrawing.Blocks.Item(blkName): On Error GoTo 0
    If Not testBlk Is Nothing Then Exit Sub
    dbPath = GetDBPath(): If dbPath = "" Then Exit Sub
    folderPath = Left$(dbPath, InStrRev(dbPath, "\") - 1)
    dwgPath = folderPath & "\" & blkName & ".dwg"
    If Dir(dwgPath) = "" Then Exit Sub
    insPt(0) = 0: insPt(1) = 0: insPt(2) = 0
    On Error Resume Next
    Set blkRef = ThisDrawing.ModelSpace.InsertBlock(insPt, dwgPath, 1#, 1#, 1#, 0)
    If Not blkRef Is Nothing Then blkRef.Delete
    On Error GoTo 0
End Sub

Public Sub InsertEvapBlocks(ByRef sets() As tRefrigSet, ByVal n As Long)
    Dim i As Long, pt As Variant, rotAngle As Double, blkRef As AcadBlockReference
    Dim props As Variant, j As Integer, oProp As AcadDynamicBlockReferenceProperty
    Dim atts As Variant, att As AcadAttributeReference, k As Integer
    Dim dLen As Double, dWid As Double, sFansRaw As String, nFans As Integer, targetVisState As String
    Dim sWeight As String, sManuf As String, sModel As String
    
    Dim targetBlockPath As String
    Dim targetBlockName As String
    Dim posName As Long
    Dim evapQty As Integer, q As Integer
    Dim compType As String

    On Error Resume Next
    For i = 1 To n
        dLen = ParseDimension(sets(i).evap.length): dWid = ParseDimension(sets(i).evap.Width)
        sFansRaw = Trim(sets(i).evap.Fans): sWeight = Trim(sets(i).evap.Weight)
        sManuf = UCase(Trim(sets(i).evap.Manufacture)): sModel = UCase(Trim(sets(i).evap.Model))
        
        evapQty = val(sets(i).evap.qty)
        If evapQty < 1 Then evapQty = 1
        
        If InStr(1, UCase(sets(i).headerLine), "-10") > 0 Or InStr(1, UCase(sets(i).headerLine), "FREEZER") > 0 Then
            compType = "FREEZER"
        Else
            compType = "COOLER"
        End If
        
        ' 1. Obtener ruta del archivo DWG
        targetBlockPath = GetBlockPath(sManuf)
        
        If Trim(targetBlockPath) = "" Then
            MsgBox "No hay un bloque .dwg asociado para la marca: " & sManuf & vbCrLf & "Por favor configúrelo en el panel de control.", vbExclamation, "Falta Configuración"
            GoTo NextIteration
        End If
        
        ' --- NUEVA VERIFICACIÓN DE SEGURIDAD (Evita el fallo silencioso) ---
        If Dir(targetBlockPath) = "" Then
            MsgBox "No se encontró el archivo de bloque en la ruta:" & vbCrLf & targetBlockPath & vbCrLf & vbCrLf & "Verifique que el archivo .dwg está junto a su base de datos.", vbCritical, "Archivo no encontrado"
            GoTo NextIteration
        End If
        ' -------------------------------------------------------------------
        
        posName = InStrRev(targetBlockPath, "\")
        If posName > 0 Then
            targetBlockName = Mid$(targetBlockPath, posName + 1)
            targetBlockName = Replace(UCase(targetBlockName), ".DWG", "")
        Else
            targetBlockName = Replace(UCase(targetBlockPath), ".DWG", "")
        End If

        nFans = val(sFansRaw): If nFans < 1 Then nFans = 1
        If nFans = 1 Then targetVisState = "1 Fan" Else targetVisState = nFans & " Fans"
        If dLen <= 0 Then dLen = 12
        If dWid <= 0 Then dWid = 12

        For q = 1 To evapQty
            ThisDrawing.Utility.Prompt vbCrLf & "Insertando " & compType & " | Item " & sets(i).evap.Item & " | Unidad " & q & " de " & evapQty & "..."
            
            Err.Clear
            pt = ThisDrawing.Utility.GetPoint(, "Click punto para " & compType & " (Item " & sets(i).evap.Item & " - Unidad " & q & " de " & evapQty & "): ")
            If Err.Number <> 0 Then Exit Sub
            
            Err.Clear
            rotAngle = ThisDrawing.Utility.GetAngle(pt, "Indique ángulo de rotación: ")
            If Err.Number <> 0 Then rotAngle = 0
            
            ' Insertar bloque
            Set blkRef = ThisDrawing.ModelSpace.InsertBlock(pt, targetBlockPath, 1#, 1#, 1#, rotAngle)
            If blkRef Is Nothing Then GoTo NextUnit
            
            ' Propiedades Dinámicas
            props = blkRef.GetDynamicBlockProperties
            If IsArray(props) Then
                For j = LBound(props) To UBound(props)
                    Set oProp = props(j): Dim pName As String: pName = UCase(oProp.PropertyName)
                    If pName = "LENGTH" Then oProp.Value = dLen
                    If pName = "WIDTH" Then oProp.Value = dWid
                    If pName = "SIZE" Or pName = "FANS" Or pName = "VISIBILITY1" Then
                        Err.Clear: oProp.Value = targetVisState
                        If Err.Number <> 0 Then
                            Err.Clear: oProp.Value = CStr(nFans)
                            If Err.Number <> 0 Then oProp.Value = nFans & " Fans"
                        End If
                    End If
                Next j
            End If
            
            ' Atributos (Weight)
            atts = blkRef.GetAttributes
            If IsArray(atts) Then
                For k = LBound(atts) To UBound(atts)
                    Set att = atts(k)
                    If UCase(att.TagString) = "WEIGHT" Then
                        If sWeight <> "" Then att.TextString = sWeight & " LBS" Else att.TextString = "-"
                    End If
                Next k
            End If
NextUnit:
        Next q
NextIteration:
    Next i
    ThisDrawing.Utility.Prompt vbCrLf & "Inserción de evaporadores finalizada con éxito." & vbCrLf
End Sub
' =========================================================
' 10. LANZADOR PRINCIPAL
' =========================================================

Public Sub RF_ShowRefrigForm()
    On Error GoTo CrashHandler ' <-- NUEVO: Envolvemos el arranque en un manejador de errores seguro
    
    Load frmLoading
    frmLoading.StartLoading 5
    frmLoading.show vbModeless
    
    Call OpenDB ' <-- CORRECCIÓN: Antes decía "OpenDB:", lo cual VBA leía como una etiqueta inactiva
    frmLoading.UpdateProgress 1, "Base de Datos Conectada"
    
    Load frmRefrigSpecs
    frmLoading.UpdateProgress 2, "Interfaz Preparada"
    
    frmRefrigSpecs.LoadCondenserData
    frmLoading.UpdateProgress 3, "Condensadoras Listas"
    
    frmRefrigSpecs.LoadEvaporatorData
    frmLoading.UpdateProgress 4, "Evaporadoras Listas"
    
    frmRefrigSpecs.LoadAccessoryData
    frmLoading.UpdateProgress 5, "Todo en Orden"
    
    Unload frmLoading
    frmRefrigSpecs.show vbModal
    
    Exit Sub

CrashHandler:
    MsgBox "Falla crítica al iniciar el programa: " & Err.Description, vbCritical, "Error del Sistema"
    CloseDB ' <-- NUEVO: Garantiza matar el proceso de Excel ante un colapso en el arranque
    On Error Resume Next
    Unload frmLoading
End Sub

' =========================================================
' 11. GESTIÓN DE CONFIGURACIONES GLOBALES (CONFIG & BLOCK_MAP)
' =========================================================

Public Function GetConfig(ByVal key As String, ByVal defaultVal As String) As String
    Dim ws As Object, r As Long
    Call OpenDB
    If gWB Is Nothing Then GetConfig = defaultVal: Exit Function
    
    On Error Resume Next
    Set ws = gWB.Worksheets("CONFIG")
    On Error GoTo 0
    
    If ws Is Nothing Then GetConfig = defaultVal: Exit Function
    
    For r = 1 To ws.UsedRange.Rows.Count
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = UCase(Trim(key)) Then
            GetConfig = Trim(CStr(ws.Cells(r, 2).Value))
            Exit Function
        End If
    Next r
    
    GetConfig = defaultVal
End Function

Public Sub SaveConfig(ByVal key As String, ByVal val As String)
    Dim ws As Object, r As Long, found As Boolean
    Call OpenDB
    If gWB Is Nothing Then Exit Sub
    
    On Error Resume Next
    Set ws = gWB.Worksheets("CONFIG")
    If ws Is Nothing Then
        ' Si la hoja no existe, la crea automáticamente para no dar error
        Set ws = gWB.Worksheets.Add(After:=gWB.Worksheets(gWB.Worksheets.Count))
        ws.Name = "CONFIG"
        ws.Cells(1, 1).Value = "PARAMETER"
        ws.Cells(1, 2).Value = "VALUE"
        ws.Rows(1).Font.Bold = True
    End If
    On Error GoTo 0
    
    found = False
    For r = 1 To ws.UsedRange.Rows.Count
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = UCase(Trim(key)) Then
            ws.Cells(r, 2).Value = Trim(val)
            found = True
            Exit For
        End If
    Next r
    
    If Not found Then
        r = ws.UsedRange.Rows.Count + 1
        ws.Cells(r, 1).Value = UCase(Trim(key))
        ws.Cells(r, 2).Value = Trim(val)
    End If
    
    gWB.Save
End Sub

'=========================================================
' REEMPLAZA ESTA FUNCIÓN EN TU SECCIÓN 11
'=========================================================
Public Function GetBlockPath(ByVal sManuf As String) As String
    Dim ws As Object, r As Long, fileName As String
    Dim dbPath As String, dbFolder As String
    
    Call OpenDB
    If gWB Is Nothing Then Exit Function
    
    On Error Resume Next
    Set ws = gWB.Worksheets("BLOCK_MAP")
    On Error GoTo 0
    
    If ws Is Nothing Then Exit Function
    
    ' --- CORRECCIÓN PARA ONEDRIVE ---
    ' En lugar de usar gWB.Path (que devuelve un link HTTPS),
    ' usamos la ruta local exacta guardada en el TXT del usuario.
    dbPath = GetDBPath()
    If dbPath <> "" Then
        dbFolder = Left$(dbPath, InStrRev(dbPath, "\"))
    Else
        Exit Function
    End If
    
    For r = 2 To ws.UsedRange.Rows.Count
        If UCase(Trim(CStr(ws.Cells(r, 1).Value))) = UCase(Trim(sManuf)) Then
            fileName = Trim(CStr(ws.Cells(r, 2).Value))
            
            ' Si tiene barras, nos quedamos solo con el nombre del DWG
            If InStr(1, fileName, "\") > 0 Then
                fileName = Mid$(fileName, InStrRev(fileName, "\") + 1)
            End If
            
            GetBlockPath = dbFolder & fileName
            Exit Function
        End If
    Next r
    
    GetBlockPath = ""
End Function
