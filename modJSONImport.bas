Attribute VB_Name = "modJSONImport"
Option Explicit

' =========================================================
' MOTOR DE LECTURA Y PROCESAMIENTO DE TEXTO (FORMATO JSON)
' =========================================================

Public Sub ProcesarCotizacionJSON()
    Dim ruta As Variant
    Dim jsonText As String
    
    ' 1. Abrir ventana de Windows para seleccionar el archivo (.txt) usando Excel
    Dim xlApp As Object
    Set xlApp = CreateObject("Excel.Application")
    ' Forzar que la ventana quede al frente
    xlApp.Visible = False
    ruta = xlApp.GetOpenFilename("Archivos de texto (*.txt), *.txt", , "Seleccione el archivo .txt con la Cotización")
    xlApp.Quit
    Set xlApp = Nothing
    
    ' Si el usuario presiona "Cancelar", la ruta devuelve "False"
    If CStr(ruta) = "False" Or CStr(ruta) = "Falso" Then Exit Sub
    If Trim(CStr(ruta)) = "" Then Exit Sub
    
    ' 2. Leer archivo con ADODB.Stream (Soporta UTF-8 nativo, evita errores de VBA)
    On Error GoTo ErrLectura
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Charset = "UTF-8"
    stream.Open
    stream.LoadFromFile CStr(ruta)
    jsonText = stream.ReadText
    stream.Close
    Set stream = Nothing
    On Error GoTo 0
    
    If Trim(jsonText) = "" Then
        MsgBox "El archivo de texto está vacío.", vbExclamation
        Exit Sub
    End If
    
    ' 3. Inicializar el motor JavaScript oculto de Windows
    Dim html As Object, js As Object
    Set html = CreateObject("htmlfile")
    html.write "<meta http-equiv='X-UA-Compatible' content='IE=9' />"
    Set js = html.parentWindow
    
    ' Inyectamos funciones de ayuda JS (Usamos eval que es 100% compatible con VBA)
    js.execScript "function parseData(str) { return eval('(' + str + ')'); }", "JScript"
    js.execScript "function getLength(arr) { return arr ? arr.length : 0; }", "JScript"
    js.execScript "function getItem(arr, i) { return arr[i]; }", "JScript"
    js.execScript "function getProp(obj, p) { return obj && obj[p] ? obj[p] : ''; }", "JScript"
    
    Dim jsonObj As Object, compArray As Object, comp As Object
    Dim enc As Object, cond As Object, evap As Object
    Dim i As Long, length As Long
    Dim s As tRefrigSet
    
    ' 4. Parsear el texto usando la función JS inyectada
    On Error Resume Next
    Set jsonObj = js.parseData(jsonText)
    If Err.Number <> 0 Or jsonObj Is Nothing Then
        MsgBox "Error: El texto dentro del archivo .txt no tiene una estructura JSON válida.", vbCritical, "Error de Estructura"
        Exit Sub
    End If
    On Error GoTo 0
    
    ' 5. Extraer los compartimentos (Array)
    Set compArray = js.getProp(jsonObj, "compartimentos")
    length = js.getLength(compArray)
    
    If length = 0 Then
        MsgBox "No se encontraron compartimentos en el texto.", vbExclamation
        Exit Sub
    End If
    
    ' 6. Iterar sobre cada compartimento y enviarlo al Formulario
    For i = 0 To length - 1
        Set comp = js.getItem(compArray, i)
        Set enc = js.getProp(comp, "encabezado")
        Set cond = js.getProp(comp, "condensadora")
        Set evap = js.getProp(comp, "evaporadora")
        
        ' Armar el encabezado
        s.headerLine = js.getProp(enc, "sistema") & " | " & _
                       js.getProp(enc, "tipo_condensadora") & " | " & _
                       js.getProp(enc, "enfriamiento") & " | " & _
                       js.getProp(enc, "temperatura") & " | " & _
                       js.getProp(enc, "ubicacion")
        s.headerLine = UCase(s.headerLine)
        
        ' Extraer Condensadora
        s.cond.Model = js.getProp(cond, "modelo")
        s.cond.qty = js.getProp(cond, "cantidad")
        
        ' Extraer Evaporadora
        s.evap.Model = js.getProp(evap, "modelo")
        s.evap.qty = js.getProp(evap, "cantidad")
        s.evap.VPH = js.getProp(evap, "voltaje")
        
        ' Extraer Accesorios
        s.Accessories = js.getProp(comp, "accesorios")
        
        ' Limpiar estructuras temporales por si la IA dejó algo nulo
        If IsNull(s.cond.Model) Then s.cond.Model = "-"
        If IsNull(s.evap.Model) Then s.evap.Model = "-"
        If IsNull(s.Accessories) Then s.Accessories = "-"
        
        ' Enviar el Set crudo al formulario para que él busque en Excel
        frmRefrigSpecs.AgregarSetImportado s
    Next i
    
    ' 7. Refrescar la tabla HTML
    frmRefrigSpecs.FinalizarImportacionMasiva
    
    MsgBox "¡Cotización importada con éxito!" & vbCrLf & _
           "Se agregaron " & length & " compartimentos.", vbInformation, "Importación Automática"
    Exit Sub

ErrLectura:
    MsgBox "Error al intentar leer el archivo .txt: " & Err.Description, vbCritical
End Sub

