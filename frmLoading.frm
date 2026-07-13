VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLoading 
   Caption         =   "Loading..."
   ClientHeight    =   2040
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   8955.001
   OleObjectBlob   =   "frmLoading.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmLoading"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' NOMBRES DE TUS CONTROLES (Ajústalos aquí si los tuyos se llaman diferente)
' Frame contenedor:       fraProgress
' Barra de color (Label): lblProgressBar
' Texto porcentaje:       lblPercent
' Texto estado:           lblStatus

Private mMaxSteps As Long
Private mCurrentStep As Long
Private mMaxBarWidth As Single

Private Sub UserForm_Initialize()
    ' Guardamos el ancho máximo del frame para calcular el porcentaje
    ' Usamos InsideWidth para mayor precisión
    mMaxBarWidth = Me.fraProgress.InsideWidth
    
    ' Estado inicial
    Me.lblProgressBar.Width = 0
    Me.lblPercent.Caption = "0%"
    Me.lblStatus.Caption = "Initializing..."
End Sub

'=========================================================
' INICIAR EL PROCESO
'=========================================================
Public Sub StartLoading(ByVal totalSteps As Long)
    If totalSteps <= 0 Then totalSteps = 1
    mMaxSteps = totalSteps
    mCurrentStep = 0
    
    UpdateVisuals 0, "Starting..."
End Sub

'=========================================================
' ACTUALIZAR PROGRESO
'=========================================================
Public Sub UpdateProgress(ByVal stepNum As Long, Optional ByVal statusText As String = "")
    If stepNum > mMaxSteps Then stepNum = mMaxSteps
    mCurrentStep = stepNum
    
    If statusText = "" Then statusText = Me.lblStatus.Caption
    
    UpdateVisuals mCurrentStep, statusText
End Sub

'=========================================================
' RUTINA INTERNA DE DIBUJO
'=========================================================
Private Sub UpdateVisuals(ByVal step As Long, ByVal txt As String)
    Dim pct As Double
    
    ' Calcular porcentaje (0.0 a 1.0)
    pct = step / mMaxSteps
    
    ' Actualizar textos
    Me.lblStatus.Caption = txt
    Me.lblPercent.Caption = Format(pct, "0%")
    
    ' Actualizar ancho de la barra
    Me.lblProgressBar.Width = pct * mMaxBarWidth
    
    ' IMPORTANTE: Forzar a Windows a redibujar el formulario ahora mismo
    Me.Repaint
    DoEvents ' Permite que el SO respire un milisegundo
End Sub
