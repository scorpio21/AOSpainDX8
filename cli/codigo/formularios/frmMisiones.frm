VERSION 5.00
Begin VB.Form frmMisiones 
   BackColor       =   &H00121314&
   BorderStyle     =   0  'None
   Caption         =   "Misiones"
   ClientHeight    =   6000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6300
   LinkTopic       =   "Form1"
   ScaleHeight     =   400
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ListBox lstMisiones 
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00E6E6E6&
      Height          =   1395
      IntegralHeight  =   0   'False
      Left            =   270
      TabIndex        =   0
      Top             =   660
      Width           =   5760
   End
   Begin VB.Label lblTexto 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00E6E6E6&
      Height          =   1020
      Left            =   420
      TabIndex        =   1
      Top             =   2610
      Width           =   5460
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblObjetivo 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H005AD6FA&
      Height          =   510
      Left            =   420
      TabIndex        =   2
      Top             =   3720
      Width           =   5460
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblPremio 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H0080E07E&
      Height          =   510
      Left            =   420
      TabIndex        =   3
      Top             =   4350
      Width           =   5460
      WordWrap        =   -1  'True
   End
   Begin VB.Image imgAccion 
      Height          =   450
      Left            =   270
      Top             =   5325
      Width           =   1800
   End
   Begin VB.Image imgComerciar 
      Height          =   450
      Left            =   2250
      Top             =   5325
      Width           =   1800
   End
   Begin VB.Image imgCerrar 
      Height          =   450
      Left            =   4230
      Top             =   5325
      Width           =   1800
   End
End
Attribute VB_Name = "frmMisiones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Ventana del NPC: sus misiones, para aceptar o entregar. La llena el servidor:
' MISC (vaciar), MISQ (una mision) y MISV (mostrar, con o sin boton Comerciar).

Private Const MAX_LISTA As Integer = 20

Private Ids(MAX_LISTA) As Integer
Private Estados(MAX_LISTA) As Integer       ' 0 nueva, 1 en curso, 2 para entregar, 3 bloqueada
Private Textos(MAX_LISTA) As String
Private Objetivos(MAX_LISTA) As String
Private Premios(MAX_LISTA) As String

Private Function Ruta(ByVal Nombre As String) As String
    Ruta = App.Path & "\Graficos\Interfaz\" & Nombre & ".jpg"
End Function

Private Sub Form_Load()
    Me.Picture = LoadPicture(Ruta("misiones"))
    imgComerciar.Picture = LoadPicture(Ruta("mis_comerciar"))
    imgCerrar.Picture = LoadPicture(Ruta("mis_cerrar"))
End Sub

Public Sub Vaciar()
    lstMisiones.Clear
    lblTexto.Caption = ""
    lblObjetivo.Caption = ""
    lblPremio.Caption = ""
    imgAccion.Visible = False
End Sub

' id^estado^nombre^texto^objetivo^premio
Public Sub Agregar(ByVal Datos As String)
    Dim p() As String
    Dim n As Integer

    p = Split(Datos, "^")
    If UBound(p) < 5 Or lstMisiones.ListCount > MAX_LISTA Then Exit Sub
    n = lstMisiones.ListCount
    Ids(n) = Val(p(0))
    Estados(n) = Val(p(1))
    Textos(n) = p(3)
    Objetivos(n) = p(4)
    Premios(n) = p(5)
    lstMisiones.AddItem Choose(Estados(n) + 1, "Nueva:  ", "En curso:  ", "Entregar:  ", "Bloqueada:  ") & p(2)
End Sub

Public Sub Mostrar(ByVal Comercia As Boolean)
    imgComerciar.Visible = Comercia
    If lstMisiones.ListCount = 0 Then
        If Not Comercia Then
            Unload Me
            Exit Sub
        End If
    Else
        lstMisiones.ListIndex = 0
    End If
    If Not Me.Visible Then Me.Show vbModeless, frmMain
End Sub

Private Sub lstMisiones_Click()
    Dim n As Integer
    n = lstMisiones.ListIndex
    If n < 0 Then Exit Sub
    lblTexto.Caption = Textos(n)
    lblTexto.ForeColor = IIf(Estados(n) = 3, &H808080, &HE6E6E6)
    lblObjetivo.Caption = IIf(Estados(n) = 3, "Falta: ", "Objetivo: ") & Objetivos(n)
    lblPremio.Caption = "Premio: " & Premios(n)
    imgAccion.Visible = (Estados(n) = 0 Or Estados(n) = 2)
    If Estados(n) = 0 Then imgAccion.Picture = LoadPicture(Ruta("mis_aceptar"))
    If Estados(n) = 2 Then imgAccion.Picture = LoadPicture(Ruta("mis_entregar"))
End Sub

Private Sub imgAccion_Click()
    Dim n As Integer
    n = lstMisiones.ListIndex
    If n < 0 Then Exit Sub
    imgAccion.Visible = False       ' hasta que conteste el servidor
    If Estados(n) = 0 Then Call SendData("ZQA" & Ids(n))
    If Estados(n) = 2 Then Call SendData("ZQE" & Ids(n))
End Sub

Private Sub imgComerciar_Click()
    Call SendData("ZQC")
    Unload Me
End Sub

Private Sub imgCerrar_Click()
    Unload Me
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton Then Call Auto_Drag(Me.hwnd)
End Sub
