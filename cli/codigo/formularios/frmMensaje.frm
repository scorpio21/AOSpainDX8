VERSION 5.00
Begin VB.Form frmMensaje 
   AutoRedraw      =   -1  'True
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "AOSpain"
   ClientHeight    =   2700
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6000
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   180
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   400
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Image Boton 
      Height          =   510
      Index           =   0
      Left            =   1950
      Top             =   1950
      Width           =   2100
   End
   Begin VB.Image Boton 
      Height          =   510
      Index           =   1
      Left            =   1950
      Top             =   1950
      Width           =   2100
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Palatino Linotype"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080D0F0&
      Height          =   360
      Left            =   300
      TabIndex        =   1
      Top             =   240
      Width           =   5400
   End
   Begin VB.Label msg 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   255
      Left            =   480
      TabIndex        =   0
      Top             =   930
      Width           =   5040
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "frmMensaje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Ventana de avisos y preguntas. Se usa desde modAvisos (MsgBox y Avisar).
Option Explicit

Public Respuesta As VbMsgBoxResult
Public Contestado As Boolean    ' ya no esta en pantalla
Public Pulsado As Boolean       ' lo ha cerrado el jugador

Private Const CARPETA As String = "\Graficos\Avisos\"
Private Const ANCHO As Integer = 400
Private Pregunta As Boolean
Private Encendido As Integer

Public Sub Preparar(ByVal Texto As String, ByVal Titulo As String, ByVal EsPregunta As Boolean)
    Dim Alto As Integer
    Pregunta = EsPregunta
    Contestado = False
    Respuesta = IIf(Pregunta, vbNo, vbOK)     ' si la cierran sin contestar
    Encendido = -1

    lblTitulo.Caption = Titulo
    msg.Caption = Texto
    Alto = msg.Height
    If Alto < 34 Then Alto = 34
    msg.Top = 62 + (Alto - msg.Height) \ 2
    Alto = 62 + Alto + 22                       ' donde empiezan los botones
    Me.Height = (Alto + 34 + 20) * Screen.TwipsPerPixelY
    Me.Move (Screen.Width - Me.Width) \ 2, (Screen.Height - Me.Height) \ 2

    boton(0).Move IIf(Pregunta, 48, 130), Alto
    boton(1).Move 212, Alto
    boton(1).Visible = Pregunta
    Call Pintar(0, False)
    If Pregunta Then Call Pintar(1, False)
    Call Marco(Alto + 34 + 20)
End Sub

Private Sub Marco(ByVal Alto As Integer)
    Const ORO As Long = &H54AAD6
    Const LILA As Long = &H6E3446
    Me.Cls
    Me.PaintPicture LoadPicture(App.Path & CARPETA & "Fondo.jpg"), 0, 0
    Me.Line (0, 0)-(ANCHO - 1, Alto - 1), ORO, B
    Me.Line (1, 1)-(ANCHO - 2, Alto - 2), ORO, B
    Me.Line (5, 5)-(ANCHO - 6, Alto - 6), LILA, B
    Me.Line (40, 46)-(ANCHO - 40, 46), ORO
End Sub

Private Sub Pintar(ByVal Cual As Integer, ByVal Vivo As Boolean)
    Dim Nombre As String
    Nombre = IIf(Pregunta, IIf(Cual = 0, "Si", "No"), "Aceptar")
    boton(Cual).Picture = LoadPicture(App.Path & CARPETA & Nombre & IIf(Vivo, "_on", "") & ".jpg")
End Sub

Private Sub Encender(ByVal Cual As Integer)
    If Cual = Encendido Then Exit Sub
    If Encendido >= 0 Then Call Pintar(Encendido, False)
    Encendido = Cual
    If Cual >= 0 Then Call Pintar(Cual, True)
End Sub

Private Sub Contestar(ByVal Que As VbMsgBoxResult)
    Respuesta = Que
    Pulsado = True
    Unload Me
End Sub

Private Sub boton_Click(Index As Integer)
    Call PlayWaveDS(SND_CLICK)
    If Pregunta Then
        Call Contestar(IIf(Index = 0, vbYes, vbNo))
    Else
        Call Contestar(vbOK)
    End If
End Sub

Private Sub boton_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Index)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(-1)
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then Call Contestar(IIf(Pregunta, vbYes, vbOK))
    If KeyCode = vbKeyEscape Then Call Contestar(IIf(Pregunta, vbNo, vbOK))
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Contestado = True
End Sub
