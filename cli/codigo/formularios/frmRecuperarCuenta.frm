VERSION 5.00
Begin VB.Form frmRecuperarCuenta 
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "AOSpain"
   ClientHeight    =   4200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6300
   ControlBox      =   0   'False
   Icon            =   "frmRecuperarCuenta.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   280
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtNombre 
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   255
      Left            =   720
      TabIndex        =   0
      Top             =   1860
      Width           =   4860
   End
   Begin VB.TextBox txtMail 
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   255
      Left            =   720
      TabIndex        =   1
      Top             =   2700
      Width           =   4860
   End
   Begin VB.TextBox txtRespuesta 
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   255
      Left            =   720
      TabIndex        =   2
      Top             =   4380
      Visible         =   0   'False
      Width           =   4860
   End
   Begin VB.Label txtPregunta 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   450
      Left            =   600
      TabIndex        =   3
      Top             =   3465
      UseMnemonic     =   0   'False
      Visible         =   0   'False
      Width           =   5100
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   0
      Left            =   600
      Top             =   3330
      Width           =   2400
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   1
      Left            =   3300
      Top             =   3330
      Width           =   2400
   End
End
Attribute VB_Name = "frmRecuperarCuenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Recuperar una cuenta en dos pasos: cuenta y correo, y despues la respuesta secreta.
Option Explicit

Private Const CARPETA As String = "\Graficos\VentanasCuenta\"
Private Encendido As Integer
Private EnPasoDos As Boolean

Private Sub Form_Load()
    EnPasoDos = False
    Me.Picture = LoadPicture(App.Path & CARPETA & "Recuperar1.jpg")
    Encendido = -1
    Call Pintar(0, False)
    Call Pintar(1, False)
    If frmCuent.Visible = True Then Unload frmCuent
End Sub

' El correo es correcto: el servidor ha mandado la pregunta secreta.
Public Sub PasoDos(ByVal Pregunta As String)
    EnPasoDos = True
    Me.Height = 392 * Screen.TwipsPerPixelY
    Me.Top = (Screen.Height - Me.Height) \ 2
    Me.Picture = LoadPicture(App.Path & CARPETA & "Recuperar2.jpg")
    boton(0).Top = 334
    boton(1).Top = 334
    Encendido = -1
    Call Pintar(0, False)
    Call Pintar(1, False)
    txtNombre.Locked = True
    txtMail.Locked = True
    txtPregunta.Caption = Pregunta
    txtPregunta.Visible = True
    txtRespuesta.Visible = True
    On Error Resume Next    ' sin foco si hay un aviso delante
    txtRespuesta.SetFocus
End Sub

Private Function NombreBoton(ByVal Cual As Integer) As String
    NombreBoton = IIf(Cual = 0, "Cancelar", IIf(EnPasoDos, "Recuperar", "Siguiente"))
End Function

Private Sub Pintar(ByVal Cual As Integer, ByVal Vivo As Boolean)
    boton(Cual).Picture = LoadPicture(App.Path & CARPETA & NombreBoton(Cual) & IIf(Vivo, "_on", "") & ".jpg")
End Sub

Private Sub Encender(ByVal Cual As Integer)
    If Cual = Encendido Then Exit Sub
    If Encendido >= 0 Then Call Pintar(Encendido, False)
    Encendido = Cual
    If Cual >= 0 Then Call Pintar(Cual, True)
End Sub

Private Sub boton_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Index)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(-1)
End Sub

Private Sub boton_Click(Index As Integer)
    Call PlayWaveDS(SND_CLICK)
    If Index = 0 Then Call Cancelar Else Call Aceptar
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then KeyAscii = 0: Call Aceptar
    If KeyAscii = vbKeyEscape Then KeyAscii = 0: Call Cancelar
End Sub

Private Sub Cancelar()
    If frmMain.Socket1.Connected Then
        frmMain.Socket1.Disconnect
        frmMain.Socket1.Cleanup
    End If
    Unload Me
End Sub

Private Sub Aceptar()
    If txtNombre.Text = "" Or txtMail.Text = "" Or (EnPasoDos And txtRespuesta.Text = "") Then
        MsgBox "Rellena todos los datos.", vbExclamation
        Exit Sub
    End If
    If EnPasoDos Then
        Call SendData("REECUU" & txtNombre.Text & "," & txtRespuesta.Text)
    Else
        If Not ConectarSinEntrar() Then Exit Sub
        Call SendData("RECCUU" & txtNombre.Text & "," & txtMail.Text)
    End If
End Sub
