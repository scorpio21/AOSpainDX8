VERSION 5.00
Begin VB.Form frmEliminarCuenta 
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "AOSpain"
   ClientHeight    =   5880
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6300
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   392
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtCuenta 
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
   Begin VB.TextBox txtPass 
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
      IMEMode         =   3  'DISABLE
      Left            =   720
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   2700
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
      TabIndex        =   2
      Top             =   3540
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
      TabIndex        =   3
      Top             =   4380
      Width           =   4860
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   0
      Left            =   600
      Top             =   5010
      Width           =   2400
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   1
      Left            =   3300
      Top             =   5010
      Width           =   2400
   End
End
Attribute VB_Name = "frmEliminarCuenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Elimina una cuenta con todos sus personajes. El servidor comprueba los cuatro datos.
Option Explicit

Private Const CARPETA As String = "\Graficos\VentanasCuenta\"
Private Encendido As Integer

Private Sub Form_Load()
    Me.Picture = LoadPicture(App.Path & CARPETA & "Eliminar.jpg")
    Encendido = -1
    Call Pintar(0, False)
    Call Pintar(1, False)
End Sub

Private Function NombreBoton(ByVal Cual As Integer) As String
    NombreBoton = IIf(Cual = 0, "Cancelar", "Eliminar_b")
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
    If txtCuenta.Text = "" Or txtPass.Text = "" Or txtMail.Text = "" Or txtRespuesta.Text = "" Then
        MsgBox "Rellena los cuatro datos.", vbExclamation
        Exit Sub
    End If
    If MsgBox("¿Seguro que quieres eliminar la cuenta " & txtCuenta.Text & " con todos sus personajes?", vbYesNo + vbQuestion, "Eliminar cuenta") <> vbYes Then Exit Sub
    If Not ConectarSinEntrar() Then Exit Sub
    ' BRCU cuenta,(vacio),clave,correo,respuesta. Si acierta, el servidor contesta BRCUOK
    Call SendData("BRCU" & txtCuenta.Text & ",," & txtPass.Text & "," & txtMail.Text & "," & txtRespuesta.Text)
End Sub
