VERSION 5.00
Begin VB.Form frmCambiarPass 
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Cambiar contraseña"
   ClientHeight    =   6720
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6300
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   448
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      TabIndex        =   4
      Top             =   1800
      UseMnemonic     =   0   'False
      Width           =   5100
   End
   Begin VB.TextBox respuesta 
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
      Top             =   2700
      Width           =   4860
   End
   Begin VB.TextBox passant 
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
      Top             =   3540
      Width           =   4860
   End
   Begin VB.TextBox newpass 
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
      TabIndex        =   2
      Top             =   4380
      Width           =   4860
   End
   Begin VB.TextBox repnewpass 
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
      TabIndex        =   3
      Top             =   5220
      Width           =   4860
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   0
      Left            =   600
      Top             =   5850
      Width           =   2400
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   1
      Left            =   3300
      Top             =   5850
      Width           =   2400
   End
End
Attribute VB_Name = "frmCambiarPass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Cambia la clave de la cuenta en la que se ha entrado. TCP.bas pone la pregunta secreta
' y cierra la ventana cuando el servidor confirma el cambio.
Option Explicit

Private Const CARPETA As String = "\Graficos\VentanasCuenta\"
Private Encendido As Integer

Private Sub Form_Load()
    Me.Picture = LoadPicture(App.Path & CARPETA & "Cambiar.jpg")
    Encendido = -1
    Call Pintar(0, False)
    Call Pintar(1, False)
End Sub

Private Function NombreBoton(ByVal Cual As Integer) As String
    NombreBoton = IIf(Cual = 0, "Cancelar", "Cambiar_b")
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
    If Index = 0 Then Unload Me Else Call Aceptar
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then KeyAscii = 0: Call Aceptar
    If KeyAscii = vbKeyEscape Then KeyAscii = 0: Unload Me
End Sub

Private Sub Aceptar()
    Dim Falta As String

    ' los datos viajan separados por comas
    If txtPregunta.Caption = "" Then
        Falta = "Espera un momento: aún no ha llegado tu pregunta secreta."
    ElseIf respuesta.Text = "" Or passant.Text = "" Or newpass.Text = "" Or repnewpass.Text = "" Then
        Falta = "Rellena los cuatro datos."
    ElseIf Len(newpass.Text) < 6 Then
        Falta = "La contraseña nueva debe tener al menos 6 caracteres."
    ElseIf InStr(newpass.Text, ",") > 0 Then
        Falta = "La contraseña nueva no puede llevar comas."
    ElseIf newpass.Text <> repnewpass.Text Then
        Falta = "Las dos contraseñas nuevas no coinciden."
    ElseIf newpass.Text = passant.Text Then
        Falta = "La contraseña nueva es igual que la actual."
    End If
    If Falta <> "" Then
        MsgBox Falta, vbExclamation
        Exit Sub
    End If
    Call SendData("REPASS" & nombrecuent & "," & txtPregunta.Caption & "," & respuesta.Text & "," & passant.Text & "," & newpass.Text & "," & repnewpass.Text)
End Sub
