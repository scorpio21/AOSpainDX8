VERSION 5.00
Begin VB.Form frmayuda 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Ayuda"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9600
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmayuda"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   3150
      Left            =   720
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   4830
      Width           =   8160
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   3675
      MousePointer    =   1
      Tag             =   "l_cerrar_150"
      Top             =   8250
      Width           =   2250
   End
End
Attribute VB_Name = "frmayuda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Load()
    Call Vestir(Me)
    Dim T As String
    T = T & "/AYUDA: los comandos principales para empezar a jugar." & vbCrLf
    T = T & "/GM: llama a un Game Master para una pregunta, una sugerencia o avisar de un fallo." & vbCrLf
    T = T & "/MEDITAR: recupera el maná que gastan los hechizos." & vbCrLf
    T = T & "/DESCANSAR: recupera energía si estás frente a una fogata." & vbCrLf
    T = T & "/CURAR: haz clic antes en un sacerdote y te llenará la vida." & vbCrLf
    T = T & "/RESUCITAR: si estás muerto, haz clic en un sacerdote y revivirás." & vbCrLf
    T = T & "/EST: muestra la posición, el estado y las estadísticas de tu personaje." & vbCrLf
    T = T & "/ONLINE: cuántos jugadores hay conectados y sus nombres." & vbCrLf
    T = T & "/MSGCLAN: habla con los miembros de tu clan." & vbCrLf
    T = T & "/ONLINECLAN: los miembros de tu clan que están conectados." & vbCrLf
    T = T & "/MUERTES: cuántos ciudadanos, criminales y criaturas has matado." & vbCrLf
    T = T & "/COMERCIAR: haz clic en un jugador o un vendedor para comerciar con él." & vbCrLf
    T = T & "\NOMBRE mensaje: mensaje privado a un personaje cercano." & vbCrLf
    Text1.Text = T
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        KeyAscii = 0
        Call Command1_Click
    ElseIf KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Call Command1_Click
    End If
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Arrastrar(Me, Button, Y)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Apagar(Me)
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command1)
End Sub
