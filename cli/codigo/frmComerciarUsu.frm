VERSION 5.00
Begin VB.Form frmComerciarUsu 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   6720
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6300
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   448
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      TabIndex        =   0
      Height          =   480
      Left            =   345
      Top             =   735
      Width           =   480
   End
   Begin VB.Label lblEstadoResp 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Esperando respuesta..."
      ForeColor       =   &H0082E1FF&
      Visible         =   0   'False
      Height          =   255
      Left            =   1050
      Top             =   870
      Width           =   3540
   End
   Begin VB.ListBox List2 
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
      TabIndex        =   2
      Height          =   3750
      Left            =   300
      Top             =   1890
      Width           =   2640
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00F0E6E2&
      Alignment       =   2  'Center
      Caption         =   "Cantidad: 0"
      Height          =   240
      Left            =   300
      Top             =   5760
      Width           =   2640
   End
   Begin VB.OptionButton optQue 
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
      Caption         =   "Objeto"
      Index           =   0
      Value           =   -1  'True
      Height          =   240
      Left            =   3480
      Top             =   1905
      Width           =   1050
   End
   Begin VB.OptionButton optQue 
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
      Caption         =   "Oro"
      Index           =   1
      Height          =   240
      Left            =   4770
      Top             =   1905
      Width           =   900
   End
   Begin VB.ListBox List1 
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
      TabIndex        =   7
      Height          =   3360
      Left            =   3360
      Top             =   2220
      Width           =   2640
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00F0E6E2&
      Alignment       =   1  'Right Justify
      Caption         =   "Cantidad:"
      Height          =   240
      Left            =   3330
      Top             =   5760
      Width           =   1290
   End
   Begin VB.TextBox txtCant 
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
      BorderStyle     =   0  'None
      Alignment       =   2  'Center
      Text            =   "1"
      Height          =   240
      Left            =   4710
      Top             =   5760
      Width           =   1230
   End
   Begin VB.CommandButton cmdOfrecer 
      Caption         =   "Ofrecer"
      Visible         =   0   'False
      Height          =   150
      Left            =   0
      Top             =   0
      Width           =   150
   End
   Begin VB.CommandButton cmdAceptar 
      Caption         =   "Aceptar"
      Enabled         =   0   'False
      Visible         =   0   'False
      Height          =   150
      Left            =   0
      Top             =   0
      Width           =   150
   End
   Begin VB.CommandButton cmdRechazar 
      Caption         =   "Rechazar"
      Enabled         =   0   'False
      Visible         =   0   'False
      Height          =   150
      Left            =   0
      Top             =   0
      Width           =   150
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cerrar"
      Visible         =   0   'False
      Height          =   150
      Left            =   0
      Top             =   0
      Width           =   150
   End
   Begin VB.Image imgCerrar 
      Height          =   390
      Left            =   4680
      MousePointer    =   99  'Custom
      Top             =   780
      Width           =   1260
   End
   Begin VB.Image imgOfrecer 
      Height          =   390
      Left            =   3360
      MousePointer    =   99  'Custom
      Top             =   6090
      Width           =   2640
   End
   Begin VB.Image imgAceptar 
      Height          =   390
      Left            =   300
      MousePointer    =   99  'Custom
      Top             =   6090
      Width           =   1290
   End
   Begin VB.Image imgRechazar 
      Height          =   390
      Left            =   1650
      MousePointer    =   99  'Custom
      Top             =   6090
      Width           =   1290
   End
End
Attribute VB_Name = "frmComerciarUsu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'
'
'[Alejo]

Private Sub cmdAceptar_Click()
Call SendData("COMUSUOK")
End Sub

Private Sub cmdOfrecer_Click()

If optQue(0).value = True Then
    If List1.ListIndex < 0 Then Exit Sub
    If List1.ItemData(List1.ListIndex) <= 0 Then Exit Sub
    
    If Val(txtCant.Text) > List1.ItemData(List1.ListIndex) Or _
        Val(txtCant.Text) <= 0 Then Exit Sub
ElseIf optQue(1).value = True Then
    If Val(txtCant.Text) > UserGLD Then Exit Sub
End If

If optQue(0).value = True Then
    Call SendData("OFRECER" & List1.ListIndex + 1 & "," & Trim(Val(txtCant.Text)))
ElseIf optQue(1).value = True Then
    Call SendData("OFRECER" & FLAGORO & "," & Trim(Val(txtCant.Text)))
Else
    Exit Sub
End If

lblEstadoResp.Visible = True

End Sub

Private Sub cmdRechazar_Click()
Call SendData("COMUSUNO")
End Sub

Private Sub Command2_Click()
Call SendData("FINCOMUSU")

End Sub

Private Sub Form_Deactivate()
Me.SetFocus
Picture1.SetFocus

End Sub

Private Sub Form_Load()
    lblEstadoResp.Visible = False
    Me.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\intercambio.jpg")
    Call PintarBotones("")
End Sub

' Encendido: el boton que esta bajo el raton
Private Sub PintarBotones(ByVal Encendido As String)
    Static Pintado As String
    Dim Estado As String

    Estado = "." & Encendido & cmdAceptar.Enabled
    If Estado = Pintado And imgCerrar.Picture <> 0 Then Exit Sub
    Pintado = Estado
    Call Pintar(imgCerrar, "cerrar", Encendido, True)
    Call Pintar(imgOfrecer, "ofrecer", Encendido, True)
    Call Pintar(imgAceptar, "aceptar", Encendido, cmdAceptar.Enabled)
    Call Pintar(imgRechazar, "rechazar", Encendido, cmdRechazar.Enabled)
End Sub

Private Sub Pintar(Img As Image, ByVal Nombre As String, ByVal Encendido As String, ByVal Activo As Boolean)
    Dim Sufijo As String

    If Not Activo Then
        Sufijo = "_off"
    ElseIf Encendido = Nombre Then
        Sufijo = "_on"
    End If
    Img.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\" & Nombre & Sufijo & ".jpg")
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton And Y < 36 Then Call Auto_Drag(Me.hwnd)   ' se arrastra por el titulo
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PintarBotones("")
End Sub

Private Sub imgCerrar_Click()
    Call Command2_Click
End Sub

Private Sub imgOfrecer_Click()
    Call cmdOfrecer_Click
End Sub

Private Sub imgAceptar_Click()
    If cmdAceptar.Enabled Then Call cmdAceptar_Click
End Sub

Private Sub imgRechazar_Click()
    If cmdRechazar.Enabled Then Call cmdRechazar_Click
End Sub

Private Sub imgCerrar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PintarBotones("cerrar")
End Sub

Private Sub imgOfrecer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PintarBotones("ofrecer")
End Sub

Private Sub imgAceptar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PintarBotones("aceptar")
End Sub

Private Sub imgRechazar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PintarBotones("rechazar")
End Sub

Private Sub Form_LostFocus()
Me.SetFocus
Picture1.SetFocus

End Sub

Private Sub List1_Click()
DibujaGrh UserInventory(List1.ListIndex + 1).GrhIndex

End Sub

Public Sub DibujaGrh(Grh As Integer)
Dim SR As RECT, DR As RECT

SR.Left = 0
SR.Top = 0
SR.Right = 32
SR.Bottom = 32

DR.Left = 0
DR.Top = 0
DR.Right = 32
DR.Bottom = 32

Call DrawGrhtoHdc(Picture1.hWnd, Picture1.Hdc, Grh, SR, DR)

End Sub

Private Sub List2_Click()
If List2.ListIndex >= 0 Then
    DibujaGrh OtroInventario(List2.ListIndex + 1).GrhIndex
    Label3.Caption = "Cantidad: " & List2.ItemData(List2.ListIndex)
    cmdAceptar.Enabled = True
    cmdRechazar.Enabled = True
Else
    cmdAceptar.Enabled = False
    cmdRechazar.Enabled = False
End If

    Call PintarBotones("")
End Sub

Private Sub optQue_Click(Index As Integer)
Select Case Index
Case 0
    List1.Enabled = True
Case 1
    List1.Enabled = False
End Select

End Sub

Private Sub txtCant_KeyDown(KeyCode As Integer, Shift As Integer)
If Not (KeyCode >= 48 And KeyCode <= 57) Then
    KeyCode = 0
End If

End Sub

Private Sub txtCant_KeyPress(KeyAscii As Integer)
If Not (KeyAscii >= 48 And KeyAscii <= 57) Then
    KeyAscii = 0
End If

End Sub

'[/Alejo]

