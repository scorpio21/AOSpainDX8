VERSION 5.00
Begin VB.Form frmComerciar 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   7290
   ClientLeft      =   45
   ClientTop       =   45
   ClientWidth     =   6930
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   486
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   462
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox cantidad 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3090
      TabIndex        =   9
      Text            =   "1"
      Top             =   6825
      Width           =   1065
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
      BorderStyle     =   0  'None
      Alignment       =   2  'Center
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      FillStyle       =   0  'Solid
      Height          =   480
      Left            =   390
      ScaleHeight     =   540
      ScaleWidth      =   495
      TabIndex        =   3
      Top             =   825
      Width           =   480
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
   End
   Begin VB.CommandButton Command2 
      Caption         =   "OK"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   6195
      MouseIcon       =   "frmComerciar.frx":0000
      MousePointer    =   99  'Custom
      TabIndex        =   2
      Top             =   6780
      Width           =   465
   End
   Begin VB.Image imgSalir 
      Height          =   390
      Left            =   5430
      MousePointer    =   99  'Custom
      Top             =   6750
      Width           =   1200
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3900
      Index           =   1
      Left            =   3720
      TabIndex        =   1
      Top             =   2100
      Width           =   2850
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
   End
   Begin VB.ListBox List1 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3900
      Index           =   0
      Left            =   360
      TabIndex        =   0
      Top             =   2100
      Width           =   2850
      Appearance      =   0  'Flat
      BackColor       =   &H000D0909&
      ForeColor       =   &H00F0E6E2&
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   195
      Left            =   2265
      TabIndex        =   10
      Top             =   6750
      Width           =   645
   End
   Begin VB.Image Image1 
      Height          =   420
      Index           =   1
      Left            =   3720
      MouseIcon       =   "frmComerciar.frx":0152
      MousePointer    =   99  'Custom
      Tag             =   "1"
      Top             =   6180
      Width           =   2850
   End
   Begin VB.Image Image1 
      Height          =   420
      Index           =   0
      Left            =   360
      MouseIcon       =   "frmComerciar.frx":02A4
      MousePointer    =   99  'Custom
      Tag             =   "1"
      Top             =   6180
      Width           =   2850
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      ForeColor       =   &H000000FF&
      Height          =   195
      Index           =   3
      Left            =   4200
      TabIndex        =   8
      Top             =   1230
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      ForeColor       =   &H000000FF&
      Height          =   195
      Index           =   4
      Left            =   4200
      TabIndex        =   7
      Top             =   960
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      ForeColor       =   &H000000FF&
      Height          =   195
      Index           =   2
      Left            =   2280
      TabIndex        =   6
      Top             =   1230
      Width           =   45
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      ForeColor       =   &H000000FF&
      Height          =   195
      Index           =   1
      Left            =   1950
      TabIndex        =   5
      Top             =   945
      Width           =   45
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      ForeColor       =   &H000000FF&
      Height          =   195
      Index           =   0
      Left            =   1110
      TabIndex        =   4
      Top             =   690
      Width           =   45
   End
End
Attribute VB_Name = "frmComerciar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Marquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matias Fernando Pequeño
'
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 numero 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Codigo Postal 1900
'Pablo Ignacio Marquez



Option Explicit

'[CODE]:MatuX
'
'    Le puse el iconito de la manito a los botones ^_^ y
'   le puse borde a la ventana.
'
'[END]'

'<-------------------------NUEVO-------------------------->
'<-------------------------NUEVO-------------------------->
'<-------------------------NUEVO-------------------------->
Public LastIndex1 As Integer
Public LastIndex2 As Integer




Private Sub cantidad_Change()
If Val(cantidad.Text) < 0 Then
    cantidad.Text = 1
End If

If Val(cantidad.Text) > MAX_INVENTORY_OBJS Then
    cantidad.Text = 1
End If

End Sub

Private Sub cantidad_KeyPress(KeyAscii As Integer)
If (KeyAscii <> 8) Then
    If (KeyAscii <> 6) And (KeyAscii < 48 Or KeyAscii > 57) Then
        KeyAscii = 0
    End If
End If
End Sub

Private Sub Command2_Click()
SendData ("FINCOM")
End Sub



Private Sub Form_Deactivate()
Me.SetFocus
End Sub


Private Sub Form_Load()
    Dim i As Integer
    'Cargamos la interfase
    Me.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\comercio.jpg")
    Image1(0).Picture = LoadPicture(App.Path & "\Graficos\Interfaz\comprar.jpg")
    Image1(1).Picture = LoadPicture(App.Path & "\Graficos\Interfaz\vender.jpg")
    imgSalir.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\salir.jpg")
    imgSalir.MouseIcon = Image1(0).MouseIcon
    Command2.Visible = False
    Label2.Visible = False
    For i = 0 To 4
        Label1(i).Font.Name = "Tahoma"
        Label1(i).Font.Bold = True
        Label1(i).ForeColor = Choose(i + 1, RGB(255, 225, 130), RGB(255, 215, 80), RGB(230, 234, 245), RGB(170, 205, 255), RGB(170, 205, 255))
    Next i

End Sub


Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton And Y < 36 Then Call Auto_Drag(Me.hwnd)   ' se arrastra por el titulo
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call ApagarBotones
End Sub

Private Sub imgSalir_Click()
    Call PlayWaveDS(SND_WAV_CLICK)
    Call Command2_Click
End Sub

Private Sub imgSalir_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If imgSalir.Tag <> "on" Then
        Call ApagarBotones
        imgSalir.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\salir_on.jpg")
        imgSalir.Tag = "on"
    End If
End Sub

Private Sub ApagarBotones()
    If Image1(0).Tag = 0 Then
        Image1(0).Picture = LoadPicture(App.Path & "\Graficos\Interfaz\comprar.jpg")
        Image1(0).Tag = 1
    End If
    If Image1(1).Tag = 0 Then
        Image1(1).Picture = LoadPicture(App.Path & "\Graficos\Interfaz\vender.jpg")
        Image1(1).Tag = 1
    End If
    If imgSalir.Tag = "on" Then
        imgSalir.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\salir.jpg")
        imgSalir.Tag = ""
    End If
End Sub

Private Sub Image1_Click(Index As Integer)

Call PlayWaveDS(SND_WAV_CLICK)

If List1(Index).List(List1(Index).ListIndex) = "Nada" Or _
   List1(Index).ListIndex < 0 Then Exit Sub

Select Case Index
    Case 0
        frmComerciar.List1(0).SetFocus
        LastIndex1 = List1(0).ListIndex
        If UserGLD >= NPCInventory(List1(0).ListIndex + 1).Valor * Val(cantidad) Then
                SendData ("COMP" & "," & List1(0).ListIndex + 1 & "," & cantidad.Text)
                
        Else
            AddtoRichTextBox frmMain.RecTxt, "No tienes suficiente oro.", 2, 51, 223, 1, 1
            Exit Sub
        End If
   Case 1
        LastIndex2 = List1(1).ListIndex
        If UserInventory(List1(1).ListIndex + 1).Equipped = 0 Then
            SendData ("VEND" & "," & List1(1).ListIndex + 1 & "," & cantidad.Text)
        Else
            AddtoRichTextBox frmMain.RecTxt, "No podes vender el item porque lo estas usando.", 2, 51, 223, 1, 1
            Exit Sub
        End If
                
End Select
List1(0).Clear

List1(1).Clear

NPCInvDim = 0
End Sub

Private Sub Image1_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Image1(Index).Tag = 1 Then
        Call ApagarBotones
        Image1(Index).Picture = LoadPicture(App.Path & "\Graficos\Interfaz\" & IIf(Index = 0, "comprar", "vender") & "_on.jpg")
        Image1(Index).Tag = 0
    End If
End Sub

Private Sub list1_Click(Index As Integer)
Dim SR As RECT, DR As RECT

SR.Left = 0
SR.Top = 0
SR.Right = 32
SR.bottom = 32

DR.Left = 0
DR.Top = 0
DR.Right = 32
DR.bottom = 32

Label1(3).Visible = False
Label1(4).Visible = False

Select Case Index
    Case 0
        Label1(0).Caption = NPCInventory(List1(0).ListIndex + 1).Name
        Label1(1).Caption = NPCInventory(List1(0).ListIndex + 1).Valor
        Label1(2).Caption = NPCInventory(List1(0).ListIndex + 1).amount
        Select Case NPCInventory(List1(0).ListIndex + 1).OBJType
            Case 2
                Label1(3).Caption = "Max Golpe:" & NPCInventory(List1(0).ListIndex + 1).MaxHit
                Label1(4).Caption = "Min Golpe:" & NPCInventory(List1(0).ListIndex + 1).MinHit
                Label1(3).Visible = True
                Label1(4).Visible = True
            Case 3
                Label1(3).Visible = False
                Label1(4).Caption = "Defensa:" & NPCInventory(List1(0).ListIndex + 1).Def
                Label1(4).Visible = True
        End Select
        Call DrawGrhtoHdc(Picture1.hwnd, Picture1.hDC, NPCInventory(List1(0).ListIndex + 1).GrhIndex, SR, DR)
    Case 1
        Label1(0).Caption = UserInventory(List1(1).ListIndex + 1).Name
        Label1(1).Caption = UserInventory(List1(1).ListIndex + 1).Valor
        Label1(2).Caption = UserInventory(List1(1).ListIndex + 1).amount
        Select Case UserInventory(List1(1).ListIndex + 1).OBJType
            Case 2
                Label1(3).Caption = "Max Golpe:" & UserInventory(List1(1).ListIndex + 1).MaxHit
                Label1(4).Caption = "Min Golpe:" & UserInventory(List1(1).ListIndex + 1).MinHit
                Label1(3).Visible = True
                Label1(4).Visible = True
            Case 3
                Label1(3).Visible = False
                Label1(4).Caption = "Defensa:" & UserInventory(List1(1).ListIndex + 1).Def
                Label1(4).Visible = True
        End Select
        Call DrawGrhtoHdc(Picture1.hwnd, Picture1.hDC, UserInventory(List1(1).ListIndex + 1).GrhIndex, SR, DR)
End Select
Picture1.Refresh

End Sub
'<-------------------------NUEVO-------------------------->
'<-------------------------NUEVO-------------------------->
'<-------------------------NUEVO-------------------------->
Private Sub List1_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call ApagarBotones
End Sub
