VERSION 5.00
Begin VB.Form frmGuildLeader 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Administración del clan"
   ClientHeight    =   8100
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8400
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmGuildLeader"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   540
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox guildslist 
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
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
      Height          =   1500
      Left            =   345
      TabIndex        =   0
      Top             =   1155
      Width           =   3690
   End
   Begin VB.ListBox members 
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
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
      Height          =   1500
      Left            =   4365
      TabIndex        =   1
      Top             =   1155
      Width           =   3690
   End
   Begin VB.TextBox txtguildnews 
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
      Height          =   750
      Left            =   420
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   3840
      Width           =   5760
   End
   Begin VB.ListBox solicitudes 
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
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
      Height          =   1500
      Left            =   345
      TabIndex        =   3
      Top             =   5205
      Width           =   3690
   End
   Begin VB.Label Miembros 
      Appearance      =   0  'Flat
      BackStyle       =   0  'Transparent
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
      Height          =   255
      Left            =   390
      TabIndex        =   4
      Top             =   7500
      UseMnemonic     =   0   'False
      Width           =   3750
   End
   Begin VB.Image Command4 
      Height          =   480
      Left            =   300
      MousePointer    =   1
      Tag             =   "b_ver-clan_252"
      Top             =   2790
      Width           =   3780
   End
   Begin VB.Image Command2 
      Height          =   480
      Left            =   4320
      MousePointer    =   1
      Tag             =   "b_ver-miembro_252"
      Top             =   2790
      Width           =   3780
   End
   Begin VB.Image Command3 
      Height          =   480
      Left            =   6450
      MousePointer    =   1
      Tag             =   "b_actualizar_110"
      Top             =   3975
      Width           =   1650
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   300
      MousePointer    =   1
      Tag             =   "b_ver-solicitud_252"
      Top             =   6840
      Width           =   3780
   End
   Begin VB.Image Command5 
      Height          =   480
      Left            =   4320
      MousePointer    =   1
      Tag             =   "b_editar-codigo-y-descripcion_252"
      Top             =   5160
      Width           =   3780
   End
   Begin VB.Image Command6 
      Height          =   480
      Left            =   4320
      MousePointer    =   1
      Tag             =   "b_cambiar-la-web-del-clan_252"
      Top             =   5730
      Width           =   3780
   End
   Begin VB.Image Command7 
      Height          =   480
      Left            =   4320
      MousePointer    =   1
      Tag             =   "b_propuestas-de-paz_252"
      Top             =   6300
      Width           =   3780
   End
   Begin VB.Image Command8 
      Height          =   480
      Left            =   4320
      MousePointer    =   1
      Tag             =   "b_cerrar_252"
      Top             =   7350
      Width           =   3780
   End
End
Attribute VB_Name = "frmGuildLeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matías Fernando Pequeño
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
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez

Private Sub Command1_Click()

frmCharInfo.frmsolicitudes = True
Call SendData("1HRINFO<" & solicitudes.List(solicitudes.ListIndex))

'Unload Me

End Sub

Private Sub Command2_Click()

frmCharInfo.frmmiembros = True
Call SendData("1HRINFO<" & members.List(members.ListIndex))

'Unload Me

End Sub

Private Sub Command3_Click()

Dim k$

k$ = Replace(txtguildnews, vbCrLf, "º")

Call SendData("ACTGNEWS" & k$)

End Sub

Private Sub Command4_Click()

frmGuildBrief.EsLeader = True
Call SendData("CLANDETAILS" & guildslist.List(guildslist.ListIndex))

'Unload Me

End Sub

Private Sub Command5_Click()

Call frmGuildDetails.Show(vbModal, frmGuildLeader)

'Unload Me

End Sub

Private Sub Command6_Click()
Call frmGuildURL.Show(vbModeless, frmGuildLeader)
'Unload Me
End Sub

Private Sub Command7_Click()
Call SendData("ENVPROPP")
End Sub

Private Sub Command8_Click()
Unload Me
frmMain.SetFocus
End Sub


Public Sub ParseLeaderInfo(ByVal Data As String)

If Me.Visible Then Exit Sub

Dim r%, t%

r% = Val(ReadField(1, Data, Asc("¬")))

For t% = 1 To r%
    guildslist.AddItem ReadField(1 + t%, Data, Asc("¬"))
Next t%

r% = Val(ReadField(t% + 1, Data, Asc("¬")))
Miembros.Caption = "El clan cuenta con " & r% & " miembros."

Dim k%

For k% = 1 To r%
    members.AddItem ReadField(t% + 1 + k%, Data, Asc("¬"))
Next k%

txtguildnews = Replace(ReadField(t% + k% + 1, Data, Asc("¬")), "º", vbCrLf)

t% = t% + k% + 2

r% = Val(ReadField(t%, Data, Asc("¬")))

For k% = 1 To r%
    solicitudes.AddItem ReadField(t% + k%, Data, Asc("¬"))
Next k%

Me.Show vbModeless, frmMain

End Sub

Private Sub Form_Deactivate()
'Me.SetFocus
End Sub

Private Sub Form_Load()
    Call Vestir(Me)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        KeyAscii = 0
        Call Command8_Click
    End If
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Arrastrar(Me, Button, Y)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Apagar(Me)
End Sub

Private Sub Command4_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command4_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command4)
End Sub

Private Sub Command2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command2)
End Sub

Private Sub Command3_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command3)
End Sub

Private Sub Command1_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command1)
End Sub

Private Sub Command5_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command5_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command5)
End Sub

Private Sub Command6_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command6_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command6)
End Sub

Private Sub Command7_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command7_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command7)
End Sub

Private Sub Command8_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command8_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command8)
End Sub
