VERSION 5.00
Begin VB.Form frmGuildAdm 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Clanes"
   ClientHeight    =   8700
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6900
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmGuildAdm"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   580
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   460
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox GuildsList 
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
      Height          =   2970
      Left            =   1245
      TabIndex        =   0
      Top             =   4755
      Width           =   4410
   End
   Begin VB.Image Command3 
      Height          =   480
      Left            =   1350
      MousePointer    =   1
      Tag             =   "l_cerrar_135"
      Top             =   7950
      Width           =   2025
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   3525
      MousePointer    =   1
      Tag             =   "l_detalles_135"
      Top             =   7950
      Width           =   2025
   End
End
Attribute VB_Name = "frmGuildAdm"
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

'If GuildsList.ListIndex = 0 Then Exit Sub
Call SendData("CLANDETAILS" & guildslist.List(guildslist.ListIndex))

End Sub

Private Sub Command3_Click()
Unload Me
End Sub

Public Sub ParseGuildList(ByVal Rdata As String)

Dim j As Integer, k As Integer

k = CInt(ReadField(1, Rdata, 44))

For j = 1 To k
    guildslist.AddItem ReadField(1 + j, Rdata, 44)
Next j

Me.Show

End Sub

Private Sub Form_Load()
    Call Vestir(Me)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        KeyAscii = 0
        Call Command3_Click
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
