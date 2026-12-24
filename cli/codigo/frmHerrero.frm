VERSION 5.00
Begin VB.Form frmHerrero 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Herrería"
   ClientHeight    =   8760
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7200
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmHerrero"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   584
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ListBox lstArmas 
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
      Height          =   2550
      Left            =   1425
      TabIndex        =   0
      Top             =   5115
      Width           =   4350
   End
   Begin VB.ListBox lstArmaduras 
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
      Height          =   2550
      Left            =   1425
      TabIndex        =   1
      Top             =   5115
      Visible         =   0   'False
      Width           =   4350
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   1380
      MousePointer    =   1
      Tag             =   "l_armas_143"
      Top             =   4440
      Width           =   2145
   End
   Begin VB.Image Command2 
      Height          =   480
      Left            =   3675
      MousePointer    =   1
      Tag             =   "l_armaduras_143"
      Top             =   4440
      Width           =   2145
   End
   Begin VB.Image Command4 
      Height          =   480
      Left            =   1380
      MousePointer    =   1
      Tag             =   "l_salir_143"
      Top             =   7950
      Width           =   2145
   End
   Begin VB.Image Command3 
      Height          =   480
      Left            =   3675
      MousePointer    =   1
      Tag             =   "l_construir_143"
      Top             =   7950
      Width           =   2145
   End
End
Attribute VB_Name = "frmHerrero"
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
lstArmaduras.Visible = False
lstArmas.Visible = True
End Sub

Private Sub Command2_Click()
lstArmaduras.Visible = True
lstArmas.Visible = False
End Sub

Private Sub Command3_Click()

On Error Resume Next

If lstArmas.Visible Then
 Call SendData("CNS" & ArmasHerrero(lstArmas.ListIndex))
Else
 Call SendData("CNS" & ArmadurasHerrero(lstArmaduras.ListIndex))
End If

Unload Me

End Sub

Private Sub Command4_Click()
Unload Me
End Sub

Private Sub Form_Deactivate()
On Error Resume Next     ' puede haber un aviso delante
Me.SetFocus
End Sub

Private Sub Form_Load()
    Call Vestir(Me)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        KeyAscii = 0
        Call Command4_Click
    ElseIf KeyAscii = vbKeyReturn Then
        KeyAscii = 0
        Call Command3_Click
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

Private Sub Command2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command2)
End Sub

Private Sub Command4_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command4_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command4)
End Sub

Private Sub Command3_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command3)
End Sub
