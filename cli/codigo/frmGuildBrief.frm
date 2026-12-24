VERSION 5.00
Begin VB.Form frmGuildBrief 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Detalles del clan"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11400
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmGuildBrief"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   760
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Desc 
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
      Height          =   660
      Left            =   570
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   7350
      Width           =   10260
   End
   Begin VB.Label nombre 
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
      Left            =   600
      TabIndex        =   1
      Top             =   3030
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label fundador 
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
      Left            =   600
      TabIndex        =   2
      Top             =   3285
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label creacion 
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
      Left            =   600
      TabIndex        =   3
      Top             =   3540
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label lider 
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
      Left            =   600
      TabIndex        =   4
      Top             =   3795
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label web 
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
      Left            =   600
      TabIndex        =   5
      Top             =   4050
      UseMnemonic     =   0   'False
      Width           =   4950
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
      Left            =   5850
      TabIndex        =   6
      Top             =   3030
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label eleccion 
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
      Left            =   5850
      TabIndex        =   7
      Top             =   3285
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label Oro 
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
      Left            =   5850
      TabIndex        =   8
      Top             =   3540
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label Enemigos 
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
      Left            =   5850
      TabIndex        =   9
      Top             =   3795
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label Aliados 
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
      Left            =   5850
      TabIndex        =   10
      Top             =   4050
      UseMnemonic     =   0   'False
      Width           =   4950
   End
   Begin VB.Label Codex 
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
      Index           =   0
      Left            =   600
      TabIndex        =   11
      Top             =   4800
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Label Codex 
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
      Index           =   1
      Left            =   600
      TabIndex        =   12
      Top             =   5055
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Label Codex 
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
      Index           =   2
      Left            =   600
      TabIndex        =   13
      Top             =   5310
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Label Codex 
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
      Index           =   3
      Left            =   600
      TabIndex        =   14
      Top             =   5565
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Label Codex 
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
      Index           =   4
      Left            =   600
      TabIndex        =   15
      Top             =   5820
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Label Codex 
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
      Index           =   5
      Left            =   600
      TabIndex        =   16
      Top             =   6075
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Label Codex 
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
      Index           =   6
      Left            =   600
      TabIndex        =   17
      Top             =   6330
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Label Codex 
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
      Index           =   7
      Left            =   600
      TabIndex        =   18
      Top             =   6585
      UseMnemonic     =   0   'False
      Width           =   10200
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   300
      MousePointer    =   1
      Tag             =   "l_cerrar_136"
      Top             =   8250
      Width           =   2040
   End
   Begin VB.Image Command3 
      Height          =   480
      Left            =   2490
      MousePointer    =   1
      Tag             =   "l_ofrecer-paz_136"
      Top             =   8250
      Width           =   2040
   End
   Begin VB.Image aliado 
      Height          =   480
      Left            =   4680
      MousePointer    =   1
      Tag             =   "l_declarar-aliado_136"
      Top             =   8250
      Width           =   2040
   End
   Begin VB.Image Guerra 
      Height          =   480
      Left            =   6870
      MousePointer    =   1
      Tag             =   "l_declarar-guerra_136"
      Top             =   8250
      Width           =   2040
   End
   Begin VB.Image Command2 
      Height          =   480
      Left            =   9060
      MousePointer    =   1
      Tag             =   "l_pedir-ingreso_136"
      Top             =   8250
      Width           =   2040
   End
End
Attribute VB_Name = "frmGuildBrief"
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

Public EsLeader As Boolean


Public Sub ParseGuildInfo(ByVal Buffer As String)

If Not EsLeader Then
    guerra.Visible = False
    aliado.Visible = False
    Command3.Visible = False
Else
    guerra.Visible = True
    aliado.Visible = True
    Command3.Visible = True
End If

Nombre.Caption = "Nombre: " & ReadField(1, Buffer, Asc("¬"))
fundador.Caption = "Fundador: " & ReadField(2, Buffer, Asc("¬"))
creacion.Caption = "Fecha de creación: " & ReadField(3, Buffer, Asc("¬"))
lider.Caption = "Líder: " & ReadField(4, Buffer, Asc("¬"))
web.Caption = "Web: " & ReadField(5, Buffer, Asc("¬"))
Miembros.Caption = "Miembros: " & ReadField(6, Buffer, Asc("¬"))
eleccion.Caption = "Días para elegir líder: " & ReadField(7, Buffer, Asc("¬"))
Oro.Caption = "Oro: " & ReadField(8, Buffer, Asc("¬"))
Enemigos.Caption = "Clanes enemigos: " & ReadField(9, Buffer, Asc("¬"))
aliados.Caption = "Clanes aliados: " & ReadField(10, Buffer, Asc("¬"))

Dim t%, k%
k% = Val(ReadField(11, Buffer, Asc("¬")))

For t% = 1 To k%
    Codex(t% - 1).Caption = ReadField(11 + t%, Buffer, Asc("¬"))
Next t%


Dim des$

des$ = ReadField(11 + t%, Buffer, Asc("¬"))

desc = Replace(des$, "º", vbCrLf)

Me.Show vbModeless, frmMain

End Sub

Private Sub aliado_Click()
Call SendData("DECALIAD" & Right(Nombre, Len(Nombre) - 8))
Unload Me
End Sub

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Command2_Click()

Call frmGuildSol.RecieveSolicitud(Right$(Nombre, Len(Nombre) - 8))
Call frmGuildSol.Show(vbModeless, frmGuildBrief)
'Unload Me

End Sub

Private Sub Command3_Click()
frmCommet.Nombre = Right(Nombre.Caption, Len(Nombre.Caption) - 8)
Call frmCommet.Show(vbModeless, frmGuildBrief)
'Unload Me
End Sub

Private Sub Guerra_Click()
Call SendData("DECGUERR" & Right(Nombre.Caption, Len(Nombre.Caption) - 8))
Unload Me
End Sub

Private Sub Form_Load()
    Call Vestir(Me)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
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

Private Sub Command3_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command3_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command3)
End Sub

Private Sub aliado_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub aliado_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, aliado)
End Sub

Private Sub Guerra_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Guerra_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Guerra)
End Sub

Private Sub Command2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command2_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command2)
End Sub
