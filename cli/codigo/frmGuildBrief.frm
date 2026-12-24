VERSION 5.00
Begin VB.Form frmGuildBrief 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Detalles del clan"
   ClientHeight    =   8850
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10200
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmGuildBrief"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   590
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   680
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
      Height          =   960
      Left            =   420
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   6840
      Width           =   9360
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
      Left            =   450
      TabIndex        =   1
      Top             =   960
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   2
      Top             =   1215
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   3
      Top             =   1470
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   4
      Top             =   1725
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   5
      Top             =   1980
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   6
      Top             =   2235
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   7
      Top             =   2490
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   8
      Top             =   2745
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   9
      Top             =   3000
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   10
      Top             =   3255
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   11
      Top             =   4170
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   12
      Top             =   4425
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   13
      Top             =   4680
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   14
      Top             =   4935
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   15
      Top             =   5190
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   16
      Top             =   5445
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   17
      Top             =   5700
      UseMnemonic     =   0   'False
      Width           =   9300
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
      Left            =   450
      TabIndex        =   18
      Top             =   5955
      UseMnemonic     =   0   'False
      Width           =   9300
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   300
      MousePointer    =   1
      Tag             =   "b_cerrar_120"
      Top             =   8100
      Width           =   1800
   End
   Begin VB.Image Command3 
      Height          =   480
      Left            =   2250
      MousePointer    =   1
      Tag             =   "b_ofrecer-paz_120"
      Top             =   8100
      Width           =   1800
   End
   Begin VB.Image aliado 
      Height          =   480
      Left            =   4200
      MousePointer    =   1
      Tag             =   "b_declarar-aliado_120"
      Top             =   8100
      Width           =   1800
   End
   Begin VB.Image Guerra 
      Height          =   480
      Left            =   6150
      MousePointer    =   1
      Tag             =   "b_declarar-guerra_120"
      Top             =   8100
      Width           =   1800
   End
   Begin VB.Image Command2 
      Height          =   480
      Left            =   8100
      MousePointer    =   1
      Tag             =   "b_pedir-ingreso_120"
      Top             =   8100
      Width           =   1800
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
