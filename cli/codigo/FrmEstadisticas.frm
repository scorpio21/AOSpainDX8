VERSION 5.00
Begin VB.Form frmEstadisticas 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Estadísticas"
   ClientHeight    =   7050
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   9150
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmEstadisticas"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   470
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   610
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label Atri 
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
      Left            =   540
      TabIndex        =   0
      Top             =   1260
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Atri 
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
      Left            =   540
      TabIndex        =   1
      Top             =   1530
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Atri 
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
      Left            =   540
      TabIndex        =   2
      Top             =   1800
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Atri 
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
      Left            =   540
      TabIndex        =   3
      Top             =   2070
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Atri 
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
      Left            =   540
      TabIndex        =   4
      Top             =   2340
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Label4 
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
      Left            =   540
      TabIndex        =   5
      Top             =   3240
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Label4 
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
      Left            =   540
      TabIndex        =   6
      Top             =   3615
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Label4 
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
      Left            =   540
      TabIndex        =   7
      Top             =   3990
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Label4 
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
      Left            =   540
      TabIndex        =   8
      Top             =   4365
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Label4 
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
      Left            =   540
      TabIndex        =   9
      Top             =   4740
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Label4 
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
      Left            =   540
      TabIndex        =   10
      Top             =   5115
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Label4 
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
      Left            =   540
      TabIndex        =   11
      Top             =   5490
      UseMnemonic     =   0   'False
      Width           =   2550
   End
   Begin VB.Label Skills 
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
      Left            =   3630
      TabIndex        =   12
      Top             =   1290
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Left            =   3630
      TabIndex        =   13
      Top             =   1710
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Left            =   3630
      TabIndex        =   14
      Top             =   2130
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Left            =   3630
      TabIndex        =   15
      Top             =   2550
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Left            =   3630
      TabIndex        =   16
      Top             =   2970
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Left            =   3630
      TabIndex        =   17
      Top             =   3390
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Left            =   3630
      TabIndex        =   18
      Top             =   3810
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   8
      Left            =   3630
      TabIndex        =   19
      Top             =   4230
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   9
      Left            =   3630
      TabIndex        =   20
      Top             =   4650
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   10
      Left            =   3630
      TabIndex        =   21
      Top             =   5070
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   11
      Left            =   3630
      TabIndex        =   22
      Top             =   5490
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   12
      Left            =   6240
      TabIndex        =   23
      Top             =   1290
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   13
      Left            =   6240
      TabIndex        =   24
      Top             =   1710
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   14
      Left            =   6240
      TabIndex        =   25
      Top             =   2130
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   15
      Left            =   6240
      TabIndex        =   26
      Top             =   2550
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   16
      Left            =   6240
      TabIndex        =   27
      Top             =   2970
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   17
      Left            =   6240
      TabIndex        =   28
      Top             =   3390
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   18
      Left            =   6240
      TabIndex        =   29
      Top             =   3810
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   19
      Left            =   6240
      TabIndex        =   30
      Top             =   4230
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   20
      Left            =   6240
      TabIndex        =   31
      Top             =   4650
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   21
      Left            =   6240
      TabIndex        =   32
      Top             =   5070
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Label Skills 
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
      Index           =   22
      Left            =   6240
      TabIndex        =   33
      Top             =   5490
      UseMnemonic     =   0   'False
      Width           =   2460
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   3450
      MousePointer    =   1
      Tag             =   "b_cerrar_150"
      Top             =   6300
      Width           =   2250
   End
End
Attribute VB_Name = "frmEstadisticas"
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


Option Explicit

Private Sub Command1_Click()
Unload Me
End Sub

Private Sub Form_Deactivate()
Me.Visible = False
End Sub


Public Sub Iniciar_Labels()
'Iniciamos los labels con los valores de los atributos y los skills
Dim i As Integer
For i = 1 To NUMATRIBUTOS
    Atri(i).Caption = AtributosNames(i) & ": " & UserAtributos(i)
Next
For i = 1 To NUMSKILLS
    Skills(i).Caption = SkillsNames(i) & ": " & UserSkills(i)
Next


Label4(1).Caption = "Asesino: " & UserReputacion.AsesinoRep
Label4(2).Caption = "Bandido: " & UserReputacion.BandidoRep
Label4(3).Caption = "Burgués: " & UserReputacion.BurguesRep
Label4(4).Caption = "Ladrón: " & UserReputacion.LadronesRep
Label4(5).Caption = "Noble: " & UserReputacion.NobleRep
Label4(6).Caption = "Plebe: " & UserReputacion.PlebeRep

If UserReputacion.Promedio < 0 Then
    Label4(7).ForeColor = &H6070F0
    Label4(7).Caption = "Estado: CRIMINAL"
Else
    Label4(7).ForeColor = &HF0D6E2
    Label4(7).Caption = "Estado: Ciudadano"
End If

End Sub

Private Sub Form_Load()
    Call Vestir(Me)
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
