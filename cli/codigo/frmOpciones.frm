VERSION 5.00
Begin VB.Form frmOpciones 
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Opciones"
   ClientHeight    =   5880
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6300
   ControlBox      =   0   'False
   Icon            =   "frmOpciones.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   392
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   420
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Shape mando 
      BackColor       =   &H00F0D6E2&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0080D0F0&
      Height          =   285
      Index           =   0
      Left            =   4800
      Top             =   1095
      Width           =   150
   End
   Begin VB.Shape nivel 
      BackColor       =   &H00C0508C&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   0
      Left            =   2115
      Top             =   1170
      Width           =   2820
   End
   Begin VB.Label valor 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "100%"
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
      Height          =   240
      Index           =   0
      Left            =   5040
      TabIndex        =   0
      Top             =   1125
      Width           =   660
   End
   Begin VB.Shape mando 
      BackColor       =   &H00F0D6E2&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0080D0F0&
      Height          =   285
      Index           =   1
      Left            =   4800
      Top             =   1695
      Width           =   150
   End
   Begin VB.Shape nivel 
      BackColor       =   &H00C0508C&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   1
      Left            =   2115
      Top             =   1770
      Width           =   2820
   End
   Begin VB.Label valor 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "100%"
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
      Height          =   240
      Index           =   1
      Left            =   5040
      TabIndex        =   1
      Top             =   1725
      Width           =   660
   End
   Begin VB.Shape mando 
      BackColor       =   &H00F0D6E2&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0080D0F0&
      Height          =   285
      Index           =   2
      Left            =   4800
      Top             =   2295
      Width           =   150
   End
   Begin VB.Shape nivel 
      BackColor       =   &H00C0508C&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   2
      Left            =   2115
      Top             =   2370
      Width           =   2820
   End
   Begin VB.Label valor 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "100%"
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
      Height          =   240
      Index           =   2
      Left            =   5040
      TabIndex        =   2
      Top             =   2325
      Width           =   660
   End
   Begin VB.Shape mando 
      BackColor       =   &H00F0D6E2&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0080D0F0&
      Height          =   285
      Index           =   3
      Left            =   4800
      Top             =   2895
      Width           =   150
   End
   Begin VB.Shape nivel 
      BackColor       =   &H00C0508C&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   3
      Left            =   2115
      Top             =   2970
      Width           =   2820
   End
   Begin VB.Label valor 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "100%"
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
      Height          =   240
      Index           =   3
      Left            =   5040
      TabIndex        =   3
      Top             =   2925
      Width           =   660
   End
   Begin VB.Shape mando 
      BackColor       =   &H00F0D6E2&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0080D0F0&
      Height          =   285
      Index           =   4
      Left            =   4800
      Top             =   3495
      Width           =   150
   End
   Begin VB.Shape nivel 
      BackColor       =   &H00C0508C&
      BackStyle       =   1  'Opaque
      BorderStyle     =   0  'Transparent
      Height          =   135
      Index           =   4
      Left            =   2115
      Top             =   3570
      Width           =   2820
   End
   Begin VB.Label valor 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "100%"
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
      Height          =   240
      Index           =   4
      Left            =   5040
      TabIndex        =   4
      Top             =   3525
      Width           =   660
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   0
      Left            =   600
      Top             =   4200
      Width           =   2400
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   1
      Left            =   3300
      Top             =   4200
      Width           =   2400
   End
   Begin VB.Image boton 
      Height          =   540
      Index           =   2
      Left            =   600
      Top             =   4980
      Width           =   5100
   End
End
Attribute VB_Name = "frmOpciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Marquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matias Fernando Peque�o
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

Private Const CARPETA As String = "\Graficos\Opciones\"
Private Const BARRA_X As Single = 141
Private Const BARRA_ANCHO As Single = 188
Private Encendido As Integer
Private Moviendo As Integer     ' barra que se arrastra, -1 si ninguna

Private Sub Form_Load()
    Dim i As Integer
    Me.Picture = LoadPicture(App.Path & CARPETA & "Opciones.jpg")
    Encendido = -1
    Moviendo = -1
    For i = 0 To 4
        Call PintarBarra(i)
    Next i
End Sub

Private Sub Form_Activate()     ' la tecla M tambien cambia la musica
    Dim i As Integer
    For i = 0 To 2
        Call Pintar(i, False)
    Next i
End Sub

Private Sub Pintar(ByVal Cual As Integer, ByVal Vivo As Boolean)
    Dim Nombre As String
    Select Case Cual
        Case 0: Nombre = IIf(Musica = 0, "Musica_si", "Musica_no")
        Case 1: Nombre = IIf(Fx = 0, "Efectos_si", "Efectos_no")
        Case 2: Nombre = "Cerrar"
    End Select
    boton(Cual).Picture = LoadPicture(App.Path & CARPETA & Nombre & IIf(Vivo, "_on", "") & ".jpg")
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

Private Sub boton_Click(Index As Integer)
    Call PlayWaveDS(SND_WAV_CLICK)
    Select Case Index
        Case 0
            Call AlternarMusica
        Case 1
            Fx = IIf(Fx = 0, 1, 0)
            Opciones.Audio = IIf(Fx = 0, 1, 0)
        Case 2
            Me.Visible = False
            Exit Sub
    End Select
    Call Pintar(Index, True)
End Sub

Private Sub PintarBarra(ByVal Cual As Integer)
    nivel(Cual).Width = BARRA_ANCHO * VolSonido(Cual) / 100
    mando(Cual).Left = BARRA_X - 5 + BARRA_ANCHO * VolSonido(Cual) / 100
    valor(Cual).Caption = VolSonido(Cual) & "%"
End Sub

Private Sub MoverBarra(ByVal X As Single)
    Dim v As Single
    v = (X - BARRA_X) * 100 / BARRA_ANCHO
    If v < 0 Then v = 0
    If v > 100 Then v = 100
    VolSonido(Moviendo) = v
    Call PintarBarra(Moviendo)
    Sound.Volumenes_Aplicar
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Integer
    If Button <> vbLeftButton Then Exit Sub
    For i = 0 To 4
        If Abs(Y - (82 + i * 40)) <= 12 And X >= BARRA_X - 8 And X <= BARRA_X + BARRA_ANCHO + 8 Then
            Moviendo = i
            Call MoverBarra(X)
        End If
    Next i
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(-1)
    If Moviendo >= 0 Then Call MoverBarra(X)
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Moviendo < 0 Then Exit Sub
    Call GuardarVolumenes
    ' una muestra de como queda
    If Moviendo = vsEfectos Then Call PlayWaveDS("10.wav")
    If Moviendo = vsVoces Then Call Sound.Voz_Play("comerciante")
    Moviendo = -1
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then KeyAscii = 0: Me.Visible = False
End Sub

Private Sub Form_Deactivate()
    Me.Visible = False
End Sub
