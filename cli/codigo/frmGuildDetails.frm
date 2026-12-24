VERSION 5.00
Begin VB.Form frmGuildDetails 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Descripción y código del clan"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10800
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmGuildDetails"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   720
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtDesc 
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
      Height          =   600
      Left            =   720
      MultiLine       =   -1  'True
      TabIndex        =   0
      Top             =   5190
      Width           =   9360
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   0
      Left            =   720
      TabIndex        =   1
      Top             =   6615
      Width           =   4485
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   1
      Left            =   720
      TabIndex        =   2
      Top             =   7020
      Width           =   4485
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   2
      Left            =   720
      TabIndex        =   3
      Top             =   7425
      Width           =   4485
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   3
      Left            =   720
      TabIndex        =   4
      Top             =   7830
      Width           =   4485
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   4
      Left            =   5595
      TabIndex        =   5
      Top             =   6615
      Width           =   4485
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   5
      Left            =   5595
      TabIndex        =   6
      Top             =   7020
      Width           =   4485
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   6
      Left            =   5595
      TabIndex        =   7
      Top             =   7425
      Width           =   4485
   End
   Begin VB.TextBox txtCodex1 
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
      Height          =   225
      Index           =   7
      Left            =   5595
      TabIndex        =   8
      Top             =   7830
      Width           =   4485
   End
   Begin VB.Image Command1 
      Height          =   480
      Index           =   0
      Left            =   3075
      MousePointer    =   1
      Tag             =   "l_cancelar_150"
      Top             =   8250
      Width           =   2250
   End
   Begin VB.Image Command1 
      Height          =   480
      Index           =   1
      Left            =   5475
      MousePointer    =   1
      Tag             =   "l_aceptar_150"
      Top             =   8250
      Width           =   2250
   End
End
Attribute VB_Name = "frmGuildDetails"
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


Private Sub Command1_Click(Index As Integer)
Select Case Index

Case 0
    Unload Me
Case 1
    Dim fdesc$
    fdesc$ = Replace(txtDesc, vbCrLf, "º", , , vbBinaryCompare)
    
'    If Not AsciiValidos(fdesc$) Then
'        MsgBox "La descripcion contiene caracteres invalidos"
'        Exit Sub
'    End If
    
    Dim k As Integer
    Dim Cont As Integer
    Cont = 0
    For k = 0 To txtCodex1.UBound
'        If Not AsciiValidos(txtCodex1(k)) Then
'            MsgBox "El codex tiene invalidos"
'            Exit Sub
'        End If
        If Len(txtCodex1(k).Text) > 0 Then Cont = Cont + 1
    Next k
    If Cont < 4 Then
            MsgBox "Debes definir al menos cuatro mandamientos."
            Exit Sub
    End If
    
    Dim chunk$
    
    If CreandoClan Then
        chunk$ = "CIG" & fdesc$
        chunk$ = chunk$ & "¬" & ClanName & "¬" & Site & "¬" & Cont
    Else
        chunk$ = "DESCOD" & fdesc$ & "¬" & Cont
    End If
    
    
    
    For k = 0 To txtCodex1.UBound
        chunk$ = chunk$ & "¬" & txtCodex1(k)
    Next k
    
    
    Call SendData(chunk$)
    
    CreandoClan = False
    
    Unload Me
    
End Select



End Sub

Private Sub Form_Deactivate()
On Error Resume Next     ' puede haber un aviso delante

If Not frmGuildLeader.Visible Then
    Me.SetFocus
Else
    'Unload Me
End If

End Sub

Private Sub Form_Load()
    Call Vestir(Me)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        KeyAscii = 0
        Call Command1_Click(0)
    End If
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Arrastrar(Me, Button, Y)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Apagar(Me)
End Sub

Private Sub Command1_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Command1_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Command1(Index))
End Sub
