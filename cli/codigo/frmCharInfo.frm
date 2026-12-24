VERSION 5.00
Begin VB.Form frmCharInfo 
   Appearance      =   0  'Flat
   BackColor       =   &H001D0C10&
   BorderStyle     =   0  'None
   Caption         =   "Información del personaje"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10200
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmCharInfo"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label Nombre 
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
      Left            =   510
      TabIndex        =   0
      Top             =   4890
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label Raza 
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
      Left            =   510
      TabIndex        =   1
      Top             =   5145
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label Clase 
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
      Left            =   510
      TabIndex        =   2
      Top             =   5400
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label Genero 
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
      Left            =   510
      TabIndex        =   3
      Top             =   5655
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label Nivel 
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
      Left            =   510
      TabIndex        =   4
      Top             =   5910
      UseMnemonic     =   0   'False
      Width           =   4350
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
      Left            =   510
      TabIndex        =   5
      Top             =   6165
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label Banco 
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
      Left            =   510
      TabIndex        =   6
      Top             =   6420
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label status 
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
      Left            =   510
      TabIndex        =   7
      Top             =   6675
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label Solicitudes 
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
      Left            =   5340
      TabIndex        =   8
      Top             =   4890
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label solicitudesRechazadas 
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
      Left            =   5340
      TabIndex        =   9
      Top             =   5145
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label fundo 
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
      Left            =   5340
      TabIndex        =   10
      Top             =   5400
      UseMnemonic     =   0   'False
      Width           =   4350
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
      Left            =   5340
      TabIndex        =   11
      Top             =   5655
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label integro 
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
      Left            =   5340
      TabIndex        =   12
      Top             =   5910
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label faccion 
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
      Left            =   5340
      TabIndex        =   13
      Top             =   6165
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label Ciudadanos 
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
      Left            =   5340
      TabIndex        =   14
      Top             =   7020
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label criminales 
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
      Left            =   5340
      TabIndex        =   15
      Top             =   7275
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Label reputacion 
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
      Left            =   5340
      TabIndex        =   16
      Top             =   7530
      UseMnemonic     =   0   'False
      Width           =   4350
   End
   Begin VB.Image Command1 
      Height          =   480
      Left            =   300
      MousePointer    =   1
      Tag             =   "l_cerrar_120"
      Top             =   8250
      Width           =   1800
   End
   Begin VB.Image Echar 
      Height          =   480
      Left            =   2250
      MousePointer    =   1
      Tag             =   "l_echar_120"
      Top             =   8250
      Width           =   1800
   End
   Begin VB.Image desc 
      Height          =   480
      Left            =   4200
      MousePointer    =   1
      Tag             =   "l_peticion_120"
      Top             =   8250
      Width           =   1800
   End
   Begin VB.Image Rechazar 
      Height          =   480
      Left            =   6150
      MousePointer    =   1
      Tag             =   "l_rechazar_120"
      Top             =   8250
      Width           =   1800
   End
   Begin VB.Image Aceptar 
      Height          =   480
      Left            =   8100
      MousePointer    =   1
      Tag             =   "l_aceptar_120"
      Top             =   8250
      Width           =   1800
   End
End
Attribute VB_Name = "frmCharInfo"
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



Public frmmiembros As Boolean
Public frmsolicitudes As Boolean

Private Sub Aceptar_Click()
frmmiembros = False
frmsolicitudes = False
Call SendData("ACEPTARI" & Right(Nombre, Len(Nombre) - 8))
Unload frmGuildLeader
Call SendData("GLINFO")
Unload Me
End Sub

Private Sub Command1_Click()
Unload Me
End Sub


Public Sub parseCharInfo(ByVal Rdata As String)

If frmmiembros Then
    Rechazar.Visible = False
    Aceptar.Visible = False
    Echar.Visible = True
    desc.Visible = False
Else
    Rechazar.Visible = True
    Aceptar.Visible = True
    Echar.Visible = False
    desc.Visible = True
End If


'h$ = "CHRINFO" & UserName & ","
'h$ = h$ & MiUser.Raza & ","
'h$ = h$ & MiUser.Clase & ","
'h$ = h$ & MiUser.Genero & ","
'h$ = h$ & MiUser.Stats.ELV & ","
'h$ = h$ & MiUser.Stats.GLD & ","
'h$ = h$ & MiUser.Stats.Banco & ","
'h$ = h$ & MiUser.Reputacion.Promedio & ","


Nombre.Caption = "Nombre: " & ReadField(1, Rdata, 44)
Raza.Caption = "Raza: " & ReadField(2, Rdata, 44)
Clase.Caption = "Clase: " & ReadField(3, Rdata, 44)
Genero.Caption = "Género: " & ReadField(4, Rdata, 44)
Nivel.Caption = "Nivel: " & ReadField(5, Rdata, 44)
Oro.Caption = "Oro: " & ReadField(6, Rdata, 44)
Banco.Caption = "Banco: " & ReadField(7, Rdata, 44)

Dim Y As Long, k As Long

Y = Val(ReadField(8, Rdata, 44))

If Y > 0 Then
    status.Caption = "Estado: Ciudadano"
Else
    status.Caption = "Estado: Criminal"
End If


'h$ = h$ & MiUser.GuildInfo.FundoClan & ","9
'h$ = h$ & MiUser.GuildInfo.EsGuildLeader & ","10
'h$ = h$ & MiUser.GuildInfo.Echadas & ","11
'h$ = h$ & MiUser.GuildInfo.Solicitudes & ","12
'h$ = h$ & MiUser.GuildInfo.solicitudesRechazadas & ","13
'h$ = h$ & MiUser.GuildInfo.VecesFueGuildLeader & ","14
'h$ = h$ & MiUser.GuildInfo.ClanesParticipo & ","15

'h$ = h$ & MiUser.GuildInfo.ClanFundado & ","16
'h$ = h$ & MiUser.GuildInfo.GuildName & ","17



Y = Val(ReadField(9, Rdata, 44))

Solicitudes.Caption = "Solicitudes de ingreso a clanes: " & ReadField(12, Rdata, 44)
solicitudesRechazadas.Caption = "Solicitudes rechazadas: " & ReadField(13, Rdata, 44)


If Y = 1 Then
    fundo.Caption = "Fundó el clan: " & ReadField(16, Rdata, 44)
Else
    fundo.Caption = "Fundó el clan: Ninguno"
End If


lider.Caption = "Veces que fue líder: " & ReadField(14, Rdata, 44)
integro.Caption = "Clanes en los que ha estado: " & ReadField(15, Rdata, 44)

'h$ = h$ & MiUser.faccion.ArmadaReal & "," 18
'h$ = h$ & MiUser.faccion.FuerzasCaos & "," 19
'h$ = h$ & MiUser.faccion.CiudadanosMatados & "," 20
'h$ = h$ & MiUser.faccion.CriminalesMatados 21

Y = Val(ReadField(18, Rdata, 44))

If Y = 1 Then
    faccion.Caption = "Facción: Ejército Real"
Else
    k = Val(ReadField(19, Rdata, 44))
    If k = 1 Then
        faccion.Caption = "Facción: Fuerzas del Caos"
    Else
        faccion.Caption = "Facción: Ninguna"
    End If
End If

Ciudadanos.Caption = "Ciudadanos asesinados: " & ReadField(20, Rdata, 44)
criminales.Caption = "Criminales asesinados: " & ReadField(21, Rdata, 44)
reputacion.Caption = "Reputación: " & Val(ReadField(8, Rdata, 44))
Me.Show vbModeless, frmMain


End Sub

Private Sub desc_Click()
Call SendData("ENVCOMEN" & Right(Nombre, Len(Nombre) - 8))
End Sub

Private Sub Echar_Click()
Call SendData("ECHARCLA" & Right(Nombre, Len(Nombre) - 8))
frmmiembros = False
frmsolicitudes = False
Unload frmGuildLeader
Call SendData("GLINFO")
Unload Me
End Sub

Private Sub Rechazar_Click()
Call SendData("RECHAZAR" & Right(Nombre, Len(Nombre) - 8))
frmmiembros = False
frmsolicitudes = False
Unload frmGuildLeader
Call SendData("GLINFO")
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

Private Sub Echar_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Echar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Echar)
End Sub

Private Sub desc_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub desc_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, desc)
End Sub

Private Sub Rechazar_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Rechazar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Rechazar)
End Sub

Private Sub Aceptar_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PlayWaveDS(SND_WAV_CLICK)
End Sub

Private Sub Aceptar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call Encender(Me, Aceptar)
End Sub
