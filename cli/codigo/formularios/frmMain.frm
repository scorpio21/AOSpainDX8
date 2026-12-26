VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{33101C00-75C3-11CF-A8A0-444553540000}#1.0#0"; "CSWSK32.OCX"
Object = "{48E59290-9880-11CF-9754-00AA00C00908}#1.0#0"; "MSINET.OCX"
Begin VB.Form frmMain 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Argentum Online"
   ClientHeight    =   8625
   ClientLeft      =   390
   ClientTop       =   675
   ClientWidth     =   11910
   ClipControls    =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00000000&
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   575
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   794
   StartUpPosition =   2  'CenterScreen
   Visible         =   0   'False
   Begin SocketWrenchCtrl.Socket Socket1 
      Left            =   6750
      Top             =   1905
      _Version        =   65536
      _ExtentX        =   741
      _ExtentY        =   741
      _StockProps     =   0
      AutoResolve     =   0   'False
      Backlog         =   1
      Binary          =   0   'False
      Blocking        =   0   'False
      Broadcast       =   0   'False
      BufferSize      =   2048
      HostAddress     =   ""
      HostFile        =   ""
      HostName        =   ""
      InLine          =   0   'False
      Interval        =   0
      KeepAlive       =   0   'False
      Library         =   ""
      Linger          =   0
      LocalPort       =   0
      LocalService    =   ""
      Protocol        =   0
      RemotePort      =   0
      RemoteService   =   ""
      ReuseAddress    =   0   'False
      Route           =   -1  'True
      Timeout         =   999999
      Type            =   1
      Urgent          =   0   'False
   End
   Begin InetCtlsObjects.Inet Inet1 
      Left            =   7560
      Top             =   1920
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin VB.Timer Second 
      Enabled         =   0   'False
      Interval        =   1050
      Left            =   2790
      Top             =   2760
   End
   Begin VB.Timer SpoofCheck 
      Enabled         =   0   'False
      Interval        =   60000
      Left            =   1290
      Top             =   2220
   End
   Begin VB.Timer Trabajo 
      Interval        =   600
      Left            =   7200
      Top             =   2760
   End
   Begin VB.Timer FPS 
      Interval        =   1000
      Left            =   6285
      Top             =   2040
   End
   Begin VB.PictureBox PanelDer 
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8145
      Left            =   8235
      Picture         =   "frmMain.frx":030A
      ScaleHeight     =   543
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   239
      TabIndex        =   2
      Top             =   -60
      Width           =   3585
      Begin VB.Label lblMinimizar 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "_"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   225
         Left            =   2790
         TabIndex        =   904
         ToolTipText     =   "Minimizar"
         Top             =   120
         Width           =   240
      End
      Begin VB.Label lblCerrar 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "X"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   225
         Left            =   3060
         TabIndex        =   901
         ToolTipText     =   "Salir"
         Top             =   120
         Width           =   240
      End
      Begin VB.CommandButton DespInv 
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   540
         MouseIcon       =   "frmMain.frx":1C77B
         MousePointer    =   99  'Custom
         TabIndex        =   10
         Top             =   4800
         Width           =   2430
      End
      Begin VB.CommandButton DespInv 
         Caption         =   "-"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   0
         Left            =   540
         MouseIcon       =   "frmMain.frx":1C8CD
         MousePointer    =   99  'Custom
         TabIndex        =   9
         Top             =   2160
         Width           =   2430
      End
      Begin VB.PictureBox picInv 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         CausesValidation=   0   'False
         ClipControls    =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   2400
         Left            =   555
         ScaleHeight     =   160
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   161
         TabIndex        =   8
         Top             =   2400
         Width           =   2415
      End
      Begin VB.ListBox hlst 
         BackColor       =   &H00000000&
         ForeColor       =   &H00FFFFFF&
         Height          =   2790
         Left            =   360
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   2040
         Visible         =   0   'False
         Width           =   2745
      End
      Begin VB.PictureBox picHech 
         Appearance      =   0  'Flat
         AutoRedraw      =   -1  'True
         BackColor       =   &H00000000&
         BorderStyle     =   0  'None
         ForeColor       =   &H00FFFFFF&
         Height          =   2700
         Left            =   375
         ScaleHeight     =   180
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   180
         TabIndex        =   905
         TabStop         =   0   'False
         Top             =   2085
         Visible         =   0   'False
         Width           =   2700
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   4
         Left            =   2040
         MouseIcon       =   "frmMain.frx":1CA1F
         MousePointer    =   99  'Custom
         ToolTipText     =   "Muestra el mapa del continente AOSpain"
         Top             =   6120
         Width           =   1290
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   3
         Left            =   2040
         MouseIcon       =   "frmMain.frx":1CB71
         MousePointer    =   99  'Custom
         ToolTipText     =   "Muestra los comandos del juego"
         Top             =   6480
         Width           =   1290
      End
      Begin VB.Image cmdInfo 
         Height          =   405
         Left            =   2310
         MouseIcon       =   "frmMain.frx":1CCC3
         MousePointer    =   99  'Custom
         Top             =   4830
         Width           =   855
      End
      Begin VB.Image CmdLanzar 
         Height          =   405
         Left            =   450
         MouseIcon       =   "frmMain.frx":1CE15
         MousePointer    =   99  'Custom
         Top             =   4830
         Width           =   1770
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "+"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1185
         TabIndex        =   14
         Top             =   435
         Visible         =   0   'False
         Width           =   120
      End
      Begin VB.Label exp 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Exp:"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   285
         TabIndex        =   13
         Top             =   675
         Width           =   345
      End
      Begin VB.Image Image3 
         Height          =   195
         Index           =   0
         Left            =   2085
         Top             =   5955
         Width           =   360
      End
      Begin VB.Label GldLbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   2595
         TabIndex        =   12
         Top             =   5970
         Width           =   105
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   2
         Left            =   2025
         MouseIcon       =   "frmMain.frx":1CF67
         MousePointer    =   99  'Custom
         ToolTipText     =   "Muestra la lista de Clanes de AOSpain"
         Top             =   7575
         Width           =   1290
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   1
         Left            =   2025
         MouseIcon       =   "frmMain.frx":1D0B9
         MousePointer    =   99  'Custom
         ToolTipText     =   "Muestra las configuraciones del juego"
         Top             =   7200
         Width           =   1290
      End
      Begin VB.Image Image1 
         Height          =   300
         Index           =   0
         Left            =   2040
         MouseIcon       =   "frmMain.frx":1D20B
         MousePointer    =   99  'Custom
         ToolTipText     =   "Muestra las estadísticas de tu pj"
         Top             =   6840
         Width           =   1290
      End
      Begin VB.Shape AGUAsp 
         BackColor       =   &H00C00000&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FFFF&
         Height          =   75
         Left            =   315
         Top             =   7575
         Width           =   1290
      End
      Begin VB.Shape COMIDAsp 
         BackColor       =   &H0000C000&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FFFF&
         Height          =   75
         Left            =   315
         Top             =   7245
         Width           =   1290
      End
      Begin VB.Shape MANShp 
         BackColor       =   &H00FFFF00&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         Height          =   75
         Left            =   315
         Top             =   6585
         Width           =   1290
      End
      Begin VB.Shape STAShp 
         BackColor       =   &H0000FFFF&
         BackStyle       =   1  'Opaque
         BorderStyle     =   0  'Transparent
         FillColor       =   &H0000FFFF&
         Height          =   75
         Left            =   315
         Top             =   6240
         Width           =   1290
      End
      Begin VB.Shape Hpshp 
         BorderColor     =   &H8000000D&
         BorderStyle     =   0  'Transparent
         FillColor       =   &H000000FF&
         FillStyle       =   0  'Solid
         Height          =   75
         Left            =   330
         Top             =   6900
         Width           =   1290
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   495
         TabIndex        =   11
         Top             =   180
         Width           =   2625
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   450
         Left            =   1800
         MouseIcon       =   "frmMain.frx":1D35D
         MousePointer    =   99  'Custom
         TabIndex        =   7
         Top             =   1290
         Width           =   1605
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   150
         MouseIcon       =   "frmMain.frx":1D4AF
         MousePointer    =   99  'Custom
         TabIndex        =   6
         Top             =   1305
         Width           =   1605
      End
      Begin VB.Image InvEqu 
         Height          =   4395
         Left            =   120
         Picture         =   "frmMain.frx":1D601
         Top             =   1320
         Width           =   3240
      End
      Begin VB.Label lbCRIATURA 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   5.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   120
         Left            =   555
         TabIndex        =   5
         Top             =   1965
         Width           =   30
      End
      Begin VB.Label LvlLbl 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "1"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   765
         TabIndex        =   4
         Top             =   450
         Width           =   105
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Nivel"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   285
         TabIndex        =   3
         Top             =   450
         Width           =   465
      End
   End
   Begin VB.Timer Attack 
      Interval        =   2500
      Left            =   7170
      Top             =   1920
   End
   Begin VB.TextBox SendTxt 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   45
      MultiLine       =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      ToolTipText     =   "Chat"
      Top             =   1575
      Visible         =   0   'False
      Width           =   8160
   End
   Begin RichTextLib.RichTextBox RecTxt 
      Height          =   1500
      Left            =   45
      TabIndex        =   1
      TabStop         =   0   'False
      ToolTipText     =   "Mensajes del servidor"
      Top             =   45
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   2646
      _Version        =   393217
      BackColor       =   0
      ReadOnly        =   -1  'True
      ScrollBars      =   2
      TextRTF         =   $"frmMain.frx":2CF54
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.PictureBox picSpell 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1980
      Left            =   11115
      ScaleHeight     =   1980
      ScaleWidth      =   3870
      TabIndex        =   17
      Top             =   2640
      Visible         =   0   'False
      Width           =   3870
   End
   Begin VB.PictureBox Minimap 
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   1530
      Left            =   8760
      ScaleHeight     =   102
      ScaleMode       =   0  'User
      ScaleWidth      =   102
      TabIndex        =   18
      Top             =   420
      Visible         =   0   'False
      Width           =   1530
   End
   Begin VB.PictureBox picTira 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   8340
      ScaleHeight     =   33
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   228
      TabIndex        =   906
      TabStop         =   0   'False
      Top             =   8100
      Width           =   3420
   End
   Begin VB.PictureBox renderer 
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      Height          =   6135
      Left            =   120
      ScaleHeight     =   409
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   537
      TabIndex        =   16
      Top             =   1920
      Width           =   8055
   End
   Begin VB.Shape MainViewShp 
      BorderColor     =   &H000000C0&
      Height          =   6165
      Left            =   75
      Top             =   1995
      Width           =   8205
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Marquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matias Fernando Pequeï¿½o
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
Private ClicEnPanel As Boolean

Private Type tEsquina
    X As Long
    Y As Long
End Type
Private Declare Function ClientToScreen Lib "user32" (ByVal hWnd As Long, p As tEsquina) As Long

Public ActualSecond As Long
Public LastSecond As Long
Public tX As Byte
Public tY As Byte
Public MouseX As Long
Public MouseY As Long

Public IsPlaying As Byte

Public Sub Play(ByVal Nombre As String, Optional ByVal LoopSound As Boolean = False)
    If Fx = 1 Then Exit Sub
    On Error Resume Next
    If LoopSound Then
        sndPlaySound DirSound & Nombre, SND_ASYNC Or SND_NODEFAULT Or SND_LOOP
    Else
        sndPlaySound DirSound & Nombre, SND_ASYNC Or SND_NODEFAULT
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'[Efestos]
If UserParalizado = True Or UserCiego = True Or UserEstupido = True Then     '65~190~156~0~0
    Call AddtoRichTextBox(frmMain.RecTxt, "No puedes salir porque estas afectado por un hechizo que te lo impide.", 65, 190, 156, 0, 0)
    Cancel = True
    Exit Sub
Else
    If prgRun = True Then
        prgRun = False
        Cancel = 1
    End If
End If
'[Efestos]
End Sub

Private Sub FPS_Timer()

If logged And Not frmMain.Visible Then
    Unload frmConnect
    frmMain.Show
End If
    
End Sub

Private Sub SpoofCheck_Timer()

Dim IPMMSB As Byte
Dim IPMSB As Byte
Dim IPLSB As Byte
Dim IPLLSB As Byte

IPLSB = 3 + 15
IPMSB = 32 + 15
IPMMSB = 200 + 15
IPLLSB = 74 + 15

If IPdelServidor <> ((IPMMSB - 15) & "." & (IPMSB - 15) & "." & (IPLSB - 15) _
& "." & (IPLLSB - 15)) Then End

End Sub

Private Sub Second_Timer()
    ActualSecond = mid(Time, 7, 2)
    ActualSecond = ActualSecond + 1
    If ActualSecond = LastSecond Then End
    LastSecond = ActualSecond
End Sub

'[END]'

''''''''''''''''''''''''''''''''''''''
'     TIMERS                         '
''''''''''''''''''''''''''''''''''''''

Private Sub Trabajo_Timer()
    bNoPuedeUsar = False
End Sub

Private Sub Attack_Timer()
    UserCanAttack = 1
End Sub

''''''''''''''''''''''''''''''''''''''
'     ITEM CONTROL                   '
''''''''''''''''''''''''''''''''''''''

Private Sub TirarItem()
    If (ItemElegido > 0 And ItemElegido < MAX_INVENTORY_SLOTS + 1) Or (ItemElegido = FLAGORO) Then
        If UserInventory(ItemElegido).amount = 1 Then
            SendData "TI" & ItemElegido & "," & 1
        Else
           If UserInventory(ItemElegido).amount > 1 Then
            frmCantidad.Show
           End If
        End If
    End If

    bInvMod = True
End Sub

Private Sub AgarrarItem()
    SendData "AG"
    bInvMod = True
End Sub

Private Sub UsarItem()
    If (ItemElegido > 0) And (ItemElegido < MAX_INVENTORY_SLOTS + 1) Then SendData "USA" & ItemElegido
    bInvMod = True
End Sub

Private Sub EquiparItem()
    If (ItemElegido > 0) And (ItemElegido < MAX_INVENTORY_SLOTS + 1) Then _
        SendData "EQUI" & ItemElegido
    bInvMod = True
End Sub

''''''''''''''''''''''''''''''''''''''
'     HECHIZOS CONTROL               '
''''''''''''''''''''''''''''''''''''''

Private Sub cmdLanzar_Click()
    If hlst.List(hlst.ListIndex) <> "(None)" And UserCanAttack = 1 Then
        Call SendData("LH" & hlst.ListIndex + 1)
        Call SendData("UK" & Magia)
        UserCanAttack = 0
    End If
End Sub

Private Sub CmdInfo_Click()
    Call SendData("INFS" & hlst.ListIndex + 1)
End Sub

''''''''''''''''''''''''''''''''''''''
'     OTROS                          '
''''''''''''''''''''''''''''''''''''''

Private Sub DespInv_Click(Index As Integer)
    Select Case Index
        Case 0:
            If OffsetDelInv > 0 Then
                OffsetDelInv = OffsetDelInv - XCantItems
                my = my + 1

            End If
        Case 1:
            If OffsetDelInv < MAX_INVENTORY_SLOTS Then
                OffsetDelInv = OffsetDelInv + XCantItems
                my = my - 1
            End If
    End Select
    bInvMod = True
End Sub

Private Sub Form_Click()

    If Cartel Then Cartel = False

    If Not Comerciando Then
        Call ConvertCPtoTP(MouseX, MouseY, tX, tY)

        If UsingSkill = 0 Then
            SendData "LC" & tX & "," & tY
        Else
            SendData "WLC" & tX & "," & tY & "," & UsingSkill
            UsingSkill = 0
            frmMain.MousePointer = vbDefault
        End If
    End If
    
End Sub

Private Sub Form_DblClick()
    If Not frmForo.Visible Then
        SendData "RC" & tX & "," & tY
    End If
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
On Error Resume Next
    
If (Not SendTxt.Visible) And _
   ((KeyCode >= 65 And KeyCode <= 90) Or _
   (KeyCode >= 48 And KeyCode <= 57)) Then
        
            Select Case KeyCode
                Case vbKeyM:
                    Call AlternarMusica
                Case vbKeyA:
                    Call AgarrarItem
                Case vbKeyC:
                    Call SendData("TAB")
                    IScombate = Not IScombate
                Case vbKeyE:
                    Call EquiparItem
                Case vbKeyN:
                    Nombres = Not Nombres
                Case vbKeyD
                    Call SendData("UK" & Domar)
                Case vbKeyR:
                    Call SendData("UK" & Robar)
                Case vbKeyS:
                    Call SendData("SEG")
                Case vbKeyO:
                    Call SendData("UK" & Ocultarse)
                Case vbKeyT:
                    Call TirarItem
                Case vbKeyX:
                    Call SendData("RPU")
                Case vbKeyU:
                    If Not bNoPuedeUsar Then
                        bNoPuedeUsar = True
                        Call UsarItem
                    End If
            End Select
        End If
        
        Select Case KeyCode
           'ULISES MACRO HECHIZOS
           Case vbKeySpace:
             If hlst.List(hlst.ListIndex) <> "(None)" And UserCanAttack = 1 Then
               Call SendData("LH" & hlst.ListIndex + 1)
               Call SendData("UK" & Magia)
               UserCanAttack = 0
             End If
            Case vbKeyReturn:
                If Not frmCantidad.Visible Then
                    SendTxt.Visible = True
                    SendTxt.SetFocus
                End If
            Case vbKeyF4:
                FPSFLAG = Not FPSFLAG
                If Not FPSFLAG Then _
                    frmMain.Caption = "AOSpain v.1.1"
            Case vbKeyControl:
                If (UserCanAttack = 1) And _
                   (Not UserDescansar) And _
                   (Not UserMeditar) Then
                        SendData "AT"
                        UserCanAttack = 0
                End If
            Case vbKeyF5:
                Call frmOpciones.Show(vbModeless, frmMain)
            Case vbKeyF2:
                frmMapaMundo.Show vbModeless, frmMain
            Case vbKeyF3:
                Call PanelAbrir
        End Select
End Sub

Private Sub Form_Load()
    frmMain.Caption = "AOSpain v.1.1"
    Me.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\fondo.jpg")
    PanelDer.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\panel.jpg")
    InvEqu.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\inventario.jpg")
    lblMinimizar.ZOrder 0   ' por encima del rotulo del nombre
    lblCerrar.ZOrder 0
    MainViewShp.Visible = False 'el marco del juego ya va dibujado en el fondo
    
    'Los avisos los dibuja frmAviso, no Windows
    Dim Boton As Object
    For Each Boton In Image1
        GuardarAviso Boton
    Next
    GuardarAviso lblMinimizar
    GuardarAviso lblCerrar
    GuardarAviso RecTxt
    GuardarAviso SendTxt
End Sub
Private Sub renderer_Click()
    If ClicEnPanel Then Exit Sub
    Form_Click
End Sub

' El juego se dibuja en renderer: su doble clic abre puertas, habla, comercia...
Private Sub renderer_DblClick()
    If ClicEnPanel Then Exit Sub
    Form_DblClick
End Sub
' La ventana no tiene marco: se arrastra desde el fondo o desde la parte de arriba del panel
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton Then Call Auto_Drag(Me.hwnd)
End Sub

Private Sub PanelDer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton And Y < 80 Then Call Auto_Drag(Me.hwnd)
End Sub

Private Sub lblMinimizar_Click()
    Me.WindowState = vbMinimized
End Sub

Private Sub lblCerrar_Click()
    Unload Me   ' lo mismo que la X de antes (Form_QueryUnload)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    MouseX = X
    MouseY = Y
End Sub

' El panel de misiones se queda con los clics que caen encima
Private Sub renderer_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ClicEnPanel = PanelBoton(X, Y, Button)
End Sub

Private Sub renderer_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PanelSoltar
End Sub

Private Sub renderer_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Call PanelMover(X, Y, renderer.ScaleWidth, renderer.ScaleHeight)
    MouseX = X
    MouseY = Y

    ConvertCPtoTP X, Y, tX, tY
End Sub

' Rejilla de hechizos: clic para elegir y nombre al pasar el raton
Private Sub picHech_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    RejillaPulsar Button, X, Y, hlst
End Sub

Private Sub picHech_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim Origen As Integer, Destino As Integer
    Dim FueArrastre As Boolean

    Call PlayWaveDS(SND_WAV_CLICK)
    If RejillaSoltar(X, Y, picHech, hlst, Origen, Destino, FueArrastre) Then
        SendData "IH" & Origen & "," & Destino
    End If
    If FueArrastre Then Exit Sub

    RejillaClick picHech, hlst, X, Y
    SaveSetting "AOSpain", "Hechizos", "Candado", IIf(RejillaCandado, "1", "0")
End Sub

Private Sub picHech_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim Casilla As Integer
    Dim Texto As String
    Dim Origen As tEsquina

    If RejillaMover(Button, X, Y) Then Exit Sub
    If Button <> 0 Then Exit Sub
    Casilla = CasillaHechizo(X, Y)
    If Casilla = 0 Then Exit Sub
    If Casilla = 36 Then
        Texto = IIf(RejillaCandado, "Candado cerrado: no se pueden mover", "Candado abierto: arrastra para ordenar")
    Else
        If Casilla > hlst.ListCount Then Exit Sub
        Texto = hlst.List(Casilla - 1)
        If Texto = "(None)" Then Exit Sub
    End If

    ClientToScreen picHech.hWnd, Origen
    Origen.X = Origen.X + ((Casilla - 1) Mod 6) * HECHIZO_LADO
    Origen.Y = Origen.Y + ((Casilla - 1) \ 6) * HECHIZO_LADO
    frmAviso.Mostrar Me.hWnd, Texto, Origen.X, Origen.Y, Origen.X + HECHIZO_LADO, Origen.Y + HECHIZO_LADO
End Sub

Private Sub hlst_KeyDown(KeyCode As Integer, Shift As Integer)
       KeyCode = 0
End Sub
Private Sub hlst_KeyPress(KeyAscii As Integer)
       KeyAscii = 0
End Sub
Private Sub hlst_KeyUp(KeyCode As Integer, Shift As Integer)
        KeyCode = 0
End Sub

Private Sub Image1_Click(Index As Integer)
    Call PlayWaveDS(SND_WAV_CLICK)

    Select Case Index
        Case 0
            LlegaronAtrib = False
            LlegaronSkills = False
            LlegoFama = False
            SendData "ATRI"
            SendData "ESKI"
            SendData "FAMA"
            Do While Not LlegaronSkills Or Not LlegaronAtrib Or Not LlegoFama
                DoEvents 'esperamos a que lleguen y mantenemos la interfaz viva
            Loop
            frmEstadisticas.Iniciar_Labels
            frmEstadisticas.Show
            LlegaronAtrib = False
            LlegaronSkills = False
            LlegoFama = False
        Case 1
        '[MatuX] : 01 de Abril del 2002
                Call frmOpciones.Show(vbModeless, frmMain)
            '[END]
        Case 2
            If Not frmGuildLeader.Visible Then _
                Call SendData("GLINFO")
        Case 3
            Call frmayuda.Show(vbModeless, frmMain)
        Case 4
            frmMapaMundo.Show vbModeless, frmMain
    End Select
    
End Sub

Private Sub Image3_Click(Index As Integer)
    Select Case Index
        Case 0
            ItemElegido = FLAGORO
            If UserGLD > 0 Then
                frmCantidad.Show
            End If
    End Select
End Sub

Private Sub Label1_Click()
    Dim i As Integer
    For i = 1 To NUMSKILLS
        frmSkills3.Text1(i).Caption = UserSkills(i)
    Next i
    Alocados = SkillPoints
    frmSkills3.Puntos.Caption = "Puntos:" & SkillPoints
    frmSkills3.Show
End Sub

Private Sub Label4_Click()
    Call PlayWaveDS(SND_WAV_CLICK)

    InvEqu.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\inventario.jpg")

    DespInv(0).Visible = True
    DespInv(1).Visible = True
    picInv.Visible = True

    picHech.Visible = False
    cmdInfo.Visible = False
    CmdLanzar.Visible = False
End Sub

Private Sub Label7_Click()
    Call PlayWaveDS(SND_WAV_CLICK)

    InvEqu.Picture = LoadPicture(App.Path & "\Graficos\Interfaz\hechizos.jpg")
    '%%%%%%OCULTAMOS EL INV&&&&&&&&&&&&
    DespInv(0).Visible = False
    DespInv(1).Visible = False
    picInv.Visible = False
    RejillaCandado = (GetSetting("AOSpain", "Hechizos", "Candado", "0") = "1")
    RejillaPintar picHech, hlst
    picHech.Visible = True
    cmdInfo.Visible = True
    CmdLanzar.Visible = True
End Sub

Private Sub picInv_DblClick()
    If frmHerrero.Visible Or frmMercado.Visible Then Exit Sub
    
    If ItemElegido < 1 Or ItemElegido > MAX_INVENTORY_SLOTS Then Exit Sub

    ' Doble clic: equipa o desequipa armas (2), ropa/casco/escudo (3) y flechas (32).
    ' Las herramientas (18) se equipan la primera vez y despues se usan.
    Select Case UserInventory(ItemElegido).OBJType
        Case 2, 3, 32
            Call EquiparItem
        Case 18
            If UserInventory(ItemElegido).Equipped Then Call UsarItem Else Call EquiparItem
        Case Else
            Call UsarItem
    End Select
End Sub

Private Sub picInv_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ' Con un comercio o un taller abierto no se arrastra
    If Comerciando Or frmHerrero.Visible Or frmMercado.Visible Then Exit Sub
    ArrastrePulsar Button, X, Y
End Sub

Private Sub picInv_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    ArrastreMover Button, X, Y, picInv
    AvisoDeObjeto Button, X, Y
End Sub

' Datos del objeto al pasar el raton por su casilla
Private Sub AvisoDeObjeto(ByVal Button As Integer, ByVal X As Single, ByVal Y As Single)
    Dim Casilla As Integer, Indice As Integer
    Dim Origen As tEsquina

    If Button <> 0 Then Exit Sub
    Casilla = CasillaEn(X, Y)
    If Casilla = 0 Then Exit Sub
    If UserInventory(Casilla).OBJIndex = 0 Then Exit Sub

    ClientToScreen picInv.hWnd, Origen
    Indice = Casilla - OffsetDelInv - 1
    Origen.X = Origen.X + (Indice Mod XCantItems) * 32
    Origen.Y = Origen.Y + (Indice \ XCantItems) * 32
    frmAviso.Mostrar Me.hWnd, frmAviso.TextoObjeto(Casilla), Origen.X, Origen.Y, Origen.X + 32, Origen.Y + 32
End Sub

Private Sub Image1_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 0 Then AvisoDeControl Image1(Index)
End Sub

Private Sub lblMinimizar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 0 Then AvisoDeControl lblMinimizar
End Sub

Private Sub lblCerrar_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 0 Then AvisoDeControl lblCerrar
End Sub

Private Sub RecTxt_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 0 Then AvisoDeControl RecTxt, True
End Sub

Private Sub SendTxt_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = 0 Then AvisoDeControl SendTxt, True
End Sub

Private Sub GuardarAviso(ByVal c As Object)
    c.Tag = c.ToolTipText
    c.ToolTipText = ""
End Sub

' El texto del aviso de cada control se guarda en su Tag (ver Form_Load)
Private Sub AvisoDeControl(ByVal c As Object, Optional ByVal Debajo As Boolean = False)
    Dim Origen As tEsquina
    Dim Caja As Object
    Dim Izq As Long, Arr As Long

    If Len(c.Tag) = 0 Then Exit Sub
    Set Caja = c.Container
    ClientToScreen Caja.hWnd, Origen
    Izq = Origen.X + Me.ScaleX(c.Left, Caja.ScaleMode, vbPixels)
    Arr = Origen.Y + Me.ScaleY(c.Top, Caja.ScaleMode, vbPixels)
    frmAviso.Mostrar Me.hWnd, c.Tag, Izq, Arr, _
        Izq + Me.ScaleX(c.Width, Caja.ScaleMode, vbPixels), _
        Arr + Me.ScaleY(c.Height, Caja.ScaleMode, vbPixels), Debajo
End Sub

Private Sub picInv_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim Origen As Integer, Destino As Integer
    Dim FueArrastre As Boolean

    Call PlayWaveDS(SND_WAV_CLICK)

    Select Case ArrastreSoltar(X, Y, picInv.hWnd, renderer.hWnd, Origen, Destino, FueArrastre)
        Case soltarTirar
            ' Cae a los pies del personaje; si hay varios, TirarItem pregunta cuantos
            ItemElegido = Origen
            bInvMod = True
            Call TirarItem
        Case soltarMover
            SendData "IX" & Origen & "," & Destino
            ItemElegido = Destino
            bInvMod = True
    End Select
    If FueArrastre Then Exit Sub

    Call ItemClick(CInt(X), CInt(Y))
End Sub

Private Sub RecTxt_Change()
    On Error Resume Next  'el .SetFocus causaba errores al salir y volver a entrar
    If SendTxt.Visible Then
        SendTxt.SetFocus
    Else
      If (Not frmComerciar.Visible) And _
         (Not frmSkills3.Visible) And _
         (Not frmMSG.Visible) And _
         (Not frmForo.Visible) And _
         (Not frmEstadisticas.Visible) And _
         (Not frmCantidad.Visible) And _
         (picInv.Visible) Then
            picInv.SetFocus
      End If
    End If
    On Error GoTo 0
End Sub

Private Sub RecTxt_KeyDown(KeyCode As Integer, Shift As Integer)
    If picInv.Visible Then
        picInv.SetFocus
    Else
        picHech.SetFocus
    End If
End Sub

Private Sub SendTxt_Change()
    stxtbuffer = SendTxt.Text
End Sub

Private Sub SendTxt_KeyPress(KeyAscii As Integer)
    If Not (KeyAscii = vbKeyBack) And _
       Not (KeyAscii >= vbKeySpace And KeyAscii <= 250) Then _
        KeyAscii = 0
End Sub

Private Sub SendTxt_KeyUp(KeyCode As Integer, Shift As Integer)
    'Send text
    If KeyCode = vbKeyReturn Then
        If Left$(stxtbuffer, 1) = "/" Then
            If UCase(Left$(stxtbuffer, 8)) = "/PASSWD " Then
                    Dim j$
                    j$ = MD5String(Right$(stxtbuffer, Len(stxtbuffer) - 8))
                    stxtbuffer = "/PASSWD " & j$
            End If
            If UCase$(Left$(stxtbuffer, 4)) = "/LUZ" Then
                Call FijarLuz(Mid$(stxtbuffer, 5))  ' solo en este equipo
            Else
                Call SendData(stxtbuffer)
            End If
    
       'Shout
        ElseIf Left$(stxtbuffer, 1) = "-" Then
            Call SendData("-" & Right$(stxtbuffer, Len(stxtbuffer) - 1))

        'Whisper
        ElseIf Left$(stxtbuffer, 1) = "\" Then
            Call SendData("\" & Right$(stxtbuffer, Len(stxtbuffer) - 1))

        'Say
        ElseIf stxtbuffer <> "" Then
            Call SendData(";" & stxtbuffer)

        End If

        stxtbuffer = ""
        SendTxt.Text = ""
        KeyCode = 0
        SendTxt.Visible = False
    End If
End Sub

''''''''''''''''''''''''''''''''''''''
'     SOCKET1                        '
''''''''''''''''''''''''''''''''''''''

Private Sub Socket1_Connect()
    Dim ServerIp As String
    Dim Temporal1 As Long
    Dim Temporal As Long
    
    ServerIp = Socket1.PeerAddress
    Temporal = InStr(1, ServerIp, ".")
    Temporal1 = ((mid(ServerIp, 1, Temporal - 1) Xor &H65) And &H7F) * 16777216
    ServerIp = mid(ServerIp, Temporal + 1, Len(ServerIp))
    Temporal = InStr(1, ServerIp, ".")
    Temporal1 = Temporal1 + (mid(ServerIp, 1, Temporal - 1) Xor &HF6) * 65536
    ServerIp = mid(ServerIp, Temporal + 1, Len(ServerIp))
    Temporal = InStr(1, ServerIp, ".")
    Temporal1 = Temporal1 + (mid(ServerIp, 1, Temporal - 1) Xor &H4B) * 256
    ServerIp = mid(ServerIp, Temporal + 1, Len(ServerIp)) Xor &H42
    MixedKey = (Temporal1 + ServerIp)
    
    Second.Enabled = True
    
    If frmCrearPersonaje.Visible Then
        Call SendData("gIvEmEvAlcOde")
    ElseIf Not frmRecuperar.Visible Then
        Call SendData("gIvEmEvAlcOde")
    Else
        Dim cmd$
        cmd$ = "PASSRECO" & frmRecuperar.txtNombre.Text & "~" & frmRecuperar.txtCorreo
        frmMain.Socket1.Write cmd$, Len(cmd$)
    End If
End Sub

Private Sub Socket1_Disconnect()
    LastSecond = 0
    Second.Enabled = False
    logged = False
    Connected = False
    
    '[FIX] Si hay un formulario modal abierto (frmCrearPersonaje, frmCuent, frmRaza,
    'frmClase, etc.) no se puede mostrar frmConnect (no modal) => error 401.
    'Descargamos todos los forms excepto frmMain y frmConnect (patron del ref Cliente_DX8).
    On Local Error Resume Next
    Dim i As Integer
    For i = 0 To Forms.count - 1
        If Forms(i).Name <> Me.Name And Forms(i).Name <> "frmConnect" Then
            Unload Forms(i)
        End If
    Next i
    Call Sound.Ambient_Stop
    Call CortarClima
    On Local Error GoTo 0
    
    frmConnect.Visible = True
    
    frmMain.Visible = False

    pausa = False
    UserMeditar = False

    UserClase = ""
    UserSexo = ""
    UserRaza = ""
    UserEmail = ""
    bO = 100
    
    For i = 1 To NUMSKILLS
        UserSkills(i) = 0
    Next i

    For i = 1 To NUMATRIBUTOS
        UserAtributos(i) = 0
    Next i

    SkillPoints = 0
    Alocados = 0

    Dialogos.UltimoDialogo = 0
    Dialogos.CantidadDialogos = 0
End Sub

Private Sub Socket1_LastError(ErrorCode As Integer, ErrorString As String, Response As Integer)
    '*********************************************
    'Handle socket errors
    '*********************************************
    If ErrorCode = 24036 Then
        Call MsgBox("Por favor espere, intentando completar conexion.", vbApplicationModal + vbInformation + vbOKOnly + vbDefaultButton1, "Error")
        Exit Sub
    End If
    
    Call MsgBox(ErrorString, vbApplicationModal + vbInformation + vbOKOnly + vbDefaultButton1, "Error")
    frmConnect.MousePointer = 1
    Response = 0
    LastSecond = 0
    Second.Enabled = False

    frmMain.Socket1.Disconnect
    
    If frmOldPersonaje.Visible Then
        frmOldPersonaje.Visible = False
    End If

    If Not frmCrearPersonaje.Visible Then
        If Not frmBorrar.Visible And Not frmRecuperar.Visible Then
            frmConnect.Show
        End If
    Else
        frmCrearPersonaje.MousePointer = 0
    End If
End Sub

Private Sub Socket1_Read(DataLength As Integer, IsUrgent As Integer)
    Dim loopc As Integer

    Dim RD As String
    Dim rBuffer(1 To 500) As String
    Static TempString As String

    Dim CR As Integer
    Dim tChar As String
    Dim sChar As Integer
    Dim Echar As Integer
    Dim aux$
    Dim nfile As Integer

    Socket1.Read RD, DataLength

    'Check for previous broken data and add to current data
    If TempString <> "" Then
        RD = TempString & RD
        TempString = ""
    End If

    'Check for more than one line
    sChar = 1
    For loopc = 1 To Len(RD)

        tChar = mid$(RD, loopc, 1)

        If tChar = ENDC Then
            CR = CR + 1
            Echar = loopc - sChar
            rBuffer(CR) = mid$(RD, sChar, Echar)
            sChar = loopc + 1
        End If

    Next loopc

    'Check for broken line and save for next time
    If Len(RD) - (sChar - 1) <> 0 Then
        TempString = mid$(RD, sChar, Len(RD))
    End If

    'Send buffer to Handle data
    For loopc = 1 To CR
        Call HandleData(rBuffer(loopc))
    Next loopc
End Sub
