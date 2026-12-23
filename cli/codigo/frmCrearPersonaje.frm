VERSION 5.00
Begin VB.Form frmCrearPersonaje 
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9000
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   600
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   800
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox lstProfesion 
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":0000
      Left            =   1380
      List            =   "frmCrearPersonaje.frx":0037
      Style           =   2  'Dropdown List
      TabIndex        =   31
      Top             =   3960
      Width           =   2400
   End
   Begin VB.ComboBox lstGenero 
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":00D1
      Left            =   1380
      List            =   "frmCrearPersonaje.frx":00DB
      Style           =   2  'Dropdown List
      TabIndex        =   30
      Top             =   3450
      Width           =   2400
   End
   Begin VB.ComboBox lstRaza 
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":00EE
      Left            =   1380
      List            =   "frmCrearPersonaje.frx":0107
      Style           =   2  'Dropdown List
      TabIndex        =   29
      Top             =   2940
      Width           =   2400
   End
   Begin VB.ComboBox lstHogar 
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   315
      ItemData        =   "frmCrearPersonaje.frx":0142
      Left            =   4665
      List            =   "frmCrearPersonaje.frx":0152
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   5250
      Width           =   2520
   End
   Begin VB.TextBox txtNombre 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BackColor       =   &H0034171E&
      BorderStyle     =   0  'None
      ForeColor       =   &H00F0D6E2&
      Height          =   255
      Left            =   690
      TabIndex        =   0
      Top             =   1890
      Width           =   3000
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   43
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":017F
      MousePointer    =   99  'Custom
      Top             =   7635
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   42
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":02D1
      MousePointer    =   99  'Custom
      Top             =   7635
      Width           =   270
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   21
      Left            =   10695
      TabIndex        =   34
      Top             =   7650
      Width           =   420
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "+3"
      ForeColor       =   &H00FFFF80&
      Height          =   195
      Left            =   4020
      TabIndex        =   33
      Top             =   4260
      Visible         =   0   'False
      Width           =   195
   End
   Begin VB.Image Image1 
      Height          =   3165
      Left            =   4665
      Stretch         =   -1  'True
      Top             =   1635
      Width           =   2520
   End
   Begin VB.Label Puntos 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H0080D0F0&
      Height          =   225
      Left            =   10995
      TabIndex        =   32
      Top             =   1605
      Width           =   480
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   3
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":0423
      MousePointer    =   99  'Custom
      Top             =   2235
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   5
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":0575
      MousePointer    =   99  'Custom
      Top             =   2505
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   7
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":06C7
      MousePointer    =   99  'Custom
      Top             =   2775
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   9
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":0819
      MousePointer    =   99  'Custom
      Top             =   3045
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   11
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":096B
      MousePointer    =   99  'Custom
      Top             =   3315
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   13
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":0ABD
      MousePointer    =   99  'Custom
      Top             =   3585
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   15
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":0C0F
      MousePointer    =   99  'Custom
      Top             =   3855
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   17
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":0D61
      MousePointer    =   99  'Custom
      Top             =   4125
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   19
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":0EB3
      MousePointer    =   99  'Custom
      Top             =   4395
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   21
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":1005
      MousePointer    =   99  'Custom
      Top             =   4665
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   23
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":1157
      MousePointer    =   99  'Custom
      Top             =   4935
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   25
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":12A9
      MousePointer    =   99  'Custom
      Top             =   5205
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   27
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":13FB
      MousePointer    =   99  'Custom
      Top             =   5475
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   1
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":154D
      MousePointer    =   99  'Custom
      Top             =   1965
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   0
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":169F
      MousePointer    =   99  'Custom
      Top             =   1965
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   2
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":17F1
      MousePointer    =   99  'Custom
      Top             =   2235
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   4
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":1943
      MousePointer    =   99  'Custom
      Top             =   2505
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   6
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":1A95
      MousePointer    =   99  'Custom
      Top             =   2775
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   8
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":1BE7
      MousePointer    =   99  'Custom
      Top             =   3045
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   10
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":1D39
      MousePointer    =   99  'Custom
      Top             =   3315
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   12
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":1E8B
      MousePointer    =   99  'Custom
      Top             =   3585
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   14
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":1FDD
      MousePointer    =   99  'Custom
      Top             =   3855
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   16
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":212F
      MousePointer    =   99  'Custom
      Top             =   4125
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   18
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":2281
      MousePointer    =   99  'Custom
      Top             =   4395
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   20
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":23D3
      MousePointer    =   99  'Custom
      Top             =   4665
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   22
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":2525
      MousePointer    =   99  'Custom
      Top             =   4935
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   24
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":2677
      MousePointer    =   99  'Custom
      Top             =   5205
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   26
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":27C9
      MousePointer    =   99  'Custom
      Top             =   5475
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   28
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":291B
      MousePointer    =   99  'Custom
      Top             =   5745
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   29
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":2A6D
      MousePointer    =   99  'Custom
      Top             =   5745
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   30
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":2BBF
      MousePointer    =   99  'Custom
      Top             =   6015
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   31
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":2D11
      MousePointer    =   99  'Custom
      Top             =   6015
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   32
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":2E63
      MousePointer    =   99  'Custom
      Top             =   6285
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   33
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":2FB5
      MousePointer    =   99  'Custom
      Top             =   6285
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   34
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":3107
      MousePointer    =   99  'Custom
      Top             =   6555
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   35
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":3259
      MousePointer    =   99  'Custom
      Top             =   6555
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   36
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":33AB
      MousePointer    =   99  'Custom
      Top             =   6825
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   37
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":34FD
      MousePointer    =   99  'Custom
      Top             =   6825
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   38
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":364F
      MousePointer    =   99  'Custom
      Top             =   7095
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   39
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":37A1
      MousePointer    =   99  'Custom
      Top             =   7095
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   40
      Left            =   11190
      MouseIcon       =   "frmCrearPersonaje.frx":38F3
      MousePointer    =   99  'Custom
      Top             =   7365
      Width           =   270
   End
   Begin VB.Image command1 
      Height          =   240
      Index           =   41
      Left            =   10350
      MouseIcon       =   "frmCrearPersonaje.frx":3A45
      MousePointer    =   99  'Custom
      Top             =   7365
      Width           =   270
   End
   Begin VB.Image boton 
      Height          =   450
      Index           =   2
      Left            =   600
      MouseIcon       =   "frmCrearPersonaje.frx":3B97
      MousePointer    =   99  'Custom
      Top             =   7410
      Width           =   3180
   End
   Begin VB.Image boton 
      Height          =   510
      Index           =   1
      Left            =   540
      MouseIcon       =   "frmCrearPersonaje.frx":3CE9
      MousePointer    =   99  'Custom
      Top             =   8280
      Width           =   2700
   End
   Begin VB.Image boton 
      Height          =   510
      Index           =   0
      Left            =   8760
      MouseIcon       =   "frmCrearPersonaje.frx":3E3B
      MousePointer    =   99  'Custom
      Top             =   8280
      Width           =   2700
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   20
      Left            =   10695
      TabIndex        =   28
      Top             =   7380
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   19
      Left            =   10695
      TabIndex        =   27
      Top             =   7110
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   18
      Left            =   10695
      TabIndex        =   26
      Top             =   6840
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   17
      Left            =   10695
      TabIndex        =   25
      Top             =   6570
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   16
      Left            =   10695
      TabIndex        =   24
      Top             =   6300
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   15
      Left            =   10695
      TabIndex        =   23
      Top             =   6030
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   14
      Left            =   10695
      TabIndex        =   22
      Top             =   5760
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   13
      Left            =   10695
      TabIndex        =   21
      Top             =   5490
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   12
      Left            =   10695
      TabIndex        =   20
      Top             =   5220
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   11
      Left            =   10695
      TabIndex        =   19
      Top             =   4950
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   10
      Left            =   10695
      TabIndex        =   18
      Top             =   4680
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   9
      Left            =   10695
      TabIndex        =   17
      Top             =   4410
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   8
      Left            =   10695
      TabIndex        =   16
      Top             =   4140
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   7
      Left            =   10695
      TabIndex        =   15
      Top             =   3870
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   6
      Left            =   10695
      TabIndex        =   14
      Top             =   3600
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   5
      Left            =   10695
      TabIndex        =   13
      Top             =   3330
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   4
      Left            =   10695
      TabIndex        =   12
      Top             =   3060
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   3
      Left            =   10695
      TabIndex        =   11
      Top             =   2790
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   2
      Left            =   10695
      TabIndex        =   10
      Top             =   2520
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   0
      Left            =   10695
      TabIndex        =   9
      Top             =   1980
      Width           =   420
   End
   Begin VB.Label Skill 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00F0D6E2&
      Height          =   210
      Index           =   1
      Left            =   10695
      TabIndex        =   8
      Top             =   2250
      Width           =   420
   End
   Begin VB.Image imgHogar 
      Stretch         =   -1  'True
      Height          =   2175
      Left            =   4665
      Picture         =   "frmCrearPersonaje.frx":3F8D
      Top             =   5715
      Width           =   2520
   End
   Begin VB.Label lbCarisma 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "11"
      ForeColor       =   &H0080D0F0&
      Height          =   240
      Left            =   3120
      TabIndex        =   6
      Top             =   6435
      Width           =   630
   End
   Begin VB.Label lbSabiduria 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      ForeColor       =   &H00FFFF00&
      Height          =   255
      Left            =   3840
      TabIndex        =   5
      Top             =   4260
      Visible         =   0   'False
      Width           =   270
   End
   Begin VB.Label lbInteligencia 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "5"
      ForeColor       =   &H0080D0F0&
      Height          =   240
      Left            =   3120
      TabIndex        =   4
      Top             =   5970
      Width           =   630
   End
   Begin VB.Label lbConstitucion 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "8"
      ForeColor       =   &H0080D0F0&
      Height          =   240
      Left            =   3120
      TabIndex        =   3
      Top             =   6900
      Width           =   630
   End
   Begin VB.Label lbAgilidad 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      ForeColor       =   &H0080D0F0&
      Height          =   240
      Left            =   3120
      TabIndex        =   2
      Top             =   5505
      Width           =   630
   End
   Begin VB.Label lbFuerza 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "12"
      ForeColor       =   &H0080D0F0&
      Height          =   240
      Left            =   3120
      TabIndex        =   1
      Top             =   5040
      Width           =   630
   End
End
Attribute VB_Name = "frmCrearPersonaje"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Marquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matias Fernando Pequeño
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

Public SkillPoints As Byte
Private Const CARPETA As String = "\Graficos\CrearPersonaje\"
Private Encendido As Integer

Function CheckData() As Boolean
If UserRaza = "" Then
    MsgBox "Seleccione la raza del personaje."
    Exit Function
End If

If UserSexo = "" Then
    MsgBox "Seleccione el sexo del personaje."
    Exit Function
End If

If UserClase = "" Then
    MsgBox "Seleccione la clase del personaje."
    Exit Function
End If

If UserClase = "" Then
    MsgBox "Seleccione la clase del personaje."
    Exit Function
End If

If UserHogar = "" Then
    MsgBox "Seleccione el hogar del personaje."
    Exit Function
End If

If SkillPoints > 0 Then
    MsgBox "Asigne los skillpoints del personaje."
    Exit Function
End If

Dim i As Integer
For i = 1 To NUMATRIBUTOS
    If UserAtributos(i) = 0 Then
        MsgBox "Los atributos del personaje son invalidos."
        Exit Function
    End If
Next i

CheckData = True


End Function

Private Sub boton_Click(Index As Integer)

Call PlayWaveDS(SND_WAV_CLICK)

Select Case Index
    Case 0
        
        Dim i As Integer
        Dim k As Object
        i = 1
        For Each k In Skill
            UserSkills(i) = k.Caption
            i = i + 1
        Next
        
        UserName = txtNombre.Text
        
        If Right(UserName, 1) = " " Then
                UserName = RTrim(UserName)
                MsgBox "Nombre invalido, se han removido los espacios al final del nombre"
        End If
        
        UserRaza = lstRaza.List(lstRaza.ListIndex)
        UserSexo = lstGenero.List(lstGenero.ListIndex)
        UserClase = lstProfesion.List(lstProfesion.ListIndex)
        
        UserAtributos(1) = Val(lbFuerza.Caption)
        UserAtributos(2) = Val(lbInteligencia.Caption)
        UserAtributos(3) = Val(lbAgilidad.Caption)
        UserAtributos(4) = Val(lbCarisma.Caption)
        UserAtributos(5) = Val(lbConstitucion.Caption)
        
        UserHogar = lstHogar.List(lstHogar.ListIndex)
        
        If CheckData() Then
            If EstadoLogin = LoginAccount Or EstadoLogin = Dados Or frmCuent.Visible Then
                ' modo cuenta: socket ya conectado desde ALOGIN
                EstadoLogin = CrearNuevoPj
                If frmMain.Socket1.Connected Then
                    Call Login(0)  ' NLOGIN formato Ori + nombrecuent field 39
                Else
                    frmMensaje.Show
                    frmMensaje.msg.Caption = "Se ha perdido la conexion con el servidor."
                    Unload Me
                End If
            Else
                frmPasswd.Show vbModal   ' flujo clásico intacto
            End If
        End If
        
    Case 1
        If Musica = 0 Then
            CurMidi = DirMidi & MUS_Inicio & ".mid"
    'DX8: LoopMidi = 1  '-- LoopMidi eliminado (loop gestionado por clsSoundEngine)
            Call CargarMIDI(CurMidi)
            Call Play_Midi
        End If
        
        frmConnect.Picture = LoadPicture(App.Path & "\Graficos\conectar.jpg")
        Me.Visible = False
        
        
    Case 2
        Call PlayWaveDS(SND_WAV_DICE)
        Call TirarDados
      
End Select


End Sub


Function RandomNumber(ByVal LowerBound As Variant, ByVal UpperBound As Variant) As Single

Randomize Timer

RandomNumber = (UpperBound - LowerBound + 1) * Rnd + LowerBound
If RandomNumber > UpperBound Then RandomNumber = UpperBound

End Function


Private Sub TirarDados()
lbFuerza.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
lbInteligencia.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
lbAgilidad.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
lbCarisma.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
lbConstitucion.Caption = CInt(RandomNumber(1, 6) + RandomNumber(1, 6) + RandomNumber(1, 6))
End Sub

Private Sub Command1_Click(Index As Integer)
Call PlayWaveDS(SND_WAV_CLICK)

Dim indice
If Index Mod 2 = 0 Then
    If SkillPoints > 0 Then
        indice = Index \ 2
        Skill(indice).Caption = Val(Skill(indice).Caption) + 1
        SkillPoints = SkillPoints - 1
    End If
Else
    If SkillPoints < 10 Then
        
        indice = Index \ 2
        If Val(Skill(indice).Caption) > 0 Then
            Skill(indice).Caption = Val(Skill(indice).Caption) - 1
            SkillPoints = SkillPoints + 1
        End If
    End If
End If

puntos.Caption = SkillPoints
End Sub

' pulsando deprisa, VB6 cuenta el segundo clic como doble clic
Private Sub Command1_DblClick(Index As Integer)
Call Command1_Click(Index)
End Sub

Private Sub Form_Load()
SkillPoints = 10
puntos.Caption = SkillPoints
Encendido = -1
Me.Picture = LoadPicture(App.Path & CARPETA & "Fondo.jpg")
imgHogar.Picture = LoadPicture(App.Path & CARPETA & "Mapa.jpg")

Dim i As Integer
lstProfesion.Clear
For i = LBound(ListaClases) To UBound(ListaClases)
    lstProfesion.AddItem ListaClases(i)
Next i

lstProfesion.ListIndex = 0
lstGenero.ListIndex = 0
lstRaza.ListIndex = 0
lstHogar.ListIndex = 0

Call TirarDados
End Sub

' Ilumina el boton que tiene el raton encima; -1 los apaga todos.
Private Sub Encender(ByVal Cual As Integer)
If Cual = Encendido Then Exit Sub
If Encendido >= 0 Then boton(Encendido).Picture = LoadPicture()
Encendido = Cual
If Cual >= 0 Then boton(Cual).Picture = LoadPicture(App.Path & CARPETA & "Boton" & Cual & ".jpg")
End Sub

Private Sub boton_MouseMove(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
Call Encender(Index)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
Call Encender(-1)
End Sub


Private Sub lstProfesion_Click()
Dim Ruta As String
Ruta = App.Path & CARPETA & lstProfesion.Text & ".jpg"
' hay clases sin retrato propio
If Dir$(Ruta) = "" Then Ruta = App.Path & CARPETA & "SinRetrato.jpg"
Image1.Picture = LoadPicture(Ruta)
End Sub

Private Sub txtNombre_Change()
txtNombre.Text = LTrim(txtNombre.Text)
End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
 KeyAscii = Asc(UCase(Chr(KeyAscii)))
End Sub
