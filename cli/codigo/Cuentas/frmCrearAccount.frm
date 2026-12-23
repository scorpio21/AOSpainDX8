VERSION 5.00
Begin VB.Form frmCrearAccount 
   BorderStyle     =   0  'None
   ClientHeight    =   7800
   ClientLeft      =   0
   ClientTop       =   60
   ClientWidth     =   9600
   ControlBox      =   0   'False
   Icon            =   "frmCrearAccount.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7800
   ScaleWidth      =   9600
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      Locked          =   -1  'True
      ForeColor       =   &H00F0D6E2&
      BackColor       =   &H0034171E&
      BorderStyle     =   0  'None
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1725
      Left            =   5130
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Text            =   "frmCrearAccount.frx":000C
      Top             =   4425
      Width           =   3945
   End
   Begin VB.TextBox respuesta 
      BorderStyle     =   0  'None
      Alignment       =   0  'Left Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   285
      Left            =   5190
      TabIndex        =   6
      Top             =   2790
      Width           =   3810
   End
   Begin VB.TextBox pregunta 
      BorderStyle     =   0  'None
      Alignment       =   0  'Left Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   285
      Left            =   5190
      TabIndex        =   5
      Top             =   1890
      Width           =   3810
   End
   Begin VB.CheckBox Check1 
      Appearance      =   0  'Flat
      BackColor       =   &H001D0C10&
      Caption         =   ""
      Height          =   195
      Left            =   540
      TabIndex        =   7
      Top             =   6465
      Width           =   195
   End
   Begin VB.TextBox Mail2 
      BorderStyle     =   0  'None
      Alignment       =   0  'Left Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   285
      Left            =   600
      TabIndex        =   4
      Top             =   5490
      Width           =   3810
   End
   Begin VB.TextBox Nombre 
      Alignment       =   0  'Left Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   285
      Left            =   600
      MaxLength       =   25
      TabIndex        =   0
      Top             =   1890
      Width           =   3810
   End
   Begin VB.TextBox Pass 
      BorderStyle     =   0  'None
      Alignment       =   0  'Left Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   600
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   2790
      Width           =   3810
   End
   Begin VB.TextBox RePass 
      BorderStyle     =   0  'None
      Alignment       =   0  'Left Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   600
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   3690
      Width           =   3810
   End
   Begin VB.TextBox Mail 
      BorderStyle     =   0  'None
      Alignment       =   0  'Left Justify
      Appearance      =   0  'Flat
      BackColor       =   &H0034171E&
      BeginProperty Font 
         Name            =   "Candara"
         Size            =   11
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00F0D6E2&
      Height          =   285
      Left            =   600
      TabIndex        =   3
      Top             =   4590
      Width           =   3810
   End
   Begin VB.Image Image1 
      Height          =   570
      Left            =   510
      Top             =   6840
      Width           =   2700
   End
   Begin VB.Image Image2 
      Height          =   570
      Left            =   6390
      Top             =   6840
      Width           =   2700
   End
End
Attribute VB_Name = "frmCrearAccount"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub Form_Load()
Me.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_Fondo.jpg")
Image1.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BAtrasN.jpg")
Image2.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BCrearN.jpg")
End Sub
Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
Image1.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BAtrasN.jpg")
Image2.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BCrearN.jpg")
End Sub

Private Sub Image1_Click()
Unload Me

End Sub

Private Sub Image1_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
Image1.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BAtrasA.jpg")
End Sub

Private Sub Image1_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
Image1.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BAtrasI.jpg")
End Sub

Private Sub Image2_Click()
If Len(nombre.Text) < 5 Then
    MsgBox "El nombre de la cuenta debe de tener mas de 4 caracteres.", vbCritical
    Exit Sub
End If
        
If Len(Pass.Text) < 6 Then
    MsgBox "El password de la cuenta debe de tener mas de 6 caracteres.", vbCritical
    Exit Sub
End If

If Pass <> RePass Then
    MsgBox "Las passwords que tipeo no coinciden", , "Coco rules"
    Exit Sub
End If

If Not CheckMailString(Mail) Then
    MsgBox "Direccion de mail invalida."
    Exit Sub
End If
If Mail.Text <> Mail2.Text Then
MsgBox "Los emails no coinciden"
Exit Sub
End If
If nombre = "" Or Pass = "" Or RePass = "" Or Mail = "" Or pregunta = "" Or respuesta = "" Then
    MsgBox "Completa todo!"
    Exit Sub
End If
If Not Check1.value = vbChecked Then
    MsgBox "Debe Aceptar los términos y Reglamento para poder crear la cuenta.", vbCritical
    Exit Sub
End If
Call SendData("NACCNT" & nombre & "," & Pass & "," & Mail & "," & pregunta & "," & respuesta)

Unload Me
End Sub

Private Sub Image2_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
Image2.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BCrearA.jpg")
End Sub

Private Sub Image2_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
Image2.Picture = LoadPicture(App.Path & "\Graficos\Principal\CrearCuenta_BCrearI.jpg")
End Sub
