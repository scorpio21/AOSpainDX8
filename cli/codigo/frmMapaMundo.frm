VERSION 5.00
Begin VB.Form frmMapaMundo 
   BackColor       =   &H00121314&
   BorderStyle     =   0  'None
   Caption         =   "Mapa del mundo"
   ClientHeight    =   9600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   13440
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   640
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   896
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picMapa 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00DEDEDE&
      ScaleMode       =   3  'Pixel
      Height          =   8220
      Left            =   240
      TabStop         =   0   'False
      Top             =   1140
      Width           =   9600
   End
   Begin VB.TextBox txtBuscar 
      Appearance      =   0  'Flat
      BackColor       =   &H00080808&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   10410
      TabStop         =   0   'False
      Top             =   420
      Width           =   1890
   End
   Begin VB.Label lblBuscar 
      Alignment       =   0
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   405
      Left            =   12420
      Top             =   330
      Width           =   405
   End
   Begin VB.Label lblCerrar 
      Alignment       =   0
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   345
      Left            =   12930
      Top             =   150
      Width           =   345
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1   'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0046AAD7&
      Height          =   300
      Left            =   10080
      Top             =   1200
      Width           =   3090
   End
   Begin VB.Label lblZona 
      Alignment       =   2
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   225
      Left            =   10080
      Top             =   1515
      Width           =   3090
   End
   Begin VB.Image imgDungeons 
      Height          =   240
      Left            =   10230
      Top             =   1770
      Width           =   240
   End
   Begin VB.Image imgRef 
      Height          =   240
      Left            =   11640
      Top             =   1770
      Width           =   240
   End
   Begin VB.Label lblDungeons 
      Alignment       =   0
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   240
      Left            =   10530
      Top             =   1785
      Width           =   990
   End
   Begin VB.Label lblRef 
      Alignment       =   0
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   240
      Left            =   11940
      Top             =   1785
      Width           =   1140
   End
   Begin VB.PictureBox picLista 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00121314&
      BorderStyle     =   0  'None
      ForeColor       =   &H00DEDEDE&
      ScaleMode       =   3  'Pixel
      Height          =   1440
      Left            =   10140
      TabStop         =   0   'False
      Top             =   2790
      Width           =   2970
   End
   Begin VB.VScrollBar vsLista 
      Height          =   1440
      Left            =   12900
      TabStop         =   0   'False
      Top             =   2790
      Width           =   210
   End
   Begin VB.PictureBox picBicho 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H001E1E1E&
      BorderStyle     =   0  'None
      ForeColor       =   &H00DEDEDE&
      ScaleMode       =   3  'Pixel
      Height          =   1950
      Left            =   10500
      TabStop         =   0   'False
      Top             =   4680
      Width           =   2250
   End
   Begin VB.Label lblVida 
      Alignment       =   2
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   240
      Left            =   10500
      Top             =   6765
      Width           =   1050
   End
   Begin VB.Label lblGolpe 
      Alignment       =   2
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   240
      Left            =   12030
      Top             =   6765
      Width           =   1050
   End
   Begin VB.Label lblExp 
      Alignment       =   2
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   240
      Left            =   10500
      Top             =   7125
      Width           =   1050
   End
   Begin VB.Label lblOro 
      Alignment       =   2
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      Height          =   240
      Left            =   12030
      Top             =   7125
      Width           =   1050
   End
   Begin VB.Image imgPremio 
      Index           =   0
      Height          =   420
      Left            =   10200
      Top             =   7890
      Width           =   420
   End
   Begin VB.Label lblPremio 
      Alignment       =   0
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      WordWrap        =   -1  'True
      Index           =   0
      Height          =   450
      Left            =   10740
      Top             =   7890
      Width           =   2370
   End
   Begin VB.Image imgPremio 
      Index           =   1
      Height          =   420
      Left            =   10200
      Top             =   8400
      Width           =   420
   End
   Begin VB.Label lblPremio 
      Alignment       =   0
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      WordWrap        =   -1  'True
      Index           =   1
      Height          =   450
      Left            =   10740
      Top             =   8400
      Width           =   2370
   End
   Begin VB.Image imgPremio 
      Index           =   2
      Height          =   420
      Left            =   10200
      Top             =   8910
      Width           =   420
   End
   Begin VB.Label lblPremio 
      Alignment       =   0
      BackStyle       =   0  'Transparent
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00DEDEDE&
      WordWrap        =   -1  'True
      Index           =   2
      Height          =   450
      Left            =   10740
      Top             =   8910
      Width           =   2370
   End
End
Attribute VB_Name = "frmMapaMundo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Mapa del mundo (F2). Los datos y las imagenes salen de
' Herramientas\generar_mapa_juego.py: Init\mapamundo.ini y Recursos\MapaMundo\

Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessageW Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Private Const FILAS As Integer = 6
Private Const ALTO_FILA As Integer = 16

Private Type tCelda
    Mapa As Integer
    X As Integer
    Y As Integer
    Ancho As Integer
    Alto As Integer
End Type

Private Celdas() As tCelda
Private NumCeldas As Integer
Private Bichos() As Integer
Private Cantidad() As Integer
Private NumBichos As Integer
Private Sel As Integer
Private Elegido As Integer
Private VerDungeons As Boolean
Private VerRef As Boolean
Private HayDatos As Boolean

Private Function Dato(ByVal Seccion As String, ByVal Clave As String) As String
    Dato = GetVar(iniPath & "mapamundo.ini", Seccion, Clave)
End Function

Private Function Carpeta() As String
    Carpeta = App.Path & "\Recursos\MapaMundo\"
End Function

Private Sub Form_Load()
    lblDungeons.Caption = "Dungeons"
    lblRef.Caption = "Referencias"
    vsLista.Visible = False

    HayDatos = Dir$(Carpeta & "fondo.bmp") <> "" And Val(Dato("General", "N")) > 0
    If Not HayDatos Then
        lblTitulo.Caption = "Faltan los datos del mapa"
        Exit Sub
    End If

    Me.Picture = LoadPicture(Carpeta & "fondo.bmp")
    CargarVista
    Elegir CurMap
End Sub

' Se cierra al soltar la tecla: si fuera al pulsarla, frmMain la volveria a abrir
Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF2 Or KeyCode = vbKeyEscape Then Unload Me
End Sub

' La ventana no tiene barra de titulo: se arrastra por la cabecera
Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button = vbLeftButton And Y < 66 Then
        ReleaseCapture
        SendMessageW Me.hWnd, &HA1, 2, 0
    End If
End Sub

Private Sub lblCerrar_Click()
    Unload Me
End Sub

Private Sub lblDungeons_Click()
    imgDungeons_Click
End Sub

Private Sub lblRef_Click()
    imgRef_Click
End Sub

Private Sub imgDungeons_Click()
    If Not HayDatos Then Exit Sub
    VerDungeons = Not VerDungeons
    CargarVista
End Sub

Private Sub imgRef_Click()
    If Not HayDatos Then Exit Sub
    VerRef = Not VerRef
    CargarVista
End Sub

' Carga la imagen y las zonas pulsables segun las dos casillas
Private Sub CargarVista()
    Dim i As Integer
    Dim P() As String
    Dim Seccion As String

    Seccion = IIf(VerDungeons, "Dungeons", "General")
    imgDungeons.Picture = LoadPicture(Carpeta & IIf(VerDungeons, "check_on.bmp", "check_off.bmp"))
    imgRef.Picture = LoadPicture(Carpeta & IIf(VerRef, "check_on.bmp", "check_off.bmp"))
    picMapa.Picture = LoadPicture(Carpeta & IIf(VerDungeons, "dungeons", "mundo") & IIf(VerRef, "_ref", "") & ".bmp")

    NumCeldas = Val(Dato(Seccion, "N"))
    ReDim Celdas(0 To NumCeldas)
    For i = 1 To NumCeldas
        P = Split(Dato(Seccion, "C" & i), ",")
        Celdas(i).Mapa = Val(P(0))
        Celdas(i).X = Val(P(1))
        Celdas(i).Y = Val(P(2))
        Celdas(i).Ancho = Val(P(3))
        Celdas(i).Alto = Val(P(4))
    Next i
    Marcar
End Sub

Private Function CeldaDe(ByVal Mapa As Integer) As Integer
    Dim i As Integer
    For i = 1 To NumCeldas
        If Celdas(i).Mapa = Mapa Then
            CeldaDe = i
            Exit Function
        End If
    Next i
End Function

Private Sub Marcar()
    Dim i As Integer

    picMapa.Cls
    i = CeldaDe(Elegido)
    If i > 0 Then
        With Celdas(i)
            picMapa.DrawWidth = 2
            picMapa.FillStyle = vbFSTransparent
            picMapa.Line (.X, .Y)-(.X + .Ancho, .Y + .Alto), RGB(255, 40, 40), B
        End With
    End If
    i = CeldaDe(CurMap)
    If i > 0 Then
        With Celdas(i)
            picMapa.DrawWidth = 1
            picMapa.FillStyle = vbFSSolid
            picMapa.FillColor = RGB(255, 30, 30)
            picMapa.Circle (.X + .Ancho \ 2, .Y + .Alto \ 2), 4, vbWhite
        End With
    End If
    picMapa.Refresh
End Sub

Private Sub Elegir(ByVal Mapa As Integer)
    Dim i As Integer
    Dim P() As String

    Elegido = Mapa
    Marcar

    lblTitulo.Caption = Dato("Mapa" & Mapa, "Nombre") & " (" & Mapa & ")"
    lblZona.Caption = IIf(Dato("Mapa" & Mapa, "Seguro") = "1", "Zona segura", "Zona de combate")

    NumBichos = Val(Dato("Mapa" & Mapa, "N"))
    ReDim Bichos(0 To NumBichos)
    ReDim Cantidad(0 To NumBichos)
    For i = 1 To NumBichos
        P = Split(Dato("Mapa" & Mapa, "B" & i), ",")
        Bichos(i) = Val(P(0))
        Cantidad(i) = Val(P(1))
    Next i

    vsLista.Value = 0
    vsLista.Visible = NumBichos > FILAS
    If NumBichos > FILAS Then vsLista.Max = NumBichos - FILAS
    Seleccionar IIf(NumBichos > 0, 1, 0)
End Sub

Private Sub PintarLista()
    Dim i As Integer, Fila As Integer, Y As Integer, Derecha As Integer
    Dim Texto As String

    picLista.Cls
    Derecha = IIf(vsLista.Visible, 180, 194)
    If NumBichos = 0 Then
        picLista.CurrentX = 4
        picLista.CurrentY = 2
        picLista.Print "Sin criaturas"
    End If
    For Fila = 0 To FILAS - 1
        i = vsLista.Value + Fila + 1
        If i > NumBichos Then Exit For
        Y = Fila * ALTO_FILA
        If i = Sel Then picLista.Line (0, Y)-(Derecha + 3, Y + ALTO_FILA - 1), RGB(22, 110, 200), BF
        picLista.CurrentX = 4
        picLista.CurrentY = Y + 1
        picLista.Print Dato("Npc" & Bichos(i), "Nombre");
        Texto = CStr(Cantidad(i))
        picLista.CurrentX = Derecha - picLista.TextWidth(Texto)
        picLista.CurrentY = Y + 1
        picLista.Print Texto;
    Next Fila
    picLista.Refresh
End Sub

Private Sub Seleccionar(ByVal Cual As Integer)
    Dim S As String
    Dim i As Integer, N As Integer
    Dim P() As String

    Sel = Cual
    PintarLista

    Set picBicho.Picture = Nothing
    lblVida.Caption = ""
    lblGolpe.Caption = ""
    lblExp.Caption = ""
    lblOro.Caption = ""
    For i = 0 To 2
        Set imgPremio(i).Picture = Nothing
        lblPremio(i).Caption = ""
    Next i
    If Sel = 0 Then Exit Sub

    S = "Npc" & Bichos(Sel)
    If Dir$(Carpeta & "npc" & Bichos(Sel) & ".bmp") <> "" Then
        picBicho.Picture = LoadPicture(Carpeta & "npc" & Bichos(Sel) & ".bmp")
    End If
    lblVida.Caption = Dato(S, "Vida")
    lblGolpe.Caption = Dato(S, "Golpe")
    lblExp.Caption = Dato(S, "Exp")
    lblOro.Caption = Dato(S, "Oro")

    N = Val(Dato(S, "Premios"))
    If N = 0 Then lblPremio(0).Caption = "Nada"
    For i = 0 To IIf(N > 3, 2, N - 1)
        P = Split(Dato(S, "P" & (i + 1)), ",")
        lblPremio(i).Caption = P(1)
        If Dir$(Carpeta & "obj" & Val(P(0)) & ".bmp") <> "" Then
            imgPremio(i).Picture = LoadPicture(Carpeta & "obj" & Val(P(0)) & ".bmp")
        End If
    Next i
    If N > 3 Then lblPremio(2).Caption = lblPremio(2).Caption & " (y " & (N - 3) & " mas)"
End Sub

Private Sub picLista_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Integer
    i = vsLista.Value + Int(Y / ALTO_FILA) + 1
    If i >= 1 And i <= NumBichos Then Seleccionar i
End Sub

Private Sub vsLista_Change()
    PintarLista
End Sub

Private Sub vsLista_Scroll()
    PintarLista
End Sub

Private Sub picMapa_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Integer
    For i = 1 To NumCeldas
        With Celdas(i)
            If X >= .X And X < .X + .Ancho And Y >= .Y And Y < .Y + .Alto Then
                Elegir .Mapa
                Exit Sub
            End If
        End With
    Next i
End Sub

Private Sub lblBuscar_Click()
    Buscar
End Sub

Private Sub txtBuscar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Buscar
    End If
End Sub

' Busca por numero de mapa, parte del nombre del mapa o nombre de una criatura.
' Repetir la busqueda pasa al siguiente mapa que coincide.
Private Sub Buscar()
    Dim Texto As String
    Dim i As Integer, m As Integer, Cual As Integer

    Texto = Trim$(txtBuscar.Text)
    If Not HayDatos Or Texto = "" Then Exit Sub

    If IsNumeric(Texto) Then
        If Val(Texto) > 0 And Val(Texto) <= 300 Then
            If Dato("Mapa" & Val(Texto), "N") <> "" Then
                IrA Val(Texto)
                Exit Sub
            End If
        End If
    Else
        For i = 1 To 300
            m = (Elegido + i - 1) Mod 300 + 1
            If InStr(1, Dato("Mapa" & m, "Nombre"), Texto, vbTextCompare) > 0 Then
                IrA m
                Exit Sub
            End If
        Next i
        For i = 1 To 300
            m = (Elegido + i - 1) Mod 300 + 1
            Cual = CriaturaEn(m, Texto)
            If Cual > 0 Then
                IrA m
                If Cual > FILAS Then vsLista.Value = Cual - FILAS
                Seleccionar Cual
                Exit Sub
            End If
        Next i
    End If
    lblTitulo.Caption = "No encontrado"
End Sub

' Posicion en la lista del mapa de la primera criatura con ese nombre (0 si no hay)
Private Function CriaturaEn(ByVal Mapa As Integer, ByVal Texto As String) As Integer
    Dim i As Integer
    For i = 1 To Val(Dato("Mapa" & Mapa, "N"))
        If InStr(1, Dato("Npc" & Val(Dato("Mapa" & Mapa, "B" & i)), "Nombre"), Texto, vbTextCompare) > 0 Then
            CriaturaEn = i
            Exit Function
        End If
    Next i
End Function

' Elige el mapa y, si esta en la otra vista, cambia a ella
Private Sub IrA(ByVal Mapa As Integer)
    Elegido = Mapa
    If CeldaDe(Mapa) = 0 Then
        VerDungeons = Not VerDungeons
        CargarVista
        If CeldaDe(Mapa) = 0 Then
            VerDungeons = Not VerDungeons
            CargarVista
        End If
    End If
    Elegir Mapa
End Sub
