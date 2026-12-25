VERSION 5.00
Begin VB.Form frmTrabajo 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00160A10&
   BorderStyle     =   0  'None
   Caption         =   "Trabajando"
   ClientHeight    =   5400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8400
   ControlBox      =   0   'False
   LinkTopic       =   "frmTrabajo"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   360
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Animacion 
      Interval        =   50
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "frmTrabajo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Animacion mientras la fragua o el yunque trabajan. El tiempo lo lleva el servidor
' (mensajes TRB y TRF); aqui solo se cuenta hacia atras entre un aviso y el siguiente.

Private Const CHISPAS As Integer = 60
Private Const GOLPE_X As Single = 256
Private Const GOLPE_Y As Single = 246
Private Const SIERRA_X As Single = 270
Private Const SIERRA_Y As Single = 154
Private Const AGUJA_X As Single = 280
Private Const AGUJA_Y As Single = 190
Private Const CALDERO_X As Single = 298
Private Const CALDERO_Y As Single = 96

Private Type tChispa
    X As Single
    Y As Single
    Vx As Single
    Vy As Single
    Vida As Integer
End Type

Private Chispa(1 To CHISPAS) As tChispa
Private Tipo As Integer
Private Grh As Long
Private Hechas As Integer
Private Total As Integer
Private Logradas As Integer
Private Segundos As Long        ' de cada unidad
Private Faltan As Single        ' de la unidad en curso
Private Nombre As String
Private Antes As Single
Private Paso As Long
Private Cargado As Integer      ' que fondo esta puesto

Public Sub Cargar(ByVal Datos As String)
    Dim c() As String
    c = Split(Datos, ",", 8)
    Tipo = Val(c(0)): Grh = Val(c(1)): Hechas = Val(c(2)): Total = Val(c(3))
    Segundos = Val(c(4)): Faltan = Val(c(5)): Logradas = Val(c(6)): Nombre = c(7)
    Antes = Timer
    If Cargado <> IIf(Tipo >= 3, Tipo, 1) Then
        Cargado = IIf(Tipo >= 3, Tipo, 1)
        Me.Picture = LoadPicture(App.Path & "\Graficos\Ventanas\" & IIf(Tipo = 5, "frmTrabajoPocion", IIf(Tipo = 4, "frmTrabajoTela", IIf(Tipo = 3, "frmTrabajoMadera", "frmTrabajo"))) & ".jpg")
    End If
    Call Pintar
End Sub

Private Sub Form_Load()
    Randomize
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Trabajando = False
End Sub

Private Sub Animacion_Timer()
    Dim i As Integer, t As Single

    If Not frmMain.Socket1.Connected Then
        Unload Me
        Exit Sub
    End If
    t = Timer
    If t >= Antes Then Faltan = Faltan - (t - Antes)
    Antes = t
    If Faltan < 0 Then Faltan = 0

    Paso = Paso + 1
    For i = 1 To CHISPAS
        With Chispa(i)
            If .Vida > 0 Then
                .X = .X + .Vx: .Y = .Y + .Vy
                .Vy = .Vy + 0.55
                .Vida = .Vida - 1
            End If
        End With
    Next i
    If Tipo = 3 Then                         ' serrando: saltan virutas sin parar
        For i = 1 To CHISPAS
            If Chispa(i).Vida = 0 And Rnd < 0.12 Then
                With Chispa(i)
                    .X = SIERRA_X + Sin(Paso / 3) * 34 + Rnd * 20 - 10: .Y = SIERRA_Y + 22
                    .Vx = Rnd * 4 - 2
                    .Vy = -Rnd * 3
                    .Vida = 8 + Int(Rnd * 10)
                End With
            End If
        Next i
    ElseIf Tipo < 4 And Paso Mod 16 = 0 Then ' martillazo
        For i = 1 To CHISPAS
            With Chispa(i)
                .X = GOLPE_X: .Y = GOLPE_Y
                .Vx = Rnd * 14 - 7
                .Vy = -Rnd * 9 - 1
                .Vida = 6 + Int(Rnd * 12)
            End With
        Next i
    End If
    Call Pintar
End Sub

Private Sub Fuente(ByVal Cuerpo As Single, ByVal Negrita As Boolean, ByVal Color As Long)
    Me.FontName = "Tahoma"
    Me.FontSize = Cuerpo
    Me.FontBold = Negrita
    Me.ForeColor = Color
End Sub

Private Sub Texto(ByVal X As Long, ByVal Y As Long, ByVal s As String, Optional ByVal Alinea As Integer = 0)
    If Alinea = 1 Then X = X - Me.TextWidth(s) \ 2
    If Alinea = 2 Then X = X - Me.TextWidth(s)
    Me.CurrentX = X: Me.CurrentY = Y
    Me.Print s
End Sub

Private Function Reloj(ByVal s As Long) As String
    If s >= 3600 Then
        Reloj = (s \ 3600) & " h " & ((s Mod 3600) \ 60) & " min"
    ElseIf s >= 60 Then
        Reloj = (s \ 60) & " min " & (s Mod 60) & " s"
    Else
        Reloj = s & " s"
    End If
End Function

' La sierra que va y viene: hoja de acero con dientes y mango de madera
Private Sub Sierra(ByVal X As Single)
    Dim i As Integer, Y As Single

    Y = SIERRA_Y
    For i = 0 To 16                              ' hoja, mas estrecha hacia la punta
        Me.Line (X - 70, Y + i)-(X + 46, Y + 16), RGB(150 + i * 4, 154 + i * 4, 166 + i * 4)
    Next i
    For i = 0 To 13                              ' dientes
        Me.Line (X - 68 + i * 8, Y + 17)-(X - 65 + i * 8, Y + 23), RGB(206, 210, 222)
        Me.Line (X - 65 + i * 8, Y + 23)-(X - 61 + i * 8, Y + 17), RGB(120, 124, 138)
    Next i
    Me.Line (X + 44, Y - 8)-(X + 78, Y + 22), RGB(132, 78, 36), BF
    Me.Line (X + 44, Y - 8)-(X + 78, Y + 22), RGB(58, 30, 12), B
    Me.Line (X + 53, Y)-(X + 69, Y + 14), RGB(40, 22, 10), BF
End Sub

' La aguja que sube y baja, con su hilo y las puntadas que va dejando
Private Sub Aguja()
    Dim i As Integer, X As Single, Y As Single, Fase As Long

    Fase = Paso Mod 160                          ' avanza por la tela y vuelve a empezar
    X = AGUJA_X - 70 + Fase * 0.9
    Y = AGUJA_Y - Abs(Sin(Paso / 2.5)) * 30
    For i = 0 To Fase \ 9                        ' puntadas
        Me.Line (AGUJA_X - 70 + i * 8, AGUJA_Y + 14)-(AGUJA_X - 65 + i * 8, AGUJA_Y + 14), RGB(255, 222, 120)
    Next i
    Me.Line (X, Y - 26)-(X - 14, Y - 6), RGB(255, 222, 120)      ' hilo
    Me.Line (X - 14, Y - 6)-(X - 34, AGUJA_Y + 14), RGB(255, 222, 120)
    For i = -2 To 2                              ' aguja de acero
        Me.Line (X + i, Y - 30)-(X, Y + 16), IIf(i = 0, RGB(250, 252, 255), RGB(150, 156, 172))
    Next i
    Me.Line (X - 1, Y - 27)-(X + 2, Y - 22), RGB(40, 40, 52), B  ' ojo
End Sub

' El caldero hierve: burbujas que suben, crecen y revientan
Private Sub Burbujas()
    Dim i As Integer, Fase As Single, X As Single, Y As Single, r As Single

    For i = 0 To 13
        Fase = ((Paso * (1 + (i Mod 3) * 0.3) + i * 23) Mod 60) / 60
        X = CALDERO_X + ((i * 37) Mod 34) - 17 + Sin(Paso / 7 + i) * 6 * Fase
        Y = CALDERO_Y - Fase * 40
        r = 1 + Fase * (2 + i Mod 3)
        Me.Circle (X, Y), r, IIf(i Mod 3 = 0, RGB(170, 255, 190), IIf(i Mod 3 = 1, RGB(120, 230, 160), RGB(214, 190, 255)))
        Me.PSet (X - r / 3, Y - r / 3), RGB(255, 255, 255)
    Next i
End Sub

Private Sub Pintar()
    Dim i As Integer, Ancho As Long, Avance As Single, Resto As Long

    If Total = 0 Then Exit Sub
    Me.Cls

    If Tipo = 3 Then
        Call Sierra(SIERRA_X + Sin(Paso / 3) * 34)
    End If
    If Tipo = 4 Then Call Aguja
    If Tipo = 5 Then Call Burbujas
    ' resplandor y chispas del martillazo
    If Tipo < 3 And Paso Mod 16 < 3 Then
        Me.FillStyle = 0: Me.FillColor = RGB(255, 236, 170)
        Me.Circle (GOLPE_X, GOLPE_Y), 7 - (Paso Mod 16) * 2, RGB(255, 190, 80)
        Me.FillStyle = 1
    End If
    For i = 1 To CHISPAS
        With Chispa(i)
            If .Vida > 0 Then
                Me.DrawWidth = IIf(.Vida > 9, 3, 2)
                Me.Line (.X, .Y)-(.X - .Vx * 0.8, .Y - .Vy * 0.8), IIf(Tipo = 3, IIf(.Vida > 9, RGB(238, 200, 140), RGB(178, 130, 80)), IIf(.Vida > 7, RGB(255, 232, 150), RGB(236, 110, 30)))
            End If
        End With
    Next i
    Me.DrawWidth = 1

    Call Fuente(13, True, RGB(255, 206, 110))
    Call Texto(280, 16, IIf(Tipo = 1, "Fundiendo ", IIf(Tipo = 5, "Preparando ", IIf(Tipo = 4, "Cosiendo ", IIf(Tipo = 3, "Construyendo ", "Forjando ")))) & Nombre, 1)

    Me.Line (24, 274)-(67, 317), RGB(6, 3, 10), BF
    Me.Line (24, 274)-(67, 317), RGB(214, 170, 82), B
    If Grh > 0 And Grh <= GrhCount Then
        If GrhData(Grh).Active Then Call GrhRenderToHdc(Grh, Me.hDC, 30, 280, True)
    End If

    Call Fuente(9, True, RGB(244, 238, 250))
    Call Texto(80, 272, "Van " & Hechas & " de " & Total & IIf(Tipo = 1, "  (" & Logradas & " lingotes)", ""))
    Resto = (Total - Hechas - 1) * Segundos + CLng(Faltan)
    If Resto < 0 Then Resto = 0
    Call Texto(534, 272, "Quedan " & Reloj(Resto), 2)

    ' barra de la unidad en curso
    Avance = 1 - Faltan / Segundos
    If Avance < 0 Then Avance = 0
    Ancho = 452 * Avance
    Me.Line (80, 290)-(534, 302), RGB(10, 6, 14), BF
    If Ancho > 1 Then Me.Line (81, 291)-(81 + Ancho, 301), RGB(214, 150, 40), BF
    Me.Line (80, 290)-(534, 302), RGB(130, 100, 50), B

    Call Fuente(8, False, RGB(190, 176, 204))
    Call Texto(80, 307, (3600 \ Segundos) & " por hora")
    Call Texto(24, 326, "Puedes cerrar el juego: el trabajo sigue solo.")

    Me.Line (414, 318)-(534, 340), RGB(80, 24, 30), BF
    Me.Line (414, 318)-(534, 340), RGB(214, 170, 82), B
    Call Fuente(9, True, RGB(255, 236, 220))
    Call Texto(474, 322, "Cancelar", 1)
    Me.Refresh
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Button <> vbLeftButton Then Exit Sub
    If X >= 414 And X <= 534 And Y >= 318 And Y <= 340 Then
        Call PlayWaveDS(SND_WAV_CLICK)
        Call SendData("CNT")
    ElseIf Y < 46 Then
        Call Auto_Drag(Me.hWnd)
    End If
End Sub
