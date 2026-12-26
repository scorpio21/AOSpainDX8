Attribute VB_Name = "modTiraClima"
Option Explicit

' Tira del cielo en la parte de abajo de la pantalla: la hora del mundo y el tiempo que
' hace, con lluvia, nieve, arena, estrellas y rayos dibujados encima.
' Imagenes de 228x33 en el .res: 2000-2023 las horas y 2024-2029 los cielos de mal tiempo
' (lluvia, nieve y arena, de dia y de noche). Ver Herramientas\generar_iconos_res.py.

Private Const ANCHO As Long = 228
Private Const ALTO As Long = 33
Private Const CADA As Long = 50         ' milisegundos entre cuadros
Private Const FUNDIDO As Long = 1500    ' lo que tarda en cambiar de hora
Private Const GOTAS As Long = 110

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal W As Long, ByVal H As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObj As Long) As Long
Private Declare Function SetPixelV Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal Color As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Origen As Long, ByVal Xo As Long, ByVal Yo As Long, ByVal Rop As Long) As Long
Private Declare Function AlphaBlend Lib "msimg32" (ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Origen As Long, ByVal Xo As Long, ByVal Yo As Long, ByVal Wo As Long, ByVal Ho As Long, ByVal Mezcla As Long) As Long

Private Imagen(2000 To 2029) As Object  ' StdPicture, cargadas segun hacen falta
Private Lienzo As Long, Blanco As Long  ' memorias de dibujo
Private Ultimo As Long
Private Actual As Integer, Anterior As Integer, Desde As Long
Private Cayendo As Long                 ' que clima tienen las particulas
Private PX(1 To GOTAS) As Single, PY(1 To GOTAS) As Single
Private RayoX As Long, ConRayo As Boolean

Public Function TiraBase(ByVal Hora As Single) As Integer
    TiraBase = 2000 + Int(Hora) Mod 24
End Function

' El cielo de mal tiempo que se pone encima; 0 si esta despejado
Public Function TiraCapa(ByVal Clima As Long, ByVal Hora As Single) As Integer
    If Clima = ecNada Then Exit Function
    TiraCapa = 2024 + (Clima - ecLluvia) * 2
    If Hora < 6 Or Hora >= 20 Then TiraCapa = TiraCapa + 1
End Function

Public Function TiraTexto(ByVal Clima As Long, ByVal Hora As Single) As String
    TiraTexto = Format$(Int(Hora), "00") & ":" & Format$(Int((Hora - Int(Hora)) * 60), "00")
    Select Case Clima
        Case ecLluvia: TiraTexto = TiraTexto & " - Lluvia"
        Case ecNieve: TiraTexto = TiraTexto & " - Nieve"
        Case ecArena: TiraTexto = TiraTexto & " - Tormenta de arena"
    End Select
End Function

' Se llama en cada cuadro del juego; pic es la casilla de 228x33 con AutoRedraw
Public Sub TiraCuadro(ByVal pic As Object, ByVal Ahora As Long)
    Dim Hora As Single, Clima As Long, Nueva As Integer, Paso As Single, Texto As String, Ver As Boolean

    If Ahora - Ultimo >= 0 And Ahora - Ultimo < CADA Then Exit Sub
    Ultimo = Ahora

    ' bajo tierra no se ve el cielo
    Ver = Not EsMazmorra(UserMap)
    If pic.Visible <> Ver Then pic.Visible = Ver
    If Not Ver Then Exit Sub

    Hora = HoraDelMundo
    Clima = ClimaAqui
    If Lienzo = 0 Then Call Preparar(pic)

    Nueva = TiraBase(Hora)
    If Nueva <> Actual Then
        Anterior = Actual
        Actual = Nueva
        Desde = Ahora
    End If
    Paso = 1
    If Anterior <> 0 Then
        Paso = (Ahora - Desde) / FUNDIDO
        If Paso >= 1 Or Paso < 0 Then Paso = 1: Anterior = 0
    End If
    If Paso < 1 Then
        Call Poner(pic.hDC, Anterior, 1)
        Call Poner(pic.hDC, Actual, Paso)
    Else
        Call Poner(pic.hDC, Actual, 1)
    End If

    If Clima <> ecNada Then
        Call Poner(pic.hDC, TiraCapa(Clima, Hora), FuerzaLluvia)
    ElseIf Hora >= 21 Or Hora < 5 Then
        Call Destellos(pic.hDC, Ahora)
    End If

    Call Rayos(pic.hDC)
    Call Particulas(pic.hDC, Clima)

    Texto = TiraTexto(Clima, Hora)
    If pic.ToolTipText <> Texto Then pic.ToolTipText = Texto
    pic.Refresh
End Sub

Private Sub Preparar(ByVal pic As Object)
    Dim Bmp As Long
    Lienzo = CreateCompatibleDC(pic.hDC)
    Blanco = CreateCompatibleDC(pic.hDC)
    Bmp = CreateCompatibleBitmap(pic.hDC, 1, 1)
    SelectObject Blanco, Bmp
    SetPixelV Blanco, 0, 0, vbWhite
End Sub

' Dibuja una imagen del .res, entera o transparentada
Private Sub Poner(ByVal hDC As Long, ByVal Cual As Integer, ByVal Cuanto As Single)
    Dim Antes As Long
    If Cuanto <= 0 Then Exit Sub
    If Imagen(Cual) Is Nothing Then Set Imagen(Cual) = LoadResPicture(Cual, vbResBitmap)
    Antes = SelectObject(Lienzo, Imagen(Cual).Handle)
    If Cuanto >= 1 Then
        BitBlt hDC, 0, 0, ANCHO, ALTO, Lienzo, 0, 0, vbSrcCopy
    Else
        AlphaBlend hDC, 0, 0, ANCHO, ALTO, Lienzo, 0, 0, ANCHO, ALTO, CLng(Cuanto * 255) * &H10000
    End If
    SelectObject Lienzo, Antes
End Sub

' Unas pocas estrellas que parpadean
Private Sub Destellos(ByVal hDC As Long, ByVal Ahora As Long)
    Dim i As Long
    For i = 1 To 12
        If ((Ahora \ 300) + i * 3) Mod 7 < 3 Then
            SetPixelV hDC, (i * 41) Mod ANCHO, (i * 5) Mod 12, RGB(235, 240, 255)
        End If
    Next i
End Sub

' El relampago ilumina el cielo y deja ver el rayo
Private Sub Rayos(ByVal hDC As Long)
    Dim Brillo As Single, X As Long, Y As Long
    Brillo = BrilloRelampago
    If Brillo <= 0 Then ConRayo = False: Exit Sub
    AlphaBlend hDC, 0, 0, ANCHO, ALTO, Blanco, 0, 0, 1, 1, CLng(Brillo * 255) * &H10000
    If Not ConRayo Then ConRayo = True: RayoX = 15 + Rnd * (ANCHO - 30)
    X = RayoX
    For Y = 0 To 21
        If Y Mod 4 = 0 Then X = X + Int(Rnd * 7) - 3
        SetPixelV hDC, X, Y, vbWhite
        SetPixelV hDC, X + 1, Y, RGB(200, 210, 255)
    Next Y
End Sub

Private Sub Particulas(ByVal hDC As Long, ByVal Clima As Long)
    Dim i As Long, N As Long, X As Long, Y As Long
    If Clima = ecNada Then Exit Sub
    If Clima <> Cayendo Then
        Cayendo = Clima
        For i = 1 To GOTAS
            PX(i) = Rnd * ANCHO
            PY(i) = Rnd * ALTO
        Next i
    End If
    N = GOTAS * FuerzaLluvia
    For i = 1 To N
        Select Case Clima
            Case ecLluvia
                PX(i) = PX(i) - 1.5
                PY(i) = PY(i) + 5
            Case ecNieve
                PX(i) = PX(i) + Sin((PY(i) + i) / 4) * 0.7
                PY(i) = PY(i) + 0.6 + (i Mod 3) * 0.3
            Case Else
                PX(i) = PX(i) + 6 + i Mod 4
                PY(i) = PY(i) + Sin((PX(i) + i) / 9) * 0.8
        End Select
        If PY(i) >= ALTO Then PY(i) = PY(i) - ALTO: PX(i) = Rnd * ANCHO
        If PY(i) < 0 Then PY(i) = PY(i) + ALTO
        If PX(i) < 0 Then PX(i) = PX(i) + ANCHO
        If PX(i) >= ANCHO Then PX(i) = PX(i) - ANCHO: PY(i) = Rnd * ALTO
        X = Int(PX(i)): Y = Int(PY(i))
        Select Case Clima
            Case ecLluvia
                SetPixelV hDC, X, Y, RGB(150, 175, 215)
                SetPixelV hDC, X, Y + 1, RGB(170, 195, 235)
                SetPixelV hDC, X - 1, Y + 2, RGB(200, 220, 250)
            Case ecNieve
                SetPixelV hDC, X, Y, vbWhite
                If i Mod 4 = 0 Then SetPixelV hDC, X + 1, Y, vbWhite: SetPixelV hDC, X, Y + 1, vbWhite
            Case Else
                SetPixelV hDC, X, Y, RGB(240, 200, 130)
                SetPixelV hDC, X - 1, Y, RGB(215, 170, 105)
                SetPixelV hDC, X - 2, Y, RGB(185, 140, 85)
        End Select
    Next i
End Sub
