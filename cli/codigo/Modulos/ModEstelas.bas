Attribute VB_Name = "ModEstelas"
Option Explicit

' Estela de los hechizos: una bola de luz que viaja del lanzador al objetivo.
' El efecto del hechizo (CFX) se guarda y se muestra cuando la bola llega.
' El servidor manda el rastro de cada hechizo (Estela= en Dat\Hechizos.dat).

Public Enum eEstela
    esOtros = 0
    esCuracion = 1
    esFuego = 2
    esHielo = 3
    esVeneno = 4
    esRayo = 5
    esLuz = 6
    esViento = 7
    esOscuridad = 8
    esMusica = 9
    esApocalipsis = 10
    esNuclear = 11
    esFuegoRosa = 12
    esFuegoAzul = 13
End Enum

Private Type tEstela
    Activa As Boolean
    Origen As Integer
    Destino As Integer
    Tipo As Integer
    Inicio As Long
    Duracion As Long
    X0 As Single            ' posiciones en pixeles del mapa
    Y0 As Single
    X1 As Single
    Y1 As Single
    Fx As Integer
    Loops As Integer
End Type

Private Const MAX_ESTELAS As Long = 20
Private Const PUNTOS As Long = 16          ' largo de la cola
Private Const SEPARACION As Single = 0.04  ' distancia entre puntos, en partes del recorrido
Private Const GRH_LUZ As Long = 32001      ' brillo redondo (particulas.ini)
Private Const GRH_CHISPA As Long = 32002
Private Const GRH_ESTRELLA As Long = 32005
Private Const GRH_CALAVERA As Long = 32006
Private Const GRH_ESTALLIDO As Long = 32008
Private Const GRH_LLAMA As Long = 32009
Private Const GRH_CRUZ As Long = 32011
Private Const GRH_BURBUJA As Long = 32018
Private Const GRH_ESFERA As Long = 32021
Private Const GRH_PUNTO As Long = 32031

Private Estelas(1 To MAX_ESTELAS) As tEstela

Public Sub LanzarEstela(ByVal Origen As Integer, ByVal Destino As Integer, ByVal Tipo As Integer)
    Dim i As Long, d As Single

    If Origen < 1 Or Origen > 10000 Or Destino < 1 Or Destino > 10000 Then Exit Sub
    If Origen = Destino Then Exit Sub
    If charlist(Origen).Active = 0 Or charlist(Destino).Active = 0 Then Exit Sub
    If GrhCount < GRH_PUNTO Then Exit Sub   ' no se cargaron los dibujos

    For i = 1 To MAX_ESTELAS
        If Not Estelas(i).Activa Then Exit For
    Next i
    If i > MAX_ESTELAS Then Exit Sub

    With Estelas(i)
        .Activa = True
        .Origen = Origen
        .Destino = Destino
        .Tipo = Tipo
        .Fx = 0
        .X0 = CentroX(Origen): .Y0 = CentroY(Origen)
        .X1 = CentroX(Destino): .Y1 = CentroY(Destino)
        d = Sqr((.X1 - .X0) ^ 2 + (.Y1 - .Y0) ^ 2)
        .Duracion = d * 1.8                    ' milisegundos
        If .Duracion < 160 Then .Duracion = 160
        If .Duracion > 600 Then .Duracion = 600
        If Tipo = esRayo Then .Duracion = 160  ' el rayo cae de golpe
        .Inicio = GetTickCount
    End With
End Sub

' Verdadero si hay una estela de camino: el efecto se mostrara al llegar
Public Function RetenerFx(ByVal Destino As Integer, ByVal Fx As Integer, ByVal Loops As Integer) As Boolean
    Dim i As Long

    For i = 1 To MAX_ESTELAS
        With Estelas(i)
            If .Activa And .Destino = Destino Then
                If GetTickCount - .Inicio < .Duracion Then
                    .Fx = Fx
                    .Loops = Loops
                    RetenerFx = True
                    Exit Function
                End If
            End If
        End With
    Next i
End Function

' BaseX/BaseY: lo que hay que sumar a un pixel del mapa para tener el de pantalla
Public Sub DibujarEstelas(ByVal BaseX As Long, ByVal BaseY As Long)
    Dim i As Long, t As Single

    For i = 1 To MAX_ESTELAS
        With Estelas(i)
            If .Activa Then
                If charlist(.Destino).Active <> 0 Then
                    .X1 = CentroX(.Destino): .Y1 = CentroY(.Destino)
                End If
                t = (GetTickCount - .Inicio) / .Duracion

                If t >= 1 And .Fx <> 0 Then
                    Call SetCharacterFx(.Destino, .Fx, .Loops)
                    .Fx = 0
                End If

                If .Tipo = esRayo Then
                    Call DibujarRayo(Estelas(i), t, BaseX, BaseY)
                    If t > 2.5 Then .Activa = False
                Else
                    Call DibujarCola(Estelas(i), t, BaseX, BaseY)
                    If t - (PUNTOS - 1) * SEPARACION > 1 Then .Activa = False
                End If
            End If
        End With
    Next i
End Sub

' La bola y su cola: cada tipo tiene su movimiento, sus dibujos y sus colores
Private Sub DibujarCola(ByRef E As tEstela, ByVal t As Single, ByVal BaseX As Long, ByVal BaseY As Long)
    Dim k As Long, s As Single, Cola As Single, Brillo As Single, Giro As Single
    Dim X As Single, Y As Single, nX As Single, nY As Single, d As Single, Lado As Single
    Dim Suelto As Long

    ' (nX, nY): hacia un lado del recorrido
    d = Sqr((E.X1 - E.X0) ^ 2 + (E.Y1 - E.Y0) ^ 2)
    If d < 1 Then d = 1
    nX = -(E.Y1 - E.Y0) / d
    nY = (E.X1 - E.X0) / d

    For k = PUNTOS - 1 To 0 Step -1
        s = t - k * SEPARACION
        If s >= 0 And s <= 1 Then
            Cola = k / PUNTOS           ' 0 en la cabeza, casi 1 al final
            Brillo = 1 - Cola
            X = BaseX + E.X0 + (E.X1 - E.X0) * s
            Y = BaseY + E.Y0 + (E.Y1 - E.Y0) * s
            Giro = s * d / 16
            Suelto = Int(Rnd * 17) - 8

            Select Case E.Tipo
                Case esCuracion         ' estrellas que suben
                    Punto GRH_LUZ, X, Y, 60, 230, 110, Brillo
                    If k Mod 2 = 1 Then Punto GRH_ESTRELLA, X + Suelto, Y - Cola * 34, 170, 255, 180, Brillo
                    If k = 0 Then Punto GRH_ESTRELLA, X, Y, 220, 255, 220, 1

                Case esFuego, esFuegoRosa, esFuegoAzul     ' llamas que se abren y suben
                    Lado = (Rnd - 0.5) * 26 * Cola
                    Call Llama(E.Tipo, X + nX * Lado, Y + nY * Lado - Cola * 14, Cola, Brillo, k)

                Case esHielo            ' cristales que caen
                    Punto GRH_LUZ, X, Y, 40, 130, 220, Brillo
                    If k Mod 3 = 0 Then Punto GRH_ESTALLIDO, X, Y, 150, 235, 255, Brillo
                    If k Mod 2 = 1 Then Punto GRH_ESTRELLA, X + Suelto, Y + Cola * 26, 200, 245, 255, Brillo

                Case esVeneno           ' burbujas que gotean
                    Lado = Sin(Giro) * 5
                    Punto GRH_LUZ, X + nX * Lado, Y + nY * Lado, 90, 170, 10, Brillo
                    If k Mod 2 = 0 Then Punto GRH_BURBUJA, X + Suelto, Y + Cola * 30, 190, 255, 60, Brillo

                Case esLuz              ' recta y brillante, con cruces
                    Punto GRH_LUZ, X, Y, 255, 210, 90, Brillo
                    Punto GRH_LUZ, X, Y, 120, 100, 50, Brillo
                    If k Mod 4 = 2 Then Punto GRH_CRUZ, X, Y - Cola * 12, 255, 235, 160, Brillo
                    If k = 0 Then Punto GRH_ESTRELLA, X, Y, 255, 255, 220, 1

                Case esViento           ' remolino
                    Lado = Sin(Giro) * (5 + 14 * Cola)
                    Punto GRH_BURBUJA, X + nX * Lado, Y + nY * Lado, 190, 240, 235, Brillo
                    Punto GRH_BURBUJA, X - nX * Lado, Y - nY * Lado, 130, 190, 200, Brillo
                    If k = 0 Then Punto GRH_LUZ, X, Y, 150, 200, 200, 1

                Case esOscuridad        ' calavera con dos hilos que se cruzan
                    Lado = Sin(Giro) * 12
                    If k > 0 Then
                        Punto GRH_LUZ, X + nX * Lado, Y + nY * Lado, 150, 20, 60, Brillo
                        Punto GRH_LUZ, X - nX * Lado, Y - nY * Lado, 90, 20, 170, Brillo
                    Else
                        Punto GRH_LUZ, X, Y, 130, 20, 120, 1
                        Punto GRH_CALAVERA, X, Y, 255, 150, 190, 1
                    End If

                Case esMusica           ' onda ancha que cambia de color
                    Lado = Sin(Giro * 1.3) * 16
                    Punto GRH_LUZ, X + nX * Lado, Y + nY * Lado, 255 - 170 * Cola, 90 + 90 * Cola, 220, Brillo
                    If k Mod 3 = 0 Then Punto GRH_ESTRELLA, X + nX * Lado, Y + nY * Lado, 255, 200, 255, Brillo

                Case esApocalipsis      ' dos llamas trenzadas y una cabeza grande
                    Lado = Sin(Giro) * 14
                    Punto GRH_LUZ, X + nX * Lado, Y + nY * Lado, 255, 60, 20, Brillo
                    Punto GRH_LUZ, X - nX * Lado, Y - nY * Lado, 255, 150, 20, Brillo
                    If k Mod 2 = 1 Then Punto GRH_LLAMA, X + Suelto, Y - Cola * 18, 255, 90, 30, Brillo
                    If k = 0 Then Punto GRH_ESFERA, X, Y, 255, 110, 50, 1

                Case esNuclear          ' esfera electrica con tres hilos
                    Lado = Sin(Giro) * 18
                    Punto GRH_LUZ, X, Y, 200, 255, 120, Brillo
                    Punto GRH_LUZ, X + nX * Lado, Y + nY * Lado, 60, 220, 60, Brillo
                    Punto GRH_LUZ, X - nX * Lado, Y - nY * Lado, 60, 220, 60, Brillo
                    If k = 0 Or k = 4 Then Punto GRH_ESFERA, X, Y, 190, 255, 130, Brillo

                Case Else
                    Punto GRH_LUZ, X, Y, 190, 110, 255, Brillo
                    If k < 3 Then Punto GRH_LUZ, X, Y, 190, 110, 255, Brillo
                    If k Mod 2 = 1 Then Punto GRH_CHISPA, X + Suelto, Y + Int(Rnd * 17) - 8, 190, 110, 255, Brillo
            End Select
        End If
    Next k
End Sub

Private Sub Llama(ByVal Tipo As Integer, ByVal X As Single, ByVal Y As Single, ByVal Cola As Single, ByVal Brillo As Single, ByVal k As Long)
    Dim R As Long, G As Long, B As Long
    ' claro en la cabeza y mas oscuro hacia la cola
    Select Case Tipo
        Case esFuegoRosa: R = 255: G = 150 - 120 * Cola: B = 190 - 60 * Cola
        Case esFuegoAzul: R = 120 - 110 * Cola: G = 220 - 120 * Cola: B = 255
        Case Else: R = 255: G = 190 - 160 * Cola: B = 60 - 50 * Cola
    End Select
    Punto GRH_LUZ, X, Y, R, G, B, Brillo
    If k < 3 Then Punto GRH_LUZ, X, Y, R, G, B, Brillo
    If k Mod 2 = 0 Then Punto GRH_LLAMA, X, Y - 6, R, G, B, Brillo
End Sub

' Rayo: una linea quebrada que cambia en cada cuadro, y se apaga tras el golpe
Private Sub DibujarRayo(ByRef E As tEstela, ByVal t As Single, ByVal BaseX As Long, ByVal BaseY As Long)
    Const TRAMO As Single = 22      ' pixeles entre quiebros
    Dim d As Single, Hasta As Single, p As Single, f As Single, Brillo As Single
    Dim nX As Single, nY As Single, Antes As Single, Luego As Single, Lado As Single, X As Single, Y As Single

    d = Sqr((E.X1 - E.X0) ^ 2 + (E.Y1 - E.Y0) ^ 2)
    If d < 1 Then Exit Sub
    nX = -(E.Y1 - E.Y0) / d
    nY = (E.X1 - E.X0) / d
    Hasta = d
    Brillo = 1
    If t < 1 Then Hasta = d * t Else Brillo = 1 - (t - 1) / 1.5
    If Brillo <= 0 Then Exit Sub

    Do While p <= Hasta
        If f >= 1 Or p = 0 Then
            If p > 0 Then f = f - 1
            Antes = Luego
            Luego = (Rnd - 0.5) * 26
            If p + TRAMO >= d Then Luego = 0    ' acaba en el objetivo
        End If
        Lado = Antes + (Luego - Antes) * f
        X = BaseX + E.X0 + (E.X1 - E.X0) * p / d + nX * Lado
        Y = BaseY + E.Y0 + (E.Y1 - E.Y0) * p / d + nY * Lado
        Punto GRH_PUNTO, X, Y, 230, 240, 255, Brillo
        If Int(p / 4) Mod 3 = 0 Then Punto GRH_LUZ, X, Y, 50, 80, 220, Brillo
        p = p + 4
        f = f + 4 / TRAMO
    Loop
    Punto GRH_ESTALLIDO, X, Y, 200, 220, 255, Brillo
    If t >= 1 Then Punto GRH_ESFERA, X, Y, 120, 160, 255, Brillo
End Sub

Private Sub Punto(ByVal Grh As Long, ByVal X As Long, ByVal Y As Long, ByVal R As Long, ByVal G As Long, ByVal B As Long, ByVal Brillo As Single)
    Dim c(0 To 3) As Long, i As Long

    c(0) = D3DColorARGB(255, R * Brillo, G * Brillo, B * Brillo)
    For i = 1 To 3
        c(i) = c(0)
    Next i

    With GrhData(Grh)
        Call DDrawTransGrhIndextoSurface(Grh, X - .pixelWidth \ 2, Y - .pixelHeight \ 2, 0, c(), True)
    End With
End Sub

' Centro del cuerpo del personaje, en pixeles del mapa
Private Function CentroX(ByVal CharIndex As Integer) As Single
    CentroX = charlist(CharIndex).Pos.X * 32 + charlist(CharIndex).MoveOffsetX + 16
End Function

Private Function CentroY(ByVal CharIndex As Integer) As Single
    CentroY = charlist(CharIndex).Pos.Y * 32 + charlist(CharIndex).MoveOffsetY
End Function
