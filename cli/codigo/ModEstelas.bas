Attribute VB_Name = "ModEstelas"
Option Explicit

' Estela de los hechizos: una bola de luz que viaja del lanzador al objetivo.
' El efecto del hechizo (CFX) se guarda y se muestra cuando la bola llega.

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

Private Estelas(1 To MAX_ESTELAS) As tEstela

Public Sub LanzarEstela(ByVal Origen As Integer, ByVal Destino As Integer, ByVal Tipo As Integer)
    Dim i As Long, d As Single

    If Origen < 1 Or Origen > 10000 Or Destino < 1 Or Destino > 10000 Then Exit Sub
    If Origen = Destino Then Exit Sub
    If charlist(Origen).Active = 0 Or charlist(Destino).Active = 0 Then Exit Sub
    If GrhCount < GRH_CHISPA Then Exit Sub   ' no se cargaron los dibujos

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
    Dim i As Long, k As Long
    Dim t As Single, s As Single, Brillo As Single
    Dim X As Long, Y As Long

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

                For k = PUNTOS - 1 To 0 Step -1
                    s = t - k * SEPARACION
                    If s >= 0 And s <= 1 Then
                        Brillo = 1 - k / PUNTOS
                        X = BaseX + .X0 + (.X1 - .X0) * s
                        Y = BaseY + .Y0 + (.Y1 - .Y0) * s
                        Punto GRH_LUZ, X, Y, .Tipo, Brillo
                        If k < 3 Then Punto GRH_LUZ, X, Y, .Tipo, Brillo   ' cabeza mas intensa
                        If k Mod 2 = 1 Then
                            Punto GRH_CHISPA, X + Int(Rnd * 17) - 8, Y + Int(Rnd * 17) - 8, .Tipo, Brillo
                        End If
                    End If
                Next k

                If t - (PUNTOS - 1) * SEPARACION > 1 Then .Activa = False
            End If
        End With
    Next i
End Sub

Private Sub Punto(ByVal Grh As Long, ByVal X As Long, ByVal Y As Long, ByVal Tipo As Integer, ByVal Brillo As Single)
    Dim c(0 To 3) As Long, Color As Long, i As Long
    Dim R As Long, G As Long, B As Long

    Select Case Tipo
        Case 1: R = 80: G = 255: B = 120       ' curacion
        Case 2: R = 255: G = 130: B = 30       ' dano
        Case 3: R = 80: G = 220: B = 255       ' paralisis
        Case 4: R = 150: G = 220: B = 20       ' veneno
        Case Else: R = 190: G = 110: B = 255
    End Select
    Color = D3DColorARGB(255, R * Brillo, G * Brillo, B * Brillo)
    For i = 0 To 3
        c(i) = Color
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
