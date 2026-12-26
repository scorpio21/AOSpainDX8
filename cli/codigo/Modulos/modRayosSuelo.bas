Attribute VB_Name = "modRayosSuelo"
' Los rayos que manda el servidor (ZRx,y,tipo,ms): aviso en el suelo, el rayo, la
' quemadura que deja y, si cae en un arbol, el fuego.
' Tipo: 0 normal, 1 gordo (3x3), 2 en un arbol (sin aviso).
' Dibujos 32039-32045 (Herramientas\generar_clima.py).
Option Explicit

Private Const MAXIMO As Long = 32
Private Const G_COPO As Long = 32030
Private Const G_LLAMA As Long = 32031
Private Const G_AVISO As Long = 32039
Private Const G_AVISO_GORDO As Long = 32040
Private Const G_RAYO As Long = 32041
Private Const G_QUEMADO As Long = 32042
Private Const G_FOGONAZO As Long = 32043
Private Const G_RAYO_B As Long = 32044
Private Const G_RAYO_C As Long = 32045

Private Const DURA_RAYO As Long = 420
Private Const DURA_FOGONAZO As Long = 600
Private Const DURA_QUEMADO As Long = 25000  ' los ultimos 5 s se va borrando
Private Const DURA_FUEGO As Long = 12000    ' los ultimos 3 s se apaga
Private Const LLAMAS As Long = 90

Private Type tRayo
    Activo As Boolean
    X As Long
    Y As Long
    Tipo As Long
    Cae As Long
    Sonado As Boolean
End Type

Private Rayos(1 To MAXIMO) As tRayo
Private Mapa As Integer

Public Sub LimpiarRayos()
    Dim i As Long
    For i = 1 To MAXIMO
        Rayos(i).Activo = False
    Next i
End Sub

Public Sub RayoAnunciado(ByVal Datos As String, ByVal Ahora As Long)
    Dim p() As String, i As Long, Libre As Long

    p = Split(Datos, ",")
    If UBound(p) < 3 Then Exit Sub
    If Mapa <> UserMap Then Call LimpiarRayos: Mapa = UserMap

    Libre = 1
    For i = 1 To MAXIMO
        If Not Rayos(i).Activo Then
            Libre = i
            Exit For
        ElseIf Rayos(i).Cae - Rayos(Libre).Cae < 0 Then
            Libre = i               ' si no queda sitio, se pisa el mas viejo
        End If
    Next i

    With Rayos(Libre)
        .Activo = True
        .X = Val(p(0))
        .Y = Val(p(1))
        .Tipo = Val(p(2))
        .Cae = Ahora + Val(p(3))
        .Sonado = False
    End With
End Sub

' Aviso y quemaduras: despues del suelo y antes de objetos y personajes.
' BaseX/BaseY: lo que hay que sumar a un pixel del mapa para tener el de pantalla
Public Sub DibujarRayosSuelo(ByVal Ahora As Long, ByVal BaseX As Long, ByVal BaseY As Long)
    Dim i As Long, Edad As Long, cx As Long, cy As Long, Alfa As Long
    Dim c(0 To 3) As Long

    If Not Listo Then Exit Sub
    For i = 1 To MAXIMO
        If Rayos(i).Activo Then
            With Rayos(i)
                cx = .X * 32 + 16 + BaseX
                cy = .Y * 32 + 16 + BaseY
                Edad = Ahora - .Cae
                If Edad < 0 Then
                    ' parpadea cada vez mas deprisa
                    If .Tipo < 2 And (Edad < -500 Or ((-Edad) \ 70) Mod 2 = 0) Then
                        Call Color(c, 255, 235, 120)
                        If .Tipo = 1 Then
                            Call DDrawTransGrhIndextoSurface(G_AVISO_GORDO, cx - 56, cy - 48, 0, c(), True)
                        Else
                            Call DDrawTransGrhIndextoSurface(G_AVISO, cx - 24, cy - 16, 0, c(), True)
                        End If
                    End If
                ElseIf Edad < DURA_QUEMADO Then
                    Alfa = 215
                    If Edad > DURA_QUEMADO - 5000 Then Alfa = 215 * (DURA_QUEMADO - Edad) \ 5000
                    Call Color(c, 255, 255, 255)
                    Call DDrawTransGrhIndextoSurface(G_QUEMADO, cx - 32, cy - 20, 0, c(), False, Alfa)
                    If .Tipo = 1 Then
                        Call DDrawTransGrhIndextoSurface(G_QUEMADO, cx - 62, cy - 34, 0, c(), False, Alfa)
                        Call DDrawTransGrhIndextoSurface(G_QUEMADO, cx - 4, cy - 6, 0, c(), False, Alfa)
                    End If
                Else
                    .Activo = False
                End If
            End With
        End If
    Next i
End Sub

' El rayo y el fuego: por encima de todo
Public Sub DibujarRayosAire(ByVal Ahora As Long, ByVal BaseX As Long, ByVal BaseY As Long)
    Dim i As Long, Edad As Long, cx As Long, cy As Long
    Dim c(0 To 3) As Long

    If Not Listo Then Exit Sub
    For i = 1 To MAXIMO
        If Rayos(i).Activo Then
            With Rayos(i)
                cx = .X * 32 + 16 + BaseX
                cy = .Y * 32 + 16 + BaseY
                Edad = Ahora - .Cae
                If Edad >= 0 Then
                    If Not .Sonado Then
                        .Sonado = True
                        If Edad < 1000 Then Call Relampagazo(.Tipo = 1)
                    End If
                    If Edad < DURA_RAYO Then Call Descarga(Edad, .Tipo = 1, cx, cy)
                    If Edad < DURA_FOGONAZO Then Call Impacto(i, Edad, cx, cy)
                    If .Tipo = 2 And Edad < DURA_FUEGO Then Call Arder(i, Edad, cx, cy)
                End If
            End With
        End If
    Next i
End Sub

'' El rayo parpadea como los de verdad: tres descargas, cada una por su camino
Private Sub Descarga(ByVal Edad As Long, ByVal Gordo As Boolean, ByVal cx As Long, ByVal cy As Long)
    Dim Forma As Long, Otra As Long, Luz As Long, c(0 To 3) As Long

    Select Case Edad
        Case Is < 90: Forma = G_RAYO: Otra = G_RAYO_C: Luz = 255
        Case Is < 140: Exit Sub
        Case Is < 230: Forma = G_RAYO_B: Otra = G_RAYO: Luz = 235
        Case Is < 260: Exit Sub
        Case Else: Forma = G_RAYO_C: Otra = G_RAYO_B: Luz = 255 * (DURA_RAYO - Edad) \ (DURA_RAYO - 260)
    End Select
    Call Color(c, Luz, Luz, Luz)
    ' la punta del dibujo (abajo, en el centro) va a la casilla
    Call DDrawTransGrhIndextoSurface(Forma, cx - 64, cy - 512, 0, c(), True)
    If Gordo Then
        Call DDrawTransGrhIndextoSurface(Forma, cx - 60, cy - 512, 0, c(), True)
        Call DDrawTransGrhIndextoSurface(Otra, cx - 64, cy - 512, 0, c(), True)
    End If
End Sub

' Fogonazo en el suelo y chispas que saltan y vuelven a caer
Private Sub Impacto(ByVal Rayo As Long, ByVal Edad As Long, ByVal cx As Long, ByVal cy As Long)
    Dim k As Long, Luz As Single, T As Single, Vx As Long, Vy As Long, c(0 To 3) As Long

    Luz = (DURA_FOGONAZO - Edad) / DURA_FOGONAZO
    Call Color(c, 200 * Luz, 220 * Luz, 255 * Luz)
    Call DDrawTransGrhIndextoSurface(G_FOGONAZO, cx - 64, cy - 32, 0, c(), True)
    T = Edad / DURA_FOGONAZO
    Call Color(c, 255 * Luz, 240 * Luz, 190 * Luz)
    For k = 1 To 26
        Vx = ((k * 53 + Rayo * 17) Mod 91) - 45
        Vy = 30 + (k * 37) Mod 55
        Call DDrawTransGrhIndextoSurface(G_COPO, cx + Vx * T * 1.6, cy - Vy * T * 2 + 90 * T * T, 0, c(), True)
    Next k
End Sub

' Llamas que suben por el arbol, de amarillo a rojo, y pavesas
Private Sub Arder(ByVal Rayo As Long, ByVal Edad As Long, ByVal cx As Long, ByVal cy As Long)
    Dim k As Long, Cuantas As Long, Vida As Long, T As Long, s As Long
    Dim Sube As Single, X As Long, Y As Long, c(0 To 3) As Long

    Cuantas = LLAMAS
    If Edad < 600 Then Cuantas = LLAMAS * Edad \ 600
    If Edad > DURA_FUEGO - 3000 Then Cuantas = LLAMAS * (DURA_FUEGO - Edad) \ 3000

    For k = 1 To Cuantas
        ' cada llama repite su vuelta, desfasada de las demas
        Vida = 500 + (k * 137) Mod 600
        T = Edad + k * 211
        s = (k * 7919 + (T \ Vida) * 101 + Rayo * 13) Mod 1000     ' sitio donde nace
        Sube = (T Mod Vida) / Vida                                  ' de 0 a 1
        X = cx + (s Mod 61) - 30 + Sin((T + s) / 130) * 4 - 4
        Y = cy - (s \ 7) Mod 96 - Sube * 38
        If Sube < 0.3 Then
            Call Color(c, 255, 220, 90)
        ElseIf Sube < 0.65 Then
            Call Color(c, 255, 130, 30)
        Else
            Call Color(c, 190, 45, 15)
        End If
        If k Mod 7 = 0 Then     ' pavesa
            Call DDrawTransGrhIndextoSurface(G_COPO, X, Y - Sube * 45, 0, c(), True)
        Else
            Call DDrawTransGrhIndextoSurface(G_LLAMA, X, Y, 0, c(), True)
            If Sube < 0.5 Then Call DDrawTransGrhIndextoSurface(G_LLAMA, X + 4, Y + 3, 0, c(), True)
        End If
    Next k
End Sub

' Hay dibujos y los rayos apuntados son de este mapa
Private Function Listo() As Boolean
    If GrhCount < G_RAYO_C Then Exit Function
    If Mapa <> UserMap Then Call LimpiarRayos: Mapa = UserMap
    Listo = True
End Function

Private Sub Color(ByRef c() As Long, ByVal R As Long, ByVal G As Long, ByVal B As Long)
    Dim k As Long
    c(0) = D3DColorARGB(255, R, G, B)
    For k = 1 To 3
        c(k) = c(0)
    Next k
End Sub
