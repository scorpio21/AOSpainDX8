Attribute VB_Name = "ModParticulas"
' Efectos de particulas definidos en Init\particulas.ini (formato de Argentum Online 11.5).
' El motor que los mueve y dibuja esta en TileEngine.bas.
Option Explicit

' Lluvia: gotas sueltas por toda la pantalla (un grupo de particulas solo cubre una casilla)
Private Const GOTAS As Long = 150
Private Const GRH_GOTA As Long = 32029   ' trazo vertical (particulas.ini)
Private GotaX(1 To GOTAS) As Single, GotaY(1 To GOTAS) As Single, GotaV(1 To GOTAS) As Single
Private LluviaAntes As Long

' Nieve y arena, con los dibujos de Herramientas\generar_clima.py
Private Const COPOS As Long = 220
Private Const GRH_COPO As Long = 32030
Private Const GRH_COPO_GRANDE As Long = 32031
Private Const GRH_ARENA As Long = 32032
Private Const GRH_POLVO As Long = 32033
Private Const LADO_POLVO As Long = 256
Private CopoX(1 To COPOS) As Single, CopoY(1 To COPOS) As Single, CopoV(1 To COPOS) As Single
Private CoposAntes As Long, CoposBaseX As Long, CoposBaseY As Long
Private CoposDe As eClima       ' para que se repartieron: ecNieve o ecArena
Private PolvoX As Single, PolvoY As Single

Private Type tEfecto
    Cantidad As Long
    Graficos() As Long
    Color(0 To 3) As Long
    Velocidad As Single
    Duracion As Long
    AlphaBlend As Byte
    Angulo As Integer
    x1 As Integer
    y1 As Integer
    x2 As Integer
    y2 As Integer
    vecx1 As Integer
    vecx2 As Integer
    vecy1 As Integer
    vecy2 As Integer
    life1 As Integer
    life2 As Integer
    Friccion As Integer
    Giro As Byte
    GiroMin As Single
    GiroMax As Single
    Gravedad As Byte
    FuerzaGravedad As Long
    Rebote As Long
    XMove As Byte
    YMove As Byte
    MoveX1 As Integer
    MoveX2 As Integer
    MoveY1 As Integer
    MoveY2 As Integer
End Type

Private Efectos() As tEfecto
Private TotalEfectos As Long

Public Sub CargarParticulas()
    Dim f As String, s As String, Lista As String, Color As String
    Dim i As Long, j As Long, n As Long

    f = App.Path & "\Init\particulas.ini"
    TotalEfectos = Val(GetVar(f, "INIT", "Total"))
    If TotalEfectos < 1 Then Exit Sub
    RegistrarGraficos f
    ReDim Efectos(1 To TotalEfectos)

    For i = 1 To TotalEfectos
        s = CStr(i)
        With Efectos(i)
            .Cantidad = Val(GetVar(f, s, "NumOfParticles"))
            n = Val(GetVar(f, s, "NumGrhs"))
            If n < 1 Then n = 1
            ReDim .Graficos(1 To n)
            Lista = GetVar(f, s, "Grh_List")
            For j = 1 To n
                .Graficos(j) = Val(ReadField(CInt(j), Lista, 44))
            Next j
            For j = 0 To 3
                Color = GetVar(f, s, "ColorSet" & (j + 1))
                .Color(j) = RGB(Val(ReadField(1, Color, 44)), Val(ReadField(2, Color, 44)), Val(ReadField(3, Color, 44)))
            Next j
            .Velocidad = Val(GetVar(f, s, "Speed"))
            .Duracion = Val(GetVar(f, s, "life_counter"))
            .AlphaBlend = Val(GetVar(f, s, "AlphaBlend"))
            .Angulo = Val(GetVar(f, s, "Angle"))
            .x1 = Val(GetVar(f, s, "X1"))
            .y1 = Val(GetVar(f, s, "Y1"))
            .x2 = Val(GetVar(f, s, "X2"))
            .y2 = Val(GetVar(f, s, "Y2"))
            .vecx1 = Val(GetVar(f, s, "VecX1"))
            .vecx2 = Val(GetVar(f, s, "VecX2"))
            .vecy1 = Val(GetVar(f, s, "VecY1"))
            .vecy2 = Val(GetVar(f, s, "VecY2"))
            .life1 = Val(GetVar(f, s, "Life1"))
            .life2 = Val(GetVar(f, s, "Life2"))
            .Friccion = Val(GetVar(f, s, "Friction"))
            If .Friccion < 1 Then .Friccion = 1
            .Giro = Val(GetVar(f, s, "Spin"))
            .GiroMin = Val(GetVar(f, s, "Spin_SpeedL"))
            .GiroMax = Val(GetVar(f, s, "Spin_SpeedH"))
            .Gravedad = Val(GetVar(f, s, "Gravity"))
            .FuerzaGravedad = Val(GetVar(f, s, "Grav_Strength"))
            .Rebote = Val(GetVar(f, s, "Bounce_Strength"))
            .XMove = Val(GetVar(f, s, "XMove"))
            .YMove = Val(GetVar(f, s, "YMove"))
            .MoveX1 = Val(GetVar(f, s, "move_x1"))
            .MoveX2 = Val(GetVar(f, s, "move_x2"))
            .MoveY1 = Val(GetVar(f, s, "move_y1"))
            .MoveY2 = Val(GetVar(f, s, "move_y2"))
        End With
    Next i
End Sub

' Los dibujos de las particulas no estan en Graficos.ind: se dan de alta aqui,
' a partir de la seccion [GRAFICOS] (numero=fichero,x,y,ancho,alto).
Private Sub RegistrarGraficos(ByVal f As String)
    Dim i As Long, Numero As Long, s As String

    For i = 1 To Val(GetVar(f, "GRAFICOS", "Total"))
        s = GetVar(f, "GRAFICOS", CStr(i))
        Numero = Val(ReadField(1, s, 44))
        If Numero > GrhCount Then
            GrhCount = Numero
            ReDim Preserve GrhData(1 To GrhCount)
        End If
        With GrhData(Numero)
            .FileNum = Numero
            .sx = Val(ReadField(2, s, 44))
            .sy = Val(ReadField(3, s, 44))
            .pixelWidth = Val(ReadField(4, s, 44))
            .pixelHeight = Val(ReadField(5, s, 44))
            .TileWidth = .pixelWidth / 32
            .TileHeight = .pixelHeight / 32
            .NumFrames = 1
            ReDim .Frames(1 To 1)
            .Frames(1) = Numero
            .Active = True
        End With
    Next i
End Sub

Public Sub PonerParticulasEnPersonaje(ByVal CharIndex As Integer, ByVal Efecto As Long)
    If Efecto < 1 Or Efecto > TotalEfectos Then Exit Sub
    With Efectos(Efecto)
        Char_Particle_Group_Create CharIndex, .Graficos, .Color, .Cantidad, Efecto, .AlphaBlend, .Duracion, .Velocidad, , _
            .x1, .y1, .Angulo, .vecx1, .vecx2, .vecy1, .vecy2, .life1, .life2, .Friccion, .GiroMin, .Gravedad, _
            .FuerzaGravedad, .Rebote, .x2, .y2, .XMove, .MoveX1, .MoveX2, .MoveY1, .MoveY2, .YMove, .GiroMax, .Giro
    End With
End Sub

' El servidor marca la meditacion con uno de estos FX en bucle sin fin, y con FX 0 al terminar
Public Sub ParticulasSegunFx(ByVal CharIndex As Integer, ByVal Fx As Long, ByVal Loops As Integer)
    Dim Efecto As Long

    ' La sangre de un golpe o un hechizo duran un momento: la meditacion sigue
    If Fx <> 0 And Loops <> LoopAdEternum Then Exit Sub
    Char_Particle_Group_Remove_All CharIndex
    Select Case Fx
        Case 26, 6: Efecto = 34     ' meditacionlvl1
        Case 4: Efecto = 43         ' meditacionlvl25
        Case 16: Efecto = 35        ' meditacionlvl35
        Case 50: Efecto = 36        ' meditacionlvl50
        Case Else: Exit Sub
    End Select
    PonerParticulasEnPersonaje CharIndex, Efecto
    ' Las particulas sustituyen al dibujo antiguo; si no se cargaron, se deja
    If Efecto <= TotalEfectos Then charlist(CharIndex).FxIndex = 0
End Sub

' Se llama en cada cuadro, por encima del mapa. En mapas sin lluvia no dibuja; estando bajo
' techo llueve fuera, pero no sobre las casillas cubiertas.
' BaseX/BaseY: lo que hay que sumar a un pixel del mapa para tener el de pantalla
Private Sub DibujarLluvia(ByVal Ancho As Long, ByVal Alto As Long, ByVal BaseX As Long, ByVal BaseY As Long)
    Dim i As Long, Ahora As Long, Paso As Long, Activas As Long
    Dim c(0 To 3) As Long

    If GrhCount < GRH_GOTA Then Exit Sub
    Activas = GOTAS * FuerzaLluvia

    Ahora = GetTickCount
    Paso = Ahora - LluviaAntes
    LluviaAntes = Ahora
    If Paso < 0 Or Paso > 200 Then   ' acaba de empezar: repartir por toda la pantalla
        For i = 1 To GOTAS
            GotaX(i) = Rnd * (Ancho + 120)
            GotaY(i) = IIf(i <= Activas, Rnd * Alto, Alto + 1)
            GotaV(i) = 0.25 + Rnd * 0.15   ' pixeles por milisegundo
        Next i
        Paso = 0
    End If

    For i = 0 To 3
        c(i) = D3DColorARGB(255, 150, 175, 235)
    Next i

    For i = 1 To GOTAS
        GotaY(i) = GotaY(i) + GotaV(i) * Paso
        GotaX(i) = GotaX(i) - GotaV(i) * Paso * 0.18   ' un poco de viento
        If GotaY(i) > Alto Then
            If i <= Activas Then    ' al escampar, las que sobran acaban de caer y no vuelven
                GotaY(i) = -30 - Rnd * 60
                GotaX(i) = Rnd * (Ancho + 120)
            Else
                GotaY(i) = Alto + 1
            End If
        End If
        If GotaY(i) > Alto Then
            ' fuera de la pantalla
        ElseIf Not bTecho Then
            Call DDrawTransGrhIndextoSurface(GRH_GOTA, GotaX(i), GotaY(i), 0, c(), True)
        ElseIf Not Cubierta(Int((GotaX(i) + 6 - BaseX) / 32), Int((GotaY(i) + 25 - BaseY) / 32)) Then
            Call DDrawTransGrhIndextoSurface(GRH_GOTA, GotaX(i), GotaY(i), 0, c(), True)
        End If
    Next i
End Sub

' Casilla bajo techo (los mismos triggers que ponen bTecho)
' Lo que caiga en este mapa: lluvia, nieve o arena
Public Sub DibujarClima(ByVal Ancho As Long, ByVal Alto As Long, ByVal BaseX As Long, ByVal BaseY As Long)
    Select Case ClimaAqui
        Case ecLluvia: Call DibujarLluvia(Ancho, Alto, BaseX, BaseY)
        Case ecNieve, ecArena: Call DibujarCopos(ClimaAqui, Ancho, Alto, BaseX, BaseY)
    End Select
End Sub

' Copos que caen despacio, o granos de arena que cruzan la pantalla. Se mueven con
' el mapa al andar, y el que sale por un lado entra por el otro.
Private Sub DibujarCopos(ByVal Clima As eClima, ByVal Ancho As Long, ByVal Alto As Long, ByVal BaseX As Long, ByVal BaseY As Long)
    Dim i As Long, Ahora As Long, Paso As Long, dX As Long, dY As Long
    Dim Grh As Long, Brillo As Single, Cuantos As Long, c(0 To 3) As Long

    If GrhCount < GRH_POLVO Then Exit Sub

    Ahora = GetTickCount
    Paso = Ahora - CoposAntes
    CoposAntes = Ahora
    If Paso < 0 Or Paso > 200 Or CoposDe <> Clima Then
        CoposDe = Clima
        For i = 1 To COPOS
            CopoX(i) = Rnd * (Ancho + 60) - 30
            CopoY(i) = Rnd * (Alto + 60) - 30
            CopoV(i) = IIf(Clima = ecNieve, 0.03 + Rnd * 0.03, 0.4 + Rnd * 0.35)    ' pixeles por milisegundo
        Next i
        Paso = 0
    End If

    dX = BaseX - CoposBaseX
    dY = BaseY - CoposBaseY
    CoposBaseX = BaseX
    CoposBaseY = BaseY
    If Abs(dX) > 64 Or Abs(dY) > 64 Then dX = 0: dY = 0      ' cambio de mapa o teletransporte

    If Clima = ecArena And Not bTecho Then Call DibujarPolvo(Ancho, Alto, Paso, dX, dY)

    Cuantos = IIf(Clima = ecNieve, COPOS, COPOS \ 2)
    For i = 1 To Cuantos
        If Clima = ecNieve Then
            Grh = IIf(i Mod 4 = 0, GRH_COPO_GRANDE, GRH_COPO)
            CopoX(i) = CopoX(i) + dX + (Sin(Ahora / 1100 + i) * 0.025 - 0.012) * Paso
            CopoY(i) = CopoY(i) + dY + CopoV(i) * IIf(i Mod 4 = 0, 1.5, 1) * Paso
        Else
            Grh = GRH_ARENA
            CopoX(i) = CopoX(i) + dX - CopoV(i) * Paso
            CopoY(i) = CopoY(i) + dY + (Sin(Ahora / 700 + i) * 0.03 + 0.02) * Paso
        End If
        CopoX(i) = Vuelta(CopoX(i), Ancho)
        CopoY(i) = Vuelta(CopoY(i), Alto)

        ' van apareciendo de uno en uno, sin saltos
        Brillo = (FuerzaLluvia * (Cuantos + 20) - i) / 20
        If Brillo > 1 Then Brillo = 1
        If Brillo > 0 Then
            If Not bTecho Then
                Call PintarCopo(Clima, Grh, i, Brillo, c)
            ElseIf Not Cubierta(Int((CopoX(i) - BaseX) / 32), Int((CopoY(i) - BaseY) / 32)) Then
                Call PintarCopo(Clima, Grh, i, Brillo, c)
            End If
        End If
    Next i
End Sub

Private Sub PintarCopo(ByVal Clima As eClima, ByVal Grh As Long, ByVal i As Long, ByVal Brillo As Single, ByRef c() As Long)
    Dim k As Long
    If Clima = ecNieve Then
        c(0) = D3DColorARGB(255, 235 * Brillo, 240 * Brillo, 255 * Brillo)
    Else
        c(0) = D3DColorARGB(255, 120 * Brillo, 100 * Brillo, 65 * Brillo)
    End If
    For k = 1 To 3: c(k) = c(0): Next k
    Call DDrawTransGrhIndextoSurface(Grh, CopoX(i), CopoY(i), 0, c(), True)
End Sub

Private Function Vuelta(ByVal Valor As Single, ByVal Lado As Long) As Single
    Vuelta = Valor
    If Vuelta < -30 Then Vuelta = Vuelta + Lado + 60
    If Vuelta > Lado + 30 Then Vuelta = Vuelta - Lado - 60
End Function

' Velo de polvo que recorre la pantalla
Private Sub DibujarPolvo(ByVal Ancho As Long, ByVal Alto As Long, ByVal Paso As Long, ByVal dX As Long, ByVal dY As Long)
    Dim X As Long, Y As Long, k As Long, c(0 To 3) As Long

    PolvoX = PolvoX + dX - 0.16 * Paso
    PolvoY = PolvoY + dY
    PolvoX = PolvoX - Int(PolvoX / LADO_POLVO) * LADO_POLVO
    PolvoY = PolvoY - Int(PolvoY / LADO_POLVO) * LADO_POLVO
    For k = 0 To 3
        c(k) = D3DColorARGB(255, 85 * FuerzaLluvia, 70 * FuerzaLluvia, 44 * FuerzaLluvia)
    Next k
    For Y = Int(PolvoY) - LADO_POLVO To Alto Step LADO_POLVO
        For X = Int(PolvoX) - LADO_POLVO To Ancho Step LADO_POLVO
            Call DDrawTransGrhIndextoSurface(GRH_POLVO, X, Y, 0, c(), True)
        Next X
    Next Y
End Sub

Private Function Cubierta(ByVal X As Long, ByVal Y As Long) As Boolean
    If X < LBound(MapData, 1) Or X > UBound(MapData, 1) Then Exit Function
    If Y < LBound(MapData, 2) Or Y > UBound(MapData, 2) Then Exit Function
    Select Case MapData(X, Y).trigger
        Case 1, 2, 4: Cubierta = True
    End Select
End Function
