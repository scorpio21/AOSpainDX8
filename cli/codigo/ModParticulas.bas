Attribute VB_Name = "ModParticulas"
' Efectos de particulas definidos en Init\particulas.ini (formato de Argentum Online 11.5).
' El motor que los mueve y dibuja esta en TileEngine.bas.
Option Explicit

' Lluvia: gotas sueltas por toda la pantalla (un grupo de particulas solo cubre una casilla)
Private Const GOTAS As Long = 150
Private Const GRH_GOTA As Long = 32029   ' trazo vertical (particulas.ini)
Private GotaX(1 To GOTAS) As Single, GotaY(1 To GOTAS) As Single, GotaV(1 To GOTAS) As Single
Private LluviaAntes As Long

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
Public Sub DibujarLluvia(ByVal Ancho As Long, ByVal Alto As Long, ByVal BaseX As Long, ByVal BaseY As Long)
    Dim i As Long, Ahora As Long, Paso As Long, Activas As Long
    Dim c(0 To 3) As Long

    If Not LlueveAqui Or GrhCount < GRH_GOTA Then Exit Sub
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
Private Function Cubierta(ByVal X As Long, ByVal Y As Long) As Boolean
    If X < LBound(MapData, 1) Or X > UBound(MapData, 1) Then Exit Function
    If Y < LBound(MapData, 2) Or Y > UBound(MapData, 2) Then Exit Function
    Select Case MapData(X, Y).trigger
        Case 1, 2, 4: Cubierta = True
    End Select
End Function
