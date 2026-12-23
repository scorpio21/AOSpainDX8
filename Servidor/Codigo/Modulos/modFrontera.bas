Attribute VB_Name = "modFrontera"
Option Explicit

' Mundo continuo, fase B: ver lo que pasa en los mapas vecinos.
' El margen de un mapa que tiene vecino pertenece al vecino: ahi se ve lo suyo, con las
' casillas traducidas. Es la misma regla que usa el cliente para dibujar el terreno.
' Zonas: 0=N 1=S 2=E 3=O 4=NO 5=NE 6=SO 7=SE

Private Type Frontera
    Mapa(0 To 7) As Integer
    DX(0 To 7) As Integer
    DY(0 To 7) As Integer
    W1 As Integer   ' ultima columna del margen oeste
    E1 As Integer   ' primera columna del margen este
    N1 As Integer   ' ultima fila del margen norte
    S1 As Integer   ' primera fila del margen sur
End Type

Private F() As Frontera
Private Total As Integer    ' 0 = sin tabla: todo se comporta como siempre

Private Function Vecino(ByVal Ruta As String, ByVal Map As Integer, ByVal Lado As String, Paso As Integer) As Integer
    Paso = IIf(Lado = "N" Or Lado = "S", 80, 78)
    If Map <= 0 Then Exit Function
    Vecino = Val(GetVar(Ruta, "Mapa" & Map, Lado))
    If Vecino > 0 Then Paso = Val(GetVar(Ruta, "Mapa" & Map, "Paso" & Lado))
End Function

Private Sub Poner(ByVal Map As Integer, ByVal Zona As Integer, ByVal Origen As Integer, ByVal DX As Integer, ByVal DY As Integer)
    If Origen <= 0 Or Origen > UBound(F) Then Exit Sub
    F(Map).Mapa(Zona) = Origen
    F(Map).DX(Zona) = DX
    F(Map).DY(Zona) = DY
End Sub

' El mapa en diagonal: por el vecino de arriba/abajo y, si no, por el del lado.
Private Sub PonerEsquina(ByVal Ruta As String, ByVal Map As Integer, ByVal Zona As Integer, _
                         ByVal V As Integer, ByVal LadoH As String, ByVal PasoV As Integer, _
                         ByVal L As Integer, ByVal LadoV As String, ByVal PasoL As Integer, _
                         ByVal SignoX As Integer, ByVal SignoY As Integer)
    Dim Diagonal As Integer, Paso As Integer

    Diagonal = Vecino(Ruta, V, LadoH, Paso)
    If Diagonal > 0 Then
        Poner Map, Zona, Diagonal, SignoX * Paso, SignoY * PasoV
    Else
        Diagonal = Vecino(Ruta, L, LadoV, Paso)
        Poner Map, Zona, Diagonal, SignoX * PasoL, SignoY * Paso
    End If
End Sub

Public Sub CargarVecinos(ByVal Ruta As String, ByVal Mapas As Integer)
    Dim M As Integer
    Dim N As Integer, S As Integer, E As Integer, O As Integer
    Dim pN As Integer, pS As Integer, pE As Integer, pO As Integer

    Total = 0
    If Mapas <= 0 Then Exit Sub
    ReDim F(1 To Mapas)

    For M = 1 To Mapas
        N = Vecino(Ruta, M, "N", pN)
        S = Vecino(Ruta, M, "S", pS)
        E = Vecino(Ruta, M, "E", pE)
        O = Vecino(Ruta, M, "O", pO)

        F(M).W1 = (100 - pO) \ 2
        F(M).E1 = (100 - pE) \ 2 + pE + 1
        F(M).N1 = (100 - pN) \ 2
        F(M).S1 = (100 - pS) \ 2 + pS + 1

        Poner M, 0, N, 0, pN
        Poner M, 1, S, 0, -pS
        Poner M, 2, E, -pE, 0
        Poner M, 3, O, pO, 0
        PonerEsquina Ruta, M, 4, N, "O", pN, O, "N", pO, 1, 1
        PonerEsquina Ruta, M, 5, N, "E", pN, E, "N", pE, -1, 1
        PonerEsquina Ruta, M, 6, S, "O", pS, O, "S", pO, 1, -1
        PonerEsquina Ruta, M, 7, S, "E", pS, E, "S", pE, -1, -1
    Next M

    Total = Mapas
End Sub

' Zona del margen en la que cae la casilla, o -1 si es de la zona central.
Private Function ZonaDe(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Integer
    Dim H As Integer, V As Integer

    If X <= F(Map).W1 Then
        H = -1
    ElseIf X >= F(Map).E1 Then
        H = 1
    End If
    If Y <= F(Map).N1 Then
        V = -1
    ElseIf Y >= F(Map).S1 Then
        V = 1
    End If

    ZonaDe = -1
    If V = -1 Then
        ZonaDe = IIf(H = -1, 4, IIf(H = 1, 5, 0))
    ElseIf V = 1 Then
        ZonaDe = IIf(H = -1, 6, IIf(H = 1, 7, 1))
    ElseIf H <> 0 Then
        ZonaDe = IIf(H = 1, 2, 3)
    End If
End Function

' La casilla esta en un margen que se ve desde un vecino: lo propio no se muestra.
Public Function EnMargenCubierto(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    Dim Z As Integer

    If Map <= 0 Or Map > Total Then Exit Function
    Z = ZonaDe(Map, X, Y)
    If Z >= 0 Then EnMargenCubierto = (F(Map).Mapa(Z) > 0)
End Function

' Dice si desde MapaVisor se ve la casilla (X, Y) de MapaOrigen, y donde: (vX, vY).
Public Function Ve(ByVal MapaVisor As Integer, ByVal MapaOrigen As Integer, ByVal X As Integer, ByVal Y As Integer, _
                   vX As Integer, vY As Integer) As Boolean
    Dim Z As Integer

    If MapaVisor <= 0 Or MapaVisor > Total Then Exit Function
    For Z = 0 To 7
        If F(MapaVisor).Mapa(Z) = MapaOrigen Then
            vX = X - F(MapaVisor).DX(Z)
            vY = Y - F(MapaVisor).DY(Z)
            If vX >= 1 And vX <= 100 And vY >= 1 And vY <= 100 Then
                If ZonaDe(MapaVisor, vX, vY) = Z Then
                    Ve = True
                    Exit Function
                End If
            End If
        End If
    Next Z
End Function

' Casilla del vecino que se ve en (X, Y) de Map. Falso si esa casilla es del propio mapa.
Public Function Origen(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, _
                       oMapa As Integer, oX As Integer, oY As Integer) As Boolean
    Dim Z As Integer

    If Not EnMargenCubierto(Map, X, Y) Then Exit Function
    Z = ZonaDe(Map, X, Y)
    oMapa = F(Map).Mapa(Z)
    oX = X + F(Map).DX(Z)
    oY = Y + F(Map).DY(Z)
    Origen = True
End Function

' Desplazamiento de un vecino: casilla vista desde Map = casilla del vecino - (DX, DY).
Public Function Desplaza(ByVal Map As Integer, ByVal Vecino As Integer, DX As Integer, DY As Integer) As Boolean
    Dim Z As Integer

    If Map <= 0 Or Map > Total Then Exit Function
    For Z = 0 To 7
        If F(Map).Mapa(Z) = Vecino Then
            DX = F(Map).DX(Z)
            DY = F(Map).DY(Z)
            Desplaza = True
            Exit Function
        End If
    Next Z
End Function

' Hay jugadores en algun mapa vecino (que pueden estar mirando).
Public Function VecinosConUsuarios(ByVal Map As Integer) As Boolean
    Dim Z As Integer

    If Map <= 0 Or Map > Total Then Exit Function
    For Z = 0 To 7
        If F(Map).Mapa(Z) > 0 Then
            If MapInfo(F(Map).Mapa(Z)).NumUsers > 0 Then
                VecinosConUsuarios = True
                Exit Function
            End If
        End If
    Next Z
End Function
