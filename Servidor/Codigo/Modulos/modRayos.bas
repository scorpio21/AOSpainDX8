Attribute VB_Name = "modRayos"
' Rayos que hieren. Cuando llueve, de vez en cuando cae uno donde esta un jugador a la
' intemperie: primero se avisa (ZRx,y,gordo,ms) y, pasado el aviso, hiere a quien siga ahi.
' El normal quita parte de la vida; el gordo mata en 3x3 casillas.
' Tambien caen en arboles (tipo 2): no hieren, el cliente los pinta ardiendo.
' Ajustes en Server.ini, seccion [RAYOS].
Option Explicit

Private Const MAXIMO As Long = 40   ' rayos en el aire a la vez

Private Type tRayo
    Activo As Boolean
    Mapa As Integer
    X As Integer
    Y As Integer
    Gordo As Boolean
    EnArbol As Boolean
    Cae As Long
End Type

Private Rayos(1 To MAXIMO) As tRayo
Private UltimaTirada As Long

Public RayosActivos As Boolean
Public RayosMediaSeg As Long    ' cada cuanto le toca a cada jugador, de media
Public RayosDanio As Long       ' % de la vida maxima que quita el normal
Public RayosGordos As Long      ' % de rayos que son gordos
Public RayosAviso As Long       ' milisegundos entre el aviso y el golpe
Public RayosArbolSeg As Long    ' cada cuanto cae uno en un arbol cerca de cada jugador

Public Sub CargarRayos()
    RayosActivos = (Ajuste("Activo", 1) <> 0)
    RayosMediaSeg = Ajuste("MinutosEntreRayos", 5) * 60
    RayosDanio = Ajuste("PorcentajeDanio", 30)
    RayosGordos = Ajuste("PorcentajeGordos", 10)
    RayosAviso = Ajuste("MilisegundosAviso", 1500)
    RayosArbolSeg = Ajuste("MinutosEntreArboles", 2) * 60
    If RayosArbolSeg < 1 Then RayosArbolSeg = 1
    If RayosMediaSeg < 1 Then RayosMediaSeg = 1
    If RayosAviso < 200 Then RayosAviso = 200
End Sub

Private Function Ajuste(ByVal Clave As String, ByVal Normal As Long) As Long
    Dim s As String
    s = Trim$(GetVar(IniPath & "Server.ini", "RAYOS", Clave))
    If Len(s) = 0 Then Ajuste = Normal Else Ajuste = Val(s)
End Function

' Si a este jugador le puede caer o hacer dano un rayo
Public Function PuedeCaerle(ByVal UserIndex As Integer) As Boolean
    Dim Mapa As Integer
    With UserList(UserIndex)
        If Not .Flags.UserLogged Then Exit Function
        If .Flags.Muerto <> 0 Or .Flags.Privilegios > 0 Then Exit Function
        Mapa = .Pos.Map
    End With
    If Mapa <= 0 Then Exit Function
    If Not MapInfo(Mapa).Pk Then Exit Function      ' zona segura
    If InStr(MapasNieve, "," & Mapa & ",") > 0 Then Exit Function
    If InStr(MapasDesierto, "," & Mapa & ",") > 0 Then Exit Function
    If EsNewbie(UserIndex) Then Exit Function
    PuedeCaerle = Intemperie(UserIndex)
End Function

' Avisa de un rayo donde esta ahora el jugador
Public Function LanzarRayo(ByVal UserIndex As Integer, ByVal Gordo As Boolean, ByVal Ahora As Long) As Boolean
    Dim Mapa As Integer, X As Integer, Y As Integer, aX As Integer, aY As Integer
    Mapa = UserList(UserIndex).Pos.Map
    X = UserList(UserIndex).Pos.X
    Y = UserList(UserIndex).Pos.Y
    If Not Apuntar(Mapa, X, Y, Gordo, False, Ahora) Then Exit Function
    LanzarRayo = True
    ' si pilla un arbol, arde
    If Arbol(Mapa, X, Y, IIf(Gordo, 1, 0), aX, aY) Then Call Apuntar(Mapa, aX, aY, False, True, Ahora)
End Function

' Un rayo en un arbol cercano al jugador, si hay alguno
Public Function LanzarRayoArbol(ByVal UserIndex As Integer, ByVal Ahora As Long) As Boolean
    Dim Mapa As Integer, X As Integer, Y As Integer
    With UserList(UserIndex)
        If Not .Flags.UserLogged Then Exit Function
        Mapa = .Pos.Map
        If Mapa <= 0 Then Exit Function
        If Not HayTormenta(Mapa) Then Exit Function
        If Not Arbol(Mapa, .Pos.X, .Pos.Y, 8, X, Y) Then Exit Function
    End With
    LanzarRayoArbol = Apuntar(Mapa, X, Y, False, True, Ahora)
End Function

' Mapas al aire libre donde lo que cae es lluvia
Private Function HayTormenta(ByVal Mapa As Integer) As Boolean
    If MapInfo(Mapa).Zona = "DUNGEON" Then Exit Function
    If InStr(MapasNieve, "," & Mapa & ",") > 0 Then Exit Function
    If InStr(MapasDesierto, "," & Mapa & ",") > 0 Then Exit Function
    HayTormenta = True
End Function

' Un arbol al azar a no mas de Radio casillas
Private Function Arbol(ByVal Mapa As Integer, ByVal Cx As Integer, ByVal Cy As Integer, ByVal Radio As Integer, _
                       ByRef X As Integer, ByRef Y As Integer) As Boolean
    Dim i As Integer, j As Integer, Hay As Long, Obj As Integer
    For i = Cx - Radio To Cx + Radio
        For j = Cy - Radio To Cy + Radio
            If i >= 1 And i <= 100 And j >= 1 And j <= 100 Then
                Obj = MapData(Mapa, i, j).OBJInfo.ObjIndex
                If Obj > 0 Then
                    If ObjData(Obj).ObjType = OBJTYPE_ARBOLES Then
                        Hay = Hay + 1
                        If Rnd * Hay < 1 Then X = i: Y = j
                    End If
                End If
            End If
        Next j
    Next i
    Arbol = (Hay > 0)
End Function

Private Function Apuntar(ByVal Mapa As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal Gordo As Boolean, _
                         ByVal EnArbol As Boolean, ByVal Ahora As Long) As Boolean
    Dim i As Long, Tipo As Integer
    For i = 1 To MAXIMO
        If Not Rayos(i).Activo Then
            With Rayos(i)
                .Activo = True
                .Mapa = Mapa
                .X = X
                .Y = Y
                .Gordo = Gordo
                .EnArbol = EnArbol
                .Cae = Ahora + RayosAviso
            End With
            Tipo = IIf(EnArbol, 2, IIf(Gordo, 1, 0))
            Call SendData(ToMap, 0, Mapa, "ZR" & X & "," & Y & "," & Tipo & "," & RayosAviso)
            Apuntar = True
            Exit Function
        End If
    Next i
End Function

' Se llama desde el temporizador del juego
Public Sub RayosTick(ByVal Ahora As Long)
    Dim i As Long, u As Integer

    For i = 1 To MAXIMO
        If Rayos(i).Activo Then
            If Ahora - Rayos(i).Cae >= 0 Then
                Rayos(i).Activo = False
                If Not Rayos(i).EnArbol Then Call Golpear(Rayos(i))
            End If
        End If
    Next i

    If Not RayosActivos Or Not Lloviendo Then Exit Sub
    If Ahora - UltimaTirada >= 0 And Ahora - UltimaTirada < 1000 Then Exit Sub
    UltimaTirada = Ahora
    For u = 1 To LastUser
        If Rnd * RayosMediaSeg < 1 Then
            If PuedeCaerle(u) Then Call LanzarRayo(u, Rnd * 100 < RayosGordos, Ahora)
        End If
        If Rnd * RayosArbolSeg < 1 Then Call LanzarRayoArbol(u, Ahora)
    Next u
End Sub

Private Sub Golpear(ByRef r As tRayo)
    Dim u As Integer, Alcance As Integer

    If r.Gordo Then Alcance = 1
    For u = 1 To LastUser
        With UserList(u)
            If .Flags.UserLogged And .Pos.Map = r.Mapa Then
                If Abs(.Pos.X - r.X) <= Alcance And Abs(.Pos.Y - r.Y) <= Alcance Then
                    If PuedeCaerle(u) Then Call Herir(u, r.Gordo)
                End If
            End If
        End With
    Next u
End Sub

Private Sub Herir(ByVal UserIndex As Integer, ByVal Gordo As Boolean)
    Dim Danio As Long

    With UserList(UserIndex)
        If Gordo Then
            Danio = .Stats.MinHP
        Else
            Danio = .Stats.MaxHP * RayosDanio \ 100
        End If
        .Stats.MinHP = .Stats.MinHP - Danio
        Call SendData(ToIndex, UserIndex, 0, "||¡Te ha alcanzado un " & IIf(Gordo, "rayo enorme", "rayo") & "! Pierdes " & Danio & " puntos de vida." & FONTTYPE_FIGHT)
        If .Stats.MinHP <= 0 Then
            Call SendData(ToIndex, UserIndex, 0, "6")
            Call UserDie(UserIndex)
        End If
    End With
    Call SendUserStatsBox(UserIndex)
End Sub
