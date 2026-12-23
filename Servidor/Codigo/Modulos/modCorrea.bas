Attribute VB_Name = "modCorrea"
Option Explicit

' Correa de persecucion: el NPC recuerda donde empezo a perseguir, no se aleja
' mas de CORREA_CASILLAS y vuelve por sus pasos tras CORREA_SEGUNDOS sin avanzar
' hacia nadie. Persiguiendo puede pasar al mapa vecino. Los guardias matan a toda criatura hostil que vean en zona segura.

Public Const CORREA_CASILLAS As Integer = 15
Public Const CORREA_SEGUNDOS As Single = 10
Private Const MAX_RASTRO As Integer = 100
Private Const MAX_ATASCO As Integer = 50

Private Type tCorrea
    Activa As Boolean
    Volviendo As Boolean
    Ultimo As Single
    Atasco As Integer
    Objetivo As Integer
    N As Integer
    Rastro(0 To MAX_RASTRO) As Long   ' mapa * 10000 + y * 100 + x - 1 ; el 0 es la casa
End Type

' Dinamico: VB6 no admite mas de 64K de datos fijos por modulo
Private C() As tCorrea
Private Listo As Boolean

Private Sub Preparar()
    If Listo Then Exit Sub
    ReDim C(1 To MAXNPCS) As tCorrea
    Listo = True
End Sub

Public Sub CorreaBorrar(ByVal NpcIndex As Integer)
    Preparar
    C(NpcIndex).Activa = False
    C(NpcIndex).Volviendo = False
End Sub

Private Function Casilla(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Long
    Casilla = CLng(Map) * 10000 + Y * 100 + X - 1
End Function

Private Function Aqui(ByVal NpcIndex As Integer) As Long
    With Npclist(NpcIndex).Pos
        Aqui = Casilla(.Map, .X, .Y)
    End With
End Function

Private Sub Separar(ByVal p As Long, Map As Integer, X As Integer, Y As Integer)
    Map = p \ 10000
    X = p Mod 100 + 1
    Y = (p Mod 10000) \ 100
End Sub

' Distancia a la casa, contando que puede estar en el mapa vecino
Private Function Lejos(ByVal NpcIndex As Integer) As Integer
    Dim M As Integer, X As Integer, Y As Integer, DX As Integer, DY As Integer
    Dim nX As Integer, nY As Integer

    Separar C(NpcIndex).Rastro(0), M, X, Y
    nX = Npclist(NpcIndex).Pos.X
    nY = Npclist(NpcIndex).Pos.Y
    If M <> Npclist(NpcIndex).Pos.Map Then
        If Not Desplaza(M, Npclist(NpcIndex).Pos.Map, DX, DY) Then
            Lejos = CORREA_CASILLAS
            Exit Function
        End If
        nX = nX - DX
        nY = nY - DY
    End If
    If Abs(nX - X) > Abs(nY - Y) Then Lejos = Abs(nX - X) Else Lejos = Abs(nY - Y)
End Function

' Donde hay que reaparecerlo si muere lejos de casa
Public Function CorreaMapaCasa(ByVal NpcIndex As Integer) As Integer
    Preparar
    CorreaMapaCasa = Npclist(NpcIndex).Pos.Map
    If C(NpcIndex).Activa Then CorreaMapaCasa = C(NpcIndex).Rastro(0) \ 10000
End Function

' Llamar justo antes de dar un paso hacia alguien. False = no seguir.
Public Function CorreaPersigue(ByVal NpcIndex As Integer, Optional ByVal Objetivo As Integer = 0) As Boolean
    Preparar
    If Npclist(NpcIndex).MaestroUser > 0 Then
        CorreaPersigue = True
        Exit Function
    End If
    With C(NpcIndex)
        If Not .Activa Then
            .Activa = True
            .Volviendo = False
            .N = 0
            .Atasco = 0
            .Objetivo = 0
            .Rastro(0) = Aqui(NpcIndex)
        ElseIf .Volviendo Or Lejos(NpcIndex) >= CORREA_CASILLAS Then
            Exit Function
        End If
        .Ultimo = Timer
        If Objetivo > 0 Then .Objetivo = Objetivo
    End With
    CorreaPersigue = True
End Function

' Llamar despues de cada paso: apunta el camino, sin bucles.
Public Sub CorreaPaso(ByVal NpcIndex As Integer)
    Dim i As Integer, p As Long
    Preparar
    With C(NpcIndex)
        If Not .Activa Then Exit Sub
        p = Aqui(NpcIndex)
        For i = 0 To .N
            If .Rastro(i) = p Then
                .N = i
                Exit Sub
            End If
        Next i
        If .N < MAX_RASTRO Then
            .N = .N + 1
            .Rastro(.N) = p
        End If
    End With
End Sub

' Cambia de mapa. MakeNPCChar no actualiza Pos: hay que hacerlo aqui.
Private Function Colocar(ByVal NpcIndex As Integer, ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    With Npclist(NpcIndex)
        If Not LegalPosNPC(Map, X, Y, .Flags.AguaValida) Then Exit Function
        If .Flags.TierraInvalida = 1 And Not HayAgua(Map, X, Y) Then Exit Function
        Call EraseNPCChar(ToMap, 0, .Pos.Map, NpcIndex)
        .Pos.Map = Map
        .Pos.X = X
        .Pos.Y = Y
        Call MakeNPCChar(ToMap, 0, Map, NpcIndex, Map, X, Y)
    End With
    Colocar = True
End Function

' True = este turno lo gasta yendo a por alguien que se ha ido al mapa vecino.
Public Function CorreaCruza(ByVal NpcIndex As Integer) As Boolean
    Dim UI As Integer, DX As Integer, DY As Integer
    Dim M As Integer, X As Integer, Y As Integer
    Dim Meta As WorldPos, Desde As WorldPos
    Dim Rumbo As Byte

    Preparar
    If Not C(NpcIndex).Activa Or C(NpcIndex).Volviendo Then Exit Function
    UI = C(NpcIndex).Objetivo
    If UI = 0 Or Npclist(NpcIndex).MaestroUser > 0 Then Exit Function
    If Not UserList(UI).Flags.UserLogged Then Exit Function
    If UserList(UI).Flags.Muerto <> 0 Or UserList(UI).Flags.Invisible <> 0 Then Exit Function

    Desde = Npclist(NpcIndex).Pos
    If UserList(UI).Pos.Map = Desde.Map Then Exit Function
    If Not Desplaza(Desde.Map, UserList(UI).Pos.Map, DX, DY) Then Exit Function
    Meta.Map = Desde.Map
    Meta.X = UserList(UI).Pos.X - DX
    Meta.Y = UserList(UI).Pos.Y - DY
    If Abs(Meta.X - Desde.X) > 10 Or Abs(Meta.Y - Desde.Y) > 10 Then Exit Function
    If Not CorreaPersigue(NpcIndex) Then Exit Function
    CorreaCruza = True

    Rumbo = FindDirection(Desde, Meta)
    X = Desde.X
    Y = Desde.Y
    If Rumbo = NORTH Then Y = Y - 1
    If Rumbo = SOUTH Then Y = Y + 1
    If Rumbo = EAST Then X = X + 1
    If Rumbo = WEST Then X = X - 1

    ' El siguiente paso ya es terreno del vecino: se cambia de mapa
    If Origen(Desde.Map, X, Y, M, DX, DY) Then
        If Colocar(NpcIndex, M, DX, DY) Then CorreaPaso NpcIndex
    Else
        Call MoveNPCChar(NpcIndex, Rumbo)
    End If
End Function

' True = este turno lo gasta volviendo a su sitio.
Public Function CorreaVuelve(ByVal NpcIndex As Integer) As Boolean
    Dim M As Integer, X As Integer, Y As Integer
    Dim dx As Integer, dy As Integer, p As Long, Antes As Long
    Dim Rumbo As Byte

    Preparar
    With C(NpcIndex)
        If Not .Activa Then Exit Function
        If Npclist(NpcIndex).MaestroUser > 0 Then
            CorreaBorrar NpcIndex
            Exit Function
        End If
        If Not .Volviendo Then
            ' Timer se reinicia a medianoche
            If Timer >= .Ultimo And Timer - .Ultimo < CORREA_SEGUNDOS Then Exit Function
            .Volviendo = True
            .Atasco = 0
            Npclist(NpcIndex).Movement = Npclist(NpcIndex).Flags.OldMovement
            Npclist(NpcIndex).Hostile = Npclist(NpcIndex).Flags.OldHostil
            Npclist(NpcIndex).Flags.AttackedBy = ""
        End If

        Antes = Aqui(NpcIndex)
        If Antes = .Rastro(0) Then
            CorreaBorrar NpcIndex
            Exit Function
        End If
        CorreaVuelve = True

        ' Paso anterior del rastro (el actual es el ultimo)
        p = .Rastro(.N)
        If p = Antes Then p = .Rastro(.N - 1)
        Separar p, M, X, Y
        dx = X - Npclist(NpcIndex).Pos.X
        dy = Y - Npclist(NpcIndex).Pos.Y
        If M <> Npclist(NpcIndex).Pos.Map Then
            If Colocar(NpcIndex, M, X, Y) Then CorreaPaso NpcIndex
        ElseIf Abs(dx) + Abs(dy) = 1 Then
            If dx = 1 Then
                Rumbo = EAST
            ElseIf dx = -1 Then
                Rumbo = WEST
            ElseIf dy = 1 Then
                Rumbo = SOUTH
            Else
                Rumbo = NORTH
            End If
            Call MoveNPCChar(NpcIndex, Rumbo)
        Else
            .Atasco = MAX_ATASCO    ' rastro perdido
        End If

        If Aqui(NpcIndex) = Antes Then
            .Atasco = .Atasco + 1
            If .Atasco >= MAX_ATASCO Then SaltarACasa NpcIndex
        Else
            .Atasco = 0
        End If
    End With
End Function

' Atascado: vuelve de golpe, solo si nadie lo ve salir ni llegar.
Private Sub SaltarACasa(ByVal NpcIndex As Integer)
    Dim Casa As WorldPos
    Dim M As Integer, X As Integer, Y As Integer

    Separar C(NpcIndex).Rastro(0), M, X, Y
    Casa.Map = M
    Casa.X = X
    Casa.Y = Y
    If HayPCarea(Npclist(NpcIndex).Pos) Or HayPCarea(Casa) Then Exit Sub
    If Colocar(NpcIndex, M, X, Y) Then CorreaBorrar NpcIndex
End Sub

Private Function EsGuardia(ByVal NpcIndex As Integer) As Boolean
    ' Por tipo tambien son "guardias" sacerdotes, druidas y magos: se excluyen
    With Npclist(NpcIndex)
        If .NPCtype <> NPCTYPE_GUARDIAS And .NPCtype <> NPCTYPE_GUARDIASMALVADOS _
            And .NPCtype <> NPCTYPE_GUARDIACAOS Then Exit Function
        EsGuardia = InStr(1, .Name, "Guardia", vbTextCompare) > 0
    End With
End Function

' True = el guardia gasta el turno en una criatura hostil.
Public Function GuardiaCaza(ByVal NpcIndex As Integer) As Boolean
    Dim X As Integer, Y As Integer, NI As Integer, Victima As Integer
    Dim d As Integer, Mejor As Integer, MapaCasa As Integer
    Dim Pos As WorldPos
    Dim Presa As npc

    Preparar
    If Npclist(NpcIndex).MaestroUser > 0 Then Exit Function
    If Not EsGuardia(NpcIndex) Then Exit Function
    Pos = Npclist(NpcIndex).Pos
    If MapInfo(Pos.Map).Pk Then Exit Function   ' solo en zona segura

    Mejor = 1000
    For Y = Pos.Y - 10 To Pos.Y + 10
        For X = Pos.X - 10 To Pos.X + 10
            If InMapBounds(Pos.Map, X, Y) Then
                NI = MapData(Pos.Map, X, Y).NpcIndex
                If NI > 0 Then
                    If Npclist(NI).MaestroUser = 0 And Npclist(NI).Hostile <> 0 And Not EsGuardia(NI) Then
                        ' casillas de separacion, en diagonal tambien cuenta como 1
                        d = IIf(Abs(X - Pos.X) > Abs(Y - Pos.Y), Abs(X - Pos.X), Abs(Y - Pos.Y))
                        If d > 0 And d < Mejor Then
                            Mejor = d
                            Victima = NI
                        End If
                    End If
                End If
            End If
        Next X
    Next Y
    If Victima = 0 Then Exit Function
    GuardiaCaza = True

    If Mejor = 1 Then
        If Npclist(NpcIndex).Flags.Snd1 > 0 Then Call SendData(ToNPCArea, NpcIndex, Pos.Map, "TW" & Npclist(NpcIndex).Flags.Snd1)
        Call SendData(ToNPCArea, Victima, Pos.Map, "TW" & SND_IMPACTO)
        ' Muere sin oro, objetos ni experiencia, y reaparece
        Presa = Npclist(Victima)
        MapaCasa = CorreaMapaCasa(Victima)
        Call QuitarNPC(Victima)
        Presa.Pos.Map = MapaCasa
        Call ReSpawnNpc(Presa)
    ElseIf Npclist(NpcIndex).Movement <> ESTATICO Then
        If CorreaPersigue(NpcIndex) Then
            Call MoveNPCChar(NpcIndex, FindDirection(Pos, Npclist(Victima).Pos))
        End If
    End If
End Function
