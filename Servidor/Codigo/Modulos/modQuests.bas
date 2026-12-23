Attribute VB_Name = "modQuests"
Option Explicit

' Misiones: se definen en Dat\Quests.dat y el avance se guarda en la ficha del personaje.
' Al cliente: MISR, MISP, MISX (panel) y MISC, MISQ, MISV (ventana del NPC).
' Del cliente: ZQA aceptar, ZQE entregar, ZQX abandonar, ZQC comerciar,
' ZQG donde ir (se contesta MISF x^y, o MISF0^0 si no hay flecha),
' ZQM que NPC cercanos llevan marca (MISM char^marca^char^marca...; 1 = !, 2 = ?).

Public Const MAX_QUESTS As Integer = 100
Public Const MAX_QUESTS_ACTIVAS As Integer = 5
Private Const DISTANCIA_QUEST As Integer = 3

Public Type tQuest
    Valida As Boolean
    Nombre As String
    Texto As String
    NpcDa As Integer
    NpcEntrega As Integer
    Nivel As Integer
    Requiere As Integer     ' mision que hay que haber entregado antes
    MatarNpc As Integer
    MatarCant As Integer
    MatarNombre As String
    LlevarObj As Integer
    LlevarCant As Long
    LlevarNombre As String
    Oro As Long
    Exp As Long
End Type

Public Type tQuestActiva
    Id As Integer           ' 0 = hueco libre
    Muertes As Integer
    Llevado As Long         ' lo ultimo que se le dijo al cliente
End Type

Public Type tQuestsUsuario
    Activa(1 To MAX_QUESTS_ACTIVAS) As tQuestActiva
    Hecha(1 To MAX_QUESTS) As Boolean
End Type

Public Quests(1 To MAX_QUESTS) As tQuest
Public NumQuests As Integer

Private Salidas() As String         ' por mapa, a que mapas se sale: ",2,5,"
Private SalidasLeidas() As Boolean

' Sin los signos que separan los campos en el protocolo
Private Function Limpio(ByVal S As String) As String
    Limpio = Trim$(Replace(S, "^", " "))
End Function

Private Function NombreNpcDat(ByVal Num As Integer) As String
    If Num <= 0 Then Exit Function
    NombreNpcDat = Limpio(GetVar(DatPath & IIf(Num > 499, "NPCs-HOSTILES.dat", "NPCs.dat"), "NPC" & Num, "Name"))
End Function

Public Sub CargarQuests(ByVal Archivo As String)
    Dim i As Integer
    Dim S As String
    Dim Q As tQuest
    Dim Vacia As tQuest
    Dim Total As Integer

    NumQuests = 0
    For i = 1 To MAX_QUESTS
        Quests(i) = Vacia
    Next i

    Total = val(GetVar(Archivo, "INIT", "Total"))
    If Total > MAX_QUESTS Then Total = MAX_QUESTS

    For i = 1 To Total
        S = "QUEST" & i
        Q = Vacia
        Q.Nombre = Limpio(GetVar(Archivo, S, "Nombre"))
        Q.Texto = Limpio(GetVar(Archivo, S, "Texto"))
        Q.NpcDa = val(GetVar(Archivo, S, "NpcDa"))
        Q.NpcEntrega = val(GetVar(Archivo, S, "NpcEntrega"))
        If Q.NpcEntrega = 0 Then Q.NpcEntrega = Q.NpcDa
        Q.Nivel = val(GetVar(Archivo, S, "Nivel"))
        Q.Requiere = val(GetVar(Archivo, S, "Requiere"))
        Q.MatarNpc = val(ReadField(1, GetVar(Archivo, S, "Matar"), 44))
        Q.MatarCant = val(ReadField(2, GetVar(Archivo, S, "Matar"), 44))
        Q.LlevarObj = val(ReadField(1, GetVar(Archivo, S, "Llevar"), 44))
        Q.LlevarCant = val(ReadField(2, GetVar(Archivo, S, "Llevar"), 44))
        Q.Oro = val(GetVar(Archivo, S, "Oro"))
        Q.Exp = val(GetVar(Archivo, S, "Exp"))

        Q.Valida = (Q.Nombre <> "") And (NombreNpcDat(Q.NpcDa) <> "") And (NombreNpcDat(Q.NpcEntrega) <> "")
        If Q.MatarNpc <> 0 Or Q.MatarCant <> 0 Then
            Q.MatarNombre = NombreNpcDat(Q.MatarNpc)
            If Q.MatarNombre = "" Or Q.MatarCant <= 0 Then Q.Valida = False
        End If
        If Q.LlevarObj <> 0 Or Q.LlevarCant <> 0 Then
            If Q.LlevarObj > 0 And Q.LlevarObj <= UBound(ObjData) And Q.LlevarCant > 0 Then
                Q.LlevarNombre = Limpio(ObjData(Q.LlevarObj).Name)
            End If
            If Q.LlevarNombre = "" Then Q.Valida = False
        End If
        ' sin objetivo es una mision de ir a hablar: tiene que entregarse a otro
        If Q.MatarNpc = 0 And Q.LlevarObj = 0 And Q.NpcEntrega = Q.NpcDa Then Q.Valida = False

        If Q.Valida Then
            Quests(i) = Q
            NumQuests = i
        Else
            Call LogError("Quests.dat: " & S & " esta mal definida y se ignora")
        End If
    Next i
    Call ComprobarRequisitos
End Sub

' Una mision que pide otra que no existe no se podria abrir nunca: se ignora,
' y con ella las que la piden a ella
Private Sub ComprobarRequisitos()
    Dim i As Integer, R As Integer
    Dim Quitada As Boolean, Mal As Boolean

    Do
        Quitada = False
        For i = 1 To NumQuests
            R = Quests(i).Requiere
            If Quests(i).Valida And R <> 0 Then
                Mal = (R < 1 Or R > MAX_QUESTS Or R = i)
                If Not Mal Then Mal = Not Quests(R).Valida
                If Mal Then
                    Quests(i).Valida = False
                    Quitada = True
                    Call LogError("Quests.dat: QUEST" & i & " pide una mision que no vale y se ignora")
                End If
            End If
        Next i
    Loop While Quitada
End Sub

' ---------------- ficha del personaje ----------------

Public Sub QuestsCargar(ByVal UserIndex As Integer, ByVal UserFile As String)
    Dim Vacio As tQuestsUsuario
    Dim Hechas As String
    Dim S As String
    Dim i As Integer, Id As Integer, n As Integer

    UserList(UserIndex).Misiones = Vacio

    Hechas = GetVar(UserFile, "QUESTS", "Hechas")
    For i = 1 To MAX_QUESTS
        Id = val(ReadField(i, Hechas, 44))
        If Id >= 1 And Id <= MAX_QUESTS Then UserList(UserIndex).Misiones.Hecha(Id) = True
    Next i

    For i = 1 To MAX_QUESTS_ACTIVAS
        S = GetVar(UserFile, "QUESTS", "Activa" & i)
        Id = val(ReadField(1, S, 44))
        If Id >= 1 And Id <= MAX_QUESTS Then
            ' una mision borrada de Quests.dat se descarta
            If Quests(Id).Valida Then
                n = n + 1
                UserList(UserIndex).Misiones.Activa(n).Id = Id
                UserList(UserIndex).Misiones.Activa(n).Muertes = val(ReadField(2, S, 44))
            End If
        End If
    Next i
End Sub

Public Sub QuestsGuardar(ByVal UserIndex As Integer, ByVal UserFile As String)
    Dim Hechas As String
    Dim i As Integer

    For i = 1 To MAX_QUESTS
        If UserList(UserIndex).Misiones.Hecha(i) Then Hechas = Hechas & i & ","
    Next i
    Call WriteVar(UserFile, "QUESTS", "Hechas", Hechas)

    For i = 1 To MAX_QUESTS_ACTIVAS
        With UserList(UserIndex).Misiones.Activa(i)
            If .Id > 0 Then Call WriteVar(UserFile, "QUESTS", "Activa" & i, .Id & "," & .Muertes)
        End With
    Next i
End Sub

' ---------------- consultas ----------------

Private Function Cuantos(ByVal UserIndex As Integer, ByVal ObjIndex As Integer) As Long
    Dim i As Integer
    For i = 1 To MAX_INVENTORY_SLOTS
        If UserList(UserIndex).Invent.Object(i).ObjIndex = ObjIndex Then _
            Cuantos = Cuantos + UserList(UserIndex).Invent.Object(i).Amount
    Next i
End Function

Private Function Ranura(ByVal UserIndex As Integer, ByVal Id As Integer) As Integer
    Dim i As Integer
    For i = 1 To MAX_QUESTS_ACTIVAS
        If UserList(UserIndex).Misiones.Activa(i).Id = Id Then
            Ranura = i
            Exit Function
        End If
    Next i
End Function

Private Function Cumplida(ByVal UserIndex As Integer, ByVal n As Integer) As Boolean
    Dim Id As Integer
    Id = UserList(UserIndex).Misiones.Activa(n).Id
    With Quests(Id)
        If .MatarNpc > 0 Then
            If UserList(UserIndex).Misiones.Activa(n).Muertes < .MatarCant Then Exit Function
        End If
        If .LlevarObj > 0 Then
            If Cuantos(UserIndex, .LlevarObj) < .LlevarCant Then Exit Function
        End If
    End With
    Cumplida = True
End Function

' ---------------- avisos al panel ----------------

Private Sub EnviarMision(ByVal UserIndex As Integer, ByVal n As Integer)
    Dim S As String
    Dim Obj As String
    Dim Objetivos As Integer
    Dim Tiene As Long
    Dim Id As Integer

    Id = UserList(UserIndex).Misiones.Activa(n).Id
    If Id = 0 Then Exit Sub

    With Quests(Id)
        If .MatarNpc = 0 And .LlevarObj = 0 Then
            Objetivos = 1
            Obj = "^Ve a ver a " & NombreNpcDat(.NpcEntrega) & "^0^1"
        End If
        If .MatarNpc > 0 Then
            Objetivos = Objetivos + 1
            Obj = Obj & "^Matar: " & .MatarNombre & "^" & UserList(UserIndex).Misiones.Activa(n).Muertes & "^" & .MatarCant
        End If
        If .LlevarObj > 0 Then
            Tiene = Cuantos(UserIndex, .LlevarObj)
            UserList(UserIndex).Misiones.Activa(n).Llevado = Tiene
            If Tiene > .LlevarCant Then Tiene = .LlevarCant
            Objetivos = Objetivos + 1
            Obj = Obj & "^Llevar: " & .LlevarNombre & "^" & Tiene & "^" & .LlevarCant
        End If
        S = "MISP" & Id & "^" & .Nombre & "^" & IIf(Cumplida(UserIndex, n), 1, 0) & "^" & Objetivos & Obj
    End With
    Call SendData(ToIndex, UserIndex, 0, S)
End Sub

Public Sub QuestsEnviarTodo(ByVal UserIndex As Integer)
    Dim i As Integer
    Call SendData(ToIndex, UserIndex, 0, "MISR")
    For i = 1 To MAX_QUESTS_ACTIVAS
        Call EnviarMision(UserIndex, i)
    Next i
End Sub

Private Sub AvisarSiCumplida(ByVal UserIndex As Integer, ByVal n As Integer)
    If Cumplida(UserIndex, n) Then _
        Call SendData(ToIndex, UserIndex, 0, "||Has cumplido la mision " & Quests(UserList(UserIndex).Misiones.Activa(n).Id).Nombre & ". Ve a entregarla." & FONTTYPE_INFO)
End Sub

' Desde MuereNpc: la criatura la mato el jugador o su mascota
Public Sub QuestMuerte(ByVal UserIndex As Integer, ByVal NpcNumero As Integer)
    Dim i As Integer, Id As Integer
    For i = 1 To MAX_QUESTS_ACTIVAS
        Id = UserList(UserIndex).Misiones.Activa(i).Id
        If Id > 0 Then
            If Quests(Id).MatarNpc = NpcNumero And UserList(UserIndex).Misiones.Activa(i).Muertes < Quests(Id).MatarCant Then
                UserList(UserIndex).Misiones.Activa(i).Muertes = UserList(UserIndex).Misiones.Activa(i).Muertes + 1
                Call EnviarMision(UserIndex, i)
                If UserList(UserIndex).Misiones.Activa(i).Muertes = Quests(Id).MatarCant Then Call AvisarSiCumplida(UserIndex, i)
            End If
        End If
    Next i
End Sub

' Desde ChangeUserInv: lo que hay que llevar puede haber subido o bajado
Public Sub QuestsInventario(ByVal UserIndex As Integer)
    Dim i As Integer, Id As Integer
    Dim Tiene As Long, Antes As Long

    If Not UserList(UserIndex).Flags.UserLogged Then Exit Sub
    For i = 1 To MAX_QUESTS_ACTIVAS
        Id = UserList(UserIndex).Misiones.Activa(i).Id
        If Id > 0 Then
            If Quests(Id).LlevarObj > 0 Then
                Tiene = Cuantos(UserIndex, Quests(Id).LlevarObj)
                Antes = UserList(UserIndex).Misiones.Activa(i).Llevado
                If Tiene <> Antes Then
                    Call EnviarMision(UserIndex, i)
                    If Antes < Quests(Id).LlevarCant And Tiene >= Quests(Id).LlevarCant Then Call AvisarSiCumplida(UserIndex, i)
                End If
            End If
        End If
    Next i
End Sub

' ---------------- el NPC ----------------

' Lo que impide aceptarla; vacio si nada
Private Function Falta(ByVal UserIndex As Integer, ByVal Id As Integer) As String
    With Quests(Id)
        If .Requiere > 0 Then
            If Not UserList(UserIndex).Misiones.Hecha(.Requiere) Then Falta = "terminar '" & Quests(.Requiere).Nombre & "'"
        End If
        If UserList(UserIndex).Stats.ELV < .Nivel Then Falta = Falta & IIf(Falta = "", "", " y ") & "llegar a nivel " & .Nivel
    End With
End Function

' 0 = nueva, 1 = en curso, 2 = lista para entregar, 3 = bloqueada,
' -1 = este NPC no tiene nada que decir de ella
Private Function EstadoEnNpc(ByVal UserIndex As Integer, ByVal Id As Integer, ByVal NpcNum As Integer) As Integer
    Dim n As Integer

    EstadoEnNpc = -1
    If Not Quests(Id).Valida Then Exit Function
    n = Ranura(UserIndex, Id)
    If n > 0 Then
        If Quests(Id).NpcEntrega = NpcNum And Cumplida(UserIndex, n) Then
            EstadoEnNpc = 2
        ElseIf Quests(Id).NpcEntrega = NpcNum Or Quests(Id).NpcDa = NpcNum Then
            EstadoEnNpc = 1
        End If
    ElseIf Not UserList(UserIndex).Misiones.Hecha(Id) Then
        If Quests(Id).NpcDa = NpcNum Then EstadoEnNpc = IIf(Falta(UserIndex, Id) = "", 0, 3)
    End If
End Function

' Con solo misiones bloqueadas, un comerciante abre su tienda como siempre
Private Function TieneAlgo(ByVal UserIndex As Integer, ByVal NpcNum As Integer, ByVal Comercia As Boolean) As Boolean
    Dim i As Integer, E As Integer
    For i = 1 To NumQuests
        E = EstadoEnNpc(UserIndex, i, NpcNum)
        If E >= 0 And Not (E = 3 And Comercia) Then
            TieneAlgo = True
            Exit Function
        End If
    Next i
End Function

Private Function Detalle(ByVal UserIndex As Integer, ByVal Id As Integer, ByVal Estado As Integer) As String
    Dim O As String, P As String
    With Quests(Id)
        If .MatarNpc > 0 Then O = "Matar " & .MatarCant & " x " & .MatarNombre
        If .LlevarObj > 0 Then O = O & IIf(O = "", "", " y ") & "Llevar " & .LlevarCant & " x " & .LlevarNombre
        If O = "" Then
            O = "Ir a hablar con " & NombreNpcDat(.NpcEntrega)
        ElseIf .NpcEntrega <> .NpcDa Then
            O = O & " y entregar a " & NombreNpcDat(.NpcEntrega)
        End If
        If Estado = 3 Then O = Falta(UserIndex, Id)
        If .Oro > 0 Then P = .Oro & " monedas de oro"
        If .Exp > 0 Then P = P & IIf(P = "", "", " y ") & .Exp & " de experiencia"
        Detalle = .Nombre & "^" & .Texto & "^" & O & "^" & P
    End With
End Function

' Lista para la ventana: las que se pueden entregar, las nuevas, las que van en curso y las bloqueadas
Private Sub EnviarVentana(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)
    Dim Orden As Variant
    Dim i As Integer

    Call SendData(ToIndex, UserIndex, 0, "MISC")
    For Each Orden In Array(2, 0, 1, 3)
        For i = 1 To NumQuests
            If EstadoEnNpc(UserIndex, i, Npclist(NpcIndex).Numero) = Orden Then _
                Call SendData(ToIndex, UserIndex, 0, "MISQ" & i & "^" & Orden & "^" & Detalle(UserIndex, i, Orden))
        Next i
    Next
    Call SendData(ToIndex, UserIndex, 0, "MISV" & IIf(Npclist(NpcIndex).Comercia <> 0, 1, 0))
End Sub

' Doble clic: devuelve False si ese NPC no tiene misiones para este jugador
Public Function AccionConMision(ByVal UserIndex As Integer, ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    Dim NpcIndex As Integer

    NpcIndex = MapData(Map, X, Y).NpcIndex
    If NpcIndex = 0 Then
        If InMapBounds(Map, X, Y + 1) Then NpcIndex = MapData(Map, X, Y + 1).NpcIndex
    End If
    If NpcIndex = 0 Then Exit Function
    If Not TieneAlgo(UserIndex, Npclist(NpcIndex).Numero, Npclist(NpcIndex).Comercia <> 0) Then Exit Function

    AccionConMision = True
    UserList(UserIndex).Flags.TargetNpc = NpcIndex
    UserList(UserIndex).Flags.TargetNpcTipo = Npclist(NpcIndex).NPCtype

    If UserList(UserIndex).Flags.Muerto = 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||Estas muerto." & FONTTYPE_INFO)
    ElseIf Distancia(Npclist(NpcIndex).Pos, UserList(UserIndex).Pos) > DISTANCIA_QUEST Then
        Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
    Else
        Call EnviarVentana(UserIndex, NpcIndex)
    End If
End Function

' El NPC con el que habla, si sigue vivo y cerca; 0 si no
Private Function NpcDelante(ByVal UserIndex As Integer) As Integer
    Dim n As Integer
    If UserList(UserIndex).Flags.Muerto = 1 Then Exit Function
    n = UserList(UserIndex).Flags.TargetNpc
    If n <= 0 Then Exit Function
    If Npclist(n).Pos.Map <> UserList(UserIndex).Pos.Map Then Exit Function
    If Distancia(Npclist(n).Pos, UserList(UserIndex).Pos) > DISTANCIA_QUEST Then Exit Function
    NpcDelante = n
End Function

' ---------------- ordenes del cliente ----------------

Public Sub QuestAceptar(ByVal UserIndex As Integer, ByVal Id As Integer)
    Dim Npc As Integer, n As Integer

    If Id < 1 Or Id > MAX_QUESTS Then Exit Sub
    Npc = NpcDelante(UserIndex)
    If Npc = 0 Then Exit Sub
    If EstadoEnNpc(UserIndex, Id, Npclist(Npc).Numero) <> 0 Then Exit Sub

    n = Ranura(UserIndex, 0)
    If n = 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||No puedes llevar mas de " & MAX_QUESTS_ACTIVAS & " misiones a la vez." & FONTTYPE_INFO)
        Exit Sub
    End If

    With UserList(UserIndex).Misiones.Activa(n)
        .Id = Id
        .Muertes = 0
        .Llevado = 0
    End With
    Call SendData(ToIndex, UserIndex, 0, "||Has aceptado la mision " & Quests(Id).Nombre & "." & FONTTYPE_INFO)
    Call EnviarMision(UserIndex, n)
    Call EnviarVentana(UserIndex, Npc)
    Call QuestEnviarMarcas(UserIndex)
End Sub

Public Sub QuestEntregar(ByVal UserIndex As Integer, ByVal Id As Integer)
    Dim Npc As Integer, n As Integer, i As Integer
    Dim Falta As Long, Quita As Long
    Dim Libre As tQuestActiva

    If Id < 1 Or Id > MAX_QUESTS Then Exit Sub
    Npc = NpcDelante(UserIndex)
    If Npc = 0 Then Exit Sub
    If EstadoEnNpc(UserIndex, Id, Npclist(Npc).Numero) <> 2 Then Exit Sub
    n = Ranura(UserIndex, Id)

    ' primero se cierra la mision: quitar los objetos avisa otra vez al panel
    UserList(UserIndex).Misiones.Activa(n) = Libre
    UserList(UserIndex).Misiones.Hecha(Id) = True

    With Quests(Id)
        If .LlevarObj > 0 Then
            Falta = .LlevarCant
            For i = 1 To MAX_INVENTORY_SLOTS
                If Falta > 0 And UserList(UserIndex).Invent.Object(i).ObjIndex = .LlevarObj Then
                    Quita = UserList(UserIndex).Invent.Object(i).Amount
                    If Quita > Falta Then Quita = Falta
                    Falta = Falta - Quita
                    Call QuitarUserInvItem(UserIndex, i, Quita)
                    Call UpdateUserInv(False, UserIndex, i)
                End If
            Next i
        End If
        Call AddtoVar(UserList(UserIndex).Stats.GLD, .Oro, MAXORO)
        Call AddtoVar(UserList(UserIndex).Stats.Exp, .Exp, MAXEXP)
        Call SendData(ToIndex, UserIndex, 0, "||Has entregado la mision " & .Nombre & ": " & .Oro & " de oro y " & .Exp & " de experiencia." & FONTTYPE_INFO)
    End With

    Call CheckUserLevel(UserIndex)
    Call SendUserStatsBox(UserIndex)
    Call SendData(ToIndex, UserIndex, 0, "MISX" & Id)
    Call EnviarVentana(UserIndex, Npc)
    Call QuestEnviarMarcas(UserIndex)
End Sub

Public Sub QuestAbandonar(ByVal UserIndex As Integer, ByVal Id As Integer)
    Dim n As Integer
    Dim Libre As tQuestActiva

    If Id < 1 Or Id > MAX_QUESTS Then Exit Sub
    n = Ranura(UserIndex, Id)
    If n = 0 Then Exit Sub
    UserList(UserIndex).Misiones.Activa(n) = Libre
    Call SendData(ToIndex, UserIndex, 0, "||Has abandonado la mision " & Quests(Id).Nombre & "." & FONTTYPE_INFO)
    Call SendData(ToIndex, UserIndex, 0, "MISX" & Id)
    Call QuestEnviarMarcas(UserIndex)
End Sub

' Boton Comerciar de la ventana
Public Sub QuestComerciar(ByVal UserIndex As Integer)
    Dim Npc As Integer
    Npc = NpcDelante(UserIndex)
    If Npc = 0 Then Exit Sub
    If Npclist(Npc).Comercia = 0 Then Exit Sub
    Call IniciarCOmercioNPC(UserIndex)
End Sub

' ---------------- la flecha ----------------

' A que mapas se puede ir desde este; se mira una vez por mapa
Private Function SalidasDe(ByVal Map As Integer) As String
    Dim X As Integer, Y As Integer, D As Integer
    Dim S As String

    If Not SalidasLeidas(Map) Then
        S = ","
        For Y = 1 To 100
            For X = 1 To 100
                D = MapData(Map, X, Y).TileExit.Map
                If D > 0 And D <= UBound(SalidasLeidas) And D <> Map Then
                    If InStr(S, "," & D & ",") = 0 Then S = S & D & ","
                End If
            Next X
        Next Y
        Salidas(Map) = S
        SalidasLeidas(Map) = True
    End If
    SalidasDe = Salidas(Map)
End Function

' Primer mapa al que pasar para llegar, por el camino mas corto, a uno de los Destinos
Private Function PrimerPaso(ByVal Origen As Integer, Destino() As Boolean) As Integer
    Dim Cola() As Integer, Primero() As Integer
    Dim p() As String
    Dim Ini As Integer, Fin As Integer, M As Integer, D As Integer
    Dim i As Integer

    ReDim Cola(1 To UBound(Destino))
    ReDim Primero(1 To UBound(Destino))
    Cola(1) = Origen: Ini = 1: Fin = 1
    Primero(Origen) = Origen

    Do While Ini <= Fin
        M = Cola(Ini): Ini = Ini + 1
        p = Split(SalidasDe(M), ",")
        For i = 0 To UBound(p)
            D = Val(p(i))
            If D > 0 Then
                If Primero(D) = 0 Then
                    If M = Origen Then Primero(D) = D Else Primero(D) = Primero(M)
                    If Destino(D) Then
                        PrimerPaso = Primero(D)
                        Exit Function
                    End If
                    Fin = Fin + 1: Cola(Fin) = D
                End If
            End If
        Next i
    Loop
End Function

' Casilla del mapa actual hacia la que apuntar; False si no hay adonde
Public Function QuestDestino(ByVal UserIndex As Integer, ByVal Id As Integer, ByRef X As Integer, ByRef Y As Integer) As Boolean
    Dim n As Integer, i As Integer, Npc As Integer, Aqui As Integer, Paso As Integer
    Dim cx As Integer, cy As Integer
    Dim Mejor As Long, D As Long
    Dim Destino() As Boolean
    Dim Meta(1 To 100, 1 To 100) As Boolean     ' casillas de este mapa a las que ir

    If Id < 1 Or Id > MAX_QUESTS Then Exit Function
    n = Ranura(UserIndex, Id)
    If n = 0 Then Exit Function

    ' solo hacia quien la recibe, cumplida o de ir a hablar. Las criaturas y los objetos
    ' que pide los busca el jugador
    If Not Cumplida(UserIndex, n) Then Exit Function
    Npc = Quests(Id).NpcEntrega

    Aqui = UserList(UserIndex).Pos.Map
    ReDim Destino(1 To UBound(MapData, 1))
    Mejor = 100000
    For i = 1 To LastNPC
        If Npclist(i).Flags.NPCActive And Npclist(i).Numero = Npc Then
            With Npclist(i).Pos
                If .Map = Aqui Then
                    Meta(.X, .Y) = True
                    D = Abs(.X - UserList(UserIndex).Pos.X) + Abs(.Y - UserList(UserIndex).Pos.Y)
                    If D < Mejor Then
                        Mejor = D: X = .X: Y = .Y
                        QuestDestino = True
                    End If
                ElseIf .Map > 0 And .Map <= UBound(Destino) Then
                    Destino(.Map) = True
                End If
            End With
        End If
    Next i
    If QuestDestino Then
        Call SeguirCamino(UserIndex, Meta, X, Y)
        Exit Function
    End If

    ' no hay ninguna aqui: a la salida mas cercana del camino
    On Error Resume Next
    i = UBound(SalidasLeidas)
    If Err.number <> 0 Then
        ReDim Salidas(1 To UBound(MapData, 1))
        ReDim SalidasLeidas(1 To UBound(MapData, 1))
    End If
    On Error GoTo 0

    Paso = PrimerPaso(Aqui, Destino)
    If Paso = 0 Then Exit Function
    For cy = 1 To 100
        For cx = 1 To 100
            If MapData(Aqui, cx, cy).TileExit.Map = Paso Then
                Meta(cx, cy) = True
                D = Abs(cx - UserList(UserIndex).Pos.X) + Abs(cy - UserList(UserIndex).Pos.Y)
                If D < Mejor Then
                    Mejor = D: X = cx: Y = cy
                    QuestDestino = True
                End If
            End If
        Next cx
    Next cy
    If QuestDestino Then Call SeguirCamino(UserIndex, Meta, X, Y)
End Function

' Por donde se puede andar; las salidas a otro mapa no, que te sacarian del camino
Private Function Pisable(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal Navega As Boolean) As Boolean
    If X < 1 Or X > 100 Or Y < 1 Or Y > 100 Then Exit Function
    If MapData(Map, X, Y).Blocked = 1 Then Exit Function
    If MapData(Map, X, Y).TileExit.Map > 0 Then Exit Function
    Pisable = (HayAgua(Map, X, Y) = Navega)
End Function

' Se puede ir en linea recta del jugador a la casilla sin chocar
Private Function ALaVista(ByVal Map As Integer, ByVal X0 As Integer, ByVal Y0 As Integer, ByVal X1 As Integer, ByVal Y1 As Integer, ByVal Navega As Boolean) As Boolean
    Dim i As Integer, n As Integer

    n = 2 * (Abs(X1 - X0) + Abs(Y1 - Y0))
    For i = 1 To n - 1
        If Not Pisable(Map, Int(X0 + (X1 - X0) * i / n + 0.5), Int(Y0 + (Y1 - Y0) * i / n + 0.5), Navega) Then Exit Function
    Next i
    ALaVista = True
End Function

' Cambia X,Y (el destino) por el punto del camino a pie al que se puede ir en recto,
' para que las flechas no atraviesen paredes. Si no se llega (mostrador, puerta
' cerrada), el camino va hasta la casilla mas cercana al destino
Private Sub SeguirCamino(ByVal UserIndex As Integer, Meta() As Boolean, ByRef X As Integer, ByRef Y As Integer)
    Dim Antes(1 To 10000) As Integer, Cola(1 To 10000) As Integer, Ruta(1 To 10000) As Integer
    Dim Ini As Integer, Fin As Integer, C As Integer, V As Integer, Ultima As Integer
    Dim n As Integer, i As Integer, k As Integer
    Dim cx As Integer, cy As Integer, vx As Integer, vy As Integer
    Dim Map As Integer, X0 As Integer, Y0 As Integer
    Dim Cerca As Long, D As Long
    Dim Navega As Boolean, Llega As Boolean

    Map = UserList(UserIndex).Pos.Map
    X0 = UserList(UserIndex).Pos.X
    Y0 = UserList(UserIndex).Pos.Y
    Navega = (UserList(UserIndex).Flags.Navegando = 1)

    ' una casilla es el numero (y - 1) * 100 + x
    Cola(1) = (Y0 - 1) * 100 + X0: Ini = 1: Fin = 1
    Antes(Cola(1)) = -1
    Ultima = Cola(1)
    Cerca = Abs(X - X0) + Abs(Y - Y0)

    Do While Ini <= Fin And Not Llega
        C = Cola(Ini): Ini = Ini + 1
        cx = (C - 1) Mod 100 + 1: cy = (C - 1) \ 100 + 1
        For k = 0 To 3
            vx = cx + Choose(k + 1, -1, 1, 0, 0)
            vy = cy + Choose(k + 1, 0, 0, -1, 1)
            If vx >= 1 And vx <= 100 And vy >= 1 And vy <= 100 Then
                V = (vy - 1) * 100 + vx
                If Antes(V) = 0 Then
                    If Meta(vx, vy) Then
                        Antes(V) = C: Ultima = V: X = vx: Y = vy
                        Llega = True
                        Exit For
                    ElseIf Pisable(Map, vx, vy, Navega) Then
                        Antes(V) = C
                        Fin = Fin + 1: Cola(Fin) = V
                        D = Abs(X - vx) + Abs(Y - vy)
                        If D < Cerca Then Cerca = D: Ultima = V
                    End If
                End If
            End If
        Next k
    Loop

    ' el camino, del destino hacia el jugador (sin contar su casilla)
    C = Ultima
    Do While Antes(C) > 0
        n = n + 1: Ruta(n) = C
        C = Antes(C)
    Loop
    If n = 0 Then Exit Sub

    ' el punto mas lejano que se ve; Ruta(1) es el final
    For i = 1 To n
        If ALaVista(Map, X0, Y0, (Ruta(i) - 1) Mod 100 + 1, (Ruta(i) - 1) \ 100 + 1, Navega) Then Exit For
    Next i
    ' a menos de tres casillas el cliente no dibuja flechas: en las esquinas, un poco mas alla
    If n - i + 1 < 4 Then i = n - 3
    If i < 1 Then i = 1
    If i > n Then i = n

    vx = (Ruta(i) - 1) Mod 100 + 1: vy = (Ruta(i) - 1) \ 100 + 1
    ' se ve el final y queda junto al destino: se apunta al destino mismo
    If i = 1 And Abs(X - vx) + Abs(Y - vy) <= 3 Then Exit Sub
    X = vx: Y = vy
End Sub

Public Sub QuestEnviarDestino(ByVal UserIndex As Integer, ByVal Id As Integer)
    Dim X As Integer, Y As Integer
    If Not QuestDestino(UserIndex, Id, X, Y) Then X = 0: Y = 0
    Call SendData(ToIndex, UserIndex, 0, "MISF" & X & "^" & Y)
End Sub

' ---------------- las marcas ----------------

' 2 = hay una mision que entregarle, 1 = tiene una nueva, 0 = nada
Private Function Marca(ByVal UserIndex As Integer, ByVal NpcNum As Integer) As Integer
    Dim i As Integer, E As Integer
    For i = 1 To NumQuests
        E = EstadoEnNpc(UserIndex, i, NpcNum)
        If E = 2 Then
            Marca = 2
            Exit Function
        End If
        If E = 0 Then Marca = 1
    Next i
End Function

' Los NPC que el jugador tiene a la vista
Public Sub QuestEnviarMarcas(ByVal UserIndex As Integer)
    Dim i As Integer, M As Integer
    Dim S As String

    For i = 1 To LastNPC
        If Npclist(i).Flags.NPCActive Then
            If Npclist(i).Pos.Map = UserList(UserIndex).Pos.Map Then
                If Abs(Npclist(i).Pos.X - UserList(UserIndex).Pos.X) <= 12 And Abs(Npclist(i).Pos.Y - UserList(UserIndex).Pos.Y) <= 10 Then
                    M = Marca(UserIndex, Npclist(i).Numero)
                    If M > 0 Then S = S & Npclist(i).Char.CharIndex & "^" & M & "^"
                End If
            End If
        End If
    Next i
    Call SendData(ToIndex, UserIndex, 0, "MISM" & S)
End Sub
