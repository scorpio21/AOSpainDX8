Attribute VB_Name = "modFronteraEnvio"
Option Explicit

' Mundo continuo, fase B: avisa a los jugadores de los mapas vecinos.
' Solo se ve: nada de esto permite atacar ni hacer clic al otro lado.

' El jugador esta dentro y en otro mapa (a los del mismo mapa ya se les avisa)
Private Function Mirando(ByVal i As Integer, ByVal MapaOrigen As Integer) As Boolean
    If UserList(i).ConnID > -1 Then
        If UserList(i).Flags.UserLogged Then Mirando = (UserList(i).Pos.Map <> MapaOrigen)
    End If
End Function

' Copia del texto: SendData le anade el fin de linea a lo que recibe
Private Sub Enviar(ByVal i As Integer, ByVal Msg As String)
    Call SendData(ToIndex, i, 0, Msg)
End Sub

Private Function MensajePersonaje(ByVal EsNPC As Boolean, ByVal Idx As Integer, ByVal X As Integer, ByVal Y As Integer) As String
    If EsNPC Then
        MensajePersonaje = MensajeCCNPC(Idx, X, Y)
    Else
        MensajePersonaje = MensajeCCUsuario(Idx, X, Y)
    End If
End Function

Private Sub EnviarPersonaje(ByVal Visor As Integer, ByVal EsNPC As Boolean, ByVal Idx As Integer, ByVal X As Integer, ByVal Y As Integer)
    Enviar Visor, MensajePersonaje(EsNPC, Idx, X, Y)
    If Not EsNPC Then
        If UserList(Idx).Flags.Invisible = 1 Then Enviar Visor, "NOVER" & UserList(Idx).Char.CharIndex & ",1"
    End If
End Sub

' Aviso sin coordenadas sobre algo que esta en (Map, X, Y): solo a quien lo ve
Public Sub AvisarFrontera(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal Msg As String)
    Dim i As Integer, vX As Integer, vY As Integer

    For i = 1 To LastUser
        If Mirando(i, Map) Then
            If Ve(UserList(i).Pos.Map, Map, X, Y, vX, vY) Then Enviar i, Msg
        End If
    Next i
End Sub

Public Sub AparecePersonaje(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal EsNPC As Boolean, ByVal Idx As Integer)
    Dim i As Integer, vX As Integer, vY As Integer

    For i = 1 To LastUser
        If Mirando(i, Map) Then
            If Ve(UserList(i).Pos.Map, Map, X, Y, vX, vY) Then EnviarPersonaje i, EsNPC, Idx, vX, vY
        End If
    Next i
End Sub

' Un jugador o NPC da un paso: entra en la franja (CC), se mueve dentro (MP) o sale (BP)
Public Sub MuevePersonaje(ByVal Map As Integer, ByVal X0 As Integer, ByVal Y0 As Integer, _
                          ByVal X1 As Integer, ByVal Y1 As Integer, ByVal EsNPC As Boolean, ByVal Idx As Integer)
    Dim i As Integer, aX As Integer, aY As Integer, bX As Integer, bY As Integer
    Dim Antes As Boolean, Despues As Boolean
    Dim CharIndex As Integer

    If EsNPC Then
        CharIndex = Npclist(Idx).Char.CharIndex
    Else
        CharIndex = UserList(Idx).Char.CharIndex
    End If

    For i = 1 To LastUser
        If Mirando(i, Map) Then
            Antes = Ve(UserList(i).Pos.Map, Map, X0, Y0, aX, aY)
            Despues = Ve(UserList(i).Pos.Map, Map, X1, Y1, bX, bY)
            If Antes And Despues Then
                Enviar i, "MP" & CharIndex & "," & bX & "," & bY & IIf(EsNPC, "", ",1")
            ElseIf Despues Then
                EnviarPersonaje i, EsNPC, Idx, bX, bY
            ElseIf Antes Then
                Enviar i, "BP" & CharIndex
            End If
        End If
    Next i
End Sub

' Paso de un NPC, antes de cambiar su posicion. En su propio mapa no se le ve
' mientras esta en un margen cubierto.
Public Sub MueveNPC(ByVal NpcIndex As Integer, ByVal X1 As Integer, ByVal Y1 As Integer)
    Dim Map As Integer, X0 As Integer, Y0 As Integer, CharIndex As Integer
    Dim Antes As Boolean, Despues As Boolean

    Map = Npclist(NpcIndex).Pos.Map
    X0 = Npclist(NpcIndex).Pos.X
    Y0 = Npclist(NpcIndex).Pos.Y
    CharIndex = Npclist(NpcIndex).Char.CharIndex
    Antes = Not EnMargenCubierto(Map, X0, Y0)
    Despues = Not EnMargenCubierto(Map, X1, Y1)

    If Antes And Despues Then
        Call SendData(ToMap, 0, Map, "MP" & CharIndex & "," & X1 & "," & Y1)
    ElseIf Despues Then
        Call SendData(ToMap, 0, Map, MensajeCCNPC(NpcIndex, X1, Y1))
    ElseIf Antes Then
        Call SendData(ToMap, 0, Map, "BP" & CharIndex)
    End If

    MuevePersonaje Map, X0, Y0, X1, Y1, True, NpcIndex
End Sub

Public Sub ApareceObjeto(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal Grh As Long)
    Dim i As Integer, vX As Integer, vY As Integer

    For i = 1 To LastUser
        If Mirando(i, Map) Then
            If Ve(UserList(i).Pos.Map, Map, X, Y, vX, vY) Then Enviar i, "HO" & Grh & "," & vX & "," & vY
        End If
    Next i
End Sub

Public Sub QuitaObjeto(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer)
    Dim i As Integer, vX As Integer, vY As Integer

    For i = 1 To LastUser
        If Mirando(i, Map) Then
            If Ve(UserList(i).Pos.Map, Map, X, Y, vX, vY) Then Enviar i, "BO" & vX & "," & vY
        End If
    Next i
End Sub

Private Function PosDePersonaje(ByVal CharIndex As Integer, P As WorldPos) As Boolean
    Dim n As Integer

    If CharIndex <= 0 Or CharIndex > UBound(CharList) Then Exit Function
    n = CharList(CharIndex)
    If n <= 0 Then Exit Function

    If n <= MaxUsers Then
        If UserList(n).Char.CharIndex = CharIndex Then
            P = UserList(n).Pos
            PosDePersonaje = True
            Exit Function
        End If
    End If
    If n <= UBound(Npclist) Then
        If Npclist(n).Char.CharIndex = CharIndex Then
            P = Npclist(n).Pos
            PosDePersonaje = True
        End If
    End If
End Function

' Desde SendData: efectos, invisibilidad y texto sobre la cabeza tambien se ven al otro lado
Public Sub ReenviarSiSeVe(ByVal sndRoute As Byte, ByVal sndIndex As Integer, ByVal sndData As String)
    Dim CharIndex As Integer
    Dim P As WorldPos

    If sndRoute <> ToMap And sndRoute <> ToMapButIndex And sndRoute <> ToPCArea And sndRoute <> ToNPCArea Then Exit Sub

    Select Case Left$(sndData, 2)
        Case "CF"   ' CFX
            CharIndex = Val(Mid$(sndData, 4))
        Case "NO"   ' NOVER
            CharIndex = Val(Mid$(sndData, 6))
        Case "QD"   ' QDL, borrar el texto
            CharIndex = Val(Mid$(sndData, 4))
        Case "||"   ' solo lo que dice un jugador sobre su cabeza
            If sndRoute <> ToPCArea Or InStr(sndData, Chr$(176)) = 0 Then Exit Sub
            CharIndex = Val(Mid$(sndData, InStrRev(sndData, Chr$(176)) + 1))
            If CharIndex <> UserList(sndIndex).Char.CharIndex Then Exit Sub
        Case Else
            Exit Sub
    End Select

    If PosDePersonaje(CharIndex, P) Then AvisarFrontera P.Map, P.X, P.Y, sndData
End Sub

' Al entrar en un mapa: lo que hay en las franjas vecinas
Public Sub EnviarFranjas(ByVal UserIndex As Integer)
    Dim X As Integer, Y As Integer, Map As Integer
    Dim M As Integer, oX As Integer, oY As Integer
    Dim ObjIndex As Integer

    Map = UserList(UserIndex).Pos.Map
    For Y = YMinMapSize To YMaxMapSize
        For X = XMinMapSize To XMaxMapSize
            If Origen(Map, X, Y, M, oX, oY) Then
                With MapData(M, oX, oY)
                    If .UserIndex > 0 And .UserIndex <> UserIndex Then EnviarPersonaje UserIndex, False, .UserIndex, X, Y
                    If .NpcIndex > 0 Then EnviarPersonaje UserIndex, True, .NpcIndex, X, Y
                    ObjIndex = .OBJInfo.ObjIndex
                    If ObjIndex > 964 Then ObjIndex = ObjIndex - 1
                    If .OBJInfo.ObjIndex > 0 Then Enviar UserIndex, "HO" & ObjData(ObjIndex).GrhIndex & "," & X & "," & Y
                End With
            End If
        Next X
    Next Y
End Sub
