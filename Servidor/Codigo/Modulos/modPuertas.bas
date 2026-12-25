Attribute VB_Name = "modPuertas"
' Puertas: un clic las abre o las cierra, se abren solas al ponerse al lado y se cierran cuando no queda
' nadie junto a ellas. Una puerta ocupa la casilla del objeto y la de su izquierda. Las de llave, no.
Option Explicit

Private Const MAX_ABIERTAS As Integer = 200
Private Const SEGUNDOS_ABIERTA As Integer = 3      ' como poco, para que no se cierre en la cara

Private Type tAbierta
    Map As Integer
    X As Integer
    Y As Integer
    Desde As Double
End Type

Private Abiertas(1 To MAX_ABIERTAS) As tAbierta

Private Function Ahora() As Double
    Ahora = CDbl(Now) * 86400#
End Function

Private Function EsPuerta(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    Dim Obj As Integer
    If X < 2 Or X > XMaxMapSize Or Y < 1 Or Y > YMaxMapSize Then Exit Function
    Obj = MapData(Map, X, Y).OBJInfo.ObjIndex
    If Obj > 0 Then EsPuerta = (ObjData(Obj).ObjType = OBJTYPE_PUERTAS)
End Function

Private Sub Cambiar(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal Obj As Integer, ByVal Cerrada As Byte)
    MapData(Map, X, Y).OBJInfo.ObjIndex = Obj
    Call MakeObj(ToMap, 0, Map, MapData(Map, X, Y).OBJInfo, Map, X, Y)
    MapData(Map, X, Y).Blocked = Cerrada
    MapData(Map, X - 1, Y).Blocked = Cerrada
    Call Bloquear(ToMap, 0, Map, Map, X, Y, Cerrada)
    Call Bloquear(ToMap, 0, Map, Map, X - 1, Y, Cerrada)
End Sub

Private Sub Sonar(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer)
    Dim i As Integer
    For i = 1 To LastUser
        With UserList(i)
            If .Flags.UserLogged And .Pos.Map = Map And Abs(.Pos.X - X) <= 10 And Abs(.Pos.Y - Y) <= 8 Then
                Call SendData(ToIndex, i, 0, "TW" & SND_PUERTA)
            End If
        End With
    Next i
End Sub

Private Sub Abrir(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer)
    Dim i As Integer

    Call Cambiar(Map, X, Y, ObjData(MapData(Map, X, Y).OBJInfo.ObjIndex).IndexAbierta, 0)
    Call Sonar(Map, X, Y)
    For i = 1 To MAX_ABIERTAS
        If Abiertas(i).Map = 0 Then
            Abiertas(i).Map = Map: Abiertas(i).X = X: Abiertas(i).Y = Y: Abiertas(i).Desde = Ahora()
            Exit Sub
        End If
    Next i
End Sub

Private Sub Cerrar(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer)
    Dim i As Integer

    Call Cambiar(Map, X, Y, ObjData(MapData(Map, X, Y).OBJInfo.ObjIndex).IndexCerrada, 1)
    Call Sonar(Map, X, Y)
    For i = 1 To MAX_ABIERTAS
        If Abiertas(i).Map = Map And Abiertas(i).X = X And Abiertas(i).Y = Y Then Abiertas(i).Map = 0
    Next i
End Sub

' Al dar un paso: se abren las puertas sin llave que quedan al lado
Public Sub PuertasAlMoverse(ByVal UserIndex As Integer)
    Dim X As Integer, Y As Integer, Obj As Integer

    With UserList(UserIndex)
        If .Flags.Muerto = 1 Then Exit Sub
        For Y = .Pos.Y - 1 To .Pos.Y + 1
            For X = .Pos.X - 1 To .Pos.X + 2
                If EsPuerta(.Pos.Map, X, Y) Then
                    Obj = MapData(.Pos.Map, X, Y).OBJInfo.ObjIndex
                    If ObjData(Obj).Cerrada = 1 And ObjData(Obj).Llave = 0 Then Call Abrir(.Pos.Map, X, Y)
                End If
            Next X
        Next Y
    End With
End Sub

' Clic sobre una puerta (o sobre su dibujo, que ocupa mas casillas). Dice si habia una puerta
Public Function PuertaClic(ByVal UserIndex As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    Dim i As Integer, PX As Integer, PY As Integer, Map As Integer, Obj As Integer

    Map = UserList(UserIndex).Pos.Map
    For i = 0 To 3
        PX = X + IIf(i = 1 Or i = 2, 1, 0)
        PY = Y + IIf(i >= 2, 1, 0)
        If EsPuerta(Map, PX, PY) Then Exit For
    Next i
    If i > 3 Then Exit Function
    PuertaClic = True

    With UserList(UserIndex)
        If Distance(.Pos.X, .Pos.Y, PX, PY) > 2 Then
            Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
            Exit Function
        End If
        Obj = MapData(Map, PX, PY).OBJInfo.ObjIndex
        If ObjData(Obj).Llave > 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||La puerta esta cerrada con llave." & FONTTYPE_INFO)
        ElseIf ObjData(Obj).Cerrada = 1 Then
            Call Abrir(Map, PX, PY)
        ElseIf MapData(Map, PX, PY).UserIndex = 0 And MapData(Map, PX - 1, PY).UserIndex = 0 Then
            Call Cerrar(Map, PX, PY)
        End If
        .Flags.TargetObj = MapData(Map, PX, PY).OBJInfo.ObjIndex     ' para usar la llave
    End With
End Function

' Cada segundo: se cierran las que ya no tienen a nadie al lado ni dentro
Public Sub PuertasPasar()
    Dim i As Integer, j As Integer, Obj As Integer, Alguien As Boolean

    For i = 1 To MAX_ABIERTAS
        With Abiertas(i)
            If .Map > 0 Then
                Obj = MapData(.Map, .X, .Y).OBJInfo.ObjIndex
                If Not EsPuerta(.Map, .X, .Y) Then
                    .Map = 0
                ElseIf ObjData(Obj).Cerrada = 1 Then       ' ya la cerraron, o le echaron la llave
                    .Map = 0
                ElseIf Ahora() - .Desde >= SEGUNDOS_ABIERTA Then
                    Alguien = MapData(.Map, .X, .Y).NpcIndex > 0 Or MapData(.Map, .X - 1, .Y).NpcIndex > 0
                    For j = 1 To LastUser
                        If UserList(j).Flags.UserLogged And UserList(j).Pos.Map = .Map Then
                            If Abs(UserList(j).Pos.Y - .Y) <= 1 And UserList(j).Pos.X >= .X - 2 And UserList(j).Pos.X <= .X + 1 Then Alguien = True
                        End If
                    Next j
                    If Not Alguien Then Call Cerrar(.Map, .X, .Y)
                End If
            End If
        End With
    Next i
End Sub

Public Sub PuertasOlvidar()
    Dim i As Integer
    For i = 1 To MAX_ABIERTAS
        Abiertas(i).Map = 0
    Next i
End Sub

' para las pruebas: como si hubieran pasado esos segundos
Public Sub PuertasAdelantar(ByVal Segundos As Integer)
    Dim i As Integer
    For i = 1 To MAX_ABIERTAS
        Abiertas(i).Desde = Abiertas(i).Desde - Segundos
    Next i
End Sub
