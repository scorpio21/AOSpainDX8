Attribute VB_Name = "modVales"
Option Explicit

' Vales de viaje: al usar uno sale una flecha hasta su mazmorra y se gasta al entrar.
' Las rutas estan calculadas en Dat\Vales.dat (Herramientas\generar_vales.py): para cada
' vale, a pie (0) y navegando (1), los pasos que faltan desde cada salida de cada mapa.
' La flecha va por los caminos. Al cliente: VALF x1^y1^x2^y2... (los puntos del recorrido
' desde el jugador; VALF0^0 quita la flecha).

Private Type tSalida
    X As Byte
    Y As Byte
    Pasos As Integer
End Type

Private Const MAX_MAPAS_VALE As Integer = 10
Private Const COSTE_CAMINO As Long = 2
Private Const COSTE_CAMPO As Long = 5   ' tambien lo que vale cada paso de los mapas siguientes
Private Const PUNTO_CADA As Integer = 3
Private Const MAX_PUNTOS As Integer = 8

Private Camino() As Byte                ' 1 si el grafico es un camino
Private NumGrh As Integer

Private NumVales As Integer
Private ValeObj() As Integer            ' objeto de cada vale
Private ValeMapas() As Integer          ' (vale, i): mapas de su mazmorra
Private Salidas() As tSalida
Private Desde() As Long                 ' (vale, modo, mapa): primera salida
Private Cuantas() As Integer

Private Activo() As Byte                ' por usuario: vale que esta siguiendo
Private Dueno() As String               ' para no heredar el vale de quien uso antes el hueco

Public Sub CargarVales(ByVal Archivo As String)
    Dim F As Integer, v As Integer, i As Integer, n As Integer
    Dim Total As Long, R As Long
    Dim Vale As Byte, Modo As Byte, Map As Integer, S As tSalida

    ReDim Activo(1 To UBound(UserList))
    ReDim Dueno(1 To UBound(UserList))
    NumVales = 0
    If Dir$(Archivo) = "" Then Exit Sub

    F = FreeFile
    Open Archivo For Binary Access Read As #F
    Get #F, , NumVales
    ReDim ValeObj(1 To NumVales)
    ReDim ValeMapas(1 To NumVales, 1 To MAX_MAPAS_VALE)
    For v = 1 To NumVales
        Get #F, , ValeObj(v)
        Get #F, , n
        For i = 1 To n
            Get #F, , ValeMapas(v, i)
        Next i
    Next v

    Get #F, , Total
    ReDim Salidas(1 To Total)
    ReDim Desde(1 To NumVales, 0 To 1, 1 To NumMaps)
    ReDim Cuantas(1 To NumVales, 0 To 1, 1 To NumMaps)
    For R = 1 To Total
        Get #F, , Vale
        Get #F, , Modo
        Get #F, , Map
        Get #F, , S
        Salidas(R) = S
        If Cuantas(Vale, Modo, Map) = 0 Then Desde(Vale, Modo, Map) = R
        Cuantas(Vale, Modo, Map) = Cuantas(Vale, Modo, Map) + 1
    Next R
    Get #F, , NumGrh
    ReDim Camino(1 To NumGrh)
    Get #F, , Camino
    Close #F
End Sub

Private Function EnDestino(ByVal Vale As Integer, ByVal Map As Integer) As Boolean
    Dim i As Integer
    For i = 1 To MAX_MAPAS_VALE
        If ValeMapas(Vale, i) = Map Then EnDestino = True
    Next i
End Function

Private Function SlotDe(ByVal UserIndex As Integer, ByVal Obj As Integer) As Integer
    Dim i As Integer
    For i = 1 To MAX_INVENTORY_SLOTS
        If UserList(UserIndex).Invent.Object(i).ObjIndex = Obj Then SlotDe = i: Exit Function
    Next i
End Function

Private Function Sigue(ByVal UserIndex As Integer) As Integer
    If NumVales = 0 Then Exit Function
    If Dueno(UserIndex) = UserList(UserIndex).Name Then Sigue = Activo(UserIndex)
End Function

Private Sub Quitar(ByVal UserIndex As Integer)
    Activo(UserIndex) = 0
    Call SendData(ToIndex, UserIndex, 0, "VALF0^0")
End Sub

Public Sub UsarVale(ByVal UserIndex As Integer, ByVal Obj As Integer)
    Dim Vale As Integer, i As Integer, Modo As Integer, Puntos As String

    For i = 1 To NumVales
        If ValeObj(i) = Obj Then Vale = i
    Next i
    If Vale = 0 Then Exit Sub

    If EnDestino(Vale, UserList(UserIndex).Pos.Map) Then
        Call SendData(ToIndex, UserIndex, 0, "||Ya estas en ese lugar." & FONTTYPE_INFO)
        Exit Sub
    End If

    Modo = IIf(UserList(UserIndex).Flags.Navegando = 1, 1, 0)
    If Not Apuntar(UserIndex, Vale, Modo, Puntos) Then
        If Modo = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Desde aqui no se puede llegar." & FONTTYPE_INFO)
            Exit Sub
        End If
        If Not Apuntar(UserIndex, Vale, 1, Puntos) Then
            Call SendData(ToIndex, UserIndex, 0, "||Desde aqui no se puede llegar." & FONTTYPE_INFO)
            Exit Sub
        End If
        Call SendData(ToIndex, UserIndex, 0, "||Necesitas navegar para llegar. La flecha aparecera cuando embarques." & FONTTYPE_INFO)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Sigue la flecha. El vale se gastara al llegar." & FONTTYPE_INFO)
    End If

    Activo(UserIndex) = Vale
    Dueno(UserIndex) = UserList(UserIndex).Name
    Call ValeActualizar(UserIndex)
End Sub

' Tras cada paso o cambio de mapa: gasta el vale al llegar o mueve la flecha
Public Sub ValeActualizar(ByVal UserIndex As Integer)
    Dim Vale As Integer, Slot As Integer

    Vale = Sigue(UserIndex)
    If Vale = 0 Then Exit Sub

    Slot = SlotDe(UserIndex, ValeObj(Vale))
    If Slot = 0 Then Call Quitar(UserIndex): Exit Sub     ' lo ha tirado o vendido

    If EnDestino(Vale, UserList(UserIndex).Pos.Map) Then
        Call QuitarUserInvItem(UserIndex, Slot, 1)
        Call UpdateUserInv(False, UserIndex, Slot)
        Call SendData(ToIndex, UserIndex, 0, "||Has llegado a tu destino. El vale se ha gastado." & FONTTYPE_INFO)
        Call Quitar(UserIndex)
        Exit Sub
    End If

    Dim Puntos As String
    Call Apuntar(UserIndex, Vale, IIf(UserList(UserIndex).Flags.Navegando = 1, 1, 0), Puntos)
    If Puntos = "" Then Puntos = "0^0"
    Call SendData(ToIndex, UserIndex, 0, "VALF" & Puntos)
End Sub

Private Function EsCamino(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    Dim Grh As Integer
    Grh = MapData(Map, X, Y).Graphic(2)
    If Grh = 0 Then Grh = MapData(Map, X, Y).Graphic(1)
    If Grh >= 1 And Grh <= NumGrh Then EsCamino = (Camino(Grh) = 1)
End Function

' Recorrido hasta la mejor salida de este mapa, prefiriendo los caminos.
' Deja en Puntos varios puntos de ese recorrido, empezando por el mas cercano.
Private Function Apuntar(ByVal UserIndex As Integer, ByVal Vale As Integer, ByVal Modo As Integer, ByRef Puntos As String) As Boolean
    Dim Dist(1 To 10000) As Long
    Dim Antes(1 To 10000) As Integer
    Dim Ruta(1 To 10000) As Integer
    Dim Cola(0 To 5, 1 To 10000) As Integer     ' una cola por distancia (modulo 6)
    Dim Hay(0 To 5) As Integer
    Dim Pendientes As Long, D As Long, Nueva As Long
    Dim b As Integer, C As Integer, V As Integer, k As Integer, n As Integer
    Dim cx As Integer, cy As Integer, vx As Integer, vy As Integer
    Dim Map As Integer, Inicio As Integer, Ultima As Integer, i As Long
    Dim Total As Long, Mejor As Long

    Puntos = ""
    Map = UserList(UserIndex).Pos.Map
    If Cuantas(Vale, Modo, Map) = 0 Then Exit Function

    ' coste desde el jugador a cada casilla (Dist guarda coste + 1)
    Inicio = (UserList(UserIndex).Pos.Y - 1) * 100 + UserList(UserIndex).Pos.X
    Dist(Inicio) = 1
    Cola(1, 1) = Inicio: Hay(1) = 1: Pendientes = 1
    D = 1
    Do While Pendientes > 0
        b = D Mod 6
        Do While Hay(b) > 0
            C = Cola(b, Hay(b)): Hay(b) = Hay(b) - 1: Pendientes = Pendientes - 1
            cx = (C - 1) Mod 100 + 1: cy = (C - 1) \ 100 + 1
            ' en una salida el camino se acaba: pisarla lleva a otro mapa
            If Dist(C) = D And (C = Inicio Or MapData(Map, cx, cy).TileExit.Map = 0) Then
                For k = 0 To 3
                    vx = cx + Choose(k + 1, -1, 1, 0, 0)
                    vy = cy + Choose(k + 1, 0, 0, -1, 1)
                    If vx >= 1 And vx <= 100 And vy >= 1 And vy <= 100 Then
                        If MapData(Map, vx, vy).Blocked = 0 Then
                            If Modo = 1 Or Not HayAgua(Map, vx, vy) Then
                                If EsCamino(Map, vx, vy) Or HayAgua(Map, vx, vy) Then
                                    Nueva = D + COSTE_CAMINO
                                Else
                                    Nueva = D + COSTE_CAMPO
                                End If
                                V = (vy - 1) * 100 + vx
                                If Dist(V) = 0 Or Nueva < Dist(V) Then
                                    Dist(V) = Nueva: Antes(V) = C
                                    n = Nueva Mod 6
                                    Hay(n) = Hay(n) + 1: Cola(n, Hay(n)) = V
                                    Pendientes = Pendientes + 1
                                End If
                            End If
                        End If
                    End If
                Next k
            End If
        Loop
        D = D + 1
    Loop

    Mejor = 2000000000
    For i = Desde(Vale, Modo, Map) To Desde(Vale, Modo, Map) + Cuantas(Vale, Modo, Map) - 1
        With Salidas(i)
            V = (CInt(.Y) - 1) * 100 + .X
            If Dist(V) > 0 Then
                Total = Dist(V) + COSTE_CAMPO * .Pasos
                If Total < Mejor Then Mejor = Total: Ultima = V
            End If
        End With
    Next i
    If Ultima = 0 Then Exit Function

    ' el recorrido, de la salida al jugador (sin contar su casilla)
    n = 0
    C = Ultima
    Do While C <> Inicio
        n = n + 1: Ruta(n) = C
        C = Antes(C)
    Loop

    ' Ruta(n) es el primer paso: un punto cada pocos pasos, y la salida si queda cerca
    k = 0
    For i = n - PUNTO_CADA + 1 To 1 Step -PUNTO_CADA
        If k = MAX_PUNTOS Then Exit For
        C = Ruta(i): k = k + 1
        Puntos = Puntos & "^" & ((C - 1) Mod 100 + 1) & "^" & ((C - 1) \ 100 + 1)
    Next i
    If k < MAX_PUNTOS And n > 0 And C <> Ultima Then
        Puntos = Puntos & "^" & ((Ultima - 1) Mod 100 + 1) & "^" & ((Ultima - 1) \ 100 + 1)
    End If
    Puntos = Mid$(Puntos, 2)
    Apuntar = True
End Function
