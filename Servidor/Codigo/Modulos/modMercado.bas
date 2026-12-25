Attribute VB_Name = "modMercado"
Option Explicit

' Mercado de ventas: los jugadores dejan objetos a la venta y el servidor los guarda hasta que
' alguien los compra o caducan. Nunca se escribe el .chr de un desconectado: lo que se le debe
' queda apuntado como pendiente. Al quitar: quitar, grabar el personaje y grabar el mercado.
' Al dar: quitar el pendiente, grabar el mercado y dar. Si se cae en medio se pierde, no se duplica.

Public Const MAX_ANUNCIOS As Integer = 1000
Public Const MAX_ANUNCIOS_JUGADOR As Integer = 10

Public Type tAnuncio
    Id As Long              ' 0 = hueco libre
    Vendedor As String      ' en mayusculas
    Obj As Integer
    Cant As Integer
    Precio As Long          ' comprar ya
    PujaIni As Long
    Puja As Long
    Pujador As String
    Caduca As Double        ' segundos sobre Now
End Type

Public Const MAX_VENTAS As Integer = 20

Public Type tPendiente      ' lo que el mercado debe a alguien
    Nombre As String
    Obj As Integer          ' 0 = oro
    Cant As Long
End Type

Public Type tVenta
    Obj As Integer
    Cant As Integer
    Precio As Long
    Cuando As Double
End Type

Public Anuncios(1 To MAX_ANUNCIOS) As tAnuncio
Public Pendientes() As tPendiente
Public NumPendientes As Long
Public Ventas(1 To MAX_VENTAS) As tVenta    ' la mas reciente primero
Private UltimoId As Long
Private ArchivoMercado As String
Private Sucio As Boolean          ' el ultimo grabado fallo: se reintenta

Private Function Ahora() As Double
    Ahora = CDbl(Now) * 86400#
End Function

Public Sub MercadoCargar(ByVal Archivo As String)
    Dim f As Integer, l As String, p() As String, n As Integer, Vacio As tAnuncio, i As Integer
    Dim SinVenta As tVenta, v As Integer

    ArchivoMercado = Archivo
    UltimoId = 0
    Sucio = False
    For i = 1 To MAX_ANUNCIOS
        Anuncios(i) = Vacio
    Next i
    For i = 1 To MAX_VENTAS
        Ventas(i) = SinVenta
    Next i
    NumPendientes = 0
    ReDim Pendientes(1 To 16) As tPendiente
    ' si se cayo entre borrar el viejo y renombrar, queda el temporal
    If Dir$(Archivo) = "" Then
        If Dir$(Archivo & ".tmp") <> "" Then Name Archivo & ".tmp" As Archivo
    End If
    If Dir$(Archivo) = "" Then Exit Sub

    f = FreeFile
    Open Archivo For Input As #f
    Do While Not EOF(f)
        Line Input #f, l
        p = Split(l, "|")
        If UBound(p) = 1 Then
            If p(0) = "I" Then UltimoId = Val(p(1))
        ElseIf UBound(p) = 3 Then
            If p(0) = "P" And Val(p(3)) > 0 And Val(p(2)) >= 0 And Val(p(2)) <= UBound(ObjData) Then
                Call Apuntar(p(1), Val(p(2)), Val(p(3)))
            Else
                Call Anota("linea de pendiente no valida: " & l)
            End If
        ElseIf UBound(p) = 4 Then
            If p(0) = "V" And v < MAX_VENTAS And Val(p(1)) >= 1 And Val(p(1)) <= UBound(ObjData) Then
                v = v + 1
                Ventas(v).Obj = Val(p(1)): Ventas(v).Cant = Val(p(2))
                Ventas(v).Precio = Val(p(3)): Ventas(v).Cuando = Val(p(4))
            Else
                Call Anota("linea de venta no valida: " & l)
            End If
        ElseIf UBound(p) = 9 Then
            If p(0) = "A" And n < MAX_ANUNCIOS And Val(p(3)) >= 1 And Val(p(3)) <= UBound(ObjData) Then
                n = n + 1
                With Anuncios(n)
                    .Id = Val(p(1)): .Vendedor = p(2): .Obj = Val(p(3)): .Cant = Val(p(4))
                    .Precio = Val(p(5)): .PujaIni = Val(p(6)): .Puja = Val(p(7)): .Pujador = p(8)
                    .Caduca = Val(p(9))
                    If .Id > UltimoId Then UltimoId = .Id
                End With
            Else
                Call Anota("linea de anuncio no valida: " & l)
            End If
        ElseIf Len(l) > 0 Then
            Call Anota("linea no valida: " & l)
        End If
    Loop
    Close #f
End Sub

Private Sub Anota(ByVal Texto As String)
    On Error Resume Next
    Call LogError("Mercado: " & Texto)
End Sub

Public Function MercadoGrabar() As Boolean
    Dim f As Integer, i As Integer

    On Error GoTo Mal
    f = FreeFile
    Open ArchivoMercado & ".tmp" For Output As #f
    Print #f, "I|" & UltimoId
    For i = 1 To MAX_ANUNCIOS
        With Anuncios(i)
            If .Id > 0 Then
                Print #f, "A|" & .Id & "|" & .Vendedor & "|" & .Obj & "|" & .Cant & "|" & .Precio & "|" & _
                    .PujaIni & "|" & .Puja & "|" & .Pujador & "|" & Trim$(Str$(Int(.Caduca)))
            End If
        End With
    Next i
    For i = 1 To NumPendientes
        Print #f, "P|" & Pendientes(i).Nombre & "|" & Pendientes(i).Obj & "|" & Pendientes(i).Cant
    Next i
    For i = 1 To MAX_VENTAS
        With Ventas(i)
            If .Obj > 0 Then Print #f, "V|" & .Obj & "|" & .Cant & "|" & .Precio & "|" & Trim$(Str$(Int(.Cuando)))
        End With
    Next i
    Close #f
    If Dir$(ArchivoMercado) <> "" Then Kill ArchivoMercado
    Name ArchivoMercado & ".tmp" As ArchivoMercado
    Sucio = False
    MercadoGrabar = True
    Exit Function
Mal:
    Sucio = True
    Close #f
    Call Anota("no se puede grabar: " & Err.Description)
End Function

' Entero entre Desde y Hasta (llega como Double para no desbordar)
Private Function Vale(ByVal N As Double, ByVal Desde As Double, ByVal Hasta As Double) As Boolean
    Vale = N >= Desde And N <= Hasta And N = Int(N)
End Function

' Pone a la venta lo del hueco. Devuelve "" si va bien; si no, el aviso para el jugador.
Public Function Publicar(ByVal UserIndex As Integer, ByVal Slot As Double, ByVal Cant As Double, _
        ByVal Precio As Double, ByVal PujaIni As Double, ByVal Horas As Double) As String
    Dim i As Integer, Libre As Integer, Mios As Integer, Tasa As Long, Obj As Integer, Nombre As String

    With UserList(UserIndex)
        Nombre = UCase$(.Name)
        If .Flags.Muerto = 1 Then Publicar = "Estas muerto.": Exit Function
        If Not Vale(Slot, 1, MAX_INVENTORY_SLOTS) Then Publicar = "Elige un objeto de tu mochila.": Exit Function
        Obj = .Invent.Object(Slot).ObjIndex
        If Obj = 0 Then Publicar = "Elige un objeto de tu mochila.": Exit Function
        If ObjData(Obj).Newbie = 1 Then Publicar = "Los objetos de novato no se venden.": Exit Function
        If .Invent.Object(Slot).Equipped = 1 Then Publicar = "Quitate el objeto antes de venderlo.": Exit Function
        If Not Vale(Cant, 1, .Invent.Object(Slot).Amount) Then Publicar = "No tienes esa cantidad.": Exit Function
        If Not Vale(Precio, 1, MAXORO) Then Publicar = "Pon un precio entre 1 y " & MAXORO & ".": Exit Function
        If PujaIni <> 0 Then Publicar = "Las pujas todavia no estan disponibles.": Exit Function
        If Horas <> 24 And Horas <> 48 Then Publicar = "La venta dura 24 o 48 horas.": Exit Function

        For i = 1 To MAX_ANUNCIOS
            If Anuncios(i).Id = 0 Then
                If Libre = 0 Then Libre = i
            ElseIf Anuncios(i).Vendedor = Nombre Then
                Mios = Mios + 1
            End If
        Next i
        If Mios >= MAX_ANUNCIOS_JUGADOR Then Publicar = "Ya tienes " & MAX_ANUNCIOS_JUGADOR & " anuncios.": Exit Function
        If Libre = 0 Then Publicar = "El mercado esta lleno.": Exit Function

        Tasa = Int(Precio / 100)
        If Tasa < 1 Then Tasa = 1
        If .Stats.GLD < Tasa Then Publicar = "Necesitas " & Tasa & " monedas para la tasa.": Exit Function

        .Stats.GLD = .Stats.GLD - Tasa
        Call QuitarUserInvItem(UserIndex, Slot, Cant)
    End With

    UltimoId = UltimoId + 1
    With Anuncios(Libre)
        .Id = UltimoId: .Vendedor = Nombre: .Obj = Obj: .Cant = Cant
        .Precio = Precio: .PujaIni = 0: .Puja = 0: .Pujador = ""
        .Caduca = Int(Ahora() + Horas * 3600#)
    End With
    Call GrabarBienes(UserIndex)
    Call MercadoGrabar
    Call UpdateUserInv(False, UserIndex, Slot)
    Call SendUserStatsBox(UserIndex)
End Function

' El .chr solo se graba al salir, asi que durante la sesion va atrasado. Si el mercado grabara solo lo
' que toca, al caerse el servidor un objeto movido u oro sacado del banco quedaria en dos sitios. Se graba
' junto todo lo que lleva oro u objetos, escribiendo solo lo distinto (SaveUser tarda un cuarto de segundo).
Private Sub Poner(ByVal Ficha As String, ByVal Seccion As String, ByVal Clave As String, ByVal Valor As String)
    If Trim$(GetVar(Ficha, Seccion, Clave)) <> Trim$(Valor) Then Call WriteVar(Ficha, Seccion, Clave, Valor)
End Sub

Private Sub GrabarBienes(ByVal UserIndex As Integer)
    Dim Ficha As String, i As Integer

    Ficha = CharPath & UCase$(UserList(UserIndex).Name) & ".chr"
    With UserList(UserIndex)
        Call Poner(Ficha, "STATS", "GLD", Str$(.Stats.GLD))
        Call Poner(Ficha, "STATS", "BANCO", Str$(.Stats.Banco))
        Call Poner(Ficha, "Inventory", "CantidadItems", CStr(.Invent.NroItems))
        For i = 1 To MAX_INVENTORY_SLOTS
            Call Poner(Ficha, "Inventory", "Obj" & i, .Invent.Object(i).ObjIndex & "-" & .Invent.Object(i).Amount & "-" & .Invent.Object(i).Equipped)
        Next i
        Call Poner(Ficha, "Inventory", "WeaponEqpSlot", Str$(.Invent.WeaponEqpSlot))
        Call Poner(Ficha, "Inventory", "ArmourEqpSlot", Str$(.Invent.ArmourEqpSlot))
        Call Poner(Ficha, "Inventory", "CascoEqpSlot", Str$(.Invent.CascoEqpSlot))
        Call Poner(Ficha, "Inventory", "EscudoEqpSlot", Str$(.Invent.EscudoEqpSlot))
        Call Poner(Ficha, "Inventory", "BarcoSlot", Str$(.Invent.BarcoSlot))
        Call Poner(Ficha, "Inventory", "CaballoSlot", Str$(.Invent.CaballoSlot))
        Call Poner(Ficha, "Inventory", "MunicionSlot", Str$(.Invent.MunicionEqpSlot))
        Call Poner(Ficha, "BancoInventory", "CantidadItems", CStr(.BancoInvent.NroItems))
        For i = 1 To MAX_BANCOINVENTORY_SLOTS
            Call Poner(Ficha, "BancoInventory", "Obj" & i, .BancoInvent.Object(i).ObjIndex & "-" & .BancoInvent.Object(i).Amount)
        Next i
        ' un encargo a medias o una mision entregada sin grabar tambien duplicarian lo que dan
        Call Poner(Ficha, "ENCARGO", "Tipo", Str$(.Encargo.Tipo))
        Call Poner(Ficha, "ENCARGO", "Obj", Str$(.Encargo.Obj))
        Call Poner(Ficha, "ENCARGO", "Origen", Str$(.Encargo.Origen))
        Call Poner(Ficha, "ENCARGO", "Restantes", Str$(.Encargo.Restantes))
        Call Poner(Ficha, "ENCARGO", "Total", Str$(.Encargo.Total))
        Call Poner(Ficha, "ENCARGO", "Logradas", Str$(.Encargo.Logradas))
        Call Poner(Ficha, "ENCARGO", "Proximo", Str$(Int(.Encargo.Proximo)))
    End With
    Call QuestsGuardar(UserIndex, Ficha)
End Sub

Public Function Comprar(ByVal UserIndex As Integer, ByVal Id As Double, ByVal PrecioVisto As Double) As String
    Dim i As Integer, A As tAnuncio, Vacio As tAnuncio, Nombre As String

    Nombre = UCase$(UserList(UserIndex).Name)
    If UserList(UserIndex).Flags.Muerto = 1 Then Comprar = "Estas muerto.": Exit Function
    i = Buscar(Id)
    If i = 0 Then Comprar = "Ese anuncio ya no esta.": Exit Function
    A = Anuncios(i)
    If A.Caduca <= Ahora() Then Comprar = "Ese anuncio ya no esta.": Exit Function
    If A.Vendedor = Nombre Then Comprar = "No puedes comprar tu propio anuncio.": Exit Function
    If PrecioVisto <> A.Precio Then Comprar = "El precio ha cambiado.": Exit Function
    If UserList(UserIndex).Stats.GLD < A.Precio Then Comprar = "No tienes suficiente oro.": Exit Function

    UserList(UserIndex).Stats.GLD = UserList(UserIndex).Stats.GLD - A.Precio
    Call GrabarBienes(UserIndex)

    Anuncios(i) = Vacio
    Call Apuntar(Nombre, A.Obj, A.Cant)
    Call Apuntar(A.Vendedor, 0, A.Precio - Int(A.Precio * 5# / 100#))
    Call AnotarVenta(A.Obj, A.Cant, A.Precio)
    Call MercadoGrabar

    Call Avisar(A.Vendedor, "Has vendido " & A.Cant & " x " & ObjData(A.Obj).Name & ".")
    Call EntregarSiEsta(Nombre)
    Call EntregarSiEsta(A.Vendedor)
    Call SendUserStatsBox(UserIndex)
End Function

Public Function Retirar(ByVal UserIndex As Integer, ByVal Id As Double) As String
    Dim i As Integer, A As tAnuncio, Vacio As tAnuncio

    i = Buscar(Id)
    If i = 0 Then Retirar = "Ese anuncio ya no esta.": Exit Function
    A = Anuncios(i)
    If A.Vendedor <> UCase$(UserList(UserIndex).Name) Then Retirar = "Ese anuncio no es tuyo.": Exit Function

    Anuncios(i) = Vacio
    Call Apuntar(A.Vendedor, A.Obj, A.Cant)
    Call MercadoGrabar
    Call EntregarSiEsta(A.Vendedor)
End Function

' Una vez por segundo: lo caducado vuelve a su dueno
Public Sub MercadoPasar()
    Dim i As Integer, t As Double, A As tAnuncio, Vacio As tAnuncio
    Dim Duenos As New Collection, v As Variant

    If Sucio Then
        If MercadoGrabar() Then     ' el disco vuelve: se entrega lo que esperaba
            For i = 1 To LastUser
                If UserList(i).Flags.UserLogged Then Call MercadoEntregar(i)
            Next i
        End If
    End If

    t = Ahora()
    For i = 1 To MAX_ANUNCIOS
        If Anuncios(i).Id > 0 And Anuncios(i).Caduca <= t Then
            A = Anuncios(i)
            Anuncios(i) = Vacio
            Call Apuntar(A.Vendedor, A.Obj, A.Cant)
            Duenos.Add A.Vendedor
        End If
    Next i
    If Duenos.Count = 0 Then Exit Sub
    Call MercadoGrabar
    For Each v In Duenos
        Call EntregarSiEsta(CStr(v))
    Next v
End Sub

' Da al personaje lo que se le debe. Lo que no quepa en el banco sigue apuntado.
Public Sub MercadoEntregar(ByVal UserIndex As Integer)
    Dim Nombre As String, Suyos() As tPendiente, n As Long, i As Long, j As Long
    Dim Resto As Long, Dado As Boolean

    Nombre = UCase$(UserList(UserIndex).Name)
    If NumPendientes = 0 Then Exit Sub
    ReDim Suyos(1 To NumPendientes) As tPendiente
    For i = 1 To NumPendientes
        If Pendientes(i).Nombre = Nombre Then
            n = n + 1
            Suyos(n) = Pendientes(i)
        Else
            j = j + 1
            Pendientes(j) = Pendientes(i)
        End If
    Next i
    If n = 0 Then Exit Sub
    NumPendientes = j
    If Not MercadoGrabar() Then         ' sin apuntarlo no se entrega
        For i = 1 To n
            Call Apuntar(Suyos(i).Nombre, Suyos(i).Obj, Suyos(i).Cant)
        Next i
        Exit Sub
    End If

    For i = 1 To n
        If Suyos(i).Obj = 0 Then
            Resto = DarOro(UserIndex, Suyos(i).Cant)
        Else
            Resto = DarAlBanco(UserIndex, Suyos(i).Obj, Suyos(i).Cant)
        End If
        If Resto < Suyos(i).Cant Then
            Dado = True
            If Suyos(i).Obj = 0 Then
                Call SendData(ToIndex, UserIndex, 0, "||Mercado: " & (Suyos(i).Cant - Resto) & " monedas de oro en tu cuenta del banco." & FONTTYPE_INFO)
            Else
                Call SendData(ToIndex, UserIndex, 0, "||Mercado: " & (Suyos(i).Cant - Resto) & " x " & ObjData(Suyos(i).Obj).Name & " en tu banco." & FONTTYPE_INFO)
            End If
        End If
        If Resto > 0 Then Call Apuntar(Nombre, Suyos(i).Obj, Resto)
    Next i
    If Dado Then Call GrabarBienes(UserIndex)
    Call MercadoGrabar
End Sub

' El personaje se borra: sus anuncios y lo que se le debia se pierden con el
Public Sub MercadoBorrarPersonaje(ByVal Nombre As String)
    Dim i As Long, j As Long, Vacio As tAnuncio

    Nombre = UCase$(Nombre)
    For i = 1 To MAX_ANUNCIOS
        If Anuncios(i).Id > 0 And Anuncios(i).Vendedor = Nombre Then Anuncios(i) = Vacio
    Next i
    For i = 1 To NumPendientes
        If Pendientes(i).Nombre <> Nombre Then
            j = j + 1
            Pendientes(j) = Pendientes(i)
        End If
    Next i
    NumPendientes = j
    Call MercadoGrabar
End Sub

Private Function Buscar(ByVal Id As Double) As Integer
    Dim i As Integer
    If Not Vale(Id, 1, 2000000000#) Then Exit Function
    For i = 1 To MAX_ANUNCIOS
        If Anuncios(i).Id = Id Then Buscar = i: Exit Function
    Next i
End Function

Private Sub Apuntar(ByVal Nombre As String, ByVal Obj As Integer, ByVal Cant As Long)
    If Cant <= 0 Then Exit Sub
    NumPendientes = NumPendientes + 1
    If NumPendientes > UBound(Pendientes) Then ReDim Preserve Pendientes(1 To NumPendientes * 2) As tPendiente
    Pendientes(NumPendientes).Nombre = Nombre
    Pendientes(NumPendientes).Obj = Obj
    Pendientes(NumPendientes).Cant = Cant
End Sub

Private Sub AnotarVenta(ByVal Obj As Integer, ByVal Cant As Integer, ByVal Precio As Long)
    Dim i As Integer
    For i = MAX_VENTAS To 2 Step -1
        Ventas(i) = Ventas(i - 1)
    Next i
    Ventas(1).Obj = Obj: Ventas(1).Cant = Cant: Ventas(1).Precio = Precio: Ventas(1).Cuando = Int(Ahora())
End Sub

' Indice del personaje si esta jugando, 0 si no
Private Function Conectado(ByVal Nombre As String) As Integer
    Dim i As Integer
    For i = 1 To LastUser
        If UserList(i).Flags.UserLogged Then
            If UCase$(UserList(i).Name) = Nombre Then Conectado = i: Exit Function
        End If
    Next i
End Function

Private Sub EntregarSiEsta(ByVal Nombre As String)
    Dim u As Integer
    u = Conectado(Nombre)
    If u > 0 Then Call MercadoEntregar(u)
End Sub

Private Sub Avisar(ByVal Nombre As String, ByVal Texto As String)
    Dim u As Integer
    u = Conectado(Nombre)
    If u > 0 Then Call SendData(ToIndex, u, 0, "||Mercado: " & Texto & FONTTYPE_INFO)
End Sub

' Devuelven lo que no ha cabido
Private Function DarOro(ByVal UserIndex As Integer, ByVal Cant As Long) As Long
    Dim Hueco As Long

    With UserList(UserIndex).Stats
        Hueco = MAXORO - .Banco
        If Hueco < 0 Then Hueco = 0
        If Hueco > Cant Then Hueco = Cant
        .Banco = .Banco + Hueco
    End With
    DarOro = Cant - Hueco
End Function

Private Function DarAlBanco(ByVal UserIndex As Integer, ByVal Obj As Integer, ByVal Cant As Long) As Long
    Dim i As Integer, Cabe As Long, Pasada As Integer

    With UserList(UserIndex).BancoInvent
        For Pasada = 1 To 2         ' primero los montones que ya hay, luego los huecos
            For i = 1 To MAX_BANCOINVENTORY_SLOTS
                If Cant = 0 Then Exit For
                If .Object(i).ObjIndex = IIf(Pasada = 1, Obj, 0) Then
                    If Pasada = 2 Then
                        .Object(i).ObjIndex = Obj
                        .Object(i).Amount = 0
                        .NroItems = .NroItems + 1
                    End If
                    Cabe = MAX_INVENTORY_OBJS - .Object(i).Amount
                    If Cabe > Cant Then Cabe = Cant
                    If Cabe > 0 Then
                        .Object(i).Amount = .Object(i).Amount + Cabe
                        Cant = Cant - Cabe
                    End If
                End If
            Next i
        Next Pasada
    End With
    DarAlBanco = Cant
End Function

' ---------------- listas para el cliente ----------------
' Ningun mensaje pasa de 2048 bytes: van por paginas

Private Function Limpia(ByVal Texto As String) As String
    Limpia = Trim$(Replace(Replace(Texto, "~", ""), ",", ""))
End Function

Private Function EnCategoria(ByVal Obj As Integer, ByVal Categoria As Integer) As Boolean
    Dim c As Integer
    Select Case ObjData(Obj).ObjType
        Case 2, 32: c = 1
        Case 3: c = 2
        Case 11: c = 3
        Case 14, 23, 29: c = 4
        Case Else: c = 5
    End Select
    If Obj = OBJ_HIERBA Or Obj = OBJ_FLORES Or Obj = OBJ_LANA Then c = 4
    EnCategoria = (Categoria < 1 Or Categoria > 5 Or c = Categoria)
End Function

' Huecos de los anuncios que pasan el filtro, el publicado mas tarde primero
Private Function Filtrar(ByRef Lista() As Integer, ByVal Categoria As Double, ByVal Texto As String, ByVal Obj As Double) As Integer
    Dim i As Integer, j As Integer, n As Integer, Cat As Integer, t As Double

    If Vale(Categoria, 1, 5) Then Cat = Categoria
    Texto = Limpia(Texto)
    t = Ahora()
    ReDim Lista(1 To MAX_ANUNCIOS) As Integer
    For i = 1 To MAX_ANUNCIOS
        With Anuncios(i)
            If .Id > 0 And .Caduca > t Then
                If (Obj = 0 Or .Obj = Obj) And EnCategoria(.Obj, Cat) Then
                    If Len(Texto) = 0 Or InStr(1, ObjData(.Obj).Name, Texto, vbTextCompare) > 0 Then
                        j = n
                        Do While j > 0
                            If Anuncios(Lista(j)).Id > .Id Then Exit Do
                            Lista(j + 1) = Lista(j)
                            j = j - 1
                        Loop
                        Lista(j + 1) = i
                        n = n + 1
                    End If
                End If
            End If
        End With
    Next i
    Filtrar = n
End Function

Private Function Paginas(ByVal n As Integer, ByVal PorPagina As Integer) As Integer
    Paginas = (n + PorPagina - 1) \ PorPagina
    If Paginas < 1 Then Paginas = 1
End Function

Private Function Fila(ByVal UserIndex As Integer, ByVal i As Integer) As String
    With Anuncios(i)
        Fila = "~" & .Id & "," & .Obj & "," & ObjData(.Obj).GrhIndex & "," & .Cant & "," & .Precio & "," & .Puja & "," & _
            CLng(.Caduca - Ahora()) & "," & IIf(.Vendedor = UCase$(UserList(UserIndex).Name), 1, 0) & "," & _
            .Vendedor & "," & ObjData(.Obj).Name
    End With
End Function

Public Function ListaAnuncios(ByVal UserIndex As Integer, ByVal Pagina As Double, ByVal Categoria As Double, _
        ByVal Texto As String, ByVal Obj As Double) As String
    Dim l() As Integer, n As Integer, p As Integer, k As Integer, cad As String

    n = Filtrar(l, Categoria, Texto, Obj)
    p = 1
    If Vale(Pagina, 1, Paginas(n, 8)) Then p = Pagina
    cad = "ZML" & p & "," & Paginas(n, 8)
    For k = (p - 1) * 8 + 1 To p * 8
        If k > n Then Exit For
        cad = cad & Fila(UserIndex, l(k))
    Next k
    ListaAnuncios = cad
End Function

Public Function ListaMia(ByVal UserIndex As Integer) As String
    Dim i As Integer, cad As String, Nombre As String

    Nombre = UCase$(UserList(UserIndex).Name)
    cad = "ZMY1,1"
    For i = 1 To MAX_ANUNCIOS
        If Anuncios(i).Id > 0 And Anuncios(i).Vendedor = Nombre Then cad = cad & Fila(UserIndex, i)
    Next i
    ListaMia = cad
End Function

' Una ficha por objeto: precio mas bajo y cuantos anuncios hay; por nombre
Public Function ListaFichas(ByVal UserIndex As Integer, ByVal Pagina As Double, ByVal Categoria As Double, ByVal Texto As String) As String
    Dim l() As Integer, n As Integer, i As Integer, j As Integer, k As Integer, p As Integer, m As Integer
    Dim Obj(1 To MAX_ANUNCIOS) As Integer, Desde(1 To MAX_ANUNCIOS) As Long, Hay(1 To MAX_ANUNCIOS) As Integer
    Dim o As Integer, Precio As Long, cad As String

    n = Filtrar(l, Categoria, Texto, 0)
    For i = 1 To n
        o = Anuncios(l(i)).Obj
        Precio = Anuncios(l(i)).Precio
        For j = 1 To m
            If Obj(j) = o Then Exit For
        Next j
        If j > m Then          ' objeto nuevo: se coloca por nombre
            j = m
            Do While j > 0
                If StrComp(ObjData(Obj(j)).Name, ObjData(o).Name, vbTextCompare) <= 0 Then Exit Do
                Obj(j + 1) = Obj(j): Desde(j + 1) = Desde(j): Hay(j + 1) = Hay(j)
                j = j - 1
            Loop
            j = j + 1
            Obj(j) = o: Desde(j) = Precio: Hay(j) = 0
            m = m + 1
        End If
        If Precio < Desde(j) Then Desde(j) = Precio
        Hay(j) = Hay(j) + 1
    Next i

    p = 1
    If Vale(Pagina, 1, Paginas(m, 12)) Then p = Pagina
    cad = "ZMO" & p & "," & Paginas(m, 12)
    For k = (p - 1) * 12 + 1 To p * 12
        If k > m Then Exit For
        cad = cad & "~" & Obj(k) & "," & ObjData(Obj(k)).GrhIndex & "," & Desde(k) & "," & Hay(k) & "," & ObjData(Obj(k)).Name
    Next k
    ListaFichas = cad
End Function

Private Function ListaVentas() As String
    Dim i As Integer, cad As String
    cad = "ZMV"
    For i = 1 To 6
        With Ventas(i)
            If .Obj > 0 Then cad = cad & "~" & ObjData(.Obj).GrhIndex & "," & .Cant & "," & .Precio & "," & ObjData(.Obj).Name
        End With
    Next i
    ListaVentas = cad
End Function

' Lo que aun no se le ha podido entregar
Private Sub EnviarPendientes(ByVal UserIndex As Integer)
    Dim i As Long, cad As String, Nombre As String

    Nombre = UCase$(UserList(UserIndex).Name)
    For i = 1 To NumPendientes
        If Pendientes(i).Nombre = Nombre And Len(cad) < 900 Then
            If Pendientes(i).Obj = 0 Then
                cad = cad & "~" & Pendientes(i).Cant & " de oro"
            Else
                cad = cad & "~" & Pendientes(i).Cant & " x " & ObjData(Pendientes(i).Obj).Name
            End If
        End If
    Next i
    Call SendData(ToIndex, UserIndex, 0, "ZME" & cad)
End Sub

' ---------------- el subastador ----------------

Public Function ConSubastador(ByVal UserIndex As Integer) As Boolean
    Dim Npc As Integer

    With UserList(UserIndex)
        Npc = .Flags.TargetNpc
        If Npc < 1 Or .Flags.Muerto = 1 Then Exit Function
        If Npclist(Npc).NPCtype <> NPCTYPE_SUBASTADOR Then Exit Function
        If Npclist(Npc).Pos.Map <> .Pos.Map Then Exit Function
        If Distancia(Npclist(Npc).Pos, .Pos) > 3 Then Exit Function
        If .ComUsu.DestUsu > 0 Then Exit Function       ' comerciando con otro jugador
    End With
    ConSubastador = True
End Function

Public Sub MercadoAbrir(ByVal UserIndex As Integer)
    Call SendData(ToIndex, UserIndex, 0, "ZMI" & UserList(UserIndex).Stats.GLD)
    Call MercadoEntregar(UserIndex)
    Call EnviarPendientes(UserIndex)
End Sub

Private Function EsDelHueco(ByVal UserIndex As Integer, ByVal Slot As Double, ByVal Obj As Double) As Boolean
    If Not Vale(Slot, 1, MAX_INVENTORY_SLOTS) Then Exit Function
    EsDelHueco = (UserList(UserIndex).Invent.Object(Slot).ObjIndex = Obj And Obj > 0)
End Function

' Ordenes del cliente (ZM + letra); todo se comprueba aqui
Public Sub MercadoOrden(ByVal UserIndex As Integer, ByVal rdata As String)
    Dim Que As String, p() As String, Aviso As String

    If Not ConSubastador(UserIndex) Then Exit Sub
    Que = UCase$(Mid$(rdata, 3, 1))
    p = Split(Mid$(rdata, 4) & ",,,,,", ",")

    Select Case Que
        Case "O"    ' fichas: pagina,categoria,texto
            Call SendData(ToIndex, UserIndex, 0, ListaFichas(UserIndex, Val(p(0)), Val(p(1)), p(2)))
        Case "B"    ' anuncios: pagina,categoria,objeto,texto
            Call SendData(ToIndex, UserIndex, 0, ListaAnuncios(UserIndex, Val(p(0)), Val(p(1)), p(3), Val(p(2))))
        Case "Y"
            Call SendData(ToIndex, UserIndex, 0, ListaMia(UserIndex))
            Call EnviarPendientes(UserIndex)
        Case "V"
            Call SendData(ToIndex, UserIndex, 0, ListaVentas())
        Case "P", "C", "R"
            If Que = "P" Then       ' hueco,cant,precio,pujaIni,horas,objeto
                If Not EsDelHueco(UserIndex, Val(p(0)), Val(p(5))) Then
                    Aviso = "Ese objeto ha cambiado de sitio: eligelo otra vez."
                Else
                    Aviso = Publicar(UserIndex, Val(p(0)), Val(p(1)), Val(p(2)), Val(p(3)), Val(p(4)))
                    If Aviso = "" Then Aviso = "Objeto puesto a la venta."
                End If
            ElseIf Que = "C" Then   ' id,precio visto
                Aviso = Comprar(UserIndex, Val(p(0)), Val(p(1)))
                If Aviso = "" Then Aviso = "Compra hecha."
            Else                    ' id
                Aviso = Retirar(UserIndex, Val(p(0)))
                If Aviso = "" Then Aviso = "Anuncio retirado."
            End If
            Call SendData(ToIndex, UserIndex, 0, "||Mercado: " & Aviso & FONTTYPE_INFO)
            Call SendData(ToIndex, UserIndex, 0, "ZMA" & UserList(UserIndex).Stats.GLD)    ' que vuelva a pedir la lista
    End Select
End Sub
