VERSION 5.00
Begin VB.Form frmMercado
   AutoRedraw      =   -1  'True
   BackColor       =   &H00160A10&
   BorderStyle     =   0  'None
   Caption         =   "Mercado"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11700
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmMercado"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   560
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   780
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmMercado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Ventana del mercado, dibujada sobre Graficos\Ventanas\frmMercado.jpg (Herramientas\generar_mercado.py).
' El servidor manda las listas (ZMO, ZML, ZMY, ZMV) y comprueba todo; aqui solo se pinta y se pide.

Private Const RECIENTES As Integer = 0
Private Const OBJETOS As Integer = 1
Private Const VENDER As Integer = 2
Private Const MIO As Integer = 3

Private Type tFila
    Id As Long
    Obj As Integer
    Grh As Long
    Cant As Long
    Precio As Long
    Quedan As Long
    Mio As Boolean
    Vendedor As String
    Nombre As String
End Type

Private Type tFicha
    Obj As Integer
    Grh As Long
    Desde As Long
    Hay As Long
    Nombre As String
End Type

Private Filas(1 To 10) As tFila     ' anuncios de la pagina a la vista
Private NumFilas As Integer
Private Fichas(1 To 12) As tFicha
Private NumFichas As Integer
Private Mias(1 To 10) As tFila
Private NumMias As Integer
Private Vendidas(1 To 6) As tFicha  ' Hay = cantidad, Desde = precio
Private NumVendidas As Integer
Private Pendiente As String

Private Oro As Long
Private Pestana As Integer
Private Categoria As Integer
Private Pagina As Integer
Private Paginas As Integer
Private Buscado As String
Private DeObjeto As Integer         ' en Objetos: el objeto cuyos anuncios se estan viendo
Private Elegida As Integer          ' fila elegida
Private Hueco As Integer            ' Vender: hueco de la mochila
Private HuecoObj As Integer         ' y lo que habia en el al elegirlo
Private Cantidad As String
Private Precio As String
Private Horas As Integer
Private Campo As Integer            ' donde se escribe: 0 buscador, 1 cantidad, 2 precio
Private Confirmar As Boolean        ' el siguiente clic compra o publica de verdad

' ---------------- mensajes del servidor ----------------

Public Sub Abrir(ByVal Datos As String)
    Oro = Val(Datos)
    Pestana = RECIENTES: Categoria = 0: Pagina = 1: Paginas = 1
    Buscado = "": DeObjeto = 0: Elegida = 0: Hueco = 0: Campo = 0: Confirmar = False
    Cantidad = "1": Precio = "": Horas = 24
    NumFilas = 0: NumFichas = 0: NumMias = 0: NumVendidas = 0: Pendiente = ""
    Call PedirTodo
    Call Pintar
End Sub

' Tras comprar, vender o retirar
Public Sub Actualizar(ByVal Datos As String)
    Oro = Val(Datos)
    Elegida = 0: Confirmar = False
    If Pestana = VENDER Then
        If Hueco > 0 Then
            If UserInventory(Hueco).OBJIndex = 0 Then Hueco = 0
        End If
    End If
    Call PedirTodo
    Call Pintar
End Sub

Private Sub PedirTodo()
    Call Pedir
    Call SendData("ZMY")
    Call SendData("ZMV")
End Sub

Private Sub Pedir()
    If Pestana = RECIENTES Then
        Call SendData("ZMB" & Pagina & "," & Categoria & ",0," & Buscado)
    ElseIf Pestana = OBJETOS Then
        If DeObjeto = 0 Then
            Call SendData("ZMO" & Pagina & "," & Categoria & "," & Buscado)
        Else
            Call SendData("ZMB" & Pagina & ",0," & DeObjeto & ",")
        End If
    End If
End Sub

Public Sub CargarAnuncios(ByVal Datos As String)
    Dim p() As String, i As Integer

    p = Split(Datos, "~")
    Pagina = Val(ReadField(1, p(0), 44)): Paginas = Val(ReadField(2, p(0), 44))
    NumFilas = 0
    For i = 1 To UBound(p)
        If NumFilas < 8 Then Call Leer(p(i), Filas, NumFilas)
    Next i
    Elegida = 0: Confirmar = False
    Call Pintar
End Sub

Public Sub CargarMias(ByVal Datos As String)
    Dim p() As String, i As Integer

    p = Split(Datos, "~")
    NumMias = 0
    For i = 1 To UBound(p)
        If NumMias < 10 Then Call Leer(p(i), Mias, NumMias)
    Next i
    Pendiente = ""
    Call Pintar
End Sub

' id,obj,grh,cant,precio,puja,segundos,mio,vendedor,nombre
Private Sub Leer(ByVal Linea As String, ByRef A() As tFila, ByRef n As Integer)
    Dim c() As String

    c = Split(Linea, ",", 10)
    If UBound(c) <> 9 Then Exit Sub
    n = n + 1
    With A(n)
        .Id = Val(c(0)): .Obj = Val(c(1)): .Grh = Val(c(2)): .Cant = Val(c(3)): .Precio = Val(c(4))
        .Quedan = Val(c(6)): .Mio = (Val(c(7)) = 1): .Vendedor = c(8): .Nombre = c(9)
    End With
End Sub

' obj,grh,desde,anuncios,nombre
Public Sub CargarFichas(ByVal Datos As String)
    Dim p() As String, c() As String, i As Integer

    p = Split(Datos, "~")
    Pagina = Val(ReadField(1, p(0), 44)): Paginas = Val(ReadField(2, p(0), 44))
    NumFichas = 0
    For i = 1 To UBound(p)
        c = Split(p(i), ",", 5)
        If UBound(c) = 4 And NumFichas < 12 Then
            NumFichas = NumFichas + 1
            With Fichas(NumFichas)
                .Obj = Val(c(0)): .Grh = Val(c(1)): .Desde = Val(c(2)): .Hay = Val(c(3)): .Nombre = c(4)
            End With
        End If
    Next i
    Call Pintar
End Sub

' grh,cant,precio,nombre
Public Sub CargarVentas(ByVal Datos As String)
    Dim p() As String, c() As String, i As Integer

    p = Split(Datos, "~")
    NumVendidas = 0
    For i = 1 To UBound(p)
        c = Split(p(i), ",", 4)
        If UBound(c) = 3 And NumVendidas < 6 Then
            NumVendidas = NumVendidas + 1
            With Vendidas(NumVendidas)
                .Grh = Val(c(0)): .Hay = Val(c(1)): .Desde = Val(c(2)): .Nombre = c(3)
            End With
        End If
    Next i
    Call Pintar
End Sub

Public Sub CargarPendientes(ByVal Datos As String)
    Pendiente = Mid$(Replace(Datos, "~", ", "), 3)
    Call Pintar
End Sub

' ---------------- dibujo ----------------

Private Sub Caja(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Fondo As Long, ByVal Borde As Long)
    Me.Line (X, Y)-(X + W - 1, Y + H - 1), Fondo, BF
    Me.Line (X, Y)-(X + W - 1, Y + H - 1), Borde, B
End Sub

Private Sub Fuente(ByVal Cuerpo As Single, ByVal Negrita As Boolean, ByVal Color As Long)
    Me.FontName = "Tahoma"
    Me.FontSize = Cuerpo
    Me.FontBold = Negrita
    Me.ForeColor = Color
End Sub

' Alinea: 0 izquierda, 1 centrado en X, 2 acaba en X
Private Sub Texto(ByVal X As Long, ByVal Y As Long, ByVal s As String, Optional ByVal Alinea As Integer = 0)
    If Alinea = 1 Then X = X - Me.TextWidth(s) \ 2
    If Alinea = 2 Then X = X - Me.TextWidth(s)
    Me.CurrentX = X: Me.CurrentY = Y
    Me.Print s
End Sub

Private Function Corta(ByVal s As String, ByVal Ancho As Long) As String
    Corta = s
    If Me.TextWidth(s) <= Ancho Then Exit Function
    Do While Len(s) > 1 And Me.TextWidth(s & "...") > Ancho
        s = Left$(s, Len(s) - 1)
    Loop
    Corta = s & "..."
End Function

' El dibujo de un objeto, centrado en un cuadro de 32 x 32
Private Sub Icono(ByVal Grh As Long, ByVal X As Long, ByVal Y As Long)
    If Grh < 1 Or Grh > GrhCount Then Exit Sub
    If Not GrhData(Grh).Active Then Exit Sub
    If GrhData(Grh).NumFrames > 1 Then Grh = GrhData(Grh).Frames(1)
    Call GrhRenderToHdc(Grh, Me.hDC, X, Y, True)
End Sub

Private Sub Boton(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal s As String, ByVal Marcado As Boolean)
    If Marcado Then
        Call Caja(X, Y, W, H, RGB(214, 170, 82), RGB(255, 214, 130))
        Call Fuente(9, True, RGB(16, 10, 22))
    Else
        Call Caja(X, Y, W, H, RGB(58, 40, 24), RGB(160, 122, 60))
        Call Fuente(9, True, RGB(244, 224, 180))
    End If
    Call Texto(X + W \ 2, Y + (H - Me.TextHeight(s)) \ 2, s, 1)
End Sub

Private Function Miles(ByVal n As Long) As String
    Miles = Format$(n, "#,##0")
End Function

Private Function Tiempo(ByVal s As Long) As String
    If s >= 3600 Then
        Tiempo = (s \ 3600) & " h"
    Else
        Tiempo = (s \ 60) & " min"
    End If
End Function

Private Sub Pintar()
    Dim i As Integer

    Me.Cls
    Call Fuente(18, True, RGB(214, 170, 82)): Call Texto(24, 18, "Mercado")
    For i = 0 To 3
        Call Fuente(11, True, IIf(i = Pestana, RGB(214, 170, 82), RGB(150, 138, 124)))
        Call Texto(205 + i * 105, 23, Choose(i + 1, "Recientes", "Objetos", "Vender", "Lo m" & Chr$(237) & "o"), 1)
        If i = Pestana Then Me.Line (168 + i * 105, 47)-(242 + i * 105, 49), RGB(214, 170, 82), BF
    Next i
    Call Fuente(9, True, RGB(214, 170, 82)): Call Texto(724, 25, "Oro: " & Miles(Oro), 2)
    Call Boton(736, 21, 24, 24, "X", False)

    Call PintarColumna
    Select Case Pestana
        Case RECIENTES
            Call PintarFiltros
            Call PintarAnuncios(128)
        Case OBJETOS
            If DeObjeto = 0 Then
                Call PintarFiltros
                Call PintarFichas
            Else
                Call Boton(20, 68, 110, 24, "< Volver", False)
                Call PintarAnuncios(128)
            End If
        Case VENDER
            Call PintarVender
        Case MIO
            Call PintarMio
    End Select
    Me.Refresh
End Sub

Private Sub PintarColumna()
    Dim i As Integer, Y As Long

    Call Fuente(8, True, RGB(214, 170, 82)): Call Texto(600, 68, "LO TUYO")
    Call Caja(598, 88, 162, 40, RGB(26, 16, 30), RGB(112, 84, 40))
    Call Fuente(9, True, RGB(236, 226, 204)): Call Texto(606, 92, "Mis ventas")
    Call Fuente(8, False, RGB(150, 138, 124)): Call Texto(606, 110, "A la venta: " & NumMias)
    Call Caja(598, 134, 162, 40, RGB(26, 16, 30), RGB(112, 84, 40))
    Call Fuente(9, True, RGB(236, 226, 204)): Call Texto(606, 138, "Por cobrar")
    Call Fuente(8, False, RGB(150, 138, 124)): Call Texto(606, 156, IIf(Pendiente = "", "Nada", Corta(Pendiente, 148)))

    Call Fuente(8, True, RGB(214, 170, 82)): Call Texto(600, 196, Chr$(218) & "LTIMAS VENTAS")
    For i = 1 To NumVendidas
        Y = 216 + (i - 1) * 54
        Call Caja(598, Y, 162, 48, RGB(26, 16, 30), RGB(112, 84, 40))
        Call Icono(Vendidas(i).Grh, 604, Y + 8)
        Call Fuente(8, False, RGB(236, 226, 204))
        Call Texto(642, Y + 7, Corta(Vendidas(i).Nombre & IIf(Vendidas(i).Hay > 1, " x" & Vendidas(i).Hay, ""), 114))
        Call Fuente(8, True, RGB(214, 170, 82)): Call Texto(642, Y + 26, Miles(Vendidas(i).Desde) & " oro")
    Next i
End Sub

Private Sub PintarFiltros()
    Dim i As Integer

    Call Caja(20, 68, 556, 24, RGB(6, 3, 10), IIf(Campo = 0, RGB(214, 170, 82), RGB(112, 84, 40)))
    If Buscado = "" Then
        Call Fuente(9, False, RGB(150, 138, 124)): Call Texto(28, 73, "Busca un objeto y pulsa Intro...")
    Else
        Call Fuente(9, False, RGB(236, 226, 204)): Call Texto(28, 73, Buscado)
    End If
    For i = 0 To 5
        Call Boton(20 + i * 93, 98, 90, 24, Choose(i + 1, "Todo", "Armas", "Ropa", "Pociones", "Materiales", "Otros"), i = Categoria)
    Next i
End Sub

Private Sub PintarPaginas(ByVal Total As Integer)
    Call Boton(448, 518, 28, 22, "<", False)
    Call Fuente(9, True, RGB(236, 226, 204)): Call Texto(512, 522, Pagina & " / " & Paginas, 1)
    Call Boton(548, 518, 28, 22, ">", False)
    If Total = 0 Then
        Call Fuente(10, False, RGB(150, 138, 124)): Call Texto(298, 300, "No hay nada a la venta.", 1)
    End If
End Sub

Private Sub PintarAnuncios(ByVal Arriba As Long)
    Dim i As Integer, Y As Long, s As String

    Call Fuente(8, True, RGB(214, 170, 82))
    Call Texto(62, Arriba, "OBJETO"): Call Texto(300, Arriba, "VENDEDOR"): Call Texto(420, Arriba, "QUEDAN")
    Call Texto(566, Arriba, "COMPRAR YA", 2)
    For i = 1 To NumFilas
        Y = Arriba + 18 + (i - 1) * 42
        With Filas(i)
            Call Caja(20, Y, 556, 39, IIf(i = Elegida, RGB(58, 40, 24), RGB(26, 16, 30)), IIf(i = Elegida, RGB(214, 170, 82), RGB(60, 44, 30)))
            Call Icono(.Grh, 24, Y + 3)
            Call Fuente(9, False, RGB(236, 226, 204))
            Call Texto(62, Y + 12, Corta(.Nombre & IIf(.Cant > 1, " x" & .Cant, ""), 230))
            Call Fuente(8, False, RGB(150, 138, 124))
            Call Texto(300, Y + 13, Corta(.Vendedor, 110)): Call Texto(420, Y + 13, Tiempo(.Quedan))
            Call Fuente(10, True, RGB(214, 170, 82)): Call Texto(566, Y + 11, Miles(.Precio), 2)
        End With
    Next i
    If Elegida > 0 Then
        With Filas(Elegida)
            If .Mio Then
                s = "Retirar"
            ElseIf Confirmar Then
                s = Chr$(191) & "Seguro? " & Miles(.Precio) & " oro"
            Else
                s = "Comprar"
            End If
        End With
        Call Boton(20, 514, 200, 30, s, Confirmar)
    End If
    Call PintarPaginas(NumFilas)
End Sub

Private Sub PintarFichas()
    Dim i As Integer, X As Long, Y As Long

    For i = 1 To NumFichas
        X = 20 + ((i - 1) Mod 2) * 280
        Y = 128 + ((i - 1) \ 2) * 64
        With Fichas(i)
            Call Caja(X, Y, 276, 60, RGB(26, 16, 30), RGB(112, 84, 40))
            Call Caja(X + 6, Y + 6, 48, 48, RGB(6, 3, 10), RGB(112, 84, 40))
            Call Icono(.Grh, X + 14, Y + 14)
            Call Fuente(10, True, RGB(236, 226, 204)): Call Texto(X + 62, Y + 10, Corta(.Nombre, 206))
            Call Fuente(9, True, RGB(214, 170, 82)): Call Texto(X + 62, Y + 34, "desde " & Miles(.Desde) & " oro")
            Call Fuente(8, False, RGB(150, 138, 124)): Call Texto(X + 268, Y + 36, .Hay & " en venta", 2)
        End With
    Next i
    Call PintarPaginas(NumFichas)
End Sub

' Lo que se cobra al publicar: 1 por ciento del precio, minimo 1
Private Function Tasa() As Long
    Tasa = Int(Val(Precio) / 100)
    If Tasa < 1 Then Tasa = 1
End Function

Private Sub PintarCampo(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal s As String, ByVal Activo As Boolean)
    Call Caja(X, Y, W, 26, RGB(6, 3, 10), IIf(Activo, RGB(214, 170, 82), RGB(112, 84, 40)))
    Call Fuente(10, False, RGB(236, 226, 204)): Call Texto(X + 8, Y + 5, s & IIf(Activo, "_", ""))
End Sub

Private Sub PintarVender()
    Dim i As Integer, X As Long, Y As Long, s As String

    Call Fuente(10, True, RGB(214, 170, 82)): Call Texto(20, 70, "Elige un objeto de tu mochila")
    For i = 1 To MAX_INVENTORY_SLOTS
        X = 20 + ((i - 1) Mod 5) * 50
        Y = 96 + ((i - 1) \ 5) * 50
        Call Caja(X, Y, 46, 46, RGB(26, 16, 30), IIf(i = Hueco, RGB(214, 170, 82), RGB(60, 44, 30)))
        If UserInventory(i).OBJIndex > 0 Then
            Call Icono(UserInventory(i).GrhIndex, X + 7, Y + 7)
            Call Fuente(7, True, RGB(236, 226, 204)): Call Texto(X + 43, Y + 32, CStr(UserInventory(i).amount), 2)
        End If
    Next i

    If Hueco = 0 Then Exit Sub
    Call Fuente(11, True, RGB(236, 226, 204)): Call Texto(290, 96, Corta(UserInventory(Hueco).Name, 280))
    Call Fuente(9, False, RGB(150, 138, 124)): Call Texto(290, 130, "Cantidad (tienes " & UserInventory(Hueco).amount & ")")
    Call PintarCampo(290, 148, 120, Cantidad, Campo = 1)
    Call Fuente(9, False, RGB(150, 138, 124)): Call Texto(290, 186, "Precio de comprar ya, por todo")
    Call PintarCampo(290, 204, 180, Precio, Campo = 2)
    Call Fuente(9, False, RGB(150, 138, 124)): Call Texto(290, 242, "Duraci" & Chr$(243) & "n")
    Call Boton(290, 260, 86, 26, "24 horas", Horas = 24)
    Call Boton(384, 260, 86, 26, "48 horas", Horas = 48)

    Call Fuente(9, False, RGB(236, 226, 204))
    Call Texto(290, 304, "Tasa al publicar (no se devuelve): " & Miles(Tasa()) & " oro")
    Call Texto(290, 322, "Comisi" & Chr$(243) & "n si se vende (5 %): " & Miles(Int(Val(Precio) * 5 / 100)) & " oro")
    s = IIf(Confirmar, Chr$(191) & "Seguro? Publicar por " & Miles(Val(Precio)), "Poner a la venta")
    Call Boton(290, 350, 280, 34, s, Confirmar)
End Sub

Private Sub PintarMio()
    Dim i As Integer, Y As Long

    Call Fuente(10, True, RGB(214, 170, 82)): Call Texto(20, 70, "Mis anuncios (" & NumMias & " de 10)")
    For i = 1 To NumMias
        Y = 92 + (i - 1) * 40
        With Mias(i)
            Call Caja(20, Y, 556, 37, IIf(i = Elegida, RGB(58, 40, 24), RGB(26, 16, 30)), IIf(i = Elegida, RGB(214, 170, 82), RGB(60, 44, 30)))
            Call Icono(.Grh, 24, Y + 2)
            Call Fuente(9, False, RGB(236, 226, 204))
            Call Texto(62, Y + 11, Corta(.Nombre & IIf(.Cant > 1, " x" & .Cant, ""), 320))
            Call Fuente(8, False, RGB(150, 138, 124)): Call Texto(420, Y + 12, Tiempo(.Quedan))
            Call Fuente(10, True, RGB(214, 170, 82)): Call Texto(566, Y + 10, Miles(.Precio), 2)
        End With
    Next i
    If Elegida > 0 Then Call Boton(20, 508, 200, 30, "Retirar", False)
    Call Fuente(8, False, RGB(150, 138, 124))
    If Pendiente <> "" Then Call Texto(240, 516, Corta("Pendiente de entrega: " & Pendiente, 330))
End Sub

' ---------------- manejo ----------------

Private Function Dentro(ByVal X As Single, ByVal Y As Single, ByVal Izq As Long, ByVal Arr As Long, ByVal W As Long, ByVal H As Long) As Boolean
    Dentro = X >= Izq And X < Izq + W And Y >= Arr And Y < Arr + H
End Function

Private Sub Ir(ByVal Nueva As Integer)
    Pestana = Nueva
    Pagina = 1: Paginas = 1: DeObjeto = 0: Elegida = 0: Confirmar = False: Hueco = 0
    NumFilas = 0: NumFichas = 0
    Campo = IIf(Nueva = VENDER, 2, 0)
    Call Pedir
    If Nueva = MIO Then Call SendData("ZMY")
    Call Pintar
End Sub

Private Sub Publicar()
    If Hueco = 0 Then Exit Sub
    If UserInventory(Hueco).OBJIndex <> HuecoObj Then    ' se ha movido o gastado mientras tanto
        Hueco = 0: Confirmar = False
        Call Pintar
        Exit Sub
    End If
    If Val(Precio) < 1 Or Val(Cantidad) < 1 Or Val(Cantidad) > UserInventory(Hueco).amount Then Exit Sub
    If Not Confirmar Then
        Confirmar = True
    Else
        Confirmar = False
        Call SendData("ZMP" & Hueco & "," & Val(Cantidad) & "," & Val(Precio) & ",0," & Horas & "," & HuecoObj)
        Hueco = 0: Precio = "": Cantidad = "1"
    End If
    Call Pintar
End Sub

Private Sub Form_Load()
    Me.Picture = LoadPicture(App.Path & "\Graficos\Ventanas\frmMercado.jpg")
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim i As Integer

    If Button <> vbLeftButton Then Exit Sub
    If Dentro(X, Y, 736, 21, 24, 24) Then
        Call PlayWaveDS(SND_WAV_CLICK)
        Unload Me
        Exit Sub
    End If
    For i = 0 To 3
        If Dentro(X, Y, 155 + i * 105, 14, 100, 38) Then
            Call PlayWaveDS(SND_WAV_CLICK)
            Call Ir(i)
            Exit Sub
        End If
    Next i
    If Y < 56 Then Call Auto_Drag(Me.hWnd): Exit Sub
    If Dentro(X, Y, 598, 88, 162, 86) Then Call Ir(MIO): Exit Sub

    Select Case Pestana
        Case VENDER
            Call ClicVender(X, Y)
        Case MIO
            For i = 1 To NumMias
                If Dentro(X, Y, 20, 92 + (i - 1) * 40, 556, 37) Then Elegida = i: Call Pintar: Exit Sub
            Next i
            If Elegida > 0 And Dentro(X, Y, 20, 508, 200, 30) Then
                Call PlayWaveDS(SND_WAV_CLICK)
                Call SendData("ZMR" & Mias(Elegida).Id)
                Elegida = 0
                Call Pintar
            End If
        Case Else
            Call ClicLista(X, Y)
    End Select
End Sub

Private Sub ClicLista(ByVal X As Single, ByVal Y As Single)
    Dim i As Integer

    If Dentro(X, Y, 448, 518, 28, 22) Or Dentro(X, Y, 548, 518, 28, 22) Then
        i = Pagina + IIf(X < 500, -1, 1)
        If i >= 1 And i <= Paginas Then
            Pagina = i: Confirmar = False
            Call Pedir
        End If
        Exit Sub
    End If

    If Pestana = OBJETOS And DeObjeto > 0 Then
        If Dentro(X, Y, 20, 68, 110, 24) Then Call Ir(OBJETOS): Exit Sub
    Else
        If Dentro(X, Y, 20, 68, 556, 24) Then Campo = 0: Call Pintar: Exit Sub
        For i = 0 To 5
            If Dentro(X, Y, 20 + i * 93, 98, 90, 24) Then
                Call PlayWaveDS(SND_WAV_CLICK)
                Categoria = i: Pagina = 1
                Call Pedir
                Call Pintar
                Exit Sub
            End If
        Next i
    End If

    If Pestana = OBJETOS And DeObjeto = 0 Then
        For i = 1 To NumFichas
            If Dentro(X, Y, 20 + ((i - 1) Mod 2) * 280, 128 + ((i - 1) \ 2) * 64, 276, 60) Then
                Call PlayWaveDS(SND_WAV_CLICK)
                DeObjeto = Fichas(i).Obj: Pagina = 1: NumFilas = 0: Elegida = 0
                Call Pedir
                Call Pintar
                Exit Sub
            End If
        Next i
        Exit Sub
    End If

    For i = 1 To NumFilas
        If Dentro(X, Y, 20, 146 + (i - 1) * 42, 556, 39) Then
            Elegida = i: Confirmar = False
            Call Pintar
            Exit Sub
        End If
    Next i
    If Elegida > 0 And Dentro(X, Y, 20, 514, 200, 30) Then
        Call PlayWaveDS(SND_WAV_CLICK)
        With Filas(Elegida)
            If .Mio Then
                Call SendData("ZMR" & .Id)
                Elegida = 0
            ElseIf Not Confirmar Then
                Confirmar = True
            Else
                Call SendData("ZMC" & .Id & "," & .Precio)
                Elegida = 0: Confirmar = False
            End If
        End With
        Call Pintar
    End If
End Sub

Private Sub ClicVender(ByVal X As Single, ByVal Y As Single)
    Dim i As Integer

    For i = 1 To MAX_INVENTORY_SLOTS
        If Dentro(X, Y, 20 + ((i - 1) Mod 5) * 50, 96 + ((i - 1) \ 5) * 50, 46, 46) Then
            If UserInventory(i).OBJIndex > 0 Then
                Hueco = i: HuecoObj = UserInventory(i).OBJIndex: Cantidad = "1": Precio = "": Campo = 2: Confirmar = False
                Call Pintar
            End If
            Exit Sub
        End If
    Next i
    If Hueco = 0 Then Exit Sub
    If Dentro(X, Y, 290, 148, 120, 26) Then Campo = 1: Confirmar = False
    If Dentro(X, Y, 290, 204, 180, 26) Then Campo = 2: Confirmar = False
    If Dentro(X, Y, 290, 260, 86, 26) Then Horas = 24: Confirmar = False
    If Dentro(X, Y, 384, 260, 86, 26) Then Horas = 48: Confirmar = False
    If Dentro(X, Y, 290, 350, 280, 34) Then
        Call PlayWaveDS(SND_WAV_CLICK)
        Call Publicar
    Else
        Call Pintar
    End If
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Dim s As String

    If Pestana = VENDER Then
        If Hueco = 0 Then Exit Sub
        s = IIf(Campo = 1, Cantidad, Precio)
        If KeyAscii = 8 Then
            If Len(s) > 0 Then s = Left$(s, Len(s) - 1)
        ElseIf KeyAscii >= 48 And KeyAscii <= 57 And Len(s) < IIf(Campo = 1, 5, 8) Then
            s = s & Chr$(KeyAscii)
        Else
            Exit Sub
        End If
        If Campo = 1 Then Cantidad = s Else Precio = s
        Confirmar = False
    ElseIf Pestana <> MIO And DeObjeto = 0 Then
        If KeyAscii = 13 Then
            Pagina = 1
            Call Pedir
        ElseIf KeyAscii = 8 Then
            If Len(Buscado) > 0 Then Buscado = Left$(Buscado, Len(Buscado) - 1)
        ElseIf KeyAscii >= 32 And Len(Buscado) < 30 And Chr$(KeyAscii) <> "~" And Chr$(KeyAscii) <> "," Then
            Buscado = Buscado & Chr$(KeyAscii)
        Else
            Exit Sub
        End If
    Else
        Exit Sub
    End If
    Call Pintar
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyEscape Then Unload Me
End Sub
