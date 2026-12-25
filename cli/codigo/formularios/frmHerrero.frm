VERSION 5.00
Begin VB.Form frmHerrero 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00160A10&
   BorderStyle     =   0  'None
   Caption         =   "Herrería"
   ClientHeight    =   7500
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   10200
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "frmHerrero"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   500
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmHerrero"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Ventana de la herreria, toda dibujada sobre el fondo de Graficos\Ventanas\frmHerrero.jpg
' (Herramientas\generar_herreria.py). Los datos llegan del servidor en el mensaje HRV.

Private Type tPieza
    Obj As Integer
    Grupo As Integer
    Grh As Long
    Pide(1 To 3) As Long        ' lingotes de hierro, plata y oro
    Skill As Integer            ' 999 = su clase no puede
    Minimo As Integer
    Maximo As Integer
    Segundos As Long
    Mineral As Long             ' fragua: dibujo del mineral, cuanto hay, cuanto pide y % de exito
    Hay As Long
    PideMineral As Long
    MaxLote As Integer          ' carpinteria: piezas por encargo
    Exito As Integer
    Nombre As String
End Type

Private Const MAX_PIEZAS As Integer = 120
Private Const FILAS As Integer = 7
Private Const ALTO_FILA As Integer = 45
Private Const LISTA_Y As Integer = 160
Private Const GRH_FRAGUA As Long = 722
Private Const GRH_MARTILLO As Long = 726    ' no hay dibujo de yunque entre los objetos

Private Pieza(1 To MAX_PIEZAS) As tPieza
Private NumPiezas As Integer
Private Tengo(1 To 3) As Long
Private GrhLingote(1 To 3) As Long
Private Skill As Integer
Private Oro As Long

Private Pestana As Integer
Private SoloPuedo As Boolean
Private Ver(1 To MAX_PIEZAS) As Integer    ' piezas de la pestaña, por skill
Private NumVer As Integer
Private Primera As Integer                  ' primera fila visible
Private Elegida As Integer                  ' indice en Pieza, 0 = ninguna
Private Arrastrando As Boolean
Private Fragua As Boolean                   ' la misma ventana, fundiendo minerales
Private Carpinteria As Boolean              ' ...o trabajando la madera
Private Costura As Boolean                  ' ...o cosiendo (usa la ficha de la carpinteria)
Private Const GRH_AGUJAS As Long = 16808
Private Pocima As Boolean                   ' ...o preparando pociones (lista del yunque con otros materiales)
Private Const GRH_MORTERO As Long = 16803
Private Const GRH_SERRUCHO As Long = 607

Public Sub Cargar(ByVal Datos As String)
    Dim p() As String, c() As String, i As Integer, k As Integer, Antes As Integer

    If Elegida > 0 Then Antes = Pieza(Elegida).Obj
    Fragua = False: Carpinteria = False: Costura = False: Pocima = False
    Call Fondo("frmHerrero")
    p = Split(Datos, "~")
    c = Split(p(0), ",")
    Skill = Val(c(0)): Oro = Val(c(1))
    For k = 1 To 3
        Tengo(k) = Val(c(1 + k))
        GrhLingote(k) = Val(c(4 + k))
    Next k

    NumPiezas = 0
    For i = 1 To UBound(p)
        c = Split(p(i), ",", 11)
        If UBound(c) = 10 And NumPiezas < MAX_PIEZAS Then
            NumPiezas = NumPiezas + 1
            With Pieza(NumPiezas)
                .Obj = Val(c(0)): .Grupo = Val(c(1)): .Grh = Val(c(2))
                For k = 1 To 3
                    .Pide(k) = Val(c(2 + k))
                Next k
                .Skill = Val(c(6)): .Minimo = Val(c(7)): .Maximo = Val(c(8))
                .Segundos = Val(c(9))
                .Nombre = Trim$(c(10))
            End With
        End If
    Next i

    Elegida = 0
    For i = 1 To NumPiezas
        If Pieza(i).Obj = Antes Then Elegida = i
    Next i
    Call Filtrar(Antes = 0)
    Call Pintar
End Sub

' El mensaje ALQ tiene la misma forma que el HRV: hierba, flores y botella en lugar de lingotes
Public Sub CargarAlquimia(ByVal Datos As String)
    If Not Pocima Then Pestana = 0: SoloPuedo = False
    Call Cargar(Datos)
    Pocima = True
    Call Fondo("frmAlquimia")
    Call Pintar
End Sub

' Datos del mensaje FRG: skill,oro ~ mineral,grh,grhLingote,hay,pide,skill,exito,segundos,nombre
Public Sub CargarFragua(ByVal Datos As String)
    Dim p() As String, c() As String, i As Integer, Antes As Integer

    If Elegida > 0 And Fragua Then Antes = Pieza(Elegida).Obj
    Fragua = True: Carpinteria = False: Costura = False: Pocima = False
    Call Fondo("frmHerrero")
    Pestana = 0: SoloPuedo = False
    p = Split(Datos, "~")
    c = Split(p(0), ",")
    Skill = Val(c(0)): Oro = Val(c(1))

    NumPiezas = 0
    For i = 1 To UBound(p)
        c = Split(p(i), ",", 9)
        If UBound(c) = 8 And NumPiezas < MAX_PIEZAS Then
            NumPiezas = NumPiezas + 1
            With Pieza(NumPiezas)
                .Obj = Val(c(0)): .Grupo = 0
                .Mineral = Val(c(1)): .Grh = Val(c(2)): .Hay = Val(c(3))
                .PideMineral = Val(c(4)): .Skill = Val(c(5)): .Exito = Val(c(6))
                .Segundos = Val(c(7)): .Nombre = Trim$(c(8))
            End With
        End If
    Next i

    Elegida = 0
    For i = 1 To NumPiezas
        If Pieza(i).Obj = Antes Then Elegida = i
    Next i
    Call Filtrar(True)
    Call Pintar
End Sub

Private Sub Fondo(ByVal Nombre As String)
    Me.Picture = LoadPicture(App.Path & "\Graficos\Ventanas\" & Nombre & ".jpg")
End Sub

' Datos del mensaje CRP: skill,oro,madera,grhMadera ~ obj,grupo,grh,madera,skill,min,max,segundos,tope,nombre
Public Sub CargarCarpinteria(ByVal Datos As String)
    Costura = False
    Call CargarTaller(Datos, "frmCarp")
End Sub

Public Sub CargarSastreria(ByVal Datos As String)
    Costura = True
    Call CargarTaller(Datos, "frmSastre")
End Sub

Private Sub CargarTaller(ByVal Datos As String, ByVal Dibujo As String)
    Dim p() As String, c() As String, i As Integer, Hay As Long, GrhMadera As Long

    Fragua = False: Carpinteria = True: Pocima = False
    Call Fondo(Dibujo)
    Pestana = 0: SoloPuedo = False
    p = Split(Datos, "~")
    c = Split(p(0), ",")
    Skill = Val(c(0)): Oro = Val(c(1)): Hay = Val(c(2)): GrhMadera = Val(c(3))

    NumPiezas = 0
    For i = 1 To UBound(p)
        c = Split(p(i), ",", 10)
        If UBound(c) = 9 And NumPiezas < MAX_PIEZAS Then
            NumPiezas = NumPiezas + 1
            With Pieza(NumPiezas)
                .Obj = Val(c(0)): .Grupo = Val(c(1)): .Grh = Val(c(2))
                .Mineral = GrhMadera: .Hay = Hay: .PideMineral = Val(c(3))
                .Skill = Val(c(4)): .Minimo = Val(c(5)): .Maximo = Val(c(6))
                .Segundos = Val(c(7)): .MaxLote = Val(c(8)): .Nombre = Trim$(c(9))
            End With
        End If
    Next i

    Elegida = 0
    Call Filtrar(True)
    Call Pintar
End Sub

Private Function Posibles(ByVal i As Integer) As Long
    Dim k As Integer, n As Long
    If Pieza(i).Skill > Skill Then Exit Function
    n = 100
    If Carpinteria Then
        If Pieza(i).PideMineral < 1 Then Exit Function
        n = Pieza(i).MaxLote
        If Pieza(i).Hay \ Pieza(i).PideMineral < n Then n = Pieza(i).Hay \ Pieza(i).PideMineral
        Posibles = n
        Exit Function
    End If
    If Fragua Then
        If Pieza(i).Hay \ Pieza(i).PideMineral < n Then n = Pieza(i).Hay \ Pieza(i).PideMineral
        Posibles = n
        Exit Function
    End If
    For k = 1 To 3
        If Pieza(i).Pide(k) > 0 Then
            If Tengo(k) \ Pieza(i).Pide(k) < n Then n = Tengo(k) \ Pieza(i).Pide(k)
        End If
    Next k
    Posibles = n
End Function

' Rellena la lista de la pestaña, ordenada por skill
Private Sub Filtrar(ByVal DesdeArriba As Boolean)
    Dim i As Integer, j As Integer, Esta As Boolean

    NumVer = 0
    For i = 1 To NumPiezas
        If Pieza(i).Grupo = Pestana And Pieza(i).Skill <= 100 Then
            If Not SoloPuedo Or Posibles(i) > 0 Then
                j = NumVer
                Do While j > 0
                    If Pieza(Ver(j)).Skill <= Pieza(i).Skill Then Exit Do
                    Ver(j + 1) = Ver(j)
                    j = j - 1
                Loop
                Ver(j + 1) = i
                NumVer = NumVer + 1
            End If
        End If
    Next i

    If DesdeArriba Then Primera = 0
    For i = 1 To NumVer
        If Ver(i) = Elegida Then Esta = True
    Next i
    If Not Esta Then
        Elegida = 0
        If NumVer > 0 Then Elegida = Ver(1)
    End If
    Call Mover(Primera)
End Sub

Private Sub Mover(ByVal Nueva As Integer)
    If Nueva > NumVer - FILAS Then Nueva = NumVer - FILAS
    If Nueva < 0 Then Nueva = 0
    Primera = Nueva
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

' El dibujo de un objeto, centrado en un cuadro de 32 x 32
Private Sub Icono(ByVal Grh As Long, ByVal X As Long, ByVal Y As Long)
    If Grh < 1 Or Grh > GrhCount Then Exit Sub
    If Not GrhData(Grh).Active Then Exit Sub
    If GrhData(Grh).NumFrames > 1 Then Grh = GrhData(Grh).Frames(1)
    Call GrhRenderToHdc(Grh, Me.hDC, X, Y, True)
End Sub

Private Sub Boton(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal s As String, ByVal Activo As Boolean, ByVal Destacado As Boolean)
    If Not Activo Then
        Call Caja(X, Y, W, H, RGB(34, 28, 38), RGB(70, 60, 76))
        Call Fuente(9, True, RGB(110, 100, 118))
    ElseIf Destacado Then
        Call Caja(X, Y, W, H, RGB(168, 112, 30), RGB(255, 214, 130))
        Call Fuente(11, True, RGB(255, 248, 230))
    Else
        Call Caja(X, Y, W, H, RGB(58, 40, 24), RGB(160, 122, 60))
        Call Fuente(9, True, RGB(244, 224, 180))
    End If
    Call Texto(X + W \ 2, Y + (H - Me.TextHeight(s)) \ 2, s, 1)
End Sub

Private Sub Pintar()
    Me.Cls
    Call PintarCabecera
    If Not Fragua Then Call PintarPestanas
    Call PintarLista
    Call PintarPieza
    Me.Refresh
End Sub

Private Sub PintarCabecera()
    Dim k As Integer, i As Integer, Proximo As Integer, Cuantas As Integer, Sig As String

    Call Icono(IIf(Pocima, GRH_MORTERO, IIf(Costura, GRH_AGUJAS, IIf(Carpinteria, GRH_SERRUCHO, IIf(Fragua, GRH_FRAGUA, GRH_MARTILLO)))), 39, 34)
    Call Fuente(16, True, RGB(255, 206, 110))
    Call Texto(104, 14, IIf(Pocima, "Alquimia", IIf(Costura, "Sastrería", IIf(Carpinteria, "Carpintería", IIf(Fragua, "Fragua", "Yunque")))))
    Call Fuente(9, True, RGB(255, 206, 110))
    Call Texto(478, 20, Oficio() & "  " & Skill & " / 100", 2)

    Call Caja(104, 44, 374, 15, RGB(10, 6, 14), RGB(130, 100, 50))
    If Skill > 0 Then Me.Line (106, 46)-(106 + 369 * IIf(Skill > 100, 100, Skill) \ 100, 56), RGB(196, 148, 52), BF

    Proximo = 999
    For i = 1 To NumPiezas
        If Pieza(i).Skill > Skill And Pieza(i).Skill < Proximo Then Proximo = Pieza(i).Skill
    Next i
    For i = 1 To NumPiezas
        If Pieza(i).Skill = Proximo And Proximo <= 100 Then
            Cuantas = Cuantas + 1
            If Len(Sig) = 0 Then Sig = Pieza(i).Nombre
        End If
    Next i
    Call Fuente(8, False, RGB(190, 176, 204))
    If Fragua Then
        Call Texto(104, 66, "5 minerales por lingote. No siempre sale uno.")
    ElseIf Cuantas = 0 Then
        Call Texto(104, 66, "Ya puedes " & IIf(Costura, "coser", IIf(Pocima, "preparar", IIf(Carpinteria, "construir", "forjar"))) & " todo lo que tu clase permite.")
    Else
        If Cuantas > 1 Then Sig = Sig & " y " & (Cuantas - 1) & " más"
        Call Texto(104, 66, "Siguiente, con " & Proximo & " de " & Oficio() & ": " & Sig)
    End If

    Call PintarLingotes

    Call Caja(644, 14, 20, 20, RGB(80, 24, 30), RGB(214, 170, 82))
    Call Fuente(10, True, RGB(255, 236, 220))
    Call Texto(654, 16, "X", 1)
End Sub

' Cuadro "Tus lingotes": oro arriba y una casilla por lingote, con la cantidad en la esquina.
' La cantidad suma los de la mochila y los del banco.
Private Sub PintarLingotes()
    Dim k As Integer, X As Long

    Call Fuente(8, True, RGB(255, 206, 110))
    Call Texto(494, 15, IIf(Pocima, "Ingredientes", IIf(Costura, "Tu lana", IIf(Carpinteria, "Tu madera", IIf(Fragua, "Tus minerales", "Tus lingotes")))))
    Call Fuente(8, True, RGB(244, 238, 250))
    Call Texto(634, 15, Corto(Oro), 2)
    Me.FillStyle = 0: Me.FillColor = RGB(236, 170, 40)
    Me.Circle (634 - Me.TextWidth(Corto(Oro)) - 8, 21), 4, RGB(255, 222, 120)
    Me.FillStyle = 1

    If Carpinteria Then
        If NumPiezas > 0 Then Call Casilla(588, 46, Pieza(1).Mineral, Pieza(1).Hay)
    ElseIf Fragua Then
        For k = 1 To IIf(NumPiezas > 4, 4, NumPiezas)
            Call Casilla(494 + (k - 1) * 35, 34, Pieza(k).Mineral, Pieza(k).Hay)
        Next k
    Else
        For k = 1 To 3
            Call Casilla(494 + (k - 1) * 47, 46, GrhLingote(k), Tengo(k))
        Next k
    End If
End Sub

Private Sub Casilla(ByVal X As Long, ByVal W As Long, ByVal Grh As Long, ByVal n As Long)
    Call Caja(X, 32, W, 52, RGB(12, 8, 18), RGB(160, 122, 60))
    Call Icono(Grh, X + (W - 32) \ 2, 36)
    Call Fuente(8, True, RGB(0, 0, 0))
    Call Texto(X + W - 1, 69, Corto(n), 2)     ' sombra
    Me.ForeColor = RGB(255, 255, 255)
    Call Texto(X + W - 2, 68, Corto(n), 2)
End Sub

' 989250 -> 989K
Private Function Corto(ByVal n As Long) As String
    If n >= 1000000 Then
        Corto = Format$(Int(n / 100000) / 10, "0.0") & "M"
    ElseIf n >= 10000 Then
        Corto = (n \ 1000) & "K"
    Else
        Corto = CStr(n)
    End If
End Function

Private Function Oficio() As String
    If Pocima Then Oficio = "Alquimia": Exit Function
    Oficio = IIf(Costura, "Sastrería", "")
    If Costura Then Exit Function
    Oficio = IIf(Carpinteria, "Carpintería", IIf(Fragua, "Minería", "Herrería"))
End Function

Private Sub PintarPestanas()
    Dim k As Integer, Nombre As String

    For k = 0 To 5
        If Pocima Then
            Nombre = Choose(k + 1, "Vida", "Maná", "Fuerza", "Agilidad", "Veneno", "Energía")
        ElseIf Costura Then
            Nombre = Choose(k + 1, "Ropa", "Túnicas", "Vestidos", "Armaduras", "Pequeños", "Otros")
        ElseIf Carpinteria Then
            Nombre = Choose(k + 1, "Arcos", "Munición", "Barcos", "Música", "Muebles", "Útiles")
        Else
            Nombre = Choose(k + 1, "Armas", "Torso", "Escudos", "Cascos", "Botas", "Útiles")
        End If
        If k = Pestana Then
            Call Caja(12 + k * 110, 96, 106, 24, RGB(98, 66, 30), RGB(255, 206, 110))
            Call Fuente(9, True, RGB(255, 236, 190))
        Else
            Call Caja(12 + k * 110, 96, 106, 24, RGB(30, 20, 36), RGB(112, 84, 40))
            Call Fuente(9, False, RGB(196, 180, 204))
        End If
        Call Texto(65 + k * 110, 101, Nombre, 1)
    Next k
End Sub

Private Sub PintarLista()
    Dim f As Integer, i As Integer, Y As Long, n As Long, s As String, H As Long

    Call Caja(24, 134, 14, 14, RGB(10, 6, 14), RGB(214, 170, 82))
    If SoloPuedo Then Me.Line (27, 137)-(34, 144), RGB(255, 206, 110), BF
    Call Fuente(8, False, RGB(216, 204, 224))
    Call Texto(46, 134, IIf(Pocima, "Solo lo que puedo preparar", IIf(Costura, "Solo lo que puedo coser", IIf(Carpinteria, "Solo lo que puedo construir", IIf(Fragua, "Solo lo que puedo fundir", "Solo lo que puedo forjar")))))

    If NumVer = 0 Then
        Call Fuente(9, False, RGB(150, 136, 160))
        Call Texto(146, 250, "No hay nada que mostrar.", 1)
    End If

    For f = 0 To FILAS - 1
        If Primera + f >= NumVer Then Exit For
        i = Ver(Primera + f + 1)
        Y = LISTA_Y + f * ALTO_FILA
        n = Posibles(i)
        If i = Elegida Then
            Call Caja(20, Y, 250, ALTO_FILA - 3, RGB(74, 50, 26), RGB(255, 206, 110))
        Else
            Call Caja(20, Y, 250, ALTO_FILA - 3, RGB(28, 19, 34), RGB(84, 64, 40))
        End If
        Call Caja(24, Y + 3, 36, 36, RGB(6, 3, 10), RGB(112, 84, 40))
        Call Icono(Pieza(i).Grh, 26, Y + 5)

        s = Pieza(i).Nombre
        Call Fuente(8, True, IIf(Pieza(i).Skill > Skill, RGB(130, 118, 140), RGB(244, 238, 250)))
        Do While Me.TextWidth(s) > 160 And Len(s) > 4
            s = Left$(s, Len(s) - 4) & "..."
        Loop
        Call Texto(66, Y + 6, s)

        Call Fuente(7, False, RGB(160, 146, 172))
        Call Texto(66, Y + 23, Oficio() & " " & Pieza(i).Skill)
        If Pieza(i).Skill > Skill Then
            Call Fuente(7, True, RGB(214, 120, 100))
            Call Texto(262, Y + 23, "Bloqueado", 2)
        ElseIf n > 0 Then
            Call Fuente(8, True, RGB(140, 220, 130))
            Call Texto(262, Y + 22, "x" & n, 2)
        End If
    Next f

    ' barra de desplazamiento
    If NumVer > FILAS Then
        Call Caja(274, LISTA_Y, 12, FILAS * ALTO_FILA - 3, RGB(12, 8, 18), RGB(84, 64, 40))
        H = (FILAS * ALTO_FILA - 3) * FILAS \ NumVer
        Y = LISTA_Y + (FILAS * ALTO_FILA - 3 - H) * Primera \ (NumVer - FILAS)
        Call Caja(275, Y, 10, H, RGB(150, 112, 52), RGB(214, 170, 82))
    End If
End Sub

Private Sub PintarPieza()
    Dim k As Integer, X As Long, n As Long, Pide As Integer

    If Elegida = 0 Then Exit Sub
    n = Posibles(Elegida)
    If Carpinteria Then
        Call PintarMadera(n)
        Exit Sub
    End If
    If Fragua Then
        Call PintarMineral(n)
        Exit Sub
    End If
    With Pieza(Elegida)
        Call Caja(316, 138, 56, 56, RGB(6, 3, 10), RGB(214, 170, 82))
        Call Icono(.Grh, 328, 150)
        Call Fuente(IIf(Len(.Nombre) > 28, 11, 13), True, RGB(255, 236, 190))
        Call Texto(384, 146, .Nombre)
        Call Fuente(8, False, RGB(170, 156, 182))
        Call Texto(384, 172, IIf(Pocima, "Poción", Choose(.Grupo + 1, "Arma", "Armadura", "Escudo", "Casco", "Botas", "Útil")))

        Call Fuente(8, True, RGB(214, 170, 82))
        Call Texto(316, 208, "Materiales  (mochila y banco)")
        X = 316
        For k = 1 To 3
            If .Pide(k) > 0 Then
                Call Caja(X, 226, 58, 58, RGB(12, 8, 18), IIf(Tengo(k) >= .Pide(k), RGB(112, 160, 90), RGB(170, 80, 70)))
                Call Icono(GrhLingote(k), X + 13, 232)
                Call Fuente(8, True, IIf(Tengo(k) >= .Pide(k), RGB(160, 232, 146), RGB(240, 130, 112)))
                Call Texto(X + 29, 266, Tengo(k) & " / " & .Pide(k), 1)
                X = X + 64
                Pide = Pide + 1
            End If
        Next k
        Call Fuente(14, True, RGB(255, 206, 110))
        Call Texto(X + 6, 242, "»")
        Call Caja(X + 30, 226, 58, 58, RGB(12, 8, 18), RGB(214, 170, 82))
        Call Icono(.Grh, X + 43, 232)
        Call Fuente(8, True, RGB(244, 238, 250))
        Call Texto(X + 59, 266, "x1", 1)

        Call Caja(316, 298, 336, 26, RGB(28, 19, 34), RGB(84, 64, 40))
        Call Fuente(9, False, RGB(216, 204, 224))
        If Pocima Then
            Call Texto(326, 303, "Efecto")
        ElseIf .Grupo = 0 Then
            Call Texto(326, 303, "Daño")
        Else
            Call Texto(326, 303, "Defensa")
        End If
        Call Fuente(9, True, RGB(140, 220, 130))
        If (.Grupo = 5 And Not Pocima) Or .Maximo = 0 Then
            Call Texto(642, 303, "-", 2)
        Else
            Call Texto(642, 303, .Minimo & " - " & .Maximo, 2)
        End If

        Call Caja(316, 328, 336, 26, RGB(28, 19, 34), RGB(84, 64, 40))
        Call Fuente(9, False, RGB(216, 204, 224))
        Call Texto(326, 333, Oficio() & " necesaria")
        Call Fuente(9, True, IIf(.Skill <= Skill, RGB(140, 220, 130), RGB(240, 130, 112)))
        Call Texto(642, 333, CStr(.Skill), 2)

        Call Fila(358, "Tiempo por pieza", Duracion(.Segundos), RGB(244, 238, 250))

        Call Fuente(8, False, RGB(240, 130, 112))
        If .Skill > Skill Then
            Call Texto(484, 385, "Te faltan " & (.Skill - Skill) & " puntos de " & Oficio() & ".", 1)
        ElseIf n = 0 Then
            Call Texto(484, 385, IIf(Pocima, "Te faltan ingredientes.", "Te faltan lingotes."), 1)
        End If
    End With

    Call PintarBotones(n, IIf(Pocima, "Hacer", "Forjar"))
End Sub

Private Sub PintarBotones(ByVal n As Long, ByVal Verbo As String)
    Call Boton(316, 402, 165, 28, Verbo & " 1", n >= 1, False)
    Call Boton(487, 402, 165, 28, Verbo & " 5", n >= 5, False)
    If n > 0 Then
        Call Boton(316, 436, 336, 40, Verbo & " todo  (" & n & ")  ·  " & Duracion(n * Pieza(Elegida).Segundos), True, True)
    Else
        Call Boton(316, 436, 336, 40, Verbo & " todo", False, True)
    End If
End Sub

Private Sub Fila(ByVal Y As Long, ByVal Que As String, ByVal Valor As String, ByVal Color As Long)
    Call Caja(316, Y, 336, 25, RGB(28, 19, 34), RGB(84, 64, 40))
    Call Fuente(9, False, RGB(216, 204, 224))
    Call Texto(326, Y + 5, Que)
    Call Fuente(9, True, Color)
    Call Texto(642, Y + 5, Valor, 2)
End Sub

Private Function Duracion(ByVal s As Long) As String
    If s >= 3600 Then
        Duracion = (s \ 3600) & " h " & ((s Mod 3600) \ 60) & " min"
    ElseIf s >= 60 Then
        Duracion = (s \ 60) & " min" & IIf(s Mod 60 > 0, " " & (s Mod 60) & " s", "")
    Else
        Duracion = s & " s"
    End If
End Function

Private Sub PintarMadera(ByVal n As Long)
    Dim Basta As Boolean

    With Pieza(Elegida)
        Basta = .Hay >= .PideMineral
        Call Caja(316, 138, 56, 56, RGB(6, 3, 10), RGB(214, 170, 82))
        Call Icono(.Grh, 328, 150)
        Call Fuente(IIf(Len(.Nombre) > 28, 11, 13), True, RGB(255, 236, 190))
        Call Texto(384, 146, .Nombre)
        Call Fuente(8, False, RGB(170, 156, 182))
        Call Texto(384, 172, IIf(Costura, "Prenda", Choose(.Grupo + 1, "Arma", "Munición", "Barco", "Instrumento", "Mueble", "Útil")))

        Call Fuente(8, True, RGB(214, 170, 82))
        Call Texto(316, 208, "Materiales  (mochila y banco)")
        Call Caja(316, 226, 92, 58, RGB(12, 8, 18), IIf(Basta, RGB(112, 160, 90), RGB(170, 80, 70)))
        Call Icono(.Mineral, 346, 232)
        Call Fuente(8, True, IIf(Basta, RGB(160, 232, 146), RGB(240, 130, 112)))
        Call Texto(362, 266, Corto(.Hay) & " / " & .PideMineral, 1)
        Call Fuente(14, True, RGB(255, 206, 110))
        Call Texto(418, 242, "»")
        Call Caja(442, 226, 58, 58, RGB(12, 8, 18), RGB(214, 170, 82))
        Call Icono(.Grh, 455, 232)
        Call Fuente(8, True, RGB(244, 238, 250))
        Call Texto(471, 266, "x1", 1)

        Call Fila(298, IIf(Costura Or .Grupo = 5, "Defensa", "Daño"), IIf(.Maximo = 0, "-", .Minimo & " - " & .Maximo), RGB(140, 220, 130))
        Call Fila(328, Oficio() & " necesaria", CStr(.Skill), IIf(.Skill <= Skill, RGB(140, 220, 130), RGB(240, 130, 112)))
        Call Fila(358, "Tiempo por pieza", Duracion(.Segundos), RGB(244, 238, 250))

        Call Fuente(8, False, RGB(240, 130, 112))
        If .Skill > Skill Then
            Call Texto(484, 385, "Te faltan " & (.Skill - Skill) & " puntos de " & Oficio() & ".", 1)
        ElseIf n = 0 Then
            Call Texto(484, 385, IIf(Costura, "Te falta lana.", "Te falta madera."), 1)
        End If
    End With
    Call PintarBotones(n, "Hacer")
End Sub

Private Sub PintarMineral(ByVal n As Long)
    With Pieza(Elegida)
        Call Caja(316, 138, 56, 56, RGB(6, 3, 10), RGB(214, 170, 82))
        Call Icono(.Grh, 328, 150)
        Call Fuente(13, True, RGB(255, 236, 190))
        Call Texto(384, 146, .Nombre)
        Call Fuente(8, False, RGB(170, 156, 182))
        Call Texto(384, 172, "Lingote")

        Call Fuente(8, True, RGB(214, 170, 82))
        Call Texto(316, 208, "Materiales  (mochila y banco)")
        Call Caja(316, 226, 70, 58, RGB(12, 8, 18), IIf(.Hay >= .PideMineral, RGB(112, 160, 90), RGB(170, 80, 70)))
        Call Icono(.Mineral, 335, 232)
        Call Fuente(8, True, IIf(.Hay >= .PideMineral, RGB(160, 232, 146), RGB(240, 130, 112)))
        Call Texto(351, 266, .Hay & " / " & .PideMineral, 1)
        Call Fuente(14, True, RGB(255, 206, 110))
        Call Texto(394, 242, "»")
        Call Caja(420, 226, 58, 58, RGB(12, 8, 18), RGB(214, 170, 82))
        Call Icono(.Grh, 433, 232)
        Call Fuente(8, True, RGB(244, 238, 250))
        Call Texto(449, 266, "x1", 1)

        Call Fila(298, "Probabilidad de éxito", .Exito & " %", RGB(255, 206, 110))
        Call Fila(328, "Minería necesaria", CStr(.Skill), IIf(.Skill <= Skill, RGB(140, 220, 130), RGB(240, 130, 112)))
        Call Fila(358, "Tiempo por lingote", Duracion(.Segundos), RGB(244, 238, 250))

        Call Fuente(8, False, RGB(240, 130, 112))
        If .Skill > Skill Then
            Call Texto(484, 385, "Te faltan " & (.Skill - Skill) & " puntos de Minería.", 1)
        ElseIf n = 0 Then
            Call Texto(484, 385, "Te faltan minerales.", 1)
        End If
    End With
    Call PintarBotones(n, "Fundir")
End Sub

' ---------------- manejo ----------------

Private Sub Forjar(ByVal Cuantas As Long)
    If Elegida = 0 Or Cuantas < 1 Then Exit Sub
    If Cuantas > Posibles(Elegida) Then Exit Sub
    Call PlayWaveDS(SND_WAV_CLICK)
    Call SendData(IIf(Pocima, "CPO", IIf(Costura, "CSA", IIf(Carpinteria, "CNC", IIf(Fragua, "CFD", "CNH")))) & Pieza(Elegida).Obj & "," & Cuantas)
End Sub

Private Function Dentro(ByVal X As Single, ByVal Y As Single, ByVal Izq As Long, ByVal Arr As Long, ByVal W As Long, ByVal H As Long) As Boolean
    Dentro = X >= Izq And X < Izq + W And Y >= Arr And Y < Arr + H
End Function

' Coloca la lista segun la altura del raton en la barra
Private Sub Llevar(ByVal Y As Single)
    If NumVer <= FILAS Then Exit Sub
    Call Mover(CInt((Y - LISTA_Y) / (FILAS * ALTO_FILA - 3) * NumVer - FILAS / 2))
    Call Pintar
End Sub

Private Sub Form_Load()
    Me.Picture = LoadPicture(App.Path & "\Graficos\Ventanas\frmHerrero.jpg")
    Arrastrando = False
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim k As Integer

    If Button <> vbLeftButton Then Exit Sub
    If Dentro(X, Y, 644, 14, 20, 20) Then
        Call PlayWaveDS(SND_WAV_CLICK)
        Unload Me
        Exit Sub
    End If
    If Y < 92 Then Call Auto_Drag(Me.hWnd): Exit Sub

    For k = 0 To IIf(Fragua, -1, 5)
        If Dentro(X, Y, 12 + k * 110, 96, 106, 24) Then
            Call PlayWaveDS(SND_WAV_CLICK)
            Pestana = k
            Elegida = 0
            Call Filtrar(True)
            Call Pintar
            Exit Sub
        End If
    Next k

    If Dentro(X, Y, 20, 130, 220, 22) Then
        SoloPuedo = Not SoloPuedo
        Call Filtrar(True)
        Call Pintar
    ElseIf Dentro(X, Y, 20, LISTA_Y, 250, FILAS * ALTO_FILA) Then
        k = Primera + Int((Y - LISTA_Y) / ALTO_FILA) + 1
        If k <= NumVer Then
            Elegida = Ver(k)
            Call PlayWaveDS(SND_WAV_CLICK)
            Call Pintar
        End If
    ElseIf Dentro(X, Y, 272, LISTA_Y, 18, FILAS * ALTO_FILA) Then
        Arrastrando = True
        Call Llevar(Y)
    ElseIf Elegida > 0 Then
        If Dentro(X, Y, 316, 402, 165, 28) Then Call Forjar(1)
        If Dentro(X, Y, 487, 402, 165, 28) Then Call Forjar(5)
        If Dentro(X, Y, 316, 436, 336, 40) Then Call Forjar(Posibles(Elegida))
    End If
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    If Arrastrando Then Call Llevar(Y)
End Sub

Private Sub Form_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
    Arrastrando = False
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim k As Integer, i As Integer

    Select Case KeyCode
        Case vbKeyEscape
            Unload Me
        Case vbKeyReturn
            Call Forjar(1)
        Case vbKeyUp, vbKeyDown, vbKeyPageUp, vbKeyPageDown
            If NumVer = 0 Then Exit Sub
            For i = 1 To NumVer
                If Ver(i) = Elegida Then k = i
            Next i
            k = k + Choose(IIf(KeyCode = vbKeyUp, 1, IIf(KeyCode = vbKeyDown, 2, IIf(KeyCode = vbKeyPageUp, 3, 4))), -1, 1, -FILAS, FILAS)
            If k < 1 Then k = 1
            If k > NumVer Then k = NumVer
            Elegida = Ver(k)
            If k <= Primera Then Call Mover(k - 1)
            If k > Primera + FILAS Then Call Mover(k - FILAS)
            Call Pintar
    End Select
End Sub

Private Sub Form_Deactivate()
    On Error Resume Next     ' puede haber un aviso delante
    Me.SetFocus
End Sub
