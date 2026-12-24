Attribute VB_Name = "modPanelMisiones"
Option Explicit

' Panel de misiones dibujado sobre el juego: se despliega, se arrastra por la
' cabecera, se cierra con la X (F3 lo abre) y el clic derecho abandona.
' El servidor manda MISR (vaciar), MISP (una mision) y MISX (quitarla).
' La flecha hacia la mision seguida: se pregunta con ZQG y contesta MISF.
' Las marcas ! y ? sobre los NPC: se pregunta con ZQM y contesta MISM.

Public Const PANEL_ANCHO As Long = 224
Private Const CABECERA As Long = 24
Private Const MAX_PANEL As Integer = 5

Private Type tMisionPanel
    Id As Integer
    Nombre As String
    Lista As Boolean
    NumObj As Integer
    Texto(1 To 2) As String
    Tiene(1 To 2) As Long
    Pide(1 To 2) As Long
End Type

Private Mis(1 To MAX_PANEL) As tMisionPanel
Private NumMis As Integer

Private PanelX As Long
Private PanelY As Long
Private Plegado As Boolean
Private Cerrado As Boolean
Private Seguida As Integer          ' la de la flecha
Private DestinoX As Integer         ' 0 = sin flecha
Private DestinoY As Integer
Private ValeHay As Boolean          ' hay un vale en uso con ruta
Private ValeN As Integer            ' puntos del recorrido
Private ValeX(1 To 10) As Integer
Private ValeY(1 To 10) As Integer
Private ProximaPregunta As Long
Private MarcaNpc(1 To 10000) As Byte    ' por CharIndex: 1 = !, 2 = ?
Private ProximaMarca As Long
' Imagenes de Graficos\Quest (1 = !, 2 = ?). Si faltan, la marca se dibuja a cuadros
Private Imagen(1 To 2) As Direct3DTexture8
Private ImagenBuscada As Boolean

Private Arrastrando As Boolean
Private AgarreX As Long
Private AgarreY As Long
Private PorAbandonar As Integer
Private AbandonarHasta As Long
Private Cargado As Boolean

Private Function Fichero() As String
    Fichero = App.Path & "\Init\panel_misiones.ini"
End Function

Private Sub Cargar()
    If Cargado Then Exit Sub
    Cargado = True
    PanelX = 8: PanelY = 8
    If Dir$(Fichero) = "" Then Exit Sub
    PanelX = Val(GetVar(Fichero, "PANEL", "X"))
    PanelY = Val(GetVar(Fichero, "PANEL", "Y"))
    Plegado = (Val(GetVar(Fichero, "PANEL", "Plegado")) = 1)
    Cerrado = (Val(GetVar(Fichero, "PANEL", "Cerrado")) = 1)
End Sub

Private Sub Guardar()
    Call WriteVar(Fichero, "PANEL", "X", CStr(PanelX))
    Call WriteVar(Fichero, "PANEL", "Y", CStr(PanelY))
    Call WriteVar(Fichero, "PANEL", "Plegado", IIf(Plegado, "1", "0"))
    Call WriteVar(Fichero, "PANEL", "Cerrado", IIf(Cerrado, "1", "0"))
End Sub

' ---------------- datos del servidor ----------------

Public Sub PanelVaciar()
    NumMis = 0
    Seguida = 0
    DestinoX = 0
    ValeHay = False
    ProximaPregunta = 0
    Erase MarcaNpc
    ProximaMarca = 0
    PorAbandonar = 0
    Arrastrando = False
End Sub

Private Function Buscar(ByVal Id As Integer) As Integer
    Dim i As Integer
    For i = 1 To NumMis
        If Mis(i).Id = Id Then
            Buscar = i
            Exit Function
        End If
    Next i
End Function

' id^nombre^lista^numero de objetivos^texto^tiene^pide[^texto^tiene^pide]
Public Sub PanelPoner(ByVal Datos As String)
    Dim p() As String
    Dim M As tMisionPanel
    Dim n As Integer, i As Integer

    p = Split(Datos, "^")
    If UBound(p) < 3 Then Exit Sub
    M.Id = Val(p(0))
    M.Nombre = p(1)
    M.Lista = (Val(p(2)) = 1)
    M.NumObj = Val(p(3))
    If M.NumObj > 2 Then M.NumObj = 2
    If UBound(p) < 3 + M.NumObj * 3 Then Exit Sub
    For i = 1 To M.NumObj
        M.Texto(i) = p(1 + i * 3)
        M.Tiene(i) = Val(p(2 + i * 3))
        M.Pide(i) = Val(p(3 + i * 3))
    Next i

    n = Buscar(M.Id)
    If n = 0 Then
        If NumMis = MAX_PANEL Then Exit Sub
        NumMis = NumMis + 1
        n = NumMis
        Seguida = M.Id
        ProximaPregunta = 0
    End If
    Mis(n) = M
End Sub

Public Sub PanelQuitar(ByVal Id As Integer)
    Dim i As Integer, n As Integer
    n = Buscar(Id)
    If n = 0 Then Exit Sub
    For i = n To NumMis - 1
        Mis(i) = Mis(i + 1)
    Next i
    NumMis = NumMis - 1
    If Seguida = Id Then
        If NumMis > 0 Then Seguida = Mis(1).Id Else Seguida = 0
        DestinoX = 0
        ProximaPregunta = 0
    End If
End Sub

Public Function MisionSeguida() As Integer
    MisionSeguida = Seguida
End Function

' x^y de la casilla a la que ir
' La flecha de un vale de viaje: se ve aunque el panel este cerrado y tapa la de la mision
Public Sub PanelVale(ByVal Datos As String)
    Dim X As Integer
    ValeN = 0
    Do While ValeN < 10
        X = Val(ReadField(ValeN * 2 + 1, Datos, 94))
        If X = 0 Then Exit Do
        ValeN = ValeN + 1
        ValeX(ValeN) = X
        ValeY(ValeN) = Val(ReadField(ValeN * 2, Datos, 94))     ' campos 2n-1 y 2n
    Loop
    ValeHay = (ValeN > 0)
End Sub

Public Sub PanelDestino(ByVal Datos As String)
    DestinoX = Val(ReadField(1, Datos, 94))
    DestinoY = Val(ReadField(2, Datos, 94))
End Sub

' char^marca^char^marca^  (vacio = ninguna)
Public Sub PanelMarcas(ByVal Datos As String)
    Dim p() As String
    Dim i As Integer, C As Long

    Erase MarcaNpc
    p = Split(Datos, "^")
    For i = 0 To UBound(p) - 1 Step 2
        C = Val(p(i))
        If C >= 1 And C <= 10000 Then MarcaNpc(C) = Val(p(i + 1))
    Next i
End Sub

' ---------------- medidas y raton ----------------

Private Function AltoMision(ByVal i As Integer) As Long
    AltoMision = 24 + Mis(i).NumObj * 22
End Function

Private Function AltoPanel() As Long
    Dim i As Integer
    AltoPanel = CABECERA
    If Plegado Then Exit Function
    For i = 1 To NumMis
        AltoPanel = AltoPanel + AltoMision(i)
    Next i
End Function

' No deja que se salga del area de juego
Private Sub Ajustar(ByVal AreaW As Long, ByVal AreaH As Long)
    If PanelX > AreaW - PANEL_ANCHO Then PanelX = AreaW - PANEL_ANCHO
    If PanelY > AreaH - AltoPanel() Then PanelY = AreaH - AltoPanel()
    If PanelX < 0 Then PanelX = 0
    If PanelY < 0 Then PanelY = 0
End Sub

Private Function Visible() As Boolean
    Cargar
    Visible = (NumMis > 0) And Not Cerrado
End Function

Public Function PanelDentro(ByVal X As Long, ByVal Y As Long) As Boolean
    If Not Visible() Then Exit Function
    PanelDentro = (X >= PanelX And X < PanelX + PANEL_ANCHO And Y >= PanelY And Y < PanelY + AltoPanel())
End Function

' Boton pulsado sobre el juego. True si era para el panel.
Public Function PanelBoton(ByVal X As Long, ByVal Y As Long, ByVal Boton As Integer) As Boolean
    Dim i As Integer
    Dim Arriba As Long

    If Not PanelDentro(X, Y) Then Exit Function
    PanelBoton = True

    If Y < PanelY + CABECERA Then
        If Boton <> 1 Then Exit Function
        If X < PanelX + 24 Then
            Cerrado = True
            Guardar
        ElseIf X >= PanelX + PANEL_ANCHO - 28 Then
            Plegado = Not Plegado
            Guardar
        Else
            Arrastrando = True
            AgarreX = X - PanelX
            AgarreY = Y - PanelY
        End If
        Exit Function
    End If

    Arriba = PanelY + CABECERA
    For i = 1 To NumMis
        If Y >= Arriba And Y < Arriba + AltoMision(i) Then
            If Boton = 1 Then
                Seguida = Mis(i).Id
                PorAbandonar = 0
                DestinoX = 0
                ProximaPregunta = 0
            ElseIf PorAbandonar = Mis(i).Id And GetTickCount < AbandonarHasta Then
                PorAbandonar = 0
                Call SendData("ZQX" & Mis(i).Id)
            Else
                ' segundo clic derecho para confirmar, sin parar el juego
                PorAbandonar = Mis(i).Id
                AbandonarHasta = GetTickCount + 3000
            End If
            Exit Function
        End If
        Arriba = Arriba + AltoMision(i)
    Next i
End Function

Public Sub PanelMover(ByVal X As Long, ByVal Y As Long, ByVal AreaW As Long, ByVal AreaH As Long)
    If Not Arrastrando Then Exit Sub
    PanelX = X - AgarreX
    PanelY = Y - AgarreY
    Ajustar AreaW, AreaH
End Sub

Public Sub PanelSoltar()
    If Not Arrastrando Then Exit Sub
    Arrastrando = False
    Guardar
End Sub

Public Sub PanelAbrir()
    Cargar
    Cerrado = False
    Plegado = False
    Guardar
End Sub

' ---------------- dibujo ----------------

Private Sub Caja(ByVal X As Long, ByVal Y As Long, ByVal W As Long, ByVal H As Long, ByVal Color As Long)
    Dim v(3) As TLVERTEX
    Dim i As Long
    If W <= 0 Or H <= 0 Then Exit Sub
    For i = 0 To 3
        v(i).X = X + (i And 1) * W
        v(i).Y = Y + (i \ 2) * H
        v(i).rhw = 1
        v(i).Color = Color
    Next i
    DirectDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, v(0), Len(v(0))
End Sub

' Para rellenar sin textura: el color y la transparencia salen del vertice
Private Sub SinTextura(ByVal Activo As Boolean)
    With DirectDevice
        If Activo Then
            .SetTexture 0, Nothing
            .SetTextureStageState 0, D3DTSS_COLOROP, D3DTOP_SELECTARG2
            .SetTextureStageState 0, D3DTSS_ALPHAOP, D3DTOP_SELECTARG2
            .SetTextureStageState 0, D3DTSS_ALPHAARG2, D3DTA_DIFFUSE
        Else
            .SetTextureStageState 0, D3DTSS_COLOROP, D3DTOP_MODULATE
            .SetTextureStageState 0, D3DTSS_ALPHAOP, D3DTOP_MODULATE
            .SetTextureStageState 0, D3DTSS_ALPHAARG2, D3DTA_TFACTOR
        End If
    End With
End Sub

' Rastro de puntas que avanzan del personaje hasta el destino
' Las puntas del vale, repartidas a lo largo del recorrido que manda el servidor
Private Sub FlechasRuta(ByVal AreaW As Long, ByVal AreaH As Long)
    Const PASO As Single = 30
    Const INICIO As Single = 36
    Dim cx As Single, cy As Single, ax As Single, ay As Single, bx As Single, by_ As Single
    Dim dx As Single, dy As Single, X As Single, Y As Single
    Dim Largo As Single, Total As Single, Hecho As Single, D As Single, Alfa As Single
    Dim i As Integer

    cx = ((AreaW / 32) \ 2) * 32 + 16
    cy = ((AreaH / 32) \ 2) * 32

    ax = cx: ay = cy
    For i = 1 To ValeN
        bx = cx + (ValeX(i) - UserPos.X) * 32: by_ = cy + (ValeY(i) - UserPos.Y) * 32
        Total = Total + Sqr((bx - ax) * (bx - ax) + (by_ - ay) * (by_ - ay))
        ax = bx: ay = by_
    Next i
    If Total < 80 Then Exit Sub

    D = INICIO + (GetTickCount Mod 700) / 700 * PASO
    ax = cx: ay = cy
    For i = 1 To ValeN
        bx = cx + (ValeX(i) - UserPos.X) * 32: by_ = cy + (ValeY(i) - UserPos.Y) * 32
        Largo = Sqr((bx - ax) * (bx - ax) + (by_ - ay) * (by_ - ay))
        If Largo > 0 Then
            dx = (bx - ax) / Largo: dy = (by_ - ay) / Largo
            Do While D < Hecho + Largo And D < Total - 20
                X = ax + dx * (D - Hecho)
                Y = ay + dy * (D - Hecho)
                If X >= -16 And Y >= -16 And X <= AreaW + 16 And Y <= AreaH + 16 Then
                    Alfa = 255
                    If (D - INICIO) * 9 < Alfa Then Alfa = (D - INICIO) * 9
                    If (Total - 20 - D) * 9 < Alfa Then Alfa = (Total - 20 - D) * 9
                    If Alfa < 0 Then Alfa = 0
                    Punta X, Y, dx, dy, 12, D3DColorARGB(Alfa, 30, 20, 0)
                    Punta X, Y, dx, dy, 9, D3DColorARGB(Alfa, 255, 205, 60)
                End If
                D = D + PASO
            Loop
        End If
        Hecho = Hecho + Largo
        ax = bx: ay = by_
    Next i
End Sub

Private Sub Flechas(ByVal AreaW As Long, ByVal AreaH As Long, ByVal HaciaX As Integer, ByVal HaciaY As Integer)
    Const PASO As Single = 30
    Const INICIO As Single = 36
    Dim cx As Single, cy As Single, dx As Single, dy As Single
    Dim X As Single, Y As Single
    Dim Largo As Single, Fin As Single, D As Single, Alfa As Single

    ' el personaje siempre esta en la casilla central
    cx = ((AreaW / 32) \ 2) * 32 + 16
    cy = ((AreaH / 32) \ 2) * 32
    dx = (HaciaX - UserPos.X) * 32
    dy = (HaciaY - UserPos.Y) * 32
    Largo = Sqr(dx * dx + dy * dy)
    If Largo < 80 Then Exit Sub     ' ya esta al lado
    dx = dx / Largo: dy = dy / Largo
    Fin = Largo - 20

    D = INICIO + (GetTickCount Mod 700) / 700 * PASO
    Do While D < Fin
        X = cx + dx * D
        Y = cy + dy * D
        ' lo que queda fuera de la pantalla no se dibuja
        If X < -16 Or Y < -16 Or X > AreaW + 16 Or Y > AreaH + 16 Then Exit Do
        ' aparecen junto al personaje y se apagan al llegar
        Alfa = 255
        If (D - INICIO) * 9 < Alfa Then Alfa = (D - INICIO) * 9
        If (Fin - D) * 9 < Alfa Then Alfa = (Fin - D) * 9
        If Alfa < 0 Then Alfa = 0
        Punta X, Y, dx, dy, 12, D3DColorARGB(Alfa, 30, 20, 0)
        Punta X, Y, dx, dy, 9, D3DColorARGB(Alfa, 255, 205, 60)
        D = D + PASO
    Loop
End Sub

' Una punta de flecha en X,Y mirando hacia (dx, dy)
Private Sub Punta(ByVal X As Single, ByVal Y As Single, ByVal dx As Single, ByVal dy As Single, ByVal T As Single, ByVal Color As Long)
    Dim v(3) As TLVERTEX
    Dim i As Long

    v(0).X = X - dx * T + dy * T: v(0).Y = Y - dy * T - dx * T        ' ala
    v(1).X = X + dx * T: v(1).Y = Y + dy * T                          ' pico
    v(2).X = X - dx * T * 0.3: v(2).Y = Y - dy * T * 0.3              ' hendidura
    v(3).X = X - dx * T - dy * T: v(3).Y = Y - dy * T + dx * T        ' otra ala
    For i = 0 To 3
        v(i).rhw = 1
        v(i).Color = Color
    Next i
    DirectDevice.DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, v(0), Len(v(0))
End Sub

' Se llama al dibujar cada personaje; X es el centro e Y el borde de arriba de la marca
Public Sub DibujarMarca(ByVal CharIndex As Long, ByVal X As Long, ByVal Y As Long)
    Dim Dibujo As Variant
    Dim Color As Long

    If MarcaNpc(CharIndex) = 0 Then Exit Sub
    Y = Y + Abs((GetTickCount \ 90) Mod 8 - 4)   ' sube y baja un poco

    If Not ImagenBuscada Then CargarImagenes
    If Not Imagen(MarcaNpc(CharIndex)) Is Nothing Then
        PintarImagen Imagen(MarcaNpc(CharIndex)), X - 8, Y + 12
        Exit Sub
    End If

    If MarcaNpc(CharIndex) = 1 Then
        Dibujo = Array(".##.", ".##.", ".##.", ".##.", ".##.", "....", ".##.", ".##.")
        Color = D3DColorARGB(255, 255, 205, 40)
    Else
        Dibujo = Array(".###.", "##.##", "...##", "..##.", "..##.", ".....", "..##.", "..##.")
        Color = D3DColorARGB(255, 110, 230, 90)
    End If
    X = X - Len(Dibujo(0)) * 3 \ 2

    SinTextura True
    Pintar Dibujo, X, Y, 1, D3DColorARGB(255, 20, 12, 0)     ' borde
    Pintar Dibujo, X, Y, 0, Color
    SinTextura False
End Sub

' Las imagenes miden 16x18: caben arriba a la izquierda de una textura de 32x32
Private Sub CargarImagenes()
    Dim Nombres As Variant
    Dim Datos() As Byte
    Dim Fichero As String
    Dim i As Integer, F As Integer

    ImagenBuscada = True
    Nombres = Array("exclamation-gold", "question-gold")
    For i = 1 To 2
        Fichero = App.Path & "\Graficos\Quest\" & Nombres(i - 1) & ".png"
        If Dir$(Fichero) <> "" Then
            F = FreeFile
            Open Fichero For Binary Access Read As #F
                ReDim Datos(0 To LOF(F) - 1)
                Get #F, , Datos
            Close #F
            Set Imagen(i) = DirectD3D8.CreateTextureFromFileInMemoryEx(DirectDevice, Datos(0), UBound(Datos) + 1, _
                32, 32, 1, 0, D3DFMT_A8R8G8B8, D3DPOOL_MANAGED, D3DX_FILTER_NONE, _
                D3DX_FILTER_NONE, ByVal 0, ByVal 0, ByVal 0)
        End If
    Next i
End Sub

' A su tamano, 16x18
Private Sub PintarImagen(Textura As Direct3DTexture8, ByVal X As Long, ByVal Y As Long)
    Dim v(3) As TLVERTEX
    Dim i As Long

    For i = 0 To 3
        v(i).X = X - 0.5 + (i And 1) * 16
        v(i).Y = Y - 0.5 + (i \ 2) * 18
        v(i).tu = (i And 1) * 0.5
        v(i).tv = (i \ 2) * 18 / 32
        v(i).rhw = 1
        v(i).Color = -1
    Next i
    With DirectDevice
        .SetTexture 0, Textura
        .SetTextureStageState 0, D3DTSS_ALPHAARG2, D3DTA_DIFFUSE
        .DrawPrimitiveUP D3DPT_TRIANGLESTRIP, 2, v(0), Len(v(0))
        .SetTextureStageState 0, D3DTSS_ALPHAARG2, D3DTA_TFACTOR
    End With
End Sub

Private Sub Pintar(Dibujo As Variant, ByVal X As Long, ByVal Y As Long, ByVal Borde As Long, ByVal Color As Long)
    Dim f As Integer, c As Integer
    For f = 0 To UBound(Dibujo)
        For c = 1 To Len(Dibujo(f))
            If Mid$(Dibujo(f), c, 1) = "#" Then Caja X + (c - 1) * 3 - Borde * 2, Y + f * 3 - Borde * 2, 3 + Borde * 4, 3 + Borde * 4, Color
        Next c
    Next f
End Sub

Private Function Corto(ByVal S As String, ByVal Largo As Integer) As String
    If Len(S) > Largo Then Corto = Left$(S, Largo - 2) & ".." Else Corto = S
End Function

Public Sub DibujarPanelMisiones(ByVal AreaW As Long, ByVal AreaH As Long)
    Dim i As Integer, k As Integer
    Dim Y As Long, Ancho As Long, Alto As Long
    Dim Cuenta As String

    ' las marcas se piden aunque no haya panel: un personaje nuevo tambien las ve
    If GetTickCount >= ProximaMarca Then
        ProximaMarca = GetTickCount + 2000
        Call SendData("ZQM")
    End If

    If ValeHay Then
        SinTextura True
        FlechasRuta AreaW, AreaH
        SinTextura False
    End If

    If Not Visible() Then Exit Sub
    Ajustar AreaW, AreaH
    Alto = AltoPanel()

    ' con el panel cerrado no se llega aqui: tampoco hay flecha
    If Seguida > 0 And GetTickCount >= ProximaPregunta Then
        ProximaPregunta = GetTickCount + 1000
        Call SendData("ZQG" & Seguida)
    End If

    ' cajas primero y letras despues
    SinTextura True
    If DestinoX > 0 And Not ValeHay Then Flechas AreaW, AreaH, DestinoX, DestinoY
    Caja PanelX, PanelY, PANEL_ANCHO, Alto, D3DColorARGB(225, 24, 20, 17)
    Caja PanelX, PanelY, PANEL_ANCHO, 1, D3DColorARGB(255, 196, 154, 72)
    Caja PanelX, PanelY + Alto - 1, PANEL_ANCHO, 1, D3DColorARGB(255, 196, 154, 72)
    Caja PanelX, PanelY, 1, Alto, D3DColorARGB(255, 196, 154, 72)
    Caja PanelX + PANEL_ANCHO - 1, PanelY, 1, Alto, D3DColorARGB(255, 196, 154, 72)
    If Not Plegado Then
        Caja PanelX + 1, PanelY + CABECERA - 1, PANEL_ANCHO - 2, 1, D3DColorARGB(255, 110, 88, 44)
        Y = PanelY + CABECERA
        For i = 1 To NumMis
            If Mis(i).Id = Seguida Then
                Caja PanelX + 2, Y + 2, PANEL_ANCHO - 4, AltoMision(i) - 3, D3DColorARGB(60, 196, 154, 72)
                Caja PanelX + 3, Y + 3, 3, AltoMision(i) - 5, D3DColorARGB(255, 214, 170, 80)
            End If
            For k = 1 To Mis(i).NumObj
                Caja PanelX + 12, Y + 18 + (k - 1) * 22 + 15, PANEL_ANCHO - 24, 4, D3DColorARGB(255, 6, 6, 6)
                If Mis(i).Pide(k) > 0 Then
                    Ancho = (PANEL_ANCHO - 24) * Mis(i).Tiene(k) / Mis(i).Pide(k)
                    If Mis(i).Tiene(k) >= Mis(i).Pide(k) Then
                        Caja PanelX + 12, Y + 18 + (k - 1) * 22 + 15, Ancho, 4, D3DColorARGB(255, 96, 190, 80)
                    Else
                        Caja PanelX + 12, Y + 18 + (k - 1) * 22 + 15, Ancho, 4, D3DColorARGB(255, 196, 154, 72)
                    End If
                End If
            Next k
            Y = Y + AltoMision(i)
        Next i
    End If
    SinTextura False

    Texto.Engine_Text_Draw PanelX + 9, PanelY + 5, "x", D3DColorXRGB(210, 214, 230)
    Texto.Engine_Text_Draw PanelX + 28, PanelY + 5, "Misiones", D3DColorXRGB(250, 214, 90)
    Texto.Engine_Text_Draw PanelX + PANEL_ANCHO - 18, PanelY + 5, IIf(Plegado, ">", "v"), D3DColorXRGB(210, 214, 230)
    If Plegado Then Exit Sub

    Y = PanelY + CABECERA
    For i = 1 To NumMis
        If PorAbandonar = Mis(i).Id And GetTickCount < AbandonarHasta Then
            Texto.Engine_Text_Draw PanelX + 12, Y + 3, "Clic derecho: abandonar", D3DColorXRGB(255, 120, 100)
        Else
            Texto.Engine_Text_Draw PanelX + 12, Y + 3, Corto(Mis(i).Nombre, 28), D3DColorXRGB(255, 255, 255)
        End If
        For k = 1 To Mis(i).NumObj
            Cuenta = Mis(i).Tiene(k) & "/" & Mis(i).Pide(k)
            Texto.Engine_Text_Draw PanelX + 12, Y + 18 + (k - 1) * 22, Corto(Mis(i).Texto(k), 24), D3DColorXRGB(196, 190, 176)
            Texto.Engine_Text_Draw PanelX + PANEL_ANCHO - 12 - Len(Cuenta) * 7, Y + 18 + (k - 1) * 22, Cuenta, D3DColorXRGB(255, 255, 255)
        Next k
        Y = Y + AltoMision(i)
    Next i
End Sub
