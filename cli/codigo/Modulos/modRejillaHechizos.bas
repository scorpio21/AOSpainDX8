Attribute VB_Name = "modRejillaHechizos"
' Rejilla de iconos de la ventana de hechizos. La lista hlst sigue guardando
' nombres y seleccion (la usan Lanzar, Info y la barra espaciadora), pero no se ve.
' Los iconos van dentro del ejecutable (hechizos.res, recurso BITMAP 1000 + numero de
' Hechizos.dat; se genera con Herramientas\generar_iconos_res.py). Si hay un
' Graficos\Hechizos\h<numero>.bmp, manda sobre el del ejecutable.
' Los hechizos se ordenan arrastrandolos. La casilla 36 (un personaje lleva 35 como
' mucho) es un candado: cerrado, no se puede arrastrar.
Option Explicit

Public Const HECHIZO_LADO As Integer = 30
Private Const COLUMNAS As Integer = 6
Private Const CASILLAS As Integer = 36
Private Const MAX_ICONO As Integer = 200

Private Const CASILLA_CANDADO As Integer = 36
Private Const RECURSO_BASE As Integer = 1000
Private Const UMBRAL As Long = 4            ' pixeles que hay que mover para que sea un arrastre

Private Type ICONINFO
    fIcon As Long
    xHotspot As Long
    yHotspot As Long
    hbmMask As Long
    hbmColor As Long
End Type

Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function CreateIconIndirect Lib "user32" (piconinfo As ICONINFO) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function CreateBitmap Lib "gdi32" (ByVal nWidth As Long, ByVal nHeight As Long, ByVal nPlanes As Long, ByVal nBitCount As Long, lpBits As Any) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Private Iconos(1 To MAX_ICONO) As Object
Public RejillaCandado As Boolean

Private Pulsada As Integer                  ' casilla donde se pulso (0 = nada que arrastrar)
Private InicioX As Single
Private InicioY As Single
Private Arrastrando As Boolean
Private HechizoArrastrado As Integer
Private hCursorHechizo As Long

' Casilla (1 a 36) bajo el punto, o 0 si cae fuera
Public Function CasillaHechizo(ByVal X As Single, ByVal Y As Single) As Integer
    If X < 0 Or Y < 0 Then Exit Function
    If X >= COLUMNAS * HECHIZO_LADO Or Y >= COLUMNAS * HECHIZO_LADO Then Exit Function
    CasillaHechizo = Int(Y / HECHIZO_LADO) * COLUMNAS + Int(X / HECHIZO_LADO) + 1
End Function

Public Sub RejillaPintarCasilla(ByVal pic As PictureBox, ByVal Casilla As Integer, ByVal Hechizo As Integer, ByVal Elegida As Integer)
    Dim X As Integer, Y As Integer
    Dim Icono As Object

    If Casilla < 1 Or Casilla > CASILLAS Then Exit Sub
    If Casilla = CASILLA_CANDADO Then
        PintarCandado pic
        Exit Sub
    End If
    X = ((Casilla - 1) Mod COLUMNAS) * HECHIZO_LADO
    Y = ((Casilla - 1) \ COLUMNAS) * HECHIZO_LADO

    pic.Line (X, Y)-(X + HECHIZO_LADO - 1, Y + HECHIZO_LADO - 1), vbBlack, BF
    If Hechizo > 0 Then
        Set Icono = IconoHechizo(Hechizo)
        If Icono Is Nothing Then
            ' Sin dibujo: al menos el numero, para saber que hay un hechizo
            pic.ForeColor = vbWhite
            pic.CurrentX = X + 8
            pic.CurrentY = Y + 8
            pic.Print Hechizo
        Else
            pic.PaintPicture Icono, X + 1, Y + 1
        End If
    Else
        pic.Line (X + 1, Y + 1)-(X + HECHIZO_LADO - 2, Y + HECHIZO_LADO - 2), RGB(60, 50, 35), B
    End If
    If Casilla = Elegida Then
        pic.Line (X, Y)-(X + HECHIZO_LADO - 1, Y + HECHIZO_LADO - 1), RGB(232, 190, 80), B
    End If
End Sub

Public Sub RejillaPintar(ByVal pic As PictureBox, ByVal lst As ListBox)
    Dim i As Integer
    For i = 1 To CASILLAS
        RejillaPintarCasilla pic, i, HechizoEn(i, lst), lst.ListIndex + 1
    Next i
End Sub

Public Sub RejillaClick(ByVal pic As PictureBox, ByVal lst As ListBox, ByVal X As Single, ByVal Y As Single)
    Dim Casilla As Integer, Antes As Integer

    Casilla = CasillaHechizo(X, Y)
    If Casilla = CASILLA_CANDADO Then
        RejillaCandado = Not RejillaCandado
        PintarCandado pic
        Exit Sub
    End If
    If Casilla = 0 Or Casilla > lst.ListCount Then Exit Sub
    Antes = lst.ListIndex + 1
    lst.ListIndex = Casilla - 1
    If Antes > 0 Then RejillaPintarCasilla pic, Antes, HechizoEn(Antes, lst), Casilla
    RejillaPintarCasilla pic, Casilla, HechizoEn(Casilla, lst), Casilla
End Sub

' Numero del hechizo que hay en la casilla, o 0 si esta vacia
Private Function HechizoEn(ByVal Casilla As Integer, ByVal lst As ListBox) As Integer
    If Casilla > lst.ListCount Or Casilla > UBound(UserHechizos) Then Exit Function
    HechizoEn = UserHechizos(Casilla)
End Function

Private Function IconoHechizo(ByVal Hechizo As Integer) As Object
    Dim Fichero As String

    If Hechizo < 1 Or Hechizo > MAX_ICONO Then Exit Function
    If Iconos(Hechizo) Is Nothing Then
        Fichero = DirGraficos() & "Hechizos\h" & Hechizo & ".bmp"
        ' Sin recurso para ese numero (o bmp estropeado) se queda en Nothing
        On Error Resume Next
        If Len(Dir$(Fichero)) > 0 Then
            Set Iconos(Hechizo) = LoadPicture(Fichero)
        Else
            Set Iconos(Hechizo) = LoadResPicture(RECURSO_BASE + Hechizo, vbResBitmap)
        End If
        On Error GoTo 0
    End If
    Set IconoHechizo = Iconos(Hechizo)
End Function

Public Sub RejillaPulsar(ByVal Button As Integer, ByVal X As Single, ByVal Y As Single, ByVal lst As ListBox)
    Dim Casilla As Integer

    Terminar
    If Button <> vbLeftButton Or RejillaCandado Then Exit Sub
    Casilla = CasillaHechizo(X, Y)
    If Casilla = 0 Or Casilla = CASILLA_CANDADO Then Exit Sub
    HechizoArrastrado = HechizoEn(Casilla, lst)
    If HechizoArrastrado = 0 Then Exit Sub
    Pulsada = Casilla
    InicioX = X
    InicioY = Y
End Sub

' Mientras se mueve con el boton pulsado. Devuelve True si se esta arrastrando.
Public Function RejillaMover(ByVal Button As Integer, ByVal X As Single, ByVal Y As Single) As Boolean
    If Pulsada = 0 Or (Button And vbLeftButton) = 0 Then Exit Function
    If Not Arrastrando Then
        If Abs(X - InicioX) < UMBRAL And Abs(Y - InicioY) < UMBRAL Then Exit Function
        Arrastrando = True
        hCursorHechizo = CrearCursor(HechizoArrastrado)
    End If
    ' Con el boton pulsado Windows no repone el cursor, asi que basta con fijarlo aqui
    If hCursorHechizo <> 0 Then SetCursor hCursorHechizo
    RejillaMover = True
End Function

' Al soltar. Devuelve True si hay que pedir al servidor que cambie Origen y Destino.
' Si no fue un arrastre, FueArrastre queda en False y se trata como un clic.
Public Function RejillaSoltar(ByVal X As Single, ByVal Y As Single, ByVal pic As PictureBox, ByVal lst As ListBox, _
                              ByRef Origen As Integer, ByRef Destino As Integer, ByRef FueArrastre As Boolean) As Boolean
    Dim Antes As Integer

    FueArrastre = Arrastrando
    Origen = Pulsada
    Destino = CasillaHechizo(X, Y)
    Terminar
    If Not FueArrastre Then Exit Function
    If Destino = 0 Or Destino = CASILLA_CANDADO Or Destino = Origen Or Destino > lst.ListCount Then Exit Function

    ' La seleccion va con el hechizo arrastrado. El dibujo lo cambia la respuesta del servidor.
    Antes = lst.ListIndex + 1
    lst.ListIndex = Destino - 1
    If Antes > 0 Then RejillaPintarCasilla pic, Antes, HechizoEn(Antes, lst), Destino
    RejillaPintarCasilla pic, Destino, HechizoEn(Destino, lst), Destino
    RejillaSoltar = True
End Function

Public Function RejillaCursor() As Long
    RejillaCursor = hCursorHechizo
End Function

Private Sub Terminar()
    Arrastrando = False
    Pulsada = 0
    If hCursorHechizo <> 0 Then
        DestroyIcon hCursorHechizo
        hCursorHechizo = 0
    End If
End Sub

' Cursor con el dibujo del hechizo (28x28, opaco)
Private Function CrearCursor(ByVal Hechizo As Integer) As Long
    Dim Icono As Object
    Dim Ceros(0 To 111) As Byte             ' mascara de 28x28 a 1 bit: todo opaco
    Dim Info As ICONINFO

    Set Icono = IconoHechizo(Hechizo)
    If Icono Is Nothing Then Exit Function
    Info.fIcon = 0
    Info.xHotspot = 14
    Info.yHotspot = 14
    Info.hbmMask = CreateBitmap(28, 28, 1, 1, Ceros(0))
    Info.hbmColor = Icono.Handle
    CrearCursor = CreateIconIndirect(Info)
    DeleteObject Info.hbmMask
End Function

Private Sub PintarCandado(ByVal pic As PictureBox)
    Dim X As Integer, Y As Integer
    Dim Color As Long

    X = 5 * HECHIZO_LADO
    Y = 5 * HECHIZO_LADO
    pic.Line (X, Y)-(X + HECHIZO_LADO - 1, Y + HECHIZO_LADO - 1), vbBlack, BF
    If RejillaCandado Then
        Color = RGB(232, 190, 80)
        ' arco cerrado: las dos patas entran en el cuerpo
        pic.Line (X + 10, Y + 7)-(X + 20, Y + 9), Color, BF
        pic.Line (X + 9, Y + 9)-(X + 11, Y + 15), Color, BF
        pic.Line (X + 19, Y + 9)-(X + 21, Y + 15), Color, BF
    Else
        Color = RGB(130, 130, 140)
        ' arco abierto: levantado y con la pata derecha suelta
        pic.Line (X + 10, Y + 3)-(X + 20, Y + 5), Color, BF
        pic.Line (X + 9, Y + 5)-(X + 11, Y + 15), Color, BF
        pic.Line (X + 19, Y + 5)-(X + 21, Y + 9), Color, BF
    End If
    pic.Line (X + 7, Y + 15)-(X + 23, Y + 25), Color, BF
    pic.Line (X + 14, Y + 18)-(X + 16, Y + 22), vbBlack, BF
End Sub
