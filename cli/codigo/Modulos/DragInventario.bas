Attribute VB_Name = "DragInventario"
Option Explicit

' Arrastrar y soltar del inventario: a otra casilla la mueve, a la pantalla del juego la tira.
' Mientras se arrastra, el cursor es el dibujo del objeto.

Public Enum eSoltar
    soltarNada = 0
    soltarMover = 1
    soltarTirar = 2
End Enum

Private Type POINTAPI
    X As Long
    Y As Long
End Type

Private Type ICONINFO
    fIcon As Long
    xHotspot As Long
    yHotspot As Long
    hbmMask As Long
    hbmColor As Long
End Type

Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
Private Declare Function WindowFromPoint Lib "user32" (ByVal X As Long, ByVal Y As Long) As Long
Private Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Private Declare Function CreateIconIndirect Lib "user32" (piconinfo As ICONINFO) As Long
Private Declare Function DestroyIcon Lib "user32" (ByVal hIcon As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hdc As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Private Declare Function CreateBitmap Lib "gdi32" (ByVal nWidth As Long, ByVal nHeight As Long, ByVal nPlanes As Long, ByVal nBitCount As Long, lpBits As Any) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hdc As Long, ByVal hObject As Long) As Long
Private Declare Function SetBkColor Lib "gdi32" (ByVal hdc As Long, ByVal crColor As Long) As Long
Private Declare Function PatBlt Lib "gdi32" (ByVal hdc As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal dwRop As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long

Private Const UMBRAL As Long = 4            ' pixeles que hay que mover para que sea un arrastre

Private SlotOrigen As Integer
Private InicioX As Single
Private InicioY As Single
Private Arrastrando As Boolean
Private hCursorObjeto As Long

' Casilla del inventario bajo un punto de picInv (0 si no hay ninguna)
Public Function CasillaEn(ByVal X As Single, ByVal Y As Single) As Integer
    Dim Casilla As Integer
    If X < 0 Or Y < 0 Or X >= XCantItems * 32 Then Exit Function
    Casilla = Int(X / 32) + 1 + Int(Y / 32) * XCantItems + OffsetDelInv
    If Casilla >= 1 And Casilla <= MAX_INVENTORY_SLOTS Then CasillaEn = Casilla
End Function

Public Sub ArrastrePulsar(ByVal Button As Integer, ByVal X As Single, ByVal Y As Single)
    Terminar
    If Button <> vbLeftButton Then Exit Sub
    SlotOrigen = CasillaEn(X, Y)
    If SlotOrigen > 0 Then
        If UserInventory(SlotOrigen).GrhIndex <= 0 Then SlotOrigen = 0
    End If
    InicioX = X
    InicioY = Y
End Sub

Public Sub ArrastreMover(ByVal Button As Integer, ByVal X As Single, ByVal Y As Single, ByVal Pic As PictureBox)
    If SlotOrigen = 0 Or (Button And vbLeftButton) = 0 Then Exit Sub
    If Not Arrastrando Then
        If Abs(X - InicioX) < UMBRAL And Abs(Y - InicioY) < UMBRAL Then Exit Sub
        Arrastrando = True
        hCursorObjeto = CrearCursor(UserInventory(SlotOrigen).GrhIndex, Pic)
    End If
    ' Con el boton pulsado Windows no repone el cursor, asi que basta con fijarlo aqui
    If hCursorObjeto <> 0 Then SetCursor hCursorObjeto
End Sub

' Al soltar. Devuelve que hay que hacer, o soltarNada si fue un clic normal o se solto fuera.
Public Function ArrastreSoltar(ByVal X As Single, ByVal Y As Single, ByVal hWndInventario As Long, _
                               ByVal hWndJuego As Long, ByRef Origen As Integer, ByRef Destino As Integer, _
                               ByRef FueArrastre As Boolean) As eSoltar
    Dim P As POINTAPI
    Dim Debajo As Long

    FueArrastre = Arrastrando
    Origen = SlotOrigen
    If Arrastrando Then
        GetCursorPos P
        Debajo = WindowFromPoint(P.X, P.Y)
        If Debajo = hWndJuego Then
            ArrastreSoltar = soltarTirar
        ElseIf Debajo = hWndInventario Then
            Destino = CasillaEn(X, Y)
            If Destino > 0 And Destino <> Origen Then ArrastreSoltar = soltarMover
        End If
    End If
    Terminar
End Function

Private Sub Terminar()
    Arrastrando = False
    SlotOrigen = 0
    If hCursorObjeto <> 0 Then
        DestroyIcon hCursorObjeto
        hCursorObjeto = 0
    End If
End Sub

' Cursor de 32x32 con el dibujo del objeto; el negro queda transparente
Private Function CrearCursor(ByVal GrhIndex As Integer, ByVal Pic As PictureBox) As Long
    Dim Frame As Long
    Dim dcColor As Long, dcMascara As Long
    Dim bmpColor As Long, bmpMascara As Long
    Dim antColor As Long, antMascara As Long
    Dim Origen As RECT, Dest As RECT
    Dim Info As ICONINFO

    If GrhIndex <= 0 Or GrhIndex > GrhCount Then Exit Function
    Frame = GrhData(GrhIndex).Frames(1)
    If Frame <= 0 Or Frame > GrhCount Then Exit Function
    With Origen
        .Left = GrhData(Frame).sx
        .Top = GrhData(Frame).sy
        .Right = .Left + GrhData(Frame).pixelWidth
        .Bottom = .Top + GrhData(Frame).pixelHeight
    End With
    Dest.Right = 32
    Dest.Bottom = 32

    dcColor = CreateCompatibleDC(Pic.hdc)
    bmpColor = CreateCompatibleBitmap(Pic.hdc, 32, 32)
    antColor = SelectObject(dcColor, bmpColor)
    PatBlt dcColor, 0, 0, 32, 32, vbBlackness
    DrawGrhtoHdc Pic.hWnd, dcColor, GrhIndex, Origen, Dest

    ' Al copiar a un mapa de 1 bit, el color de fondo (negro) se vuelve blanco: transparente
    dcMascara = CreateCompatibleDC(Pic.hdc)
    bmpMascara = CreateBitmap(32, 32, 1, 1, ByVal 0&)
    antMascara = SelectObject(dcMascara, bmpMascara)
    SetBkColor dcColor, vbBlack
    BitBlt dcMascara, 0, 0, 32, 32, dcColor, 0, 0, vbSrcCopy

    SelectObject dcColor, antColor
    SelectObject dcMascara, antMascara

    Info.fIcon = 0
    Info.xHotspot = 16
    Info.yHotspot = 16
    Info.hbmMask = bmpMascara
    Info.hbmColor = bmpColor
    CrearCursor = CreateIconIndirect(Info)

    DeleteDC dcColor
    DeleteDC dcMascara
    DeleteObject bmpColor
    DeleteObject bmpMascara
End Function
