Attribute VB_Name = "CargasInit"
'==========================================================
' CargasInit.bas - Carga e inicializacion de datos DX8
' Separado de TileEngine.bas para mayor modularidad
'==========================================================
Option Explicit
Private Declare Function TransparentBlt Lib "msimg32.dll" ( _
    ByVal hdcDest As Long, _
    ByVal nXOriginDest As Long, _
    ByVal nYOriginDest As Long, _
    ByVal nWidthDest As Long, _
    ByVal nHeightDest As Long, _
    ByVal hdcSrc As Long, _
    ByVal nXOriginSrc As Long, _
    ByVal nYOriginSrc As Long, _
    ByVal nWidthSrc As Long, _
    ByVal nHeightSrc As Long, _
    ByVal crTransparent As Long) As Long
' === Declaraciones API GDI32 - necesarias para DrawGrhtoHdc y GrhRenderToHdc ===
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
Private Declare Function StretchDIBits Lib "gdi32" (ByVal Hdc As Long, ByVal X As Long, ByVal Y As Long, ByVal dX As Long, ByVal dy As Long, ByVal SrcX As Long, ByVal SrcY As Long, ByVal wSrcWidth As Long, ByVal wSrcHeight As Long, lpBits As Any, lpBitsInfo As Any, ByVal wUsage As Long, ByVal dwRop As Long) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal Hdc As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal Hdc As Long, ByVal hObject As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal Hdc As Long) As Long
Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal X As Long, ByVal Y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dwRop As Long) As Long
Private Const SRCCOPY As Long = &HCC0020

' === Cache de bitmaps para GrhRenderToHdc (evita re-leer archivo cada frame) ===
Private GrhHdcCache_Count As Long
Private GrhHdcCache_FileNum() As Integer
Private GrhHdcCache_Picture() As Object

Public Sub DrawGrhtoHdc(ByVal hwnd As Long, ByVal Hdc As Long, ByVal grhIdx As Integer, _
                        SourceRect As RECT, destRect As RECT)

    On Error GoTo errhandler

    Static callCount As Long
    callCount = callCount + 1

    '--------------------------------------------------
    ' Validar GRH
    '--------------------------------------------------
    If grhIdx <= 0 Or grhIdx > GrhCount Then
        LogError "DrawGrhtoHdc: FAIL GrhIdx=" & grhIdx & _
                 " GrhCount=" & GrhCount
        Exit Sub
    End If

    If Not GrhData(grhIdx).Active Then
        LogError "DrawGrhtoHdc: FAIL NotActive GrhIdx=" & grhIdx
        Exit Sub
    End If

    '--------------------------------------------------
    ' Obtener frame
    '--------------------------------------------------
    Dim GrhIndex As Long

    GrhIndex = GrhData(grhIdx).Frames(1)

    If GrhIndex <= 0 Or GrhIndex > GrhCount Then
        LogError "DrawGrhtoHdc: FAIL FrameIdx=" & GrhIndex & _
                 " GrhIdx=" & grhIdx
        Exit Sub
    End If

    If Not GrhData(GrhIndex).Active Then
        LogError "DrawGrhtoHdc: FAIL FrameNotActive idx=" & GrhIndex
        Exit Sub
    End If

    '--------------------------------------------------
    ' Obtener BMP
    '--------------------------------------------------
    Dim FileNum As Integer
    Dim FileSize As Long
    Dim Buffer() As Byte
    Dim BmpFile As String

    FileNum = GrhData(GrhIndex).FileNum

    BmpFile = App.Path & "\Graficos\" & FileNum & ".bmp"

    If Dir(BmpFile) = "" Then
        LogError "DrawGrhtoHdc: FAIL NoFile " & BmpFile
        Exit Sub
    End If

    '--------------------------------------------------
    ' Leer BMP
    '--------------------------------------------------
    Dim fNum As Integer

    fNum = FreeFile

    Open BmpFile For Binary Access Read As #fNum

    FileSize = LOF(fNum)

    If FileSize < 54 Then
        Close #fNum

        LogError "DrawGrhtoHdc: BMP demasiado peque�o. " & _
                 "Size=" & FileSize & _
                 " GrhIdx=" & grhIdx

        Exit Sub
    End If

    ReDim Buffer(0 To FileSize - 1)

    Get #fNum, , Buffer

    Close #fNum

    '--------------------------------------------------
    ' Leer cabecera BMP
    '--------------------------------------------------
    Dim BiWidth As Long
    Dim BiHeight As Long
    Dim BiBitCount As Integer

    BiWidth = Buffer(18) Or _
              (CLng(Buffer(19)) * 256) Or _
              (CLng(Buffer(20)) * 65536) Or _
              (CLng(Buffer(21)) * 16777216)

    BiHeight = Buffer(22) Or _
               (CLng(Buffer(23)) * 256) Or _
               (CLng(Buffer(24)) * 65536) Or _
               (CLng(Buffer(25)) * 16777216)

    BiBitCount = Buffer(28) Or _
                 (CLng(Buffer(29)) * 256)

'    LogError "BMP HEADER: Width=" & BiWidth & _
'             " Height=" & BiHeight & _
'             " Bits=" & BiBitCount

    '--------------------------------------------------
    ' Datos del GRH - Usar SourceRect en lugar de recalcular
    '--------------------------------------------------
    Dim sx As Long
    Dim sy As Long
    Dim pw As Long
    Dim ph As Long

    ' Usar las coordenadas que nos pasaron en SourceRect
    sx = SourceRect.Left
    sy = SourceRect.Top
    pw = SourceRect.Right - SourceRect.Left
    ph = SourceRect.Bottom - SourceRect.Top

'    LogError "BMP GRH: sx=" & sx & _
'             " sy=" & sy & _
'             " pw=" & pw & _
'             " ph=" & ph

    If sx < 0 Or sy < 0 Then
        LogError "DrawGrhtoHdc: FAIL Coordenadas negativas"
        Exit Sub
    End If

    If sx >= BiWidth Or sy >= BiHeight Then
        LogError "DrawGrhtoHdc: FAIL GRH fuera del BMP"
        Exit Sub
    End If

    If sx + pw > BiWidth Then
        pw = BiWidth - sx
    End If

    If sy + ph > BiHeight Then
        ph = BiHeight - sy
    End If

    If pw <= 0 Or ph <= 0 Then
        LogError "DrawGrhtoHdc: FAIL BadDim pw=" & pw & _
                 " ph=" & ph
        Exit Sub
    End If

    '--------------------------------------------------
    ' Destino
    '--------------------------------------------------
    Dim dstW As Long
    Dim dstH As Long

    dstW = destRect.Right - destRect.Left
    dstH = destRect.Bottom - destRect.Top

    If dstW <= 0 Then dstW = pw
    If dstH <= 0 Then dstH = ph

    '--------------------------------------------------
    ' Offset de los pixels
    '--------------------------------------------------
    Dim PixelDataOffset As Long

    PixelDataOffset = Buffer(10) Or _
                     (CLng(Buffer(11)) * 256) Or _
                      (CLng(Buffer(12)) * 65536) Or _
                   (CLng(Buffer(13)) * 16777216)

'    LogError "BMP PIXELS: Offset=" & PixelDataOffset & _
'             " FileSize=" & FileSize


    If PixelDataOffset < 0 Or PixelDataOffset >= FileSize Then
        LogError "DrawGrhtoHdc: FAIL PixelDataOffset inv�lido"
        Exit Sub
    End If

    '--------------------------------------------------
    ' BITMAPINFO
    '--------------------------------------------------
    Dim colorTableSize As Long

    ' La paleta real termina justo antes de los p�xeles
    colorTableSize = PixelDataOffset - 14 - 40

    If colorTableSize < 0 Then
        LogError "BMP: ERROR tama�o de paleta=" & colorTableSize
        Exit Sub
    End If

'    LogError "BMP: PixelDataOffset=" & PixelDataOffset & _
'             " ColorTableSize=" & colorTableSize
    

    If 54 + colorTableSize > FileSize Then
        LogError "DrawGrhtoHdc: FAIL Paleta fuera del BMP"
        Exit Sub
    End If

    Dim BmInfo() As Byte

    ReDim BmInfo(0 To 40 + colorTableSize - 1)

    LogError "BMP: BmInfo creado"

    Dim i As Long

    ' Copiar BITMAPINFOHEADER byte a byte
    For i = 0 To 39
      BmInfo(i) = Buffer(14 + i)
    Next i

    LogError "BMP: header copiado"

    ' Copiar paleta byte a byte
    If colorTableSize > 0 Then

        For i = 0 To colorTableSize - 1
         BmInfo(40 + i) = Buffer(54 + i)
        Next i

        LogError "BMP: paleta copiada"

    End If

    '--------------------------------------------------
    ' Antes de StretchDIBits
    '--------------------------------------------------
   Dim DrawGrh As String

    Const SUB_NAME As String = "DrawGrhtoHdc"

    ' Calcular el offset correcto para BMP de 8 bits
    ' Para BMP de 8 bits, cada fila tiene padding para ser múltiplo de 4 bytes
    Dim rowSize As Long
    rowSize = ((BiWidth + 3) \ 4) * 4  ' Padded row size
    
    Dim pixelOffset As Long
    pixelOffset = PixelDataOffset + (sy * rowSize) + sx

    DrawGrh = "[" & SUB_NAME & "] ANTES StretchDIBits" & _
              " GrhIdx=" & grhIdx & _
              " FileNum=" & FileNum & _
              " sx=" & sx & _
              " sy=" & sy & _
              " pw=" & pw & _
              " ph=" & ph & _
              " dstW=" & dstW & _
              " dstH=" & dstH & _
              " Hdc=" & Hdc & _
              " BMP_Size=" & BiWidth & "x" & BiHeight & _
              " PixelOffset=" & PixelDataOffset & _
              " RowSize=" & rowSize & _
              " CalcOffset=" & pixelOffset
              
    If LogsEnabled And Log_DrawGrh Then
        LogLimited "DrawGrhtoHdc.log", DrawGrh, 10
    End If

    '--------------------------------------------------
    ' Dibujar
    '--------------------------------------------------
    Dim result As Long

    result = StretchDIBits( _
                Hdc, _
                destRect.Left, _
                destRect.Top, _
                dstW, _
                dstH, _
                sx, _
                BiHeight - sy - ph, _
                pw, _
                ph, _
                ByVal VarPtr(Buffer(PixelDataOffset)), _
                ByVal VarPtr(BmInfo(0)), _
                0, _
                vbSrcCopy)

    LogError "DrawGrhtoHdc: StretchDIBits result=" & result & _
             " GrhIdx=" & grhIdx & _
             " ERR=" & Err.Number & " DESC=" & Err.Description

    Exit Sub

errhandler:

    LogError "DrawGrhtoHdc: ERR=" & Err.Number & _
             " Desc=" & Err.Description & _
             " GrhIdx=" & grhIdx & _
             " FileNum=" & FileNum

End Sub

'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
'Loaders migrados (los datos .ind del cliente usan el formato historico:
'cabecera tCabecera + campos Integer/Int16; los arrays de destino son los del
'motor DX8, por eso los campos se leen en variables temporales).
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Sub LoadGrhData()
'*****************************************************************
' Carga Graficos.ind
'
' Formato:
'   Cabecera fija de 255 bytes
'   Datos de cabecera
'   Registros GRH:
'       GrhIndex As Integer
'       NumFrames As Integer
'       FileNum As Integer
'       SX As Integer
'       SY As Integer
'       pixelWidth As Integer
'       pixelHeight As Integer
'
' Los GRH animados contienen:
'       GrhIndex
'       NumFrames
'       Frame1...
'       Speed
'*****************************************************************

    On Error GoTo ErrorHandler

    Dim Grh As Long
    Dim Frame As Long
    Dim i As Long
    Dim tempint As Integer
    Dim maxGrh As Long

    Dim grhIdx As Integer
    Dim nf As Integer
    Dim FileNum As Integer
    Dim sx As Integer
    Dim sy As Integer
    Dim pw As Integer
    Dim ph As Integer
    Dim sp As Integer
    Dim fr As Integer

    Dim Handle As Integer

    Handle = FreeFile

    Open iniPath & "Graficos.ind" For Binary Access Read As #Handle

    '-------------------------------------------------------------
    ' CABECERA
    '-------------------------------------------------------------
    Get #Handle, , MiCabecera

    ' Los datos de cabecera que existen antes del primer GRH.
    For i = 1 To 5
        Get #Handle, , tempint
    Next i

    '-------------------------------------------------------------
    ' IMPORTANTE:
    ' En este Graficos.ind el primer GRH empieza en el byte 273
    ' (offset 0). VB6 utiliza posiciones desde 1.
    ' Por tanto el primer GRH est� en Seek 274.
    '-------------------------------------------------------------
    Seek #Handle, 274

    '-------------------------------------------------------------
    ' PASADA 1
    ' Buscar el GRH m�ximo para dimensionar GrhData.
    '-------------------------------------------------------------
    maxGrh = 0

    Do While Loc(Handle) <= LOF(Handle)

        Get #Handle, , grhIdx

        If grhIdx <= 0 Then Exit Do

        If grhIdx > maxGrh Then
            maxGrh = grhIdx
        End If

        Get #Handle, , nf

        If nf > 1 Then

            ' GRH animado
            For Frame = 1 To nf
                Get #Handle, , fr
            Next Frame

            Get #Handle, , sp

        Else

            ' GRH est�tico
            Get #Handle, , FileNum
            Get #Handle, , sx
            Get #Handle, , sy
            Get #Handle, , pw
            Get #Handle, , ph

        End If

    Loop

    If maxGrh <= 0 Then
        Close #Handle
        LogError "LoadGrhData: ERROR - no se encontraron GRH."
        Exit Sub
    End If

    '-------------------------------------------------------------
    ' CREAR ARRAY
    '-------------------------------------------------------------
    ReDim GrhData(1 To maxGrh) As GrhData

    '-------------------------------------------------------------
    ' PASADA 2
    ' Volvemos al primer GRH.
    '-------------------------------------------------------------
    Seek #Handle, 274

    Do While Loc(Handle) <= LOF(Handle)

        Get #Handle, , grhIdx

        If grhIdx <= 0 Then Exit Do

        If grhIdx > maxGrh Then Exit Do

        GrhData(grhIdx).Active = True

        Get #Handle, , nf

        '---------------------------------------------------------
        ' GRH ANIMADO
        '---------------------------------------------------------
        If nf > 1 Then

            GrhData(grhIdx).NumFrames = nf

            ReDim GrhData(grhIdx).Frames(1 To nf)

            For Frame = 1 To nf

                Get #Handle, , fr

                GrhData(grhIdx).Frames(Frame) = fr

            Next Frame

            Get #Handle, , sp

            GrhData(grhIdx).Speed = sp

            ' Heredar las dimensiones del primer frame
            If GrhData(grhIdx).Frames(1) > 0 _
               And GrhData(grhIdx).Frames(1) <= maxGrh Then

                GrhData(grhIdx).pixelHeight = _
                    GrhData(GrhData(grhIdx).Frames(1)).pixelHeight

                GrhData(grhIdx).pixelWidth = _
                    GrhData(GrhData(grhIdx).Frames(1)).pixelWidth

                GrhData(grhIdx).TileWidth = _
                    GrhData(GrhData(grhIdx).Frames(1)).TileWidth

                GrhData(grhIdx).TileHeight = _
                    GrhData(GrhData(grhIdx).Frames(1)).TileHeight

            End If

        Else

            '-----------------------------------------------------
            ' GRH EST�TICO
            '-----------------------------------------------------
            GrhData(grhIdx).NumFrames = 1

            ReDim GrhData(grhIdx).Frames(1)

            Get #Handle, , FileNum
            Get #Handle, , sx
            Get #Handle, , sy
            Get #Handle, , pw
            Get #Handle, , ph

            GrhData(grhIdx).FileNum = FileNum
            GrhData(grhIdx).sx = sx
            GrhData(grhIdx).sy = sy
            GrhData(grhIdx).pixelWidth = pw
            GrhData(grhIdx).pixelHeight = ph

            ' El propio GRH es su frame
            GrhData(grhIdx).Frames(1) = grhIdx

            ' IMPORTANTE:
            ' Width con TilePixelWidth
            ' Height con TilePixelHeight
            GrhData(grhIdx).TileWidth = _
                pw / TilePixelWidth

            GrhData(grhIdx).TileHeight = _
                ph / TilePixelHeight

        End If

    Loop

    Close #Handle

    GrhCount = maxGrh

    LogError "LoadGrhData: maxGrh=" & maxGrh & _
             " GrhCount=" & GrhCount

    '-------------------------------------------------------------
    ' DIAGN�STICO
    '-------------------------------------------------------------
    For i = 1 To 10

        If GrhData(i).Active Then

            LogError "GRH " & i & _
                     ": Active=" & GrhData(i).Active & _
                     " FileNum=" & GrhData(i).FileNum & _
                     " SX=" & GrhData(i).sx & _
                     " SY=" & GrhData(i).sy & _
                     " PW=" & GrhData(i).pixelWidth & _
                     " PH=" & GrhData(i).pixelHeight & _
                     " Frames=" & GrhData(i).NumFrames & _
                     " Speed=" & GrhData(i).Speed

        Else

            LogError "GRH " & i & ": INACTIVE"

        End If

    Next i

    Exit Sub

ErrorHandler:

    LogError "LoadGrhData ERROR: " & _
             Err.Number & " - " & Err.Description & _
             " Loc=" & Loc(Handle)

    On Error Resume Next

    Close #Handle

End Sub
Sub CargarCuerpos()
'*****************************************************************
'Carga Personajes.ind: MiCabecera + NumCuerpos + registros
'tIndiceCuerpo (4 grh de caminata + offset de cabeza).
'*****************************************************************
On Error Resume Next
    Dim n As Integer
    Dim i As Long
    Dim j As Byte
    Dim MisCuerpos() As tIndiceCuerpo

    n = FreeFile
    Open iniPath & "Personajes.ind" For Binary Access Read As #n

    Get #n, , MiCabecera
    Get #n, , NumCuerpos

    ReDim BodyData(0 To NumCuerpos + 1) As BodyData
    ReDim MisCuerpos(0 To NumCuerpos + 1) As tIndiceCuerpo

    LogError "CargarCuerpos: NumCuerpos=" & NumCuerpos

    For i = 1 To NumCuerpos
        Get #n, , MisCuerpos(i)
        For j = 1 To 4
            Call InitGrh(BodyData(i).Walk(j), MisCuerpos(i).Body(j), 0)
        Next j
        BodyData(i).HeadOffset.X = MisCuerpos(i).HeadOffsetX
        BodyData(i).HeadOffset.Y = MisCuerpos(i).HeadOffsetY
        If i <= 5 Then
            LogError "Body " & i & ": grhIdx=" & MisCuerpos(i).Body(1) & " HeadOffsetX=" & MisCuerpos(i).HeadOffsetX & " HeadOffsetY=" & MisCuerpos(i).HeadOffsetY
        End If
    Next i

    Close #n
End Sub

Sub CargarCabezas()
'*****************************************************************
'Carga Cabezas.ind: MiCabecera + NumHeads + registros tIndiceCabeza.
'Ademas deriva heads() (textura/coords) para DrawHead desde el
'primer grh de cada cabeza.
'*****************************************************************
On Error Resume Next
    Dim n As Integer
    Dim i As Long
    Dim j As Byte
    Dim GrhIndex As Long
    Dim Miscabezas() As tIndiceCabeza

    n = FreeFile
    Open iniPath & "Cabezas.ind" For Binary Access Read As #n

    Get #n, , MiCabecera
    Get #n, , NumHeads

    ReDim HeadData(0 To NumHeads + 1) As HeadData
    ReDim Miscabezas(0 To NumHeads + 1) As tIndiceCabeza
    ReDim heads(0 To NumHeads + 1) As tHead

    LogError "CargarCabezas: NumHeads=" & NumHeads

    For i = 1 To NumHeads
        Get #n, , Miscabezas(i)
        For j = 1 To 4
            Call InitGrh(HeadData(i).Head(j), Miscabezas(i).Head(j), 0)
        Next j
        GrhIndex = HeadData(i).Head(1).GrhIndex
        If GrhIndex > 0 And GrhIndex <= UBound(GrhData) Then
            heads(i).Texture = GrhData(GrhIndex).FileNum
            heads(i).startX = GrhData(GrhIndex).sx
            heads(i).startY = GrhData(GrhIndex).sy
        End If
        If i <= 5 Then
            LogError "Head " & i & ": grhIdx=" & GrhIndex & " FileNum=" & heads(i).Texture & " startX=" & heads(i).startX & " startY=" & heads(i).startY
        End If
    Next i

    Close #n
End Sub

Sub CargarCascos()
'*****************************************************************
'Carga Cascos.ind: MiCabecera + NumCascos + registros tIndiceCabeza.
'Ademas deriva Cascos() (textura/coords) para DrawHead.
'*****************************************************************
On Error Resume Next
    Dim n As Integer
    Dim i As Long
    Dim j As Byte
    Dim GrhIndex As Long
    Dim Miscabezas() As tIndiceCabeza

    n = FreeFile
    Open iniPath & "Cascos.ind" For Binary Access Read As #n

    Get #n, , MiCabecera
    Get #n, , NumCascos

    ReDim CascoAnimData(0 To NumCascos + 1) As HeadData
    ReDim Miscabezas(0 To NumCascos + 1) As tIndiceCabeza
    ReDim Cascos(0 To NumCascos + 1) As tHead

    For i = 1 To NumCascos
        Get #n, , Miscabezas(i)
        For j = 1 To 4
            Call InitGrh(CascoAnimData(i).Head(j), Miscabezas(i).Head(j), 0)
        Next j
        GrhIndex = CascoAnimData(i).Head(1).GrhIndex
        If GrhIndex > 0 And GrhIndex <= UBound(GrhData) Then
            Cascos(i).Texture = GrhData(GrhIndex).FileNum
            Cascos(i).startX = GrhData(GrhIndex).sx
            Cascos(i).startY = GrhData(GrhIndex).sy
        End If
    Next i

    Close #n
End Sub

Sub CargarFxs()
'*****************************************************************
'Carga Fxs.ind: MiCabecera + NumFxs + registros tIndiceFx.
'*****************************************************************
On Error Resume Next
    Dim n As Integer
    Dim i As Long

    n = FreeFile
    Open iniPath & "Fxs.ind" For Binary Access Read As #n

    Get #n, , MiCabecera
    Get #n, , NumFxs

    ReDim FxData(1 To NumFxs) As tIndiceFx

    For i = 1 To NumFxs
        Get #n, , FxData(i)
    Next i

    Close #n
End Sub

Sub CargarAtaques()
'*****************************************************************
'Carga Ataques.ind si existe (no presente en este cliente): MiCabecera
'+ NumAtaques + registros tIndiceAtaque. Si el archivo falta, deja
'AtaqueData dimensionado a 0 para que MakeChar con Ataque=0 no falle.
'*****************************************************************
On Error Resume Next
    Dim n As Integer
    Dim i As Long
    Dim j As Byte
    Dim MisAtaques() As tIndiceAtaque

    n = FreeFile
    Open iniPath & "Ataques.ind" For Binary Access Read As #n

    Get #n, , MiCabecera
    Get #n, , NumAtaques

    If NumAtaques < 1 Then NumAtaques = 0
    ReDim AtaqueData(0 To NumAtaques) As AtaqueAnimData
    ReDim MisAtaques(0 To NumAtaques) As tIndiceAtaque

    For i = 1 To NumAtaques
        Get #n, , MisAtaques(i)
        If MisAtaques(i).Body(1) Then
            For j = 1 To 4
                Call InitGrh(AtaqueData(i).AtaqueWalk(j), MisAtaques(i).Body(j), 0)
            Next j
            AtaqueData(i).HeadOffset.X = MisAtaques(i).HeadOffsetX
            AtaqueData(i).HeadOffset.Y = MisAtaques(i).HeadOffsetY
        End If
    Next i

    Close #n
End Sub

Sub LoadMiniMap()
'*****************************************************************
'El cliente no dispone de minimap.dat; los colores del minimapa se
'obtienen de GrhData.MiniMap_color (que el render dibuja directamente).
'*****************************************************************
On Error Resume Next
End Sub

Sub CargarParticulas()
'*****************************************************************
'El cliente no dispone de particulas.ini; las particulas se crean en
'tiempo de ejecucion via Particle_Group_Create / Char_Particle_Group_Create.
'*****************************************************************
On Error Resume Next
End Sub

Private Function GetGrhPictureForHdc(ByVal FileNum As Integer) As Object
    Dim i As Long
    For i = 1 To GrhHdcCache_Count
        If GrhHdcCache_FileNum(i) = FileNum Then
            Set GetGrhPictureForHdc = GrhHdcCache_Picture(i)
            Exit Function
        End If
    Next i

    On Error Resume Next
    Dim Pic As Object
    Set Pic = LoadPicture(DirGraficos & FileNum & ".bmp")
    On Error GoTo 0
    If Pic Is Nothing Then Exit Function

    GrhHdcCache_Count = GrhHdcCache_Count + 1
    ReDim Preserve GrhHdcCache_FileNum(1 To GrhHdcCache_Count)
    ReDim Preserve GrhHdcCache_Picture(1 To GrhHdcCache_Count)
    GrhHdcCache_FileNum(GrhHdcCache_Count) = FileNum
    Set GrhHdcCache_Picture(GrhHdcCache_Count) = Pic
    Set GetGrhPictureForHdc = Pic
End Function

Public Sub GrhRenderToHdc(ByVal GrhIndex As Long, ByVal DesthDC As Long, _
                          ByVal X As Integer, ByVal Y As Integer, _
                          ByVal Transparent As Boolean)

    On Error GoTo ErrorHandler

    Dim FileNum As Integer
    Dim sx As Integer, sy As Integer
    Dim pixelWidth As Integer, pixelHeight As Integer
    Dim Pic As Object
    Dim MemDC As Long
    Dim OldBmp As Long

    If GrhIndex <= 0 Then Exit Sub

    With GrhData(GrhIndex)
        sx = .sx
        sy = .sy
        pixelWidth = .pixelWidth
        pixelHeight = .pixelHeight
        FileNum = .FileNum
    End With

    If FileNum <= 0 Then Exit Sub

    Set Pic = GetGrhPictureForHdc(FileNum)
    If Pic Is Nothing Then Exit Sub

    MemDC = CreateCompatibleDC(DesthDC)

    OldBmp = SelectObject(MemDC, Pic.Handle)

    If OldBmp = 0 Then
        LogError "ERROR SelectObject: Grh=" & GrhIndex & _
                 " File=" & FileNum & _
                 " Handle=" & Pic.Handle
        DeleteDC MemDC
        Exit Sub
    End If

    If Transparent Then

        Call TransparentBlt( _
            DesthDC, _
            X, Y, _
            pixelWidth, pixelHeight, _
            MemDC, _
            sx, sy, _
            pixelWidth, pixelHeight, _
            RGB(0, 0, 0))

    Else

        Call BitBlt( _
            DesthDC, _
            X, Y, _
            pixelWidth, pixelHeight, _
            MemDC, _
            sx, sy, _
            SRCCOPY)

    End If

    Call SelectObject(MemDC, OldBmp)
    Call DeleteDC(MemDC)

    Exit Sub

ErrorHandler:

    LogError "GrhRenderToHdc ERROR: Grh=" & GrhIndex & _
             " X=" & X & _
             " Y=" & Y & _
             " HDC=" & DesthDC & _
             " Err=" & Err.Number & _
             " Desc=" & Err.Description

End Sub
