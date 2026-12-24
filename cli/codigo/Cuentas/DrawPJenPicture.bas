Attribute VB_Name = "DrawPJenPicture"

Private Type tPJCuentas
    Body As Long
    Head As Long
    Casco As Long
    Shield As Long
    Weapon As Long
    Baned As Long
    nombre As String
    LVL As Integer
    Clase As String
    Muerto As Integer
    GM As Long
    Active As Boolean
    
    ' Animacion
    FrameIndex As Integer
End Type

Private PJs(0 To 9) As tPJCuentas

Sub DibujaPJ(Grh As Grh, ByVal X As Integer, ByVal Y As Integer, Index As Integer)

    On Error GoTo ErrorHandler

    Dim iGrhIndex As Long

'    If Grh.GrhIndex <= 0 Then
'        LogError "DibujaPJ: Grh.GrhIndex INVALIDO=" & Grh.GrhIndex
'        Exit Sub
'    End If

    If Grh.GrhIndex > GrhCount Then
        LogError "DibujaPJ: Grh fuera de rango=" & Grh.GrhIndex
        Exit Sub
    End If

    If Not GrhData(Grh.GrhIndex).Active Then
        LogError "DibujaPJ: Grh INACTIVO=" & Grh.GrhIndex
        Exit Sub
    End If

    If Grh.FrameCounter <= 0 Then
        Grh.FrameCounter = 1
    End If

    If Grh.FrameCounter > GrhData(Grh.GrhIndex).NumFrames Then
        Grh.FrameCounter = 1
    End If

    iGrhIndex = GrhData(Grh.GrhIndex).Frames(Grh.FrameCounter)

    If iGrhIndex <= 0 Or iGrhIndex > GrhCount Then
        LogError "DibujaPJ: Frame INVALIDO. Grh=" & Grh.GrhIndex & _
                 " Frame=" & Grh.FrameCounter & _
                 " iGrh=" & iGrhIndex
        Exit Sub
    End If

    If Not GrhData(iGrhIndex).Active Then
        LogError "DibujaPJ: Frame INACTIVO=" & iGrhIndex
        Exit Sub
    End If
    
    'log dibujando
    Dim msgPJ As String

    msgPJ = "[DibujaPJ] DIBUJANDO Index=" & Index & _
        " Grh=" & Grh.GrhIndex & _
        " Frame=" & Grh.FrameCounter & _
        " iGrh=" & iGrhIndex & _
        " X=" & X & _
        " Y=" & Y & _
        " W=" & GrhData(iGrhIndex).pixelWidth & _
        " H=" & GrhData(iGrhIndex).pixelHeight
    
    If LogsEnabled And Log_DibujaPJ Then
        LogLimitedCategory "DibujaPJ.log", "DibujaPJ", msgPJ, 10
    End If
    
    Call GrhRenderToHdc( _
        iGrhIndex, _
        frmCuent.PJ(Index).Hdc, _
        X - (GrhData(iGrhIndex).pixelWidth \ 2), _
        Y, _
        True)

    Exit Sub

ErrorHandler:

    LogError "DibujaPJ ERROR: Index=" & Index & _
             " Grh=" & Grh.GrhIndex & _
             " Frame=" & Grh.FrameCounter & _
             " iGrh=" & iGrhIndex & _
             " Err=" & Err.Number & _
             " Desc=" & Err.Description

End Sub
Sub RenderizarPJsCuentas()

    On Error Resume Next

    Dim i As Integer
    Dim rColor As Long

    Static ContadorAnim As Integer

    rColor = RGB(255, 215, 0)

    ' El temporizador va al doble de ritmo para que las chispas se muevan suaves;
    ' el personaje sigue animandose una de cada dos veces
    Static Impar As Boolean
    Dim Elegido As Boolean
    Impar = Not Impar

    ' Reducimos la velocidad de la animación
    If Impar Then ContadorAnim = ContadorAnim + 1

    For i = 0 To 9

        Elegido = (PJs(i).Active And frmCuent.nombre(i).Caption = PJClickeado And PJClickeado <> "")
        ' sin elegir se repinta solo una de cada dos veces
        If Impar Or Elegido Then

        frmCuent.PJ(i).Cls
        If Elegido Then Call DibujarAura(frmCuent.PJ(i), False, PJs(i).Clase, PJs(i).GM = 1)

            ' Solo avanzamos el frame cada 4 ciclos
            If Impar And ContadorAnim >= 4 Then
                PJs(i).FrameIndex = PJs(i).FrameIndex + 2
            End If
            If PJs(i).Active Then
            ' en la vuelta intermedia se repite el mismo fotograma
            If Not Impar Then PJs(i).FrameIndex = PJs(i).FrameIndex - 1
            Call ActualizarDibujoPJ(i)
            If Elegido Then Call DibujarAura(frmCuent.PJ(i), True, PJs(i).Clase, PJs(i).GM = 1)
            

            If Elegido Then
                frmCuent.PJ(i).Line (0, 0)- _
                    (frmCuent.PJ(i).ScaleWidth - 1, frmCuent.PJ(i).ScaleHeight - 1), _
                    rColor, B

                frmCuent.PJ(i).Line (1, 1)- _
                    (frmCuent.PJ(i).ScaleWidth - 2, frmCuent.PJ(i).ScaleHeight - 2), _
                    rColor, B
            End If

        Else
            frmCuent.CP(i).Visible = True
        End If

        End If

    Next i

    If ContadorAnim >= 4 Then
        ContadorAnim = 0
    End If

End Sub

Public Sub LimpiarPJsCuentas()
    ' [CODE] - Limpieza centralizada de slots (10 slots)
    Dim i As Integer
    For i = 0 To 9
        PJs(i).Active = False
        PJs(i).nombre = ""
        PJs(i).LVL = 0
        PJs(i).Body = 0
        PJs(i).Head = 0

        ' Limpiamos labels y pictures del formulario
        frmCuent.nombre(i).Caption = "Nada"
        frmCuent.nombre(i).Visible = False
        frmCuent.Label2(i).Caption = "Nivel: 0"
        frmCuent.Label2(i).Visible = False
        frmCuent.CP(i).Visible = True
        frmCuent.GM(i).Visible = False
        frmCuent.PJ(i).Cls
    Next i

    PJClickeado = ""
End Sub

Private Sub ActualizarDibujoPJ(ByVal Index As Integer)
         
    Dim Body As Long, Head As Long, Casco As Long, Shield As Long, Weapon As Long
    Dim Muerto As Integer, Baned As Long
    Dim Grh As Grh
    Dim Pos As Integer
    Dim YBody As Long, YYY As Integer, XBody As Long, BBody As Long, YHead As Long
    
    Body = PJs(Index).Body
    Head = PJs(Index).Head
    Casco = PJs(Index).Casco
    Shield = PJs(Index).Shield
    Weapon = PJs(Index).Weapon
    Muerto = PJs(Index).Muerto
    Baned = PJs(Index).Baned
    
    XBody = 40
    YBody = 26
    BBody = 40
    

    If Muerto = 1 Then
        Body = 8
        Head = 500
        Casco = 0
        Shield = 0
        Weapon = 0
        YBody = 38
    End If
    
    ' Cuerpo (heading 3 = Sur, orientacion por defecto)
   If Body > 0 And Body <= UBound(BodyData) Then
    Grh = BodyData(Body).Walk(3)

    If Grh.GrhIndex > 0 Then
        PJs(Index).FrameIndex = PJs(Index).FrameIndex + 1

    If PJs(Index).FrameIndex > 6 Then
        PJs(Index).FrameIndex = 1
    End If
        Grh.FrameCounter = ((PJs(Index).FrameIndex - 1) Mod _
                            GrhData(Grh.GrhIndex).NumFrames) + 1

        Call DibujaPJ(Grh, XBody, YBody, Index)

    End If
End If

    If Muerto = 0 And Body > 0 And Body <= UBound(BodyData) Then
        YYY = BodyData(Body).HeadOffset.Y
    End If

    Dim BodyGrhIndex As Long
Dim BodyFrameIndex As Long
Dim BodyHeight As Long

BodyGrhIndex = Grh.GrhIndex
BodyFrameIndex = Grh.FrameCounter

If BodyGrhIndex > 0 And BodyGrhIndex <= GrhCount Then
    If BodyFrameIndex > 0 And BodyFrameIndex <= GrhData(BodyGrhIndex).NumFrames Then
        
        BodyFrameIndex = GrhData(BodyGrhIndex).Frames(BodyFrameIndex)
        
        If BodyFrameIndex > 0 And BodyFrameIndex <= GrhCount Then
            BodyHeight = GrhData(BodyFrameIndex).pixelHeight
        End If
        
    End If
End If

Pos = YYY + BodyHeight
    YHead = Pos + 8
    ' El fantasma se coloca como en el mapa: cabeza centrada sobre el cuerpo
    If Muerto = 1 And Body <= UBound(BodyData) Then YHead = YBody + BodyHeight - 16 + BodyData(Body).HeadOffset.Y
    ' Cabeza
    If Head > 0 And Head <= UBound(HeadData) Then
        Grh = HeadData(Head).Head(3)
        If Grh.GrhIndex > 0 Then
            Grh.FrameCounter = 1
            If Baned = 1 Then
                Call dibujaban(Index, vbBlack)
                Call dibujaban(Index, vbRed)
            End If
            Call DibujaPJ(Grh, BBody, YHead, Index)
            Debug.Print Pos + 8
        End If
    End If
        
    ' Casco
    If Casco > 0 And Casco <> 2 And Casco <= UBound(CascoAnimData) Then
        Grh = CascoAnimData(Casco).Head(3)
        If Grh.GrhIndex > 0 Then Call DibujaPJ(Grh, BBody, Pos + 2, Index)
    End If

    ' Arma
    If Weapon > 0 And Weapon <> 2 And Weapon <= UBound(WeaponAnimData) Then
        Grh = WeaponAnimData(Weapon).WeaponWalk(3)
        If Grh.GrhIndex > 0 Then
            Grh.FrameCounter = ((PJs(Index).FrameIndex - 1) Mod GrhData(Grh.GrhIndex).NumFrames) + 1
            Call DibujaPJ(Grh, XBody, YBody, Index)
        End If
    End If

    ' Escudo
    If Shield > 0 And Shield <> 2 And Shield <= UBound(ShieldAnimData) Then
        Grh = ShieldAnimData(Shield).ShieldWalk(3)
        If Grh.GrhIndex > 0 Then
            Grh.FrameCounter = ((PJs(Index).FrameIndex - 1) Mod GrhData(Grh.GrhIndex).NumFrames) + 1
            Call DibujaPJ(Grh, XBody + 4, BBody - 13, Index)
        End If
    End If
End Sub

Public Sub DibujarTodo(ByVal Index As Integer, Body As Long, Head As Long, Casco As Long, Shield As Long, Weapon As Long, Baned As Long, nombre As String, LVL As Integer, Clase As String, Muerto As Integer, GM As Long)

    With PJs(Index)
        .Body = Body
        .Head = Head
        .Casco = Casco
        .Shield = Shield
        .Weapon = Weapon
        .Baned = Baned
        .nombre = nombre
        .LVL = LVL
        .Clase = Clase
        .Muerto = Muerto
        .GM = GM
        .Active = True
        .FrameIndex = 1
    End With

    ' Actualizamos labels del formulario
frmCuent.nombre(Index).Caption = nombre
frmCuent.CP(Index).Visible = False
frmCuent.nombre(Index).Visible = True
frmCuent.Label2(Index).Visible = True

    If GM = 1 Then
        frmCuent.GM(Index).Visible = True
    Else
        frmCuent.GM(Index).Visible = False
    End If
    
    If LVL > 50 Then
        frmCuent.Label2(Index).Caption = "Nivel: 50 + " & LVL - 50
    Else
        frmCuent.Label2(Index).Caption = "Nivel: " & LVL
    End If
    
    ' Dibujamos el primer frame inmediatamente
    ActualizarDibujoPJ Index

End Sub

Sub dibujaban(Index As Integer, Color As Long)
    ' Dibuja un rectangulo de color sobre la cabeza (baneado)
    frmCuent.PJ(Index).Line (27, 0)-(55, 50), Color, BF
End Sub
