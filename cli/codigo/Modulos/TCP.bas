Attribute VB_Name = "Mod_TCP"
'Argentum Online 0.9.0.9
'
'Copyright (C) 2002 Marquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
'Copyright (C) 2002 Matias Fernando Pequeï¿½o
'
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'
'This program is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'GNU General Public License for more details.
'
'You should have received a copy of the GNU General Public License
'along with this program; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'
'Argentum Online is based on Baronsoft's VB6 Online RPG
'You can contact the original creator of ORE at aaron@baronsoft.com
'for more information about ORE please visit http://www.baronsoft.com/
'
'
'You can contact me at:
'morgolock@speedy.com.ar
'www.geocities.com/gmorgolock
'Calle 3 numero 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Codigo Postal 1900
'Pablo Ignacio Marquez

Option Explicit
Public Warping As Boolean
Public LlegaronSkills As Boolean
Public LlegaronAtrib As Boolean
Public LlegoFama As Boolean
'[B2 ACCOUNT] valcode recibido en el handshake VAL, usado en NLOGIN de cuentas (field 38)
Public ModValCoDe As Integer

Public Function PuedoQuitarFoco() As Boolean
PuedoQuitarFoco = True
'
End Function

Sub HandleData(ByVal Rdata As String)
    On Error Resume Next
    
    Dim RetVal As Variant
    Dim X As Integer
    Dim Y As Integer
    Dim CharIndex As Integer
    Dim tempint As Integer
    Dim tempstr As String
    Dim Slot As Integer
    Dim MapNumber As String
    Dim i As Integer, k As Integer
    Dim cad$, Index As Integer, m As Integer
    
    Dim rcvGM As Long
    
    Dim sData As String
    sData = UCase(Rdata)
    
    Select Case sData
        Case "LOGGED"            ' >>>>> LOGIN :: LOGGED
            logged = True
            UserCiego = False
            EngineRun = True
            IScombate = False
            UserDescansar = False
            Nombres = True
            Unload frmCuent
            If Not frmMain.Visible Then frmMain.Show
            If frmCrearPersonaje.Visible Then
                   Unload frmPasswd
                   Unload frmCrearPersonaje
                   Unload frmConnect
                   frmMain.Show
            End If
            Call SetConnected
            'Mostramos el Tip
            If tipf = "1" And PrimeraVez Then
                 Call CargarTip
                 frmtip.Visible = True
                 PrimeraVez = False
            End If
            bTecho = IIf(MapData(UserPos.X, UserPos.Y).trigger = 1 Or _
            MapData(UserPos.X, UserPos.Y).trigger = 2 Or _
            MapData(UserPos.X, UserPos.Y).trigger = 4, True, False)
            Exit Sub
        Case "QTDL"              ' >>>>> Quitar Dialogos :: QTDL
            Call Dialogos.BorrarDialogos
            Exit Sub
        Case "NAVEG"
            UserNavegando = Not UserNavegando
            Exit Sub
        Case "FINOK" ' Graceful exit ;))
            If EstadoLogin <> LoginAccount Then frmMain.Socket1.Disconnect
            frmMain.Visible = False
            logged = False
            UserParalizado = False
            IScombate = False
            pausa = False
            UserMeditar = False
            UserDescansar = False
            UserNavegando = False
            Call Sound.Sound_Stop_All
            Call Sound.Ambient_Stop
            Call CortarClima
            bFogata = False
            SkillPoints = 0
            frmMain.Label1.Visible = False
            Call Dialogos.BorrarDialogos
            For i = 1 To LastChar
                charlist(i).invisible = False
            Next i
            bO = 0
            bK = 0
            If EstadoLogin = LoginAccount Then
                If frmConnect.Visible Then Unload frmConnect
            Else
                Load frmConnect
                frmConnect.Visible = True
            End If
            Exit Sub
        Case "FINCOMOK"          ' >>>>> Finaliza Comerciar :: FINCOMOK
            frmComerciar.List1(0).Clear
            frmComerciar.List1(1).Clear
            NPCInvDim = 0
            Unload frmComerciar
            Comerciando = False
            Exit Sub
        '[KEVIN]**************************************************************
        '-----------------------------------------------------------------------------
        Case "FINBANOK"          ' >>>>> Finaliza Banco :: FINBANOK
            frmBancoObj.List1(0).Clear
            frmBancoObj.List1(1).Clear
            NPCInvDim = 0
            Unload frmBancoObj
            Comerciando = False
            Exit Sub
        '[/KEVIN]***********************************************************************
        '------------------------------------------------------------------------------
        Case "INITCOM"           ' >>>>> Inicia Comerciar :: INITCOM
            i = 1
            Do While i <= UBound(UserInventory)
                If UserInventory(i).OBJIndex <> 0 Then
                        frmComerciar.List1(1).AddItem UserInventory(i).Name
                Else
                        frmComerciar.List1(1).AddItem "Nada"
                End If
                i = i + 1
            Loop
            Comerciando = True
            frmComerciar.Show
            Call Sound.Voz_Play("comerciante")
            Exit Sub
        '[KEVIN]-----------------------------------------------
        '**************************************************************
        Case "INITBANCO"           ' >>>>> Inicia Comerciar :: INITBANCO
            Dim ii As Integer
            ii = 1
            Do While ii <= UBound(UserInventory)
                If UserInventory(ii).OBJIndex <> 0 Then
                        frmBancoObj.List1(1).AddItem UserInventory(ii).Name
                Else
                        frmBancoObj.List1(1).AddItem "Nada"
                End If
                ii = ii + 1
            Loop
            
            i = 1
            Do While i <= UBound(UserBancoInventory)
                If UserBancoInventory(i).OBJIndex <> 0 Then
                        frmBancoObj.List1(0).AddItem UserBancoInventory(i).Name
                Else
                        frmBancoObj.List1(0).AddItem "Nada"
                End If
                i = i + 1
            Loop
            Comerciando = True
            frmBancoObj.Show
            Call Sound.Voz_Play("banquero")
            Exit Sub
        '---------------------------------------------------------------
        '[/KEVIN]******************
        '[Alejo]
        Case "INITCOMUSU"
            If frmComerciarUsu.List1.ListCount > 0 Then frmComerciarUsu.List1.Clear
            If frmComerciarUsu.List2.ListCount > 0 Then frmComerciarUsu.List2.Clear
            
            For i = 1 To UBound(UserInventory)
                If UserInventory(i).OBJIndex <> 0 Then
                        frmComerciarUsu.List1.AddItem UserInventory(i).Name
                        frmComerciarUsu.List1.ItemData(frmComerciarUsu.List1.NewIndex) = UserInventory(i).amount
                Else
                        frmComerciarUsu.List1.AddItem "Nada"
                        frmComerciarUsu.List1.ItemData(frmComerciarUsu.List1.NewIndex) = 0
                End If
            Next i
            Comerciando = True
            frmComerciarUsu.Show
        Case "FINCOMUSUOK"
            frmComerciarUsu.List1.Clear
            frmComerciarUsu.List2.Clear
            
            Unload frmComerciarUsu
            Comerciando = False
            '[/Alejo]
        Case "RECPASSOK"
            Call MsgBox("¡¡¡El password fue enviado con exito!!!", vbApplicationModal + vbDefaultButton1 + vbInformation + vbOKOnly, "Envio de password")
            frmRecuperar.MousePointer = 0
            frmMain.Socket1.Disconnect
            Unload frmRecuperar
            Exit Sub
        Case "RECPASSER"
            Call MsgBox("¡¡¡No coinciden los datos con los del personaje en el servidor, el password no ha sido enviado.!!!", vbApplicationModal + vbDefaultButton1 + vbInformation + vbOKOnly, "Envio de password")
            frmRecuperar.MousePointer = 0
            frmMain.Socket1.Disconnect
            Unload frmRecuperar
            Exit Sub
        Case "BORROK"
            ' se limpia antes del aviso: mientras esta abierto llega la lista nueva
            If frmCuent.Visible Then Call LimpiarPJsCuentas
            Call MsgBox("El personaje ha sido borrado.", vbApplicationModal + vbDefaultButton1 + vbInformation + vbOKOnly, "Borrado de personaje")
            If frmCuent.Visible Then
                If frmBorrar.Visible Then frmBorrar.MousePointer = 0: Unload frmBorrar
            Else
                frmBorrar.MousePointer = 0
                frmMain.Socket1.Disconnect
                Unload frmBorrar
            End If
            Exit Sub
        Case "BRCUOK"            ' >>>>> Cuenta eliminada :: BRCUOK
            frmMain.Socket1.Disconnect
            Unload frmEliminarCuenta
            Call MsgBox("La cuenta y sus personajes han sido eliminados.", vbInformation, "Eliminar cuenta")
            Exit Sub
        Case "N1" ' <--- Npc ataco y fallo
            Call AddtoRichTextBox(frmMain.RecTxt, "La criatura fallo el golpe!!!", 255, 0, 0, True, False, False)
            Exit Sub
        Case "6" ' <--- Npc mata al usuario
            Call AddtoRichTextBox(frmMain.RecTxt, "La criatura te ha matado!!!", 255, 0, 0, True, False, False)
            Exit Sub
        Case "7" ' <--- Ataque rechazado con el escudo
            Call AddtoRichTextBox(frmMain.RecTxt, "Has rechazado el ataque con el escudo!!!", 255, 0, 0, True, False, False)
            Exit Sub
        Case "8" ' <--- Ataque rechazado con el escudo
            Call AddtoRichTextBox(frmMain.RecTxt, "El usuario rechazo el ataque con su escudo!!!", 255, 0, 0, True, False, False)
            Exit Sub
        Case "U1" ' <--- User ataco y fallo el golpe
            Call AddtoRichTextBox(frmMain.RecTxt, "Has fallado el golpe!!!", 255, 0, 0, True, False, False)
            Exit Sub
    End Select

    Select Case Left(sData, 2)
        Case "CM"              ' >>>>> Cargar Mapa :: CM
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            UserMap = ReadField(1, Rdata, 44)
            'Obtiene la version del mapa
            If FileExist(DirMapas & "Mapa" & UserMap & ".map", vbNormal) Then
                Open DirMapas & "Mapa" & UserMap & ".map" For Binary As #1
                Seek #1, 1
                Get #1, , tempint
                Close #1
                If tempint = Val(ReadField(2, Rdata, 44)) Then
                    'Si es la vers correcta cambiamos el mapa
                    Call GuardarPasoEnCurso
                    Call SwitchMap(UserMap)
                    Call DescartarTiempoCarga
                    If bLluvia(UserMap) = 0 Then
                        If bRain Then
                            'DX8: la lluvia la gestiona Sound_Render; reiniciamos el ambient
                            Call Sound.Ambient_Stop
                        End If
                    End If
                Else
                    'vers incorrecta
                    MsgBox "Error en los mapas, algun archivo ha sido modificado o esta dañado."
                    Call DeinitTileEngine
                    Call UnloadAllForms
                    End
                End If
            Else
                'no encontramos el mapa en el hd
                MsgBox "Error en los mapas, algun archivo ha sido modificado o esta dañado."
                Call DeinitTileEngine
                Call UnloadAllForms
                Call EscribirGameIni(Config_Inicio)
                End
            End If
            Exit Sub
        Case "PU"                 ' >>>>> Actualiza Posiciï¿½n Usuario :: PU
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            MapData(UserPos.X, UserPos.Y).CharIndex = 0
            UserPos.X = CInt(ReadField(1, Rdata, 44))
            UserPos.Y = CInt(ReadField(2, Rdata, 44))
            MapData(UserPos.X, UserPos.Y).CharIndex = UserCharIndex
            charlist(UserCharIndex).Pos = UserPos
            Exit Sub
        Case "N2" ' <<--- Npc nos impacto (Ahorramos ancho de banda)
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            i = Val(ReadField(1, Rdata, 44))
            Select Case i
                Case bCabeza
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡La criatura te ha pegado en la cabeza por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bBrazoIzquierdo
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡La criatura te ha pegado el brazo izquierdo por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bBrazoDerecho
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡La criatura te ha pegado el brazo derecho por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bPiernaIzquierda
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡La criatura te ha pegado la pierna izquierda por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bPiernaDerecha
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡La criatura te ha pegado la pierna derecha por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bTorso
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡La criatura te ha pegado en el torso por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
            End Select
            Exit Sub
        Case "U2" ' <<--- El user ataco un npc e impacato
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡Le has pegado a la criatura por " & Rdata & "!!", 255, 0, 0, True, False, False)
            Exit Sub
        Case "U3" ' <<--- El user ataco un user y falla
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡" & Rdata & " te ataco y fallo!!", 255, 0, 0, True, False, False)
            Exit Sub
        Case "N4" ' <<--- user nos impacto
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            i = Val(ReadField(1, Rdata, 44))
            Select Case i
                Case bCabeza
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡" & ReadField(3, Rdata, 44) & " te ha pegado en la cabeza por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bBrazoIzquierdo
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡" & ReadField(3, Rdata, 44) & " te ha pegado el brazo izquierdo por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bBrazoDerecho
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡" & ReadField(3, Rdata, 44) & " te ha pegado el brazo derecho por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bPiernaIzquierda
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡" & ReadField(3, Rdata, 44) & " te ha pegado la pierna izquierda por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bPiernaDerecha
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡" & ReadField(3, Rdata, 44) & " te ha pegado la pierna derecha por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bTorso
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡" & ReadField(3, Rdata, 44) & " te ha pegado en el torso por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
            End Select
            Exit Sub
        Case "N5" ' <<--- impactamos un user
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            i = Val(ReadField(1, Rdata, 44))
            Select Case i
                Case bCabeza
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡Le has pegado a " & ReadField(3, Rdata, 44) & " en la cabeza por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bBrazoIzquierdo
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡Le has pegado a " & ReadField(3, Rdata, 44) & " en el brazo izquierdo por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bBrazoDerecho
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡Le has pegado a " & ReadField(3, Rdata, 44) & " en el brazo derecho por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bPiernaIzquierda
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡Le has pegado a " & ReadField(3, Rdata, 44) & " en la pierna izquierda por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bPiernaDerecha
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡Le has pegado a " & ReadField(3, Rdata, 44) & " en la pierna derecha por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
                Case bTorso
                    Call AddtoRichTextBox(frmMain.RecTxt, "¡¡¡Le has pegado a " & ReadField(3, Rdata, 44) & " en el torso por " & Val(ReadField(2, Rdata, 44)), 255, 0, 0, True, False, False)
            End Select
            Exit Sub
        Case "||"                 ' >>>>> Dialogo de Usuarios y NPCs :: ||
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            Dim iuser As Integer
            iuser = Val(ReadField(3, Rdata, 176))
            If iuser > 0 Then
                Dialogos.CrearDialogo ReadField(2, Rdata, 176), iuser, Val(ReadField(1, Rdata, 176))
            Else
                  If PuedoQuitarFoco Then _
                    AddtoRichTextBox frmMain.RecTxt, ReadField(1, Rdata, 126), Val(ReadField(2, Rdata, 126)), Val(ReadField(3, Rdata, 126)), Val(ReadField(4, Rdata, 126)), Val(ReadField(5, Rdata, 126)), Val(ReadField(6, Rdata, 126))
            End If
            Exit Sub
        Case "!!"                ' >>>>> Msgbox :: !!
            If PuedoQuitarFoco Then
                Rdata = Right$(Rdata, Len(Rdata) - 2)
                Call Avisar(Rdata)
            End If
            Exit Sub
        Case "IU"                ' >>>>> Indice de Usuario en Server :: IU
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            UserIndex = Val(Rdata)
            Exit Sub
        Case "IP"                ' >>>>> Indice de Personaje de Usuario :: IP
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            UserCharIndex = Val(Rdata)
            UserPos = charlist(UserCharIndex).Pos
            Call SeguirPasoEnCurso
            Exit Sub
        Case "CC"              ' >>>>> Crear un Personaje :: CC
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            CharIndex = ReadField(4, Rdata, 44)
            X = ReadField(5, Rdata, 44)
            Y = ReadField(6, Rdata, 44)
            
            Call SetCharacterFx(CharIndex, Val(ReadField(9, Rdata, 44)), Val(ReadField(10, Rdata, 44)))
            charlist(CharIndex).Nombre = ReadField(12, Rdata, 44)
            charlist(CharIndex).Criminal = Val(ReadField(13, Rdata, 44))
            charlist(CharIndex).Vida = Val(ReadField(14, Rdata, 44))
            
            Call MakeChar(CharIndex, ReadField(1, Rdata, 44), ReadField(2, Rdata, 44), ReadField(3, Rdata, 44), X, Y, Val(ReadField(7, Rdata, 44)), Val(ReadField(8, Rdata, 44)), Val(ReadField(11, Rdata, 44)), 0)
            
            Exit Sub
        Case "BP"             ' >>>>> Borrar un Personaje :: BP
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            Call EraseChar(Val(Rdata))
            Exit Sub
        Case "MP"             ' >>>>> Mover un Personaje :: MP
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            CharIndex = Val(ReadField(1, Rdata, 44))
            
            If Fx = 0 Then
                
                        Call DoPasosFx(CharIndex)
                        'FX navegando
            
            End If
            
            Call MoveCharbyPos(CharIndex, ReadField(2, Rdata, 44), ReadField(3, Rdata, 44))
            Exit Sub
        Case "CP"             ' >>>>> Cambiar Apariencia Personaje :: CP
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            CharIndex = Val(ReadField(1, Rdata, 44))
            charlist(CharIndex).Muerto = Val(ReadField(3, Rdata, 44)) = 500
            charlist(CharIndex).Body = BodyData(Val(ReadField(2, Rdata, 44)))
            charlist(CharIndex).Head = Val(ReadField(3, Rdata, 44))
            charlist(CharIndex).Heading = Val(ReadField(4, Rdata, 44))
            Call SetCharacterFx(CharIndex, Val(ReadField(7, Rdata, 44)), Val(ReadField(8, Rdata, 44)))
            tempint = Val(ReadField(5, Rdata, 44))
            If tempint <> 0 Then charlist(CharIndex).Arma = WeaponAnimData(tempint)
            tempint = Val(ReadField(6, Rdata, 44))
            If tempint <> 0 Then charlist(CharIndex).Escudo = ShieldAnimData(tempint)
            tempint = Val(ReadField(9, Rdata, 44))
            If tempint <> 0 Then charlist(CharIndex).Casco = tempint
            Exit Sub
        Case "HO"            ' >>>>> Crear un Objeto
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            X = Val(ReadField(2, Rdata, 44))
            Y = Val(ReadField(3, Rdata, 44))
            'ID DEL OBJ EN EL CLIENTE
            MapData(X, Y).ObjGrh.GrhIndex = Val(ReadField(1, Rdata, 44))
            InitGrh MapData(X, Y).ObjGrh, MapData(X, Y).ObjGrh.GrhIndex
            Exit Sub
        Case "BO"           ' >>>>> Borrar un Objeto
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            X = Val(ReadField(1, Rdata, 44))
            Y = Val(ReadField(2, Rdata, 44))
            MapData(X, Y).ObjGrh.GrhIndex = 0
            Exit Sub
        Case "BQ"           ' >>>>> Bloquear Posiciï¿½n
            Dim b As Byte
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            MapData(Val(ReadField(1, Rdata, 44)), Val(ReadField(2, Rdata, 44))).blocked = Val(ReadField(3, Rdata, 44))
            Exit Sub
        Case "TM"           ' >>>>> Play un MIDI :: TM
            If Musica <> 0 Then
                ' apagada: se recuerda la cancion del mapa para cuando se active
                If Val(ReadField(1, Right$(Rdata, Len(Rdata) - 2), 45)) <> 0 Then _
                    CurMidi = Val(ReadField(1, Right$(Rdata, Len(Rdata) - 2), 45)) & ".mid"
            Else
                Rdata = Right$(Rdata, Len(Rdata) - 2)
                If Val(ReadField(1, Rdata, 45)) <> 0 Then
                    'Stop_Midi
                    If Musica = 0 Then
                        CurMidi = Val(ReadField(1, Rdata, 45)) & ".mid"
    'DX8: LoopMidi = Val(ReadField(2, Rdata, 45))  '-- LoopMidi eliminado (loop gestionado por clsSoundEngine)
                        Call CargarMIDI(DirMidi & CurMidi)
                        Call Play_Midi
                    End If
                End If
            End If
            Exit Sub
        Case "TW"          ' >>>>> Play un WAV :: TW
            If Fx = 0 Then
                Rdata = Right$(Rdata, Len(Rdata) - 2)
                ' TW sonido[,x,y]
                Call PlayWaveDS(VersionWav(Val(ReadField(1, Rdata, 44))), Val(ReadField(2, Rdata, 44)), Val(ReadField(3, Rdata, 44)))
            End If
            Exit Sub
        Case "GL" 'Lista de guilds
            Rdata = Right$(Rdata, Len(Rdata) - 2)
            Call frmGuildAdm.ParseGuildList(Rdata)
            Exit Sub
        Case "FO"          ' >>>>> Play un WAV :: TW
            bFogata = True
            'DX8: el fuego lo detecta y reproduce Sound_Render (GRH_FOGATA en el mapa)
            Exit Sub
    End Select

    ' Flecha de un vale de viaje: antes que "VAL", que empieza igual
    If Left$(sData, 4) = "VALF" Then
        Call PanelVale(Mid$(Rdata, 5))
        Exit Sub
    End If

    ' Un rayo va a caer: ZRx,y,tipo,ms
    If Left$(sData, 2) = "ZR" Then
        Call RayoAnunciado(Mid$(Rdata, 3), GetTickCount)
        Exit Sub
    End If

    ' Mercado: abrir, listas, ultimas ventas, pendientes y actualizar
    If Left$(sData, 3) = "ZMI" Then
        Call frmMercado.Abrir(Mid$(Rdata, 4))
        If Not frmMercado.Visible Then frmMercado.Show vbModeless, frmMain
        Exit Sub
    End If
    If Left$(sData, 2) = "ZM" Then
        If Not frmMercado.Visible Then Exit Sub
        Select Case Mid$(sData, 3, 1)
            Case "L": Call frmMercado.CargarAnuncios(Mid$(Rdata, 4))
            Case "O": Call frmMercado.CargarFichas(Mid$(Rdata, 4))
            Case "Y": Call frmMercado.CargarMias(Mid$(Rdata, 4))
            Case "V": Call frmMercado.CargarVentas(Mid$(Rdata, 4))
            Case "E": Call frmMercado.CargarPendientes(Mid$(Rdata, 4))
            Case "A": Call frmMercado.Actualizar(Mid$(Rdata, 4))
        End Select
        Exit Sub
    End If

    ' Fragua: lista de minerales
    If Left$(sData, 3) = "FRG" Then
        Call frmHerrero.CargarFragua(Mid$(Rdata, 4))
        If Not frmHerrero.Visible Then frmHerrero.Show
        Exit Sub
    End If

    ' Carpinteria: lo que se puede construir
    If Left$(sData, 3) = "CRP" Then
        Call frmHerrero.CargarCarpinteria(Mid$(Rdata, 4))
        If Not frmHerrero.Visible Then frmHerrero.Show
        Exit Sub
    End If

    ' Esquilando una oveja: mechones de lana volando (ESQ personaje,1) o fin (ESQ personaje,0)
    If Left$(sData, 3) = "ESQ" Then
        CharIndex = Val(ReadField(1, Mid$(Rdata, 4), 44))
        If CharIndex > 0 Then
            Call Char_Particle_Group_Remove_All(CharIndex)
            If Val(ReadField(2, Mid$(Rdata, 4), 44)) = 1 Then Call PonerParticulasEnPersonaje(CharIndex, 46)
        End If
        Exit Sub
    End If

    ' Alquimia: las recetas
    If Left$(sData, 3) = "ALQ" Then
        Call frmHerrero.CargarAlquimia(Mid$(Rdata, 4))
        If Not frmHerrero.Visible Then frmHerrero.Show
        Exit Sub
    End If

    ' Sastreria: lo que se puede coser
    If Left$(sData, 3) = "SAS" Then
        Call frmHerrero.CargarSastreria(Mid$(Rdata, 4))
        If Not frmHerrero.Visible Then frmHerrero.Show
        Exit Sub
    End If

    ' Encargo en marcha en la fragua, el yunque, la carpinteria o el taller de costura, y su final
    If Left$(sData, 3) = "TRB" Then
        Trabajando = True
        Unload frmHerrero
        Call frmTrabajo.Cargar(Mid$(Rdata, 4))
        If Not frmTrabajo.Visible Then frmTrabajo.Show vbModeless, frmMain
        Exit Sub
    End If
    If sData = "TRF" Then
        If Trabajando Then Unload frmTrabajo
        Exit Sub
    End If

    ' Datos de la ventana de la herreria (al usar el yunque y despues de forjar)
    If Left$(sData, 3) = "HRV" Then
        Call frmHerrero.Cargar(Mid$(Rdata, 4))
        If Not frmHerrero.Visible Then frmHerrero.Show
        Exit Sub
    End If

    ' Cambio de color de un nombre: ciudadano, criminal o newbie
    If Left$(sData, 4) = "NICK" Then
        CharIndex = Val(ReadField(1, Mid$(Rdata, 5), 44))
        If CharIndex > 0 Then charlist(CharIndex).Criminal = Val(ReadField(2, Mid$(Rdata, 5), 44))
        Exit Sub
    End If

    Select Case Left(sData, 3)
        Case "HPN"                  ' >>>>> Vida de una criatura hostil
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            charlist(Val(ReadField(1, Rdata, 44))).Vida = Val(ReadField(2, Rdata, 44))
            Exit Sub
        Case "VAL"                  ' >>>>> Validar Cliente :: VAL
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            If frmBorrar.Visible Then
                Call SendData("BORR" & frmBorrar.txtNombre.Text & "," & frmBorrar.txtPasswd.Text & "," & ValidarLoginMSG(CInt(Rdata)))
            Else
                bK = CLng(ReadField(1, Rdata, Asc(",")))
                bO = 100 'CInt(ReadField(1, Rdata, Asc(",")))
                ModValCoDe = ValidarLoginMSG(CInt(ReadField(2, Rdata, Asc(","))))
                Call Login(ModValCoDe)
            End If
            Exit Sub
        Case "BKW"                  ' >>>>> Pausa :: BKW
            pausa = Not pausa
            Exit Sub
        Case "DIA"                  ' Hora del mundo :: DIA minuto,minutos reales por dia
            Call PonerHora(Val(ReadField(1, Mid$(Rdata, 4), 44)), Val(ReadField(2, Mid$(Rdata, 4), 44)))
            Exit Sub
        Case "LLU"                  ' >>>>> Lluvia :: LLU1 llueve, LLU0 no
            bRain = (Val(Mid$(Rdata, 4)) <> 0)
            If InMapBounds(UserPos.X, UserPos.Y) Then
                bTecho = (MapData(UserPos.X, UserPos.Y).trigger = 1 Or _
                          MapData(UserPos.X, UserPos.Y).trigger = 2 Or _
                          MapData(UserPos.X, UserPos.Y).trigger = 4)
            End If
            Exit Sub
        Case "QDL"                  ' >>>>> Quitar Dialogo :: QDL
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            Call Dialogos.QuitarDialogo(Val(Rdata))
            Exit Sub
        Case "CFX"                  ' >>>>> Mostrar FX sobre Personaje :: CFX
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            CharIndex = Val(ReadField(1, Rdata, 44))
            If Not RetenerFx(CharIndex, Val(ReadField(2, Rdata, 44)), Val(ReadField(3, Rdata, 44))) Then _
                Call SetCharacterFx(CharIndex, Val(ReadField(2, Rdata, 44)), Val(ReadField(3, Rdata, 44)))
            Exit Sub
        Case "PRY"                  ' >>>>> Estela de un hechizo :: PRY origen,destino,tipo
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            Call LanzarEstela(Val(ReadField(1, Rdata, 44)), Val(ReadField(2, Rdata, 44)), Val(ReadField(3, Rdata, 44)))
            Exit Sub
        Case "AYM"                  ' >>>>> Pone Mensaje en Cola GM :: AYM
            Dim n As String, n2 As String
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            n = ReadField(2, Rdata, 176)
            n2 = ReadField(1, Rdata, 176)
            frmMSG.CrearGMmSg n, n2
            frmMSG.Show
            Exit Sub
        Case "EST"                  ' >>>>> Actualiza Estadisticas de Usuario :: EST
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            UserMaxHP = Val(ReadField(1, Rdata, 44))
            UserMinHP = Val(ReadField(2, Rdata, 44))
            UserMaxMAN = Val(ReadField(3, Rdata, 44))
            UserMinMAN = Val(ReadField(4, Rdata, 44))
            UserMaxSTA = Val(ReadField(5, Rdata, 44))
            UserMinSTA = Val(ReadField(6, Rdata, 44))
            UserGLD = Val(ReadField(7, Rdata, 44))
            UserLvl = Val(ReadField(8, Rdata, 44))
            UserPasarNivel = Val(ReadField(9, Rdata, 44))
            UserExp = Val(ReadField(10, Rdata, 44))
            frmMain.exp.Caption = "Exp:" & UserExp & "/" & UserPasarNivel
            frmMain.Hpshp.Width = (((UserMinHP / 100) / (UserMaxHP / 100)) * 94)
            
            If UserMaxMAN > 0 Then
                frmMain.MANShp.Width = (((UserMinMAN + 1 / 100) / (UserMaxMAN + 1 / 100)) * 94)
            Else
                frmMain.MANShp.Width = 0
            End If
            
            frmMain.STAShp.Width = (((UserMinSTA / 100) / (UserMaxSTA / 100)) * 94)
        
            frmMain.GldLbl.Caption = UserGLD
            frmMain.LvlLbl.Caption = UserLvl
            
            If UserMinHP = 0 Then
                UserEstado = 1
            Else
                UserEstado = 0
            End If
        
            Exit Sub
        Case "T01"                  ' >>>>> TRABAJANDO :: TRA
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            UsingSkill = Val(Rdata)
            frmMain.MousePointer = 2
            If InStr(Rdata, ",") > 0 Then Exit Sub      ' sigue en lo mismo: no se repite el aviso
            Select Case UsingSkill
                Case Magia
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre el objetivo...", 100, 100, 120, 0, 0)
                Case Pesca
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre el sitio donde quieres pescar...", 100, 100, 120, 0, 0)
                Case Robar
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre la victima...", 100, 100, 120, 0, 0)
                Case Talar
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre el arbol...", 100, 100, 120, 0, 0)
                Case Mineria
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre el yacimiento...", 100, 100, 120, 0, 0)
                Case FundirMetal
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre la fragua...", 100, 100, 120, 0, 0)
                Case Proyectiles
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre la victima...", 100, 100, 120, 0, 0)
                Case Alquimia
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre la planta...", 100, 100, 120, 0, 0)
                Case Sastreria
                    Call AddtoRichTextBox(frmMain.RecTxt, "Haz click sobre la oveja...", 100, 100, 120, 0, 0)
            End Select
            Exit Sub
        Case "CSI"                 ' >>>>> Actualiza Slot Inventario :: CSI
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            Slot = ReadField(1, Rdata, 44)
            UserInventory(Slot).OBJIndex = ReadField(2, Rdata, 44)
            UserInventory(Slot).Name = ReadField(3, Rdata, 44)
            UserInventory(Slot).amount = ReadField(4, Rdata, 44)
            UserInventory(Slot).Equipped = ReadField(5, Rdata, 44)
            UserInventory(Slot).GrhIndex = Val(ReadField(6, Rdata, 44))
            UserInventory(Slot).OBJType = Val(ReadField(7, Rdata, 44))
            UserInventory(Slot).MaxHit = Val(ReadField(8, Rdata, 44))
            UserInventory(Slot).MinHit = Val(ReadField(9, Rdata, 44))
            UserInventory(Slot).Def = Val(ReadField(10, Rdata, 44))
            UserInventory(Slot).Valor = Val(ReadField(11, Rdata, 44))
            UserInventory(Slot).MinDef = Val(ReadField(12, Rdata, 44))
            UserInventory(Slot).ClasesUso = ReadField(13, Rdata, 44)
        
            tempstr = ""
            If UserInventory(Slot).Equipped = 1 Then
                tempstr = tempstr & "(Eqp)"
            End If
            
            If UserInventory(Slot).amount > 0 Then
                tempstr = tempstr & "(" & UserInventory(Slot).amount & ") " & UserInventory(Slot).Name
            Else
                tempstr = tempstr & UserInventory(Slot).Name
            End If
            
            bInvMod = True
            
            Exit Sub
        '[KEVIN]-------------------------------------------------------
        '**********************************************************************
        Case "SBO"                 ' >>>>> Actualiza Inventario Banco :: SBO
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            Slot = ReadField(1, Rdata, 44)
            UserBancoInventory(Slot).OBJIndex = ReadField(2, Rdata, 44)
            UserBancoInventory(Slot).Name = ReadField(3, Rdata, 44)
            UserBancoInventory(Slot).amount = ReadField(4, Rdata, 44)
            UserBancoInventory(Slot).GrhIndex = Val(ReadField(5, Rdata, 44))
            UserBancoInventory(Slot).OBJType = Val(ReadField(6, Rdata, 44))
            UserBancoInventory(Slot).MaxHit = Val(ReadField(7, Rdata, 44))
            UserBancoInventory(Slot).MinHit = Val(ReadField(8, Rdata, 44))
            UserBancoInventory(Slot).Def = Val(ReadField(9, Rdata, 44))
        
            tempstr = ""
            
            If UserBancoInventory(Slot).amount > 0 Then
                tempstr = tempstr & "(" & UserBancoInventory(Slot).amount & ") " & UserBancoInventory(Slot).Name
            Else
                tempstr = tempstr & UserBancoInventory(Slot).Name
            End If
            
            bInvMod = True
            
            Exit Sub
        '************************************************************************
        '[/KEVIN]-------
        Case "SHS"                ' >>>>> Agrega hechizos a Lista Spells :: SHS
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            Slot = ReadField(1, Rdata, 44)
            UserHechizos(Slot) = ReadField(2, Rdata, 44)
            If Slot > frmMain.hlst.ListCount Then
                frmMain.hlst.AddItem ReadField(3, Rdata, 44)
            Else
                frmMain.hlst.List(Slot - 1) = ReadField(3, Rdata, 44)
            End If
            RejillaPintarCasilla frmMain.picHech, Slot, UserHechizos(Slot), frmMain.hlst.ListIndex + 1
            Exit Sub
        Case "ATR"               ' >>>>> Recibir Atributos del Personaje :: ATR
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            For i = 1 To NUMATRIBUTOS
                UserAtributos(i) = Val(ReadField(i, Rdata, 44))
            Next i
            LlegaronAtrib = True
            Exit Sub
            
        Case "DOK"               ' >>>>> Descansar OK :: DOK
            UserDescansar = Not UserDescansar
            Exit Sub
        Case "SPL"
            Rdata = Right(Rdata, Len(Rdata) - 3)
            For i = 1 To Val(ReadField(1, Rdata, 44))
                frmSpawnList.lstCriaturas.AddItem ReadField(i + 1, Rdata, 44)
            Next i
            frmSpawnList.Show
            Exit Sub
        Case "HLQ"                  ' >>>>> Cuenta creada con exito :: HLQ
            ' El servidor confirma la creacion de la cuenta (esta cuenta ya esta logueada)
            MsgBox "La cuenta fue creada con éxito.", vbInformation + vbOKOnly, "Creación de cuenta"
            Exit Sub
        Case "ERR"
            Rdata = Right$(Rdata, Len(Rdata) - 3)
            frmOldPersonaje.MousePointer = 1
            frmPasswd.MousePointer = 1
            If Not frmCrearPersonaje.Visible And EstadoLogin <> LoginAccount And EstadoLogin <> Normal And EstadoLogin <> RecuperarPass Then frmMain.Socket1.Disconnect
            If InStr(Rdata, "cambiada con") > 0 Then Unload frmCambiarPass
            MsgBox Rdata
            Exit Sub
    End Select
    
    Select Case Left(sData, 4)
        Case "CEGU"
            UserCiego = True
            Exit Sub
        Case "DUMB"
            UserEstupido = True
            Exit Sub
        Case "NATR" ' >>>>> Recibe atributos para el nuevo personaje
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            UserAtributos(1) = ReadField(1, Rdata, 44)
            UserAtributos(2) = ReadField(2, Rdata, 44)
            UserAtributos(3) = ReadField(3, Rdata, 44)
            UserAtributos(4) = ReadField(4, Rdata, 44)
            UserAtributos(5) = ReadField(5, Rdata, 44)
            
            frmCrearPersonaje.lbFuerza.Caption = UserAtributos(1)
            frmCrearPersonaje.lbInteligencia.Caption = UserAtributos(2)
            frmCrearPersonaje.lbAgilidad.Caption = UserAtributos(3)
            frmCrearPersonaje.lbCarisma.Caption = UserAtributos(4)
            frmCrearPersonaje.lbConstitucion.Caption = UserAtributos(5)
            Exit Sub
        Case "MISR"             ' >>>>> Vaciar el panel de misiones
            Call PanelVaciar
            Exit Sub
        Case "MISP"             ' >>>>> Una mision del panel
            Call PanelPoner(Mid$(Rdata, 5))
            Exit Sub
        Case "MISX"             ' >>>>> Quitar una mision del panel
            Call PanelQuitar(Val(Mid$(Rdata, 5)))
            Exit Sub
        Case "MISF"             ' >>>>> Hacia donde apunta la flecha
            Call PanelDestino(Mid$(Rdata, 5))
            Exit Sub
        Case "MISM"             ' >>>>> Marcas ! y ? sobre los NPC
            Call PanelMarcas(Mid$(Rdata, 5))
            Exit Sub
        Case "MISC"             ' >>>>> Vaciar la ventana de misiones
            Call frmMisiones.Vaciar
            Exit Sub
        Case "MISQ"             ' >>>>> Una mision de la ventana
            Call frmMisiones.Agregar(Mid$(Rdata, 5))
            Exit Sub
        Case "MISV"             ' >>>>> Mostrar la ventana de misiones
            Call frmMisiones.Mostrar(Val(Mid$(Rdata, 5)) = 1)
            Exit Sub
        Case "MCAR"              ' >>>>> Mostrar Cartel :: MCAR
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            Call InitCartel(ReadField(1, Rdata, 176), CInt(ReadField(2, Rdata, 176)))
            Exit Sub
        Case "NPCI"              ' >>>>> Recibe Item del Inventario de un NPC :: NPCI
            Rdata = Right(Rdata, Len(Rdata) - 4)
            NPCInvDim = NPCInvDim + 1
            NPCInventory(NPCInvDim).Name = ReadField(1, Rdata, 44)
            NPCInventory(NPCInvDim).amount = ReadField(2, Rdata, 44)
            NPCInventory(NPCInvDim).Valor = ReadField(3, Rdata, 44)
            NPCInventory(NPCInvDim).GrhIndex = ReadField(4, Rdata, 44)
            NPCInventory(NPCInvDim).OBJIndex = ReadField(5, Rdata, 44)
            NPCInventory(NPCInvDim).OBJType = ReadField(6, Rdata, 44)
            NPCInventory(NPCInvDim).MaxHit = ReadField(7, Rdata, 44)
            NPCInventory(NPCInvDim).MinHit = ReadField(8, Rdata, 44)
            NPCInventory(NPCInvDim).Def = ReadField(9, Rdata, 44)
            NPCInventory(NPCInvDim).C1 = ReadField(10, Rdata, 44)
            NPCInventory(NPCInvDim).C2 = ReadField(11, Rdata, 44)
            NPCInventory(NPCInvDim).C3 = ReadField(12, Rdata, 44)
            NPCInventory(NPCInvDim).C4 = ReadField(13, Rdata, 44)
            NPCInventory(NPCInvDim).C5 = ReadField(14, Rdata, 44)
            NPCInventory(NPCInvDim).C6 = ReadField(15, Rdata, 44)
            NPCInventory(NPCInvDim).C7 = ReadField(16, Rdata, 44)
            frmComerciar.List1(0).AddItem NPCInventory(NPCInvDim).Name
            
            bInvMod = True
            Exit Sub
        Case "EHYS"              ' Actualiza Hambre y Sed :: EHYS
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            UserMaxAGU = Val(ReadField(1, Rdata, 44))
            UserMinAGU = Val(ReadField(2, Rdata, 44))
            UserMaxHAM = Val(ReadField(3, Rdata, 44))
            UserMinHAM = Val(ReadField(4, Rdata, 44))
            frmMain.AGUAsp.Width = (((UserMinAGU / 100) / (UserMaxAGU / 100)) * 94)
            frmMain.COMIDAsp.Width = (((UserMinHAM / 100) / (UserMaxHAM / 100)) * 94)
            Exit Sub
        Case "FAMA"             ' >>>>> Recibe Fama de Personaje :: FAMA
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            UserReputacion.AsesinoRep = Val(ReadField(1, Rdata, 44))
            UserReputacion.BandidoRep = Val(ReadField(2, Rdata, 44))
            UserReputacion.BurguesRep = Val(ReadField(3, Rdata, 44))
            UserReputacion.LadronesRep = Val(ReadField(4, Rdata, 44))
            UserReputacion.NobleRep = Val(ReadField(5, Rdata, 44))
            UserReputacion.PlebeRep = Val(ReadField(6, Rdata, 44))
            UserReputacion.Promedio = Val(ReadField(7, Rdata, 44))
            LlegoFama = True
            Exit Sub
        Case "SUNI"             ' >>>>> Subir Nivel :: SUNI
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            SkillPoints = SkillPoints + Val(Rdata)
            frmMain.Label1.Visible = True
            Exit Sub
        Case "NENE"             ' >>>>> Nro de Personajes :: NENE
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            AddtoRichTextBox frmMain.RecTxt, "Hay " & Rdata & " npcs.", 255, 255, 255, 0, 0
            Exit Sub
        Case "RSOS"             ' >>>>> Mensaje :: RSOS
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            frmMSG.List1.AddItem Rdata
            Exit Sub
        Case "MSOS"             ' >>>>> Mensaje :: MSOS
            frmMSG.Show
            Exit Sub
        Case "FMSG"             ' >>>>> Foros :: FMSG
            Rdata = Right$(Rdata, Len(Rdata) - 4)
            frmForo.List.AddItem ReadField(1, Rdata, 176)
            frmForo.Text(frmForo.List.ListCount - 1).Text = ReadField(2, Rdata, 176)
            Load frmForo.Text(frmForo.List.ListCount)
            Exit Sub
        Case "MFOR"             ' >>>>> Foros :: MFOR
            If Not frmForo.Visible Then
                  frmForo.Show
            End If
            Exit Sub
    End Select
    
    Select Case Left(sData, 5)
        Case "MEDOK"            ' >>>>> Meditar OK :: MEDOK
            UserMeditar = Not UserMeditar
            Exit Sub
        Case "NOVER"             ' >>>>> Invisible :: NOVER
            Rdata = Right$(Rdata, Len(Rdata) - 5)
            CharIndex = Val(ReadField(1, Rdata, 44))
            charlist(CharIndex).invisible = (Val(ReadField(2, Rdata, 44)) = 1)
            Exit Sub
        Case "INIAC"
            Rdata = Right$(Rdata, Len(Rdata) - 5)
            Call LimpiarPJsCuentas
            EstadoLogin = LoginAccount   ' tras crear un personaje se quedaba en otro estado
            frmCuent.Label3.Caption = ReadField(1, Rdata, 44)
            ' Al crear un personaje, la pantalla de creacion (modal) sigue encima: se cierra
            If frmCrearPersonaje.Visible Then Unload frmCrearPersonaje
            frmCuent.Show    ' sin SetFocus: falla si hay un aviso abierto delante
            If frmConnect.Visible Then Unload frmConnect
            Exit Sub
        Case "ADDPJ"
            Rdata = Right$(Rdata, Len(Rdata) - 5)
            rcvName = ReadField(1, Rdata, 44)
            rcvIndex = CLng(ReadField(2, Rdata, 44))
            rcvHead = CLng(ReadField(3, Rdata, 44))
            rcvBody = CLng(ReadField(4, Rdata, 44))
            rcvWeapon = CLng(ReadField(5, Rdata, 44))
            rcvShield = CLng(ReadField(6, Rdata, 44))
            rcvCasco = CLng(ReadField(7, Rdata, 44))
            rcvCrimi = (CLng(ReadField(8, Rdata, 44)) = 1)
            rcvBaned = CLng(ReadField(9, Rdata, 44))
            rcvLevel = CLng(ReadField(10, Rdata, 44))
            rcvClase = ReadField(11, Rdata, 44)
            rcvMuerto = CLng(ReadField(12, Rdata, 44))
            rcvGM = CLng(ReadField(13, Rdata, 44))
            Call DibujarTodo(rcvIndex - 1, CLng(rcvBody), CLng(rcvHead), CLng(rcvCasco), CLng(rcvShield), CLng(rcvWeapon), CLng(rcvBaned), rcvName, CLng(rcvLevel), rcvClase, CLng(rcvMuerto), CLng(rcvGM))
            Exit Sub
    End Select
    
    Select Case Left(sData, 6)
        Case "NSEGUE"
            UserCiego = False
            Exit Sub
        Case "NESTUP"
            UserEstupido = False
            Exit Sub
        Case "SKILLS"           ' >>>>> Recibe Skills del Personaje :: SKILLS
            Rdata = Right$(Rdata, Len(Rdata) - 6)
            For i = 1 To NUMSKILLS
                UserSkills(i) = Val(ReadField(i, Rdata, 44))
            Next i
            LlegaronSkills = True
            Exit Sub
        Case "LSTCRI"
            Rdata = Right(Rdata, Len(Rdata) - 6)
            For i = 1 To Val(ReadField(1, Rdata, 44))
                frmEntrenador.lstCriaturas.AddItem ReadField(i + 1, Rdata, 44)
            Next i
            frmEntrenador.Show
            Exit Sub
        Case "GENPAS"
            Rdata = Right$(Rdata, Len(Rdata) - 6)
            Call AvisarClaveNueva(Rdata)
            On Error Resume Next: Unload frmRecuperarCuenta
            Exit Sub
        Case "PEDPRE"
            Rdata = Right$(Rdata, Len(Rdata) - 6)
            If frmCambiarPass.Visible Then
                frmCambiarPass.txtPregunta.Caption = Rdata
                Exit Sub
            End If
            If frmRecuperarCuenta.Visible Then
                Call frmRecuperarCuenta.PasoDos(Rdata)
            End If
            Exit Sub
        Case "REPASS"
            Rdata = Right$(Rdata, Len(Rdata) - 6)
            MsgBox Rdata
            Exit Sub
    End Select
    
    Select Case Left(sData, 7)
        Case "GUILDNE"
            Rdata = Right(Rdata, Len(Rdata) - 7)
            Call frmGuildNews.ParseGuildNews(Rdata)
            Exit Sub
        Case "PEACEDE"
            Rdata = Right(Rdata, Len(Rdata) - 7)
            Call frmUserRequest.recievePeticion(Rdata)
            Exit Sub
        Case "PEACEPR"
            Rdata = Right(Rdata, Len(Rdata) - 7)
            Call frmPeaceProp.ParsePeaceOffers(Rdata)
            Exit Sub
        Case "CHRINFO"
            Rdata = Right(Rdata, Len(Rdata) - 7)
            Call frmCharInfo.parseCharInfo(Rdata)
            Exit Sub
        Case "LEADERI"
            Rdata = Right(Rdata, Len(Rdata) - 7)
            Call frmGuildLeader.ParseLeaderInfo(Rdata)
            Exit Sub
        Case "CLANDET"
            Rdata = Right(Rdata, Len(Rdata) - 7)
            Call frmGuildBrief.ParseGuildInfo(Rdata)
            Exit Sub
        Case "SHOWFUN"
            CreandoClan = True
            Call frmGuildFoundation.Show(vbModeless, frmMain)
            Exit Sub
        Case "PARADOK"         ' >>>>> Paralizar OK :: PARADOK
            UserParalizado = Not UserParalizado
            Exit Sub
        Case "PETICIO"         ' >>>>> Paralizar OK :: PARADOK
            Rdata = Right(Rdata, Len(Rdata) - 7)
            Call frmUserRequest.recievePeticion(Rdata)
            Call frmUserRequest.Show(vbModeless, frmMain)
            Exit Sub
        Case "TRANSOK"           ' Transacciï¿½n OK :: TRANSOK
            If frmComerciar.Visible Then
                i = 1
                Do While i <= UBound(UserInventory)
                    If UserInventory(i).OBJIndex <> 0 Then
                            frmComerciar.List1(1).AddItem UserInventory(i).Name
                    Else
                            frmComerciar.List1(1).AddItem "Nada"
                    End If
                    i = i + 1
                Loop
                Rdata = Right(Rdata, Len(Rdata) - 7)
                
                If ReadField(2, Rdata, 44) = "0" Then
                        frmComerciar.List1(0).ListIndex = frmComerciar.LastIndex1
                Else
                        frmComerciar.List1(1).ListIndex = frmComerciar.LastIndex2
                End If
            End If
            Exit Sub
        '[KEVIN]------------------------------------------------------------------
        '*********************************************************************************
        Case "BANCOOK"           ' Banco OK :: BANCOOK
            If frmBancoObj.Visible Then
                i = 1
                Do While i <= UBound(UserInventory)
                    If UserInventory(i).OBJIndex <> 0 Then
                            frmBancoObj.List1(1).AddItem UserInventory(i).Name
                    Else
                            frmBancoObj.List1(1).AddItem "Nada"
                    End If
                    i = i + 1
                Loop
                
                ii = 1
                Do While ii <= UBound(UserBancoInventory)
                    If UserBancoInventory(ii).OBJIndex <> 0 Then
                            frmBancoObj.List1(0).AddItem UserBancoInventory(ii).Name
                    Else
                            frmBancoObj.List1(0).AddItem "Nada"
                    End If
                    ii = ii + 1
                Loop
                
                Rdata = Right(Rdata, Len(Rdata) - 7)
                
                If ReadField(2, Rdata, 44) = "0" Then
                        frmBancoObj.List1(0).ListIndex = frmBancoObj.LastIndex1
                Else
                        frmBancoObj.List1(1).ListIndex = frmBancoObj.LastIndex2
                End If
            End If
            Exit Sub
        '[/KEVIN]************************************************************************
        '----------------------------------------------------------------------------------
    End Select
    
    '[Alejo]
    Select Case UCase(Left(Rdata, 9))
    Case "COMUSUINV"
        Rdata = Right(Rdata, Len(Rdata) - 9)
        OtroInventario(1).OBJIndex = ReadField(2, Rdata, 44)
        OtroInventario(1).Name = ReadField(3, Rdata, 44)
        OtroInventario(1).amount = ReadField(4, Rdata, 44)
        OtroInventario(1).Equipped = ReadField(5, Rdata, 44)
        OtroInventario(1).GrhIndex = Val(ReadField(6, Rdata, 44))
        OtroInventario(1).OBJType = Val(ReadField(7, Rdata, 44))
        OtroInventario(1).MaxHit = Val(ReadField(8, Rdata, 44))
        OtroInventario(1).MinHit = Val(ReadField(9, Rdata, 44))
        OtroInventario(1).Def = Val(ReadField(10, Rdata, 44))
        OtroInventario(1).Valor = Val(ReadField(11, Rdata, 44))
        
        frmComerciarUsu.List2.Clear
        
        frmComerciarUsu.List2.AddItem OtroInventario(1).Name
        frmComerciarUsu.List2.ItemData(frmComerciarUsu.List2.NewIndex) = OtroInventario(1).amount
        
        frmComerciarUsu.lblEstadoResp.Visible = False
    End Select
    
End Sub

Sub SendData(ByVal sdData As String)
Dim retcode

Dim AuxCmd As String
AuxCmd = UCase(Left(sdData, 5))

bK = GenCrC(bK, sdData)

bO = bO + 1
If bO > 10000 Then bO = 100

'Agregamos el fin de linea
sdData = sdData & "~" & bK & ENDC

'Para evitar el spamming
If AuxCmd = "DEMSG" And Len(sdData) > 8000 Then
    Exit Sub
ElseIf Len(sdData) > 300 And AuxCmd <> "DEMSG" Then
    Exit Sub
End If

retcode = frmMain.Socket1.Write(sdData, Len(sdData))

End Sub

Public Sub EnviarLoginCuenta(ByVal sNombre As String, ByVal sPass As String)
    nombrecuent = sNombre
    UserPassword = MD5String(sPass)
    MD5HushYo = UserPassword
    EstadoLogin = LoginAccount
    Call Login(0)
End Sub

Public Sub EnviarCrearCuenta(ByVal sNombre As String, ByVal sPass As String, ByVal sEmail As String)
    frmCrearAccount.Show vbModal, frmAccLogin
End Sub

' La clave nueva vale para la cuenta y para todos sus personajes.
Private Sub AvisarClaveNueva(ByVal Clave As String)
    Dim Texto As String
    Texto = "Tu nueva contraseña es: " & Clave & vbCrLf & vbCrLf
    On Error Resume Next    ' el portapapeles puede estar ocupado por otro programa
    Clipboard.Clear
    Clipboard.SetText Clave
    If Err.Number = 0 Then
        Texto = Texto & "Ya está copiada: puedes pegarla con Ctrl+V."
    Else
        Texto = Texto & "Apúntala antes de cerrar este aviso."
    End If
    On Error GoTo 0
    MsgBox Texto & " Cámbiala por una tuya desde el panel de la cuenta.", vbInformation, "Contraseña nueva"
End Sub

' Conecta para recuperar o eliminar una cuenta. Con RecuperarPass, Login no manda
' nada al validar el cliente; con otro estado intentaria entrar con una cuenta.
Public Function ConectarSinEntrar() As Boolean
    Dim Inicio As Long
    EstadoLogin = RecuperarPass
    If Not frmMain.Socket1.Connected Then
        frmMain.Socket1.HostAddress = CurServerIp
        frmMain.Socket1.RemotePort = CurServerPort
        frmMain.Socket1.Connect
        Inicio = GetTickCount
        Do While Not frmMain.Socket1.Connected
            DoEvents
            If GetTickCount - Inicio > 3000 Then
                MsgBox "No se ha podido establecer conexion con el servidor.", vbCritical
                Exit Function
            End If
        Loop
    End If
    ConectarSinEntrar = True
End Function

Sub Login(ByVal valcode As Integer)
Dim Passcliente As String
Passcliente = "orophin"

If EstadoLogin >= Normal And EstadoLogin <= RecuperarPass Then
    Select Case EstadoLogin
        Case Normal
            SendData "OOLOGI" & PJClickeado & "," & nombrecuent
        Case LoginAccount
            SendData "ALOGIN" & nombrecuent & "," & UserPassword & "," & App.Major & "." & App.Minor & "." & App.Revision & "," & MD5HushYo
        Case BorrarPj
            SendData "BORR" & PJClickeado & "," & nombrecuent
        Case CrearNuevoPj
            SendData ("PASSCL" & Passcliente) 'Validar el cliente antes de crear un personaje de cuenta
            SendData ("NLOGIN" & UserName & "," & UserPassword _
            & "," & 0 & "," & 0 & "," _
            & App.Major & "." & App.Minor & "." & App.Revision & _
            "," & UserRaza & "," & UserSexo & "," & UserClase & "," & _
            UserAtributos(1) & "," & UserAtributos(2) & "," & UserAtributos(3) _
            & "," & UserAtributos(4) & "," & UserAtributos(5) _
             & "," & UserSkills(1) & "," & UserSkills(2) _
             & "," & UserSkills(3) & "," & UserSkills(4) _
             & "," & UserSkills(5) & "," & UserSkills(6) _
             & "," & UserSkills(7) & "," & UserSkills(8) _
             & "," & UserSkills(9) & "," & UserSkills(10) _
             & "," & UserSkills(11) & "," & UserSkills(12) _
             & "," & UserSkills(13) & "," & UserSkills(14) _
             & "," & UserSkills(15) & "," & UserSkills(16) _
             & "," & UserSkills(17) & "," & UserSkills(18) _
             & "," & UserSkills(19) & "," & UserSkills(20) _
             & "," & UserSkills(21) & "," & UserSkills(22) _
             & "," & UserEmail & "," & UserHogar & "," & ModValCoDe & "," & nombrecuent)
    End Select
    Exit Sub
End If

'Personaje grabado
If SendNewChar = False Then
    SendData ("PASSCL" & Passcliente) 'Comprobar pass del cliente ahora
    SendData ("OLOGIN" & UserName & "," & UserPassword & "," & App.Major & "." & App.Minor & "." & App.Revision & "," & valcode)
End If

'Crear personaje
If SendNewChar = True Then
    SendData ("PASSCL" & Passcliente) 'Comprobar pass del cliente ahora
    SendData ("NLOGIN" & UserName & "," & UserPassword _
    & "," & 0 & "," & 0 & "," _
    & App.Major & "." & App.Minor & "." & App.Revision & _
    "," & UserRaza & "," & UserSexo & "," & UserClase & "," & _
    UserAtributos(1) & "," & UserAtributos(2) & "," & UserAtributos(3) _
    & "," & UserAtributos(4) & "," & UserAtributos(5) _
     & "," & UserSkills(1) & "," & UserSkills(2) _
     & "," & UserSkills(3) & "," & UserSkills(4) _
     & "," & UserSkills(5) & "," & UserSkills(6) _
     & "," & UserSkills(7) & "," & UserSkills(8) _
     & "," & UserSkills(9) & "," & UserSkills(10) _
     & "," & UserSkills(11) & "," & UserSkills(12) _
     & "," & UserSkills(13) & "," & UserSkills(14) _
     & "," & UserSkills(15) & "," & UserSkills(16) _
     & "," & UserSkills(17) & "," & UserSkills(18) _
     & "," & UserSkills(19) & "," & UserSkills(20) _
     & "," & UserSkills(21) & "," & UserSkills(22) _
     & "," & UserEmail & "," & UserHogar & "," & valcode)          '[Efestos]Nuevo skill 22
End If

End Sub
