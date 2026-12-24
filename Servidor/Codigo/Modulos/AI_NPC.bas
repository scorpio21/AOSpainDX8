Attribute VB_Name = "AI"
'Argentum Online 0.9.0.2
'Copyright (C) 2002 Márquez Pablo Ignacio
'guardias
'This program is free software; you can redistribute it and/or modify
'it under the terms of the GNU General Public License as published by
'the Free Software Foundation; either version 2 of the License, or
'any later version.
'ciudadano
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
'Calle 3 número 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Código Postal 1900
'Pablo Ignacio Márquez
Option Explicit

Public Const ESTATICO = 1
Public Const MUEVE_AL_AZAR = 2
Public Const NPC_MALO_ATACA_USUARIOS_BUENOS = 3
Public Const NPCDEFENSA = 4
Public Const GUARDIAS_ATACAN_CRIMINALES = 5
Public Const GUARDIAS_ATACAN_CIUDADANOS = 6
Public Const SIGUE_AMO = 8
Public Const NPC_ATACA_NPC = 9
Public Const NPC_PATHFINDING = 10



'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'                        Modulo AI_NPC
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'AI de los NPC
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿
'?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿?¿

Private Sub GuardiasAI(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim UI As Integer

For HeadingLoop = NORTH To WEST
    nPos = Npclist(NpcIndex).Pos
    Call HeadtoPos(HeadingLoop, nPos)
    If InMapBounds(nPos.Map, nPos.X, nPos.Y) Then
        UI = MapData(nPos.Map, nPos.X, nPos.Y).UserIndex
        If UI > 0 Then
              If UserList(UI).Flags.Muerto = 0 Then
                     '¿ES CRIMINAL?
                     If criminal(UI) Then
                            Call ChangeNPCChar(ToMap, 0, nPos.Map, NpcIndex, Npclist(NpcIndex).Char.Body, Npclist(NpcIndex).Char.Head, HeadingLoop)
                            Call NpcAtacaUser(NpcIndex, UI)
                            Exit Sub
                     ElseIf Npclist(NpcIndex).Flags.AttackedBy = UserList(UI).Name _
                               And Not Npclist(NpcIndex).Flags.Follow Then
                           Call ChangeNPCChar(ToMap, 0, nPos.Map, NpcIndex, Npclist(NpcIndex).Char.Body, Npclist(NpcIndex).Char.Head, HeadingLoop)
                           Call NpcAtacaUser(NpcIndex, UI)
                           Exit Sub
                     End If
              End If
        End If
    End If
Next HeadingLoop

Call RestoreOldMovement(NpcIndex)

End Sub
Private Sub GuardiasMA(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim UI As Integer

For HeadingLoop = NORTH To WEST
    nPos = Npclist(NpcIndex).Pos
    Call HeadtoPos(HeadingLoop, nPos)
    If InMapBounds(nPos.Map, nPos.X, nPos.Y) Then
        UI = MapData(nPos.Map, nPos.X, nPos.Y).UserIndex
        If UI > 0 Then
              If UserList(UI).Flags.Muerto = 0 Then
                     '¿ES CIUDADANO?
                     If Not criminal(UI) Then
                            Call ChangeNPCChar(ToMap, 0, nPos.Map, NpcIndex, Npclist(NpcIndex).Char.Body, Npclist(NpcIndex).Char.Head, HeadingLoop)
                            Call NpcAtacaUser(NpcIndex, UI)
                            Exit Sub
                     ElseIf Npclist(NpcIndex).Flags.AttackedBy = UserList(UI).Name _
                               And Not Npclist(NpcIndex).Flags.Follow Then
                           Call ChangeNPCChar(ToMap, 0, nPos.Map, NpcIndex, Npclist(NpcIndex).Char.Body, Npclist(NpcIndex).Char.Head, HeadingLoop)
                           Call NpcAtacaUser(NpcIndex, UI)
                           Exit Sub
                     End If
              End If
        End If
    End If
Next HeadingLoop

Call RestoreOldMovement(NpcIndex)

End Sub

Private Sub HostilMalvadoAI(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim UI As Integer
For HeadingLoop = NORTH To WEST
    nPos = Npclist(NpcIndex).Pos
    Call HeadtoPos(HeadingLoop, nPos)
    If InMapBounds(nPos.Map, nPos.X, nPos.Y) Then
        UI = MapData(nPos.Map, nPos.X, nPos.Y).UserIndex
        If UI > 0 Then
            If UserList(UI).Flags.Muerto = 0 Then
                If Npclist(NpcIndex).Flags.LanzaSpells <> 0 Then
                    Dim k As Integer
                    k = RandomNumber(1, Npclist(NpcIndex).Flags.LanzaSpells)
                    Call NpcLanzaUnSpell(NpcIndex, UI)
                End If
                Call ChangeNPCChar(ToMap, 0, nPos.Map, NpcIndex, Npclist(NpcIndex).Char.Body, Npclist(NpcIndex).Char.Head, HeadingLoop)
                Call NpcAtacaUser(NpcIndex, MapData(nPos.Map, nPos.X, nPos.Y).UserIndex)
                Exit Sub
            End If
        End If
    End If
Next HeadingLoop

Call RestoreOldMovement(NpcIndex)

End Sub


Private Sub HostilBuenoAI(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim UI As Integer
For HeadingLoop = NORTH To WEST
    nPos = Npclist(NpcIndex).Pos
    Call HeadtoPos(HeadingLoop, nPos)
    If InMapBounds(nPos.Map, nPos.X, nPos.Y) Then
        UI = MapData(nPos.Map, nPos.X, nPos.Y).UserIndex
        If UI > 0 Then
            If UserList(UI).Name = Npclist(NpcIndex).Flags.AttackedBy Then
                If UserList(UI).Flags.Muerto = 0 Then
                        If Npclist(NpcIndex).Flags.LanzaSpells > 0 Then
                          Dim k As Integer
                          k = RandomNumber(1, Npclist(NpcIndex).Flags.LanzaSpells)
                          Call NpcLanzaUnSpell(NpcIndex, UI)
                        End If
                        Call ChangeNPCChar(ToMap, 0, nPos.Map, NpcIndex, Npclist(NpcIndex).Char.Body, Npclist(NpcIndex).Char.Head, HeadingLoop)
                        Call NpcAtacaUser(NpcIndex, UI)
                        Exit Sub
                End If
            End If
        End If
    End If
Next HeadingLoop

Call RestoreOldMovement(NpcIndex)

End Sub

Private Sub IrUsuarioCercano(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim UI As Integer
For Y = Npclist(NpcIndex).Pos.Y - 10 To Npclist(NpcIndex).Pos.Y + 10
    For X = Npclist(NpcIndex).Pos.X - 10 To Npclist(NpcIndex).Pos.X + 10
        If X >= MinXBorder And X <= MaxXBorder And Y >= MinYBorder And Y <= MaxYBorder Then
               UI = MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex
               If UI > 0 Then
                  If UserList(UI).Flags.Muerto = 0 And UserList(UI).Flags.Invisible = 0 Then
                       If Npclist(NpcIndex).Flags.LanzaSpells <> 0 Then Call NpcLanzaUnSpell(NpcIndex, UI)
                       tHeading = FindDirection(Npclist(NpcIndex).Pos, UserList(MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex).Pos)
                       If CorreaPersigue(NpcIndex, UI) Then Call MoveNPCChar(NpcIndex, tHeading)
                       Exit Sub
                  End If
               End If
        End If
    Next X
Next Y

Call RestoreOldMovement(NpcIndex)

End Sub

Private Sub SeguirAgresor(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim UI As Integer

For Y = Npclist(NpcIndex).Pos.Y - 10 To Npclist(NpcIndex).Pos.Y + 10
    For X = Npclist(NpcIndex).Pos.X - 10 To Npclist(NpcIndex).Pos.X + 10
        If X >= MinXBorder And X <= MaxXBorder And Y >= MinYBorder And Y <= MaxYBorder Then
            UI = MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex
            If UI > 0 Then
                If UserList(UI).Name = Npclist(NpcIndex).Flags.AttackedBy Then
                    If UserList(UI).Flags.Muerto = 0 And UserList(UI).Flags.Invisible = 0 Then
                         If Npclist(NpcIndex).Flags.LanzaSpells > 0 Then
                              Dim k As Integer
                              k = RandomNumber(1, Npclist(NpcIndex).Flags.LanzaSpells)
                              Call NpcLanzaUnSpell(NpcIndex, UI)
                         End If
                         tHeading = FindDirection(Npclist(NpcIndex).Pos, UserList(MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex).Pos)
                         If CorreaPersigue(NpcIndex, UI) Then Call MoveNPCChar(NpcIndex, tHeading)
                         Exit Sub
                    End If
                End If
            End If
        End If
    Next X
Next Y

Call RestoreOldMovement(NpcIndex)

End Sub

Private Sub RestoreOldMovement(ByVal NpcIndex As Integer)

If Npclist(NpcIndex).MaestroUser = 0 Then
    Npclist(NpcIndex).Movement = Npclist(NpcIndex).Flags.OldMovement
    Npclist(NpcIndex).Hostile = Npclist(NpcIndex).Flags.OldHostil
    Npclist(NpcIndex).Flags.AttackedBy = ""
End If

End Sub


Private Sub PersigueCriminal(ByVal NpcIndex As Integer)
Dim UI As Integer
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
For Y = Npclist(NpcIndex).Pos.Y - 10 To Npclist(NpcIndex).Pos.Y + 10
    For X = Npclist(NpcIndex).Pos.X - 10 To Npclist(NpcIndex).Pos.X + 10
        If X >= MinXBorder And X <= MaxXBorder And Y >= MinYBorder And Y <= MaxYBorder Then
           UI = MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex
           If UI > 0 Then
                If criminal(UI) Then
                   If UserList(UI).Flags.Muerto = 0 And UserList(UI).Flags.Invisible = 0 Then
                        If Npclist(NpcIndex).Flags.LanzaSpells > 0 Then
                              Dim k As Integer
                              k = RandomNumber(1, Npclist(NpcIndex).Flags.LanzaSpells)
                              Call NpcLanzaUnSpell(NpcIndex, UI)
                        End If
                        tHeading = FindDirection(Npclist(NpcIndex).Pos, UserList(MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex).Pos)
                        Call MoveNPCChar(NpcIndex, tHeading)
                        Exit Sub
                   End If
                End If
           End If
        End If
    Next X
Next Y

Call RestoreOldMovement(NpcIndex)

End Sub
Private Sub PersigueCiudadano(ByVal NpcIndex As Integer)
Dim UI As Integer
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
For Y = Npclist(NpcIndex).Pos.Y - 10 To Npclist(NpcIndex).Pos.Y + 10
    For X = Npclist(NpcIndex).Pos.X - 10 To Npclist(NpcIndex).Pos.X + 10
        If X >= MinXBorder And X <= MaxXBorder And Y >= MinYBorder And Y <= MaxYBorder Then
           UI = MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex
           If UI > 0 Then
                If Not criminal(UI) Then
                   If UserList(UI).Flags.Muerto = 0 And UserList(UI).Flags.Invisible = 0 Then
                        If Npclist(NpcIndex).Flags.LanzaSpells > 0 Then
                              Dim k As Integer
                              k = RandomNumber(1, Npclist(NpcIndex).Flags.LanzaSpells)
                              Call NpcLanzaUnSpell(NpcIndex, UI)
                        End If
                        tHeading = FindDirection(Npclist(NpcIndex).Pos, UserList(MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex).Pos)
                        Call MoveNPCChar(NpcIndex, tHeading)
                        Exit Sub
                   End If
                End If
           End If
        End If
    Next X
Next Y

Call RestoreOldMovement(NpcIndex)

End Sub

' Primer paso del camino mas corto hasta quedar a Cerca casillas de Meta; 0 si no hay
Private Function PasoHacia(ByVal NpcIndex As Integer, Meta As WorldPos, ByVal Cerca As Integer) As Byte
    Const LEJOS As Integer = 20
    Dim Primero(1 To 100, 1 To 100) As Byte
    Dim Cola(1 To 2000) As Integer
    Dim Ini As Integer, Fin As Integer, C As Integer, k As Integer
    Dim cx As Integer, cy As Integer, vx As Integer, vy As Integer
    Dim X0 As Integer, Y0 As Integer, Map As Integer
    Dim nPos As WorldPos

    Map = Npclist(NpcIndex).Pos.Map
    X0 = Npclist(NpcIndex).Pos.X: Y0 = Npclist(NpcIndex).Pos.Y
    If Meta.Map <> Map Then Exit Function
    If Abs(Meta.X - X0) + Abs(Meta.Y - Y0) <= Cerca Then Exit Function

    Cola(1) = (Y0 - 1) * 100 + X0: Ini = 1: Fin = 1
    Do While Ini <= Fin
        C = Cola(Ini): Ini = Ini + 1
        cx = (C - 1) Mod 100 + 1: cy = (C - 1) \ 100 + 1
        For k = NORTH To WEST
            nPos.Map = Map: nPos.X = cx: nPos.Y = cy
            Call HeadtoPos(CByte(k), nPos)
            vx = nPos.X: vy = nPos.Y
            If vx >= 1 And vx <= 100 And vy >= 1 And vy <= 100 And Abs(vx - X0) <= LEJOS And Abs(vy - Y0) <= LEJOS Then
                If Primero(vx, vy) = 0 And Not (vx = X0 And vy = Y0) Then
                    If PuedePisar(NpcIndex, Map, vx, vy) Then
                        If C = Cola(1) Then Primero(vx, vy) = k Else Primero(vx, vy) = Primero(cx, cy)
                        If Abs(Meta.X - vx) + Abs(Meta.Y - vy) <= Cerca Then PasoHacia = Primero(vx, vy): Exit Function
                        If Fin < 2000 Then Fin = Fin + 1: Cola(Fin) = (vy - 1) * 100 + vx
                    End If
                End If
            End If
        Next k
    Loop
End Function

' Las mismas condiciones con las que MoveNPCChar deja moverse a una mascota
Private Function PuedePisar(ByVal NpcIndex As Integer, ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer) As Boolean
    If Not LegalPos(Map, X, Y) Then Exit Function
    If Npclist(NpcIndex).Flags.AguaValida = 0 And HayAgua(Map, X, Y) Then Exit Function
    If Npclist(NpcIndex).Flags.TierraInvalida = 1 And Not HayAgua(Map, X, Y) Then Exit Function
    PuedePisar = True
End Function

Private Sub SeguirAmo(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim UI As Integer
For Y = Npclist(NpcIndex).Pos.Y - 10 To Npclist(NpcIndex).Pos.Y + 10
    For X = Npclist(NpcIndex).Pos.X - 10 To Npclist(NpcIndex).Pos.X + 10
        If X >= MinXBorder And X <= MaxXBorder And Y >= MinYBorder And Y <= MaxYBorder Then
            If Npclist(NpcIndex).Target = 0 And Npclist(NpcIndex).TargetNpc = 0 Then
                UI = MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex
                If UI > 0 Then
                   If UserList(UI).Flags.Muerto = 0 _
                   And UserList(UI).Flags.Invisible = 0 _
                   And UI = Npclist(NpcIndex).MaestroUser _
                   And Distancia(Npclist(NpcIndex).Pos, UserList(UI).Pos) > 3 Then
                        tHeading = PasoHacia(NpcIndex, UserList(UI).Pos, 3)
                        If tHeading = 0 Then tHeading = FindDirection(Npclist(NpcIndex).Pos, UserList(UI).Pos)
                        Call MoveNPCChar(NpcIndex, tHeading)
                        Exit Sub
                   End If
                End If
            End If
        End If
    Next X
Next Y

Call RestoreOldMovement(NpcIndex)

End Sub

Private Sub AiNpcAtacaNpc(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer
Dim NI As Integer
Dim bNoEsta As Boolean
For Y = Npclist(NpcIndex).Pos.Y - 10 To Npclist(NpcIndex).Pos.Y + 10
    For X = Npclist(NpcIndex).Pos.X - 10 To Npclist(NpcIndex).Pos.X + 10
        If X >= MinXBorder And X <= MaxXBorder And Y >= MinYBorder And Y <= MaxYBorder Then
           NI = MapData(Npclist(NpcIndex).Pos.Map, X, Y).NpcIndex
           If NI > 0 Then
                If Npclist(NpcIndex).TargetNpc = NI Then
                     bNoEsta = True
                     ' las mascotas rodean lo que estorbe
                     tHeading = 0
                     If Npclist(NpcIndex).MaestroUser > 0 Then tHeading = PasoHacia(NpcIndex, Npclist(NI).Pos, 1)
                     If tHeading = 0 Then tHeading = FindDirection(Npclist(NpcIndex).Pos, Npclist(NI).Pos)
                     Call MoveNPCChar(NpcIndex, tHeading)
                     ' solo pega al lado: si pegara de lejos no podrian devolverle el golpe
                     If Distancia(Npclist(NpcIndex).Pos, Npclist(NI).Pos) <= 1 Then Call NpcAtacaNpc(NpcIndex, NI)
                     Exit Sub
                End If
           End If
           
        End If
    Next X
Next Y

If Not bNoEsta Then
    If Npclist(NpcIndex).MaestroUser > 0 Then
        Call FollowAmo(NpcIndex)
    Else
        Npclist(NpcIndex).Movement = Npclist(NpcIndex).Flags.OldMovement
        Npclist(NpcIndex).Hostile = Npclist(NpcIndex).Flags.OldHostil
    End If
End If
    
End Sub

' La criatura reparte sus golpes entre el jugador y las mascotas que la atacan
Private Sub AtacaMascota(ByVal NpcIndex As Integer)
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim NI As Integer, Mascota As Integer
Dim HayUsuario As Boolean, Hacia As Byte

If Npclist(NpcIndex).CanAttack = 0 Then Exit Sub

For HeadingLoop = NORTH To WEST
    nPos = Npclist(NpcIndex).Pos
    Call HeadtoPos(HeadingLoop, nPos)
    If InMapBounds(nPos.Map, nPos.X, nPos.Y) Then
        If MapData(nPos.Map, nPos.X, nPos.Y).UserIndex > 0 Then HayUsuario = True
        NI = MapData(nPos.Map, nPos.X, nPos.Y).NpcIndex
        If NI > 0 Then
            If Npclist(NI).MaestroUser > 0 And Npclist(NI).TargetNpc = NpcIndex Then Mascota = NI: Hacia = HeadingLoop
        End If
    End If
Next HeadingLoop

If Mascota = 0 Then Exit Sub
' con el jugador tambien al lado, la mitad de los golpes para cada uno
' RandomNumber devuelve decimales: no sirve comparar con "="
If HayUsuario And RandomNumber(1, 100) <= 50 Then Exit Sub

Call ChangeNPCChar(ToMap, 0, Npclist(NpcIndex).Pos.Map, NpcIndex, Npclist(NpcIndex).Char.Body, Npclist(NpcIndex).Char.Head, Hacia)
Call NpcAtacaNpc(NpcIndex, Mascota)
End Sub

Function NPCAI(ByVal NpcIndex As Integer)
On Error GoTo ErrorHandler
        '<<<<<<<<<<< Ataques >>>>>>>>>>>>>>>>
        If Npclist(NpcIndex).MaestroUser = 0 Then
            'Busca a alguien para atacar
            ' una mascota pegada que le esta atacando tambien recibe golpes
            Call AtacaMascota(NpcIndex)
            '¿Es un guardia?
            If Npclist(NpcIndex).NPCtype = NPCTYPE_GUARDIAS Then
                    Call GuardiasAI(NpcIndex)
            ElseIf Npclist(NpcIndex).NPCtype = NPCTYPE_GUARDIASMALVADOS Or Npclist(NpcIndex).NPCtype = NPCTYPE_GUARDIACAOS Then
                    Call GuardiasMA(NpcIndex)
            ElseIf Npclist(NpcIndex).Hostile And Npclist(NpcIndex).Stats.Alineacion <> 0 Then
                    Call HostilMalvadoAI(NpcIndex)
            ElseIf Npclist(NpcIndex).Hostile And Npclist(NpcIndex).Stats.Alineacion = 0 Then
                    Call HostilBuenoAI(NpcIndex)
            End If
        Else
            'Evitamos que ataque a su amo, a menos
            'que el amo lo ataque.
            'Call HostilBuenoAI(NpcIndex)
        End If
        
        '<<<<<<<<<<<Movimiento>>>>>>>>>>>>>>>>
        If CorreaVuelve(NpcIndex) Then Exit Function
        If CorreaCruza(NpcIndex) Then Exit Function

        Select Case Npclist(NpcIndex).Movement
            Case MUEVE_AL_AZAR
                If Npclist(NpcIndex).NPCtype = NPCTYPE_GUARDIAS Then
                    If Int(RandomNumber(1, 12)) = 3 Then
                        Call MoveNPCChar(NpcIndex, CByte(RandomNumber(1, 4)))
                    End If
                    Call PersigueCriminal(NpcIndex)
                ElseIf Npclist(NpcIndex).NPCtype = NPCTYPE_GUARDIASMALVADOS Or Npclist(NpcIndex).NPCtype = NPCTYPE_GUARDIACAOS Then
                    If Int(RandomNumber(1, 12)) = 3 Then
                        Call MoveNPCChar(NpcIndex, CByte(RandomNumber(1, 4)))
                    End If
                    Call PersigueCiudadano(NpcIndex)
                Else
                    If Int(RandomNumber(1, 12)) = 3 Then
                        Call MoveNPCChar(NpcIndex, CByte(RandomNumber(1, 4)))
                    End If
                End If
            'Va hacia el usuario cercano
            Case NPC_MALO_ATACA_USUARIOS_BUENOS
                Call IrUsuarioCercano(NpcIndex)
            'Va hacia el usuario que lo ataco(FOLLOW)
            Case NPCDEFENSA
                Call SeguirAgresor(NpcIndex)
            'Persigue criminales
            Case GUARDIAS_ATACAN_CRIMINALES
                Call PersigueCriminal(NpcIndex)
            'persigue ciudadanos
            Case GUARDIAS_ATACAN_CIUDADANOS
                Call PersigueCiudadano(NpcIndex)
            Case SIGUE_AMO
                Call SeguirAmo(NpcIndex)
                If Int(RandomNumber(1, 12)) = 3 Then
                        Call MoveNPCChar(NpcIndex, CByte(RandomNumber(1, 4)))
                End If
            Case NPC_ATACA_NPC
                Call AiNpcAtacaNpc(NpcIndex)
            Case NPC_PATHFINDING
                
                If ReCalculatePath(NpcIndex) Then
                    Call PathFindingAI(NpcIndex)
                    'Existe el camino?
                    If Npclist(NpcIndex).PFINFO.NoPath Then 'Si no existe nos movemos al azar
                        'Move randomly
                        Call MoveNPCChar(NpcIndex, Int(RandomNumber(1, 4)))
                    End If
                Else
                    If Not PathEnd(NpcIndex) Then
                        Call FollowPath(NpcIndex)
                    Else
                        Npclist(NpcIndex).PFINFO.PathLenght = 0
                    End If
                End If

        End Select


Exit Function


ErrorHandler:
    Call LogError("NPCAI " & Npclist(NpcIndex).Name & " " & Npclist(NpcIndex).MaestroUser & " " & Npclist(NpcIndex).MaestroNpc & " mapa:" & Npclist(NpcIndex).Pos.Map & " x:" & Npclist(NpcIndex).Pos.X & " y:" & Npclist(NpcIndex).Pos.Y & " Mov:" & Npclist(NpcIndex).Movement & " TargU:" & Npclist(NpcIndex).Target & " TargN:" & Npclist(NpcIndex).TargetNpc)
    Dim MiNPC As Npc
    MiNPC = Npclist(NpcIndex)
    Call QuitarNPC(NpcIndex)
    Call ReSpawnNpc(MiNPC)
    
End Function


Function UserNear(ByVal NpcIndex As Integer) As Boolean
'#################################################################
'Returns True if there is an user adjacent to the npc position.
'#################################################################
UserNear = Not Int(Distance(Npclist(NpcIndex).Pos.X, Npclist(NpcIndex).Pos.Y, UserList(Npclist(NpcIndex).PFINFO.TargetUser).Pos.X, UserList(Npclist(NpcIndex).PFINFO.TargetUser).Pos.Y)) > 1
End Function

Function ReCalculatePath(ByVal NpcIndex As Integer) As Boolean
'#################################################################
'Returns true if we have to seek a new path
'#################################################################
If Npclist(NpcIndex).PFINFO.PathLenght = 0 Then
    ReCalculatePath = True
ElseIf Not UserNear(NpcIndex) And Npclist(NpcIndex).PFINFO.PathLenght = Npclist(NpcIndex).PFINFO.CurPos - 1 Then
    ReCalculatePath = True
End If
End Function

Function SimpleAI(ByVal NpcIndex As Integer) As Boolean
'#################################################################
'Old Ore4 AI function
'#################################################################
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer

For Y = Npclist(NpcIndex).Pos.Y - 5 To Npclist(NpcIndex).Pos.Y + 5    'Makes a loop that looks at
    For X = Npclist(NpcIndex).Pos.X - 5 To Npclist(NpcIndex).Pos.X + 5   '5 tiles in every direction
           'Make sure tile is legal
            If X > MinXBorder And X < MaxXBorder And Y > MinYBorder And Y < MaxYBorder Then
                'look for a user
                If MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex > 0 Then
                    'Move towards user
                    tHeading = FindDirection(Npclist(NpcIndex).Pos, UserList(MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex).Pos)
                    MoveNPCChar NpcIndex, tHeading
                    'Leave
                    Exit Function
                End If
            End If
    Next X
Next Y

End Function

Function PathEnd(ByVal NpcIndex As Integer) As Boolean
'#################################################################
'Coded By Gulfas Morgolock
'Returns if the npc has arrived to the end of its path
'#################################################################
PathEnd = Npclist(NpcIndex).PFINFO.CurPos = Npclist(NpcIndex).PFINFO.PathLenght
End Function

Function FollowPath(ByVal NpcIndex As Integer) As Boolean
'#################################################################
'Coded By Gulfas Morgolock
'Moves the npc.
'#################################################################

Dim tmpPos As WorldPos
Dim tHeading As Byte

tmpPos.Map = Npclist(NpcIndex).Pos.Map
tmpPos.X = Npclist(NpcIndex).PFINFO.Path(Npclist(NpcIndex).PFINFO.CurPos).Y ' invertí las coordenadas
tmpPos.Y = Npclist(NpcIndex).PFINFO.Path(Npclist(NpcIndex).PFINFO.CurPos).X

'Debug.Print "(" & tmpPos.X & "," & tmpPos.Y & ")"

tHeading = FindDirection(Npclist(NpcIndex).Pos, tmpPos)

MoveNPCChar NpcIndex, tHeading

Npclist(NpcIndex).PFINFO.CurPos = Npclist(NpcIndex).PFINFO.CurPos + 1

End Function

Function PathFindingAI(ByVal NpcIndex As Integer) As Boolean
'#################################################################
'Coded By Gulfas Morgolock / 11-07-02
'www.geocities.com/gmorgolock
'morgolock@speedy.com.ar
'This function seeks the shortest path from the Npc
'to the user's location.
'#################################################################
Dim nPos As WorldPos
Dim HeadingLoop As Byte
Dim tHeading As Byte
Dim Y As Integer
Dim X As Integer

For Y = Npclist(NpcIndex).Pos.Y - 10 To Npclist(NpcIndex).Pos.Y + 10    'Makes a loop that looks at
     For X = Npclist(NpcIndex).Pos.X - 10 To Npclist(NpcIndex).Pos.X + 10   '5 tiles in every direction

         'Make sure tile is legal
         If X > MinXBorder And X < MaxXBorder And Y > MinYBorder And Y < MaxYBorder Then
         
             'look for a user
             If MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex > 0 Then
                 'Move towards user
                  Dim tmpUserIndex As Integer
                  tmpUserIndex = MapData(Npclist(NpcIndex).Pos.Map, X, Y).UserIndex
                  'We have to invert the coordinates, this is because
                  'ORE refers to maps in converse way of my pathfinding
                  'routines.
                  Npclist(NpcIndex).PFINFO.Target.X = UserList(tmpUserIndex).Pos.Y
                  Npclist(NpcIndex).PFINFO.Target.Y = UserList(tmpUserIndex).Pos.X 'ops!
                  Npclist(NpcIndex).PFINFO.TargetUser = tmpUserIndex
                  If Not CorreaPersigue(NpcIndex, tmpUserIndex) Then Exit Function
                  Call SeekPath(NpcIndex)
                  Exit Function
             End If
             
         End If
              
     Next X
 Next Y
End Function


Sub NpcLanzaUnSpell(ByVal NpcIndex As Integer, ByVal UserIndex As Integer)

If UserList(UserIndex).Flags.Invisible = 1 Then Exit Sub

Dim k As Integer
k = RandomNumber(1, Npclist(NpcIndex).Flags.LanzaSpells)
Call NpcLanzaSpellSobreUser(NpcIndex, UserIndex, Npclist(NpcIndex).Spells(k))
' las mascotas responden tambien a los hechizos, no solo a los golpes
Call CheckPets(NpcIndex, UserIndex)

End Sub

