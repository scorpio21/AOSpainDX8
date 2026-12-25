Attribute VB_Name = "Trabajo"
'Argentum Online 0.9.0.4
'
'Copyright (C) 2002 Márquez Pablo Ignacio
'Copyright (C) 2002 Otto Perez
'Copyright (C) 2002 Aaron Perkins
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
'Calle 3 nï¿½mero 983 piso 7 dto A
'La Plata - Pcia, Buenos Aires - Republica Argentina
'Cï¿½digo Postal 1900
'Pablo Ignacio Márquez
Option Explicit

Private Const MINERAL_POR_LINGOTE As Integer = 5
Private Const TIPO_MUNICION As Integer = 32
Private Const MAX_RECETAS As Integer = 40
Private Type tReceta
    Obj As Integer
    Hierbas As Integer
    Flores As Integer
    Skill As Integer
    Segundos As Integer
End Type
Private Receta(1 To MAX_RECETAS) As tReceta
Private NumRecetas As Integer
Private Const MAX_BROTES As Integer = 100
Private Type tBrote          ' una planta cortada que volvera a salir
    Numero As Integer
    Pos As WorldPos
    Cuando As Double
End Type
Private Brote(1 To MAX_BROTES) As tBrote
Private Vacio(1 To MAXNPCS) As Double   ' ovejas peladas: cuando vuelve la lana
Private Const CORTES_LANA As Integer = 10      ' tijeretazos (uno por segundo) para pelar una oveja
Private Cortes(1 To MAXNPCS) As Integer        ' los que lleva; se conservan si lo dejas a medias
Private UltimoCorte(1 To MAXNPCS) As Double
Private Const SEGUNDOS_LANA As Integer = 120    ' lo que tarda una oveja en tener lana otra vez
Private Const MAX_MUNICION As Integer = 500
Private AlBanco As Long      ' lo que Entregar no pudo dejar en la mochila, para avisar
Private Const MAX_FORJA As Integer = 100

Public Sub DoPermanecerOculto(ByVal UserIndex As Integer)
On Error GoTo errhandler
Dim Suerte As Integer
Dim res As Integer

If UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 10 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= -1 Then
                    Suerte = 35
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 20 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 11 Then
                    Suerte = 30
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 30 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 21 Then
                    Suerte = 28
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 40 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 31 Then
                    Suerte = 24
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 50 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 41 Then
                    Suerte = 22
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 60 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 51 Then
                    Suerte = 20
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 70 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 61 Then
                    Suerte = 18
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 80 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 71 Then
                    Suerte = 15
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 90 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 81 Then
                    Suerte = 10
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 100 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 91 Then
                    Exit Sub
End If

If UCase(UserList(UserIndex).Clase) <> "LADRON" Then Suerte = Suerte + 50

res = RandomNumber(1, Suerte)

If res > 9 Then
   UserList(UserIndex).Flags.Oculto = 0
   UserList(UserIndex).Flags.Invisible = 0
   Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "NOVER" & UserList(UserIndex).Char.CharIndex & ",0")
   Call SendData(ToIndex, UserIndex, 0, "||¡Has vuelto a ser visible!" & FONTTYPE_INFO)
End If

Exit Sub

errhandler:
    Call LogError("Error en Sub DoPermanecerOculto")

End Sub
Public Sub DoOcultarse(ByVal UserIndex As Integer)

On Error GoTo errhandler

Dim Suerte As Integer
Dim res As Integer

If UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 10 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= -1 Then
                    Suerte = 35
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 20 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 11 Then
                    Suerte = 30
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 30 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 21 Then
                    Suerte = 28
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 40 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 31 Then
                    Suerte = 24
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 50 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 41 Then
                    Suerte = 22
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 60 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 51 Then
                    Suerte = 20
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 70 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 61 Then
                    Suerte = 18
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 80 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 71 Then
                    Suerte = 15
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 90 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 81 Then
                    Suerte = 10
ElseIf UserList(UserIndex).Stats.UserSkills(Ocultarse) <= 100 _
   And UserList(UserIndex).Stats.UserSkills(Ocultarse) >= 91 Then
                    Suerte = 7
End If

If UCase(UserList(UserIndex).Clase) <> "LADRON" And UCase(UserList(UserIndex).Clase) <> "GUERRERO" And UCase(UserList(UserIndex).Clase) <> "CAZADOR" Then Suerte = Suerte + 50

res = RandomNumber(1, Suerte)

If res <= 5 Then
   UserList(UserIndex).Flags.Oculto = 1
   UserList(UserIndex).Flags.Invisible = 1
   Call SendData(ToMap, 0, UserList(UserIndex).Pos.Map, "NOVER" & UserList(UserIndex).Char.CharIndex & ",1")
   Call SendData(ToIndex, UserIndex, 0, "||¡Te has escondido entre las sombras!" & FONTTYPE_INFO)
   Call SubirSkill(UserIndex, Ocultarse)
Else
   Call SendData(ToIndex, UserIndex, 0, "||¡No has logrado esconderte!" & FONTTYPE_INFO)
End If

Exit Sub

errhandler:
    Call LogError("Error en Sub DoOcultarse")

End Sub

'[Modificar]
Public Sub DoNavega(ByVal UserIndex As Integer, ByRef Barco As ObjData)
If UserList(UserIndex).Flags.Cabalgando = 1 Then UserList(UserIndex).Flags.Cabalgando = 0
Dim ModNave As Long
ModNave = ModNavegacion(UserList(UserIndex).Clase)

If UserList(UserIndex).Stats.UserSkills(Navegacion) / ModNave < Barco.MinSkill Then
    Call SendData(ToIndex, UserIndex, 0, "||No tienes suficientes conocimientos." & FONTTYPE_INFO)
    Call SendData(ToIndex, UserIndex, 0, "||Para usar este barco necesitas " & Barco.MinSkill * ModNave & " puntos en navegacion." & FONTTYPE_INFO)
    Exit Sub
End If

If UserList(UserIndex).Flags.Navegando = 0 Then
    
    UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
    
    If UserList(UserIndex).Flags.Muerto = 0 Then
        UserList(UserIndex).Char.Body = Barco.Ropaje
    Else
        UserList(UserIndex).Char.Body = iFragataFantasmal
    End If
    
    UserList(UserIndex).Char.ShieldAnim = NingunEscudo
    UserList(UserIndex).Char.WeaponAnim = NingunArma
    UserList(UserIndex).Char.CascoAnim = NingunCasco
    UserList(UserIndex).Flags.Navegando = 1
    
Else
    
    UserList(UserIndex).Flags.Navegando = 0
    
    If UserList(UserIndex).Flags.Muerto = 0 Then
        UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
        
        If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
            UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).Ropaje
        Else
            Call DarCuerpoDesnudo(UserIndex)
        End If
            
        If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then _
            UserList(UserIndex).Char.ShieldAnim = ObjData(UserList(UserIndex).Invent.EscudoEqpObjIndex).ShieldAnim
        If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then _
            UserList(UserIndex).Char.WeaponAnim = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).WeaponAnim
        If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
            UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
    Else
        UserList(UserIndex).Char.Body = iCuerpoMuerto
        UserList(UserIndex).Char.Head = iCabezaMuerto
        UserList(UserIndex).Char.ShieldAnim = NingunEscudo
        UserList(UserIndex).Char.WeaponAnim = NingunArma
        UserList(UserIndex).Char.CascoAnim = NingunCasco
    End If

End If

Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
Call SendData(ToIndex, UserIndex, 0, "NAVEG")

End Sub
'[Efestos]
Public Sub DoCabalga(ByVal UserIndex As Integer, ByRef Caballo As ObjData)
If UserList(UserIndex).Flags.Navegando = 1 Then UserList(UserIndex).Flags.Navegando = 0

Dim ModCaballo As Long
ModCaballo = ModEquitacion(UserList(UserIndex).Clase)

If UserList(UserIndex).Stats.UserSkills(Equitacion) / ModCaballo < Caballo.MinSkill Then
    Call SendData(ToIndex, UserIndex, 0, "||No tienes suficientes conocimientos." & FONTTYPE_INFO)
    Call SendData(ToIndex, UserIndex, 0, "||Para usar este caballo necesitas " & Caballo.MinSkill * ModCaballo & " puntos en equitacion." & FONTTYPE_INFO)
    Exit Sub
End If

If UserList(UserIndex).Flags.Cabalgando = 0 Then
    
    UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
    
    If UserList(UserIndex).Flags.Muerto = 0 Then
        UserList(UserIndex).Char.Body = Caballo.Ropaje
    End If
    
    UserList(UserIndex).Char.ShieldAnim = NingunEscudo
    UserList(UserIndex).Char.WeaponAnim = NingunArma
    UserList(UserIndex).Char.CascoAnim = NingunCasco
    UserList(UserIndex).Flags.Cabalgando = 1
    
Else
    
    UserList(UserIndex).Flags.Cabalgando = 0
    
    If UserList(UserIndex).Flags.Muerto = 0 Then
        UserList(UserIndex).Char.Head = UserList(UserIndex).OrigChar.Head
        
        If UserList(UserIndex).Invent.ArmourEqpObjIndex > 0 Then
            UserList(UserIndex).Char.Body = ObjData(UserList(UserIndex).Invent.ArmourEqpObjIndex).Ropaje
        Else
            Call DarCuerpoDesnudo(UserIndex)
        End If
            
        If UserList(UserIndex).Invent.EscudoEqpObjIndex > 0 Then _
            UserList(UserIndex).Char.ShieldAnim = ObjData(UserList(UserIndex).Invent.EscudoEqpObjIndex).ShieldAnim
        If UserList(UserIndex).Invent.WeaponEqpObjIndex > 0 Then _
            UserList(UserIndex).Char.WeaponAnim = ObjData(UserList(UserIndex).Invent.WeaponEqpObjIndex).WeaponAnim
        If UserList(UserIndex).Invent.CascoEqpObjIndex > 0 Then _
            UserList(UserIndex).Char.CascoAnim = ObjData(UserList(UserIndex).Invent.CascoEqpObjIndex).CascoAnim
    Else
        UserList(UserIndex).Char.Body = iCuerpoMuerto
        UserList(UserIndex).Char.Head = iCabezaMuerto
        UserList(UserIndex).Char.ShieldAnim = NingunEscudo
        UserList(UserIndex).Char.WeaponAnim = NingunArma
        UserList(UserIndex).Char.CascoAnim = NingunCasco
    End If

End If

Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
Call SendData(ToIndex, UserIndex, 0, "CABAL")

End Sub

Function TieneObjetos(ByVal ItemIndex As Integer, ByVal Cant As Long, ByVal UserIndex As Integer) As Boolean

Dim i As Integer
Dim Total As Long
For i = 1 To MAX_INVENTORY_SLOTS
    If UserList(UserIndex).Invent.Object(i).ObjIndex = ItemIndex Then
        Total = Total + UserList(UserIndex).Invent.Object(i).Amount
    End If
Next i

If Cant <= Total Then
    TieneObjetos = True
    Exit Function
End If
        
End Function

Function QuitarObjetos(ByVal ItemIndex As Integer, ByVal Cant As Integer, ByVal UserIndex As Integer) As Boolean

Dim i As Integer
For i = 1 To MAX_INVENTORY_SLOTS
    If UserList(UserIndex).Invent.Object(i).ObjIndex = ItemIndex Then
        'Si tiene el OBJ Sige por aca y le saca 1
        Call Desequipar(UserIndex, i)
        
        UserList(UserIndex).Invent.Object(i).Amount = UserList(UserIndex).Invent.Object(i).Amount - Cant
        Cant = Abs(UserList(UserIndex).Invent.Object(i).Amount)
               
        If UserList(UserIndex).Invent.Object(i).Amount = 0 Then
                UserList(UserIndex).Invent.Object(i).Amount = 0
                UserList(UserIndex).Invent.Object(i).ObjIndex = 0
                QuitarObjetos = True
                Exit Function
        End If
        
        If UserList(UserIndex).Invent.Object(i).Amount < 1 Then
                UserList(UserIndex).Invent.Object(i).Amount = 0
                UserList(UserIndex).Invent.Object(i).ObjIndex = 0
        End If
        
        Call UpdateUserInv(False, UserIndex, i)
        If ItemIndex = UserList(UserIndex).Invent.Object(i).ObjIndex Then
            Exit For
            'Esto es para que si saca una vez no lo haga de nuevo
        End If
    End If
Next i
End Function



 

' La misma regla con la que la ventana ofrece cada pieza
Public Function PermiteSkill(ByVal UserIndex As Integer, ByVal Obj As Integer, ByVal Skill As Integer) As Boolean
    Dim i As Integer
    For i = 1 To UBound(ArmadurasHerrero)      ' las armaduras dividen sin redondear
        If ArmadurasHerrero(i) = Obj Then
            PermiteSkill = ObjData(Obj).SkHerreria <= Skill / ModHerreriA(UserList(UserIndex).Clase)
            Exit Function
        End If
    Next i
    PermiteSkill = ObjData(Obj).SkHerreria <= Skill \ ModHerreriA(UserList(UserIndex).Clase)
End Function

Public Function ContarObjeto(ByVal UserIndex As Integer, ByVal Obj As Integer) As Long
    Dim i As Integer
    For i = 1 To MAX_INVENTORY_SLOTS
        If UserList(UserIndex).Invent.Object(i).ObjIndex = Obj Then
            ContarObjeto = ContarObjeto + UserList(UserIndex).Invent.Object(i).Amount
        End If
    Next i
End Function

' Para la herreria cuentan los lingotes de la mochila y los del banco
Public Function ContarLingote(ByVal UserIndex As Integer, ByVal Obj As Integer) As Long
    Dim i As Integer
    ContarLingote = ContarObjeto(UserIndex, Obj)
    For i = 1 To MAX_BANCOINVENTORY_SLOTS
        If UserList(UserIndex).BancoInvent.Object(i).ObjIndex = Obj Then
            ContarLingote = ContarLingote + UserList(UserIndex).BancoInvent.Object(i).Amount
        End If
    Next i
End Function

' Gasta primero los de la mochila y, lo que falte, del banco
Private Sub GastarLingotes(ByVal UserIndex As Integer, ByVal Obj As Integer, ByVal Cant As Long)
    Dim i As Integer, DeMochila As Long, Quita As Long

    DeMochila = ContarObjeto(UserIndex, Obj)
    If DeMochila > Cant Then DeMochila = Cant
    Cant = Cant - DeMochila
    Do While DeMochila > 0
        Quita = DeMochila
        If Quita > MAX_INVENTORY_OBJS Then Quita = MAX_INVENTORY_OBJS
        Call QuitarObjetos(Obj, Quita, UserIndex)
        DeMochila = DeMochila - Quita
    Loop

    For i = 1 To MAX_BANCOINVENTORY_SLOTS
        If Cant <= 0 Then Exit For
        With UserList(UserIndex).BancoInvent.Object(i)
            If .ObjIndex = Obj Then
                Quita = .Amount
                If Quita > Cant Then Quita = Cant
                Call QuitarBancoInvItem(UserIndex, i, Quita)
                Cant = Cant - Quita
            End If
        End With
    Next i
End Sub

Private Function EsDeHerrero(ByVal Obj As Integer) As Boolean
    Dim i As Integer
    For i = 1 To UBound(ArmasHerrero)
        If ArmasHerrero(i) = Obj Then EsDeHerrero = True
    Next i
    For i = 1 To UBound(ArmadurasHerrero)
        If ArmadurasHerrero(i) = Obj Then EsDeHerrero = True
    Next i
End Function




Function ModNavegacion(ByVal Clase As String) As Integer

Select Case UCase(Clase)
    Case "PIRATA"
        ModNavegacion = 1
    Case "PESCADOR"
        ModNavegacion = 1.2
    Case Else
        ModNavegacion = 2.3
End Select

End Function
'[Efestos]
Function ModEquitacion(ByVal Clase As String) As Integer

Select Case UCase(Clase)
    Case "GLADIADOR"
        ModEquitacion = 1
    Case Else
        ModEquitacion = 2.3
End Select

End Function

Function ModFundicion(ByVal Clase As String) As Integer

Select Case UCase(Clase)
    Case "MINERO"        '[Efestos] No modificar estas cifras sino da error
        ModFundicion = 1
    Case "HERRERO"
        ModFundicion = 1.2
    Case Else
        ModFundicion = 3
End Select

End Function

Function ModCarpinteria(ByVal Clase As String) As Integer

Select Case UCase(Clase)
    Case "CARPINTERO"
        ModCarpinteria = 1
    Case Else
        ModCarpinteria = 3
End Select

End Function

Function ModHerreriA(ByVal Clase As String) As Integer

Select Case UCase(Clase)
    Case "HERRERO"
        ModHerreriA = 1        '[Efestos] NO CAMBIAR!!!!!!!
    Case "MINERO"
        ModHerreriA = 1.2
    Case Else
        ModHerreriA = 4
End Select

End Function

Function ModDomar(ByVal Clase As String) As Integer
Select Case UCase(Clase)
    Case "DRUIDA"
        ModDomar = 6
    Case "CAZADOR"
        ModDomar = 6
    Case "CLERIGO"
        ModDomar = 7
    Case Else
        ModDomar = 10
End Select
End Function

Function CalcularPoderDomador(ByVal UserIndex As Integer) As Long
CalcularPoderDomador = _
UserList(UserIndex).Stats.UserAtributos(Carisma) * _
(UserList(UserIndex).Stats.UserSkills(Domar) / ModDomar(UserList(UserIndex).Clase)) _
+ RandomNumber(1, UserList(UserIndex).Stats.UserAtributos(Carisma) / 3) _
+ RandomNumber(1, UserList(UserIndex).Stats.UserAtributos(Carisma) / 3) _
+ RandomNumber(1, UserList(UserIndex).Stats.UserAtributos(Carisma) / 3)
End Function
Function FreeMascotaIndex(ByVal UserIndex As Integer) As Integer
Dim j As Integer
For j = 1 To MAXMASCOTAS
    If UserList(UserIndex).MascotasIndex(j) = 0 Then
        FreeMascotaIndex = j
        Exit Function
    End If
Next j
End Function
Sub DoDomar(ByVal UserIndex As Integer, ByVal NpcIndex As Integer)

If UserList(UserIndex).NroMacotas < MAXMASCOTAS Then
    
    If Npclist(NpcIndex).MaestroUser = UserIndex Then
        Call SendData(ToIndex, UserIndex, 0, "||La criatura ya te ha aceptado como su amo." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If Npclist(NpcIndex).MaestroNpc > 0 Or Npclist(NpcIndex).MaestroUser > 0 Then
        Call SendData(ToIndex, UserIndex, 0, "||La criatura ya tiene amo." & FONTTYPE_INFO)
        Exit Sub
    End If
    
    If Npclist(NpcIndex).Flags.Domable <= CalcularPoderDomador(UserIndex) Then
        Dim Index As Integer
        UserList(UserIndex).NroMacotas = UserList(UserIndex).NroMacotas + 1
        Index = FreeMascotaIndex(UserIndex)
        UserList(UserIndex).MascotasIndex(Index) = NpcIndex
        UserList(UserIndex).MascotasType(Index) = Npclist(NpcIndex).Numero
        
        Npclist(NpcIndex).MaestroUser = UserIndex
        
        Call FollowAmo(NpcIndex)
        
        Call SendData(ToIndex, UserIndex, 0, "||La criatura te ha aceptado como su amo." & FONTTYPE_INFO)
        Call SubirSkill(UserIndex, Domar)
        
    Else
    
        Call SendData(ToIndex, UserIndex, 0, "||No has logrado domar la criatura." & FONTTYPE_INFO)
        
    End If
Else
    Call SendData(ToIndex, UserIndex, 0, "||No podes controlar mas criaturas." & FONTTYPE_INFO)
End If
End Sub

Sub DoAdminInvisible(ByVal UserIndex As Integer)
    
    If UserList(UserIndex).Flags.AdminInvisible = 0 Then
        
        UserList(UserIndex).Flags.AdminInvisible = 1
        UserList(UserIndex).Flags.Invisible = 1
        UserList(UserIndex).Flags.OldBody = UserList(UserIndex).Char.Body
        UserList(UserIndex).Flags.OldHead = UserList(UserIndex).Char.Head
        UserList(UserIndex).Char.Body = 0
        UserList(UserIndex).Char.Head = 0
        
    Else
        
        UserList(UserIndex).Flags.AdminInvisible = 0
        UserList(UserIndex).Flags.Invisible = 0
        UserList(UserIndex).Char.Body = UserList(UserIndex).Flags.OldBody
        UserList(UserIndex).Char.Head = UserList(UserIndex).Flags.OldHead
        
    End If
    
    Call ChangeUserChar(ToMap, 0, UserList(UserIndex).Pos.Map, UserIndex, UserList(UserIndex).Char.Body, UserList(UserIndex).Char.Head, UserList(UserIndex).Char.Heading, UserList(UserIndex).Char.WeaponAnim, UserList(UserIndex).Char.ShieldAnim, UserList(UserIndex).Char.CascoAnim)
    
End Sub
Sub TratarDeHacerFogata(ByVal Map As Integer, ByVal X As Integer, ByVal Y As Integer, ByVal UserIndex As Integer)

Dim Suerte As Byte
Dim exito As Byte
Dim raise As Byte
Dim Obj As Obj

If Not LegalPos(Map, X, Y) Then Exit Sub

If MapData(Map, X, Y).OBJInfo.Amount < 3 Then
    Call SendData(ToIndex, UserIndex, 0, "||Necesitas por lo menos tres troncos para hacer una fogata." & FONTTYPE_INFO)
    Exit Sub
End If

If UserList(UserIndex).Stats.UserSkills(Supervivencia) > 1 And UserList(UserIndex).Stats.UserSkills(Supervivencia) < 6 Then
            Suerte = 3
ElseIf UserList(UserIndex).Stats.UserSkills(Supervivencia) >= 6 And UserList(UserIndex).Stats.UserSkills(Supervivencia) <= 10 Then
            Suerte = 2
ElseIf UserList(UserIndex).Stats.UserSkills(Supervivencia) >= 10 Then
            Suerte = 1
End If

exito = RandomNumber(1, Suerte)

If exito = 1 Then
    Obj.ObjIndex = FOGATA_APAG
    Obj.Amount = MapData(Map, X, Y).OBJInfo.Amount / 3
    
    If Obj.Amount > 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||Has hecho " & Obj.Amount & " fogatas." & FONTTYPE_INFO)
    Else
        Call SendData(ToIndex, UserIndex, 0, "||Has hecho una fogata." & FONTTYPE_INFO)
    End If
    
    Call MakeObj(ToMap, 0, Map, Obj, Map, X, Y)
    
    Dim Fogatita As New cGarbage
    Fogatita.Map = Map
    Fogatita.X = X
    Fogatita.Y = Y
    Call TrashCollector.Add(Fogatita)
    
Else
    Call SendData(ToIndex, UserIndex, 0, "||No has podido hacer la fogata." & FONTTYPE_INFO)
End If

Call SubirSkill(UserIndex, Supervivencia)

End Sub

Public Sub DoPescar(ByVal UserIndex As Integer)
On Error GoTo errhandler

Dim Suerte As Integer
Dim res As Integer

If UserList(UserIndex).Clase = "Pescador" Or UserList(UserIndex).Clase = "Aldeano" Then
    Call QuitarSta(UserIndex, EsfuerzoPescarPescador)
Else
    Call QuitarSta(UserIndex, EsfuerzoPescarGeneral)
End If

If UserList(UserIndex).Stats.UserSkills(Pesca) <= 10 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= -1 Then
                    Suerte = 35
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 20 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 11 Then
                    Suerte = 30
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 30 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 21 Then
                    Suerte = 28
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 40 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 31 Then
                    Suerte = 24
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 50 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 41 Then
                    Suerte = 22
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 60 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 51 Then
                    Suerte = 20
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 70 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 61 Then
                    Suerte = 18
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 80 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 71 Then
                    Suerte = 15
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 90 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 81 Then
                    Suerte = 13
ElseIf UserList(UserIndex).Stats.UserSkills(Pesca) <= 100 _
   And UserList(UserIndex).Stats.UserSkills(Pesca) >= 91 Then
                    Suerte = 7
End If
res = RandomNumber(1, Suerte)

If res < 6 Then
    Dim nPos As WorldPos
    Dim MiObj As Obj
        
    If UserList(UserIndex).Clase = "Pescador" Then
        MiObj.Amount = RandomNumber(1, 5)
    ElseIf UserList(UserIndex).Clase = "Aldeano" Then 'Neptuno
        MiObj.Amount = RandomNumber(1, 4)
    Else
        MiObj.Amount = 1
    End If
    MiObj.ObjIndex = Pescado
    
    If Not MeterItemEnInventario(UserIndex, MiObj) Then
        Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    End If
    
    Call SendData(ToIndex, UserIndex, 0, "||¡Has pescado un lindo pez!" & FONTTYPE_INFO)
    
Else
    Call SendData(ToIndex, UserIndex, 0, "||¡No has pescado nada!" & FONTTYPE_INFO)
End If

Call SubirSkill(UserIndex, Pesca)

Exit Sub

errhandler:
    Call LogError("Error en DoPescar")

End Sub

Public Sub DoRobar(ByVal LadrOnIndex As Integer, ByVal VictimaIndex As Integer)

If MapInfo(UserList(VictimaIndex).Pos.Map).Pk = 1 Then Exit Sub

If UserList(VictimaIndex).Flags.Privilegios < 2 Then
    Dim Suerte As Integer
    Dim res As Integer
    
    If UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 10 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= -1 Then
                        Suerte = 35
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 20 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 11 Then
                        Suerte = 30
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 30 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 21 Then
                        Suerte = 28
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 40 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 31 Then
                        Suerte = 24
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 50 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 41 Then
                        Suerte = 22
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 60 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 51 Then
                        Suerte = 20
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 70 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 61 Then
                        Suerte = 18
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 80 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 71 Then
                        Suerte = 15
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 90 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 81 Then
                        Suerte = 10
    ElseIf UserList(LadrOnIndex).Stats.UserSkills(Robar) <= 100 _
       And UserList(LadrOnIndex).Stats.UserSkills(Robar) >= 91 Then
                        Suerte = 5
    End If
    res = RandomNumber(1, Suerte)
    
    If res < 3 Then 'Exito robo
       
        If (RandomNumber(1, 50) < 25) And (UCase(UserList(LadrOnIndex).Clase) = "LADRON") Then
            If TieneObjetosRobables(VictimaIndex) Then
                Call RobarObjeto(LadrOnIndex, VictimaIndex)
            Else
                Call SendData(ToIndex, LadrOnIndex, 0, "||" & UserList(VictimaIndex).Name & " no tiene objetos." & FONTTYPE_INFO)
            End If
        Else 'Roba oro
            If UserList(VictimaIndex).Stats.GLD > 0 Then
                Dim n As Integer
                
                n = RandomNumber(1, 100)
                
                If n > UserList(VictimaIndex).Stats.GLD Then n = UserList(VictimaIndex).Stats.GLD
                UserList(VictimaIndex).Stats.GLD = UserList(VictimaIndex).Stats.GLD - n
                
                Call AddtoVar(UserList(LadrOnIndex).Stats.GLD, n, MAXORO)
                
                Call SendData(ToIndex, LadrOnIndex, 0, "||Le has robado " & n & " monedas de oro a " & UserList(VictimaIndex).Name & FONTTYPE_INFO)
            Else
                Call SendData(ToIndex, LadrOnIndex, 0, "||" & UserList(VictimaIndex).Name & " no tiene oro." & FONTTYPE_INFO)
            End If
        End If
    Else
        Call SendData(ToIndex, LadrOnIndex, 0, "||¡No has logrado robar nada!" & FONTTYPE_INFO)
        Call SendData(ToIndex, VictimaIndex, 0, "||¡" & UserList(LadrOnIndex).Name & " ha intentado robarte!" & FONTTYPE_INFO)
        Call SendData(ToIndex, VictimaIndex, 0, "||¡" & UserList(LadrOnIndex).Name & " es un criminal!" & FONTTYPE_INFO)
    End If

    If Not Criminal(LadrOnIndex) Then
            Call VolverCriminal(LadrOnIndex)
    End If
    
    If UserList(LadrOnIndex).Faccion.ArmadaReal = 1 Then Call ExpulsarFaccionReal(LadrOnIndex)

    Call AddtoVar(UserList(LadrOnIndex).Reputacion.LadronesRep, vlLadron, MAXREP)
    Call SubirSkill(LadrOnIndex, Robar)

End If

End Sub

Public Function ObjEsRobable(ByVal VictimaIndex As Integer, ByVal SLOT As Integer) As Boolean
' Agreguï¿½ los barcos
' Esta funcion determina quï¿½ objetos son robables.

Dim OI As Integer

OI = UserList(VictimaIndex).Invent.Object(SLOT).ObjIndex

ObjEsRobable = _
ObjData(OI).ObjType <> OBJTYPE_LLAVES And _
UserList(VictimaIndex).Invent.Object(SLOT).Equipped = 0 And _
ObjData(OI).Real = 0 And _
ObjData(OI).Caos = 0 And _
ObjData(OI).ObjType <> OBJTYPE_CABALLOS And _
ObjData(OI).ObjType <> OBJTYPE_BARCOSARMADA
End Function

Public Sub RobarObjeto(ByVal LadrOnIndex As Integer, ByVal VictimaIndex As Integer)
Dim flag As Boolean
Dim i As Integer
flag = False

If RandomNumber(1, 12) < 6 Then 'Comenzamos por el principio o el final?
    i = 1
    Do While Not flag And i <= MAX_INVENTORY_SLOTS
        'Hay objeto en este slot?
        If UserList(VictimaIndex).Invent.Object(i).ObjIndex > 0 Then
           If ObjEsRobable(VictimaIndex, i) Then
                 If RandomNumber(1, 10) < 4 Then flag = True
           End If
        End If
        If Not flag Then i = i + 1
    Loop
Else
    i = 20
    Do While Not flag And i > 0
      'Hay objeto en este slot?
      If UserList(VictimaIndex).Invent.Object(i).ObjIndex > 0 Then
         If ObjEsRobable(VictimaIndex, i) Then
               If RandomNumber(1, 10) < 4 Then flag = True
         End If
      End If
      If Not flag Then i = i - 1
    Loop
End If

If flag Then
    Dim MiObj As Obj
    Dim num As Byte
    'Cantidad al azar
    num = RandomNumber(1, 5)
                
    If num > UserList(VictimaIndex).Invent.Object(i).Amount Then
         num = UserList(VictimaIndex).Invent.Object(i).Amount
    End If
                
    MiObj.Amount = num
    MiObj.ObjIndex = UserList(VictimaIndex).Invent.Object(i).ObjIndex
    
    UserList(VictimaIndex).Invent.Object(i).Amount = UserList(VictimaIndex).Invent.Object(i).Amount - num
                
    If UserList(VictimaIndex).Invent.Object(i).Amount <= 0 Then
          Call QuitarUserInvItem(VictimaIndex, CByte(i), 1)
    End If
            
    Call UpdateUserInv(False, VictimaIndex, CByte(i))
                
    If Not MeterItemEnInventario(LadrOnIndex, MiObj) Then
        Call TirarItemAlPiso(UserList(LadrOnIndex).Pos, MiObj)
    End If
    
    Call SendData(ToIndex, LadrOnIndex, 0, "||Has robado " & MiObj.Amount & " " & ObjData(MiObj.ObjIndex).Name & FONTTYPE_INFO)
Else
    Call SendData(ToIndex, LadrOnIndex, 0, "||No has logrado robar un objetos." & FONTTYPE_INFO)
End If

End Sub
Public Sub DoApuñalar(ByVal UserIndex As Integer, ByVal VictimNpcIndex As Integer, ByVal VictimUserIndex As Integer, ByVal Daño As Integer)

Dim Suerte As Integer
Dim res As Integer

If UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 10 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= -1 Then
                    Suerte = 35
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 20 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 11 Then
                    Suerte = 30
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 30 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 21 Then
                    Suerte = 28
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 40 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 31 Then
                    Suerte = 24
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 50 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 41 Then
                    Suerte = 22
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 60 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 51 Then
                    Suerte = 20
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 70 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 61 Then
                    Suerte = 18
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 80 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 71 Then
                    Suerte = 15
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 90 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 81 Then
                    Suerte = 10
ElseIf UserList(UserIndex).Stats.UserSkills(Apuñalar) <= 100 _
   And UserList(UserIndex).Stats.UserSkills(Apuñalar) >= 91 Then
                    Suerte = 5
End If
res = RandomNumber(1, Suerte)

If res = 3 Then
    If VictimUserIndex <> 0 Then
        UserList(VictimUserIndex).Stats.MinHP = UserList(VictimUserIndex).Stats.MinHP - (Daño * 1.5)
        Call SendData(ToIndex, UserIndex, 0, "||Has Apuñalado a " & UserList(VictimUserIndex).Name & " por " & (Daño * 2) & FONTTYPE_FIGHT)
        Call SendData(ToIndex, VictimUserIndex, 0, "||Te ha Apuñalado " & UserList(UserIndex).Name & " por " & (Daño * 2) & FONTTYPE_FIGHT)
    Else
        Npclist(VictimNpcIndex).Stats.MinHP = Npclist(VictimNpcIndex).Stats.MinHP - (Daño * 2)
        If Npclist(VictimNpcIndex).Stats.MinHP < 0 Then Npclist(VictimNpcIndex).Stats.MinHP = 0
        Call AvisarVidaNPC(VictimNpcIndex)
        Call SendData(ToIndex, UserIndex, 0, "||Has Apuñalado la criatura por " & (Daño * 2) & " (" & Npclist(VictimNpcIndex).Stats.MinHP & "/" & Npclist(VictimNpcIndex).Stats.MaxHP & ")" & FONTTYPE_FIGHT)
        Call SubirSkill(UserIndex, Apuñalar)
    End If
    
Else
    Call SendData(ToIndex, UserIndex, 0, "||¡No has logrado Apuñalar a tu enemigo!" & FONTTYPE_FIGHT)
End If

End Sub

Public Sub QuitarSta(ByVal UserIndex As Integer, ByVal Cantidad As Integer)
UserList(UserIndex).Stats.MinSta = UserList(UserIndex).Stats.MinSta - Cantidad
If UserList(UserIndex).Stats.MinSta < 0 Then UserList(UserIndex).Stats.MinSta = 0
End Sub

Public Sub DoTalar(ByVal UserIndex As Integer)
On Error GoTo errhandler

Dim Suerte As Integer
Dim res As Integer

If UserList(UserIndex).Clase = "Leñador" Or UserList(UserIndex).Clase = "Aldeano" Then 'Neptuno
    Call QuitarSta(UserIndex, EsfuerzoTalarLEÑADOR)
Else
    Call QuitarSta(UserIndex, EsfuerzoTalarGeneral)
End If

If UserList(UserIndex).Stats.UserSkills(Talar) <= 10 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= -1 Then
                    Suerte = 35
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 20 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 11 Then
                    Suerte = 30
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 30 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 21 Then
                    Suerte = 28
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 40 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 31 Then
                    Suerte = 24
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 50 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 41 Then
                    Suerte = 22
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 60 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 51 Then
                    Suerte = 20
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 70 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 61 Then
                    Suerte = 18
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 80 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 71 Then
                    Suerte = 15
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 90 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 81 Then
                    Suerte = 13
ElseIf UserList(UserIndex).Stats.UserSkills(Talar) <= 100 _
   And UserList(UserIndex).Stats.UserSkills(Talar) >= 91 Then
                    Suerte = 7
End If
res = RandomNumber(1, Suerte)

If res < 6 Then
    Dim nPos As WorldPos
    Dim MiObj As Obj
    
    If UserList(UserIndex).Clase = "Leñador" Then
        MiObj.Amount = RandomNumber(1, 5)
    ElseIf UserList(UserIndex).Clase = "Aldeano" Then 'Neptuno
        MiObj.Amount = RandomNumber(1, 4)
    Else
        MiObj.Amount = 1
    End If
    
    MiObj.ObjIndex = Leña
    
    If Not MeterItemEnInventario(UserIndex, MiObj) Then
        
        Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
        
    End If
    
    Call SendData(ToIndex, UserIndex, 0, "||¡Has conseguido algo de leña!" & FONTTYPE_INFO)
    
Else
    Call SendData(ToIndex, UserIndex, 0, "||¡No has obtenido leña!" & FONTTYPE_INFO)
End If

Call SubirSkill(UserIndex, Talar)

Exit Sub

errhandler:
    Call LogError("Error en DoTalar")

End Sub

Sub VolverCriminal(ByVal UserIndex As Integer)

If UserList(UserIndex).Flags.Privilegios < 2 Then
    UserList(UserIndex).Reputacion.BurguesRep = 0
    UserList(UserIndex).Reputacion.NobleRep = 0
    UserList(UserIndex).Reputacion.PlebeRep = 0
    Call AddtoVar(UserList(UserIndex).Reputacion.BandidoRep, vlASALTO, MAXREP)
    If UserList(UserIndex).Faccion.ArmadaReal = 1 Then Call ExpulsarFaccionReal(UserIndex)
End If

End Sub

Sub VolverCiudadano(ByVal UserIndex As Integer)
UserList(UserIndex).Reputacion.LadronesRep = 0
UserList(UserIndex).Reputacion.BandidoRep = 0
UserList(UserIndex).Reputacion.AsesinoRep = 0
Call AddtoVar(UserList(UserIndex).Reputacion.PlebeRep, vlASALTO, MAXREP)
End Sub

Public Sub DoMineria(ByVal UserIndex As Integer)
On Error GoTo errhandler

Dim Suerte As Integer
Dim res As Integer
Dim metal As Integer

If UserList(UserIndex).Clase = "Minero" Or UserList(UserIndex).Clase = "Aldeano" Then 'neptuno
    Call QuitarSta(UserIndex, EsfuerzoExcavarMinero)
Else
    Call QuitarSta(UserIndex, EsfuerzoExcavarGeneral)
End If

If UserList(UserIndex).Stats.UserSkills(Mineria) <= 10 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= -1 Then
                    Suerte = 35
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 20 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 11 Then
                    Suerte = 30
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 30 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 21 Then
                    Suerte = 28
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 40 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 31 Then
                    Suerte = 24
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 50 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 41 Then
                    Suerte = 22
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 60 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 51 Then
                    Suerte = 20
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 70 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 61 Then
                    Suerte = 18
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 80 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 71 Then
                    Suerte = 15
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 90 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 81 Then
                    Suerte = 10
ElseIf UserList(UserIndex).Stats.UserSkills(Mineria) <= 100 _
   And UserList(UserIndex).Stats.UserSkills(Mineria) >= 91 Then
                    Suerte = 7
End If

res = RandomNumber(1, Suerte)

If res <= 5 Then
    Dim MiObj As Obj
    Dim nPos As WorldPos
    
    If UserList(UserIndex).Flags.TargetObj = 0 Then Exit Sub
    
    MiObj.ObjIndex = ObjData(UserList(UserIndex).Flags.TargetObj).MineralIndex
    
    If UserList(UserIndex).Clase = "Minero" Then
        MiObj.Amount = RandomNumber(8, 12)
    ElseIf UserList(UserIndex).Clase = "Aldeano" Then 'Neptuno
        MiObj.Amount = RandomNumber(6, 9)
    Else
        MiObj.Amount = 1
    End If
    
    If Not MeterItemEnInventario(UserIndex, MiObj) Then _
        Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
    
    Call SendData(ToIndex, UserIndex, 0, "||¡Has extraido algunos minerales!" & FONTTYPE_INFO)
    
Else
    Call SendData(ToIndex, UserIndex, 0, "||¡No has conseguido nada!" & FONTTYPE_INFO)
End If

Call SubirSkill(UserIndex, Mineria)

Exit Sub

errhandler:
    Call LogError("Error en Sub DoMineria")

End Sub

Public Sub DoMeditar(ByVal UserIndex As Integer)

UserList(UserIndex).Counters.IdleCount = 0

Dim Suerte As Integer
Dim res As Integer
Dim Cant As Integer
Dim pinga As Long
'[Efestos]
If UserList(UserIndex).Stats.UserSkills(Meditar) <= 10 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= -1 Then
                    Suerte = 100
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 20 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 11 Then
                    Suerte = 90
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 30 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 21 Then
                    Suerte = 80
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 40 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 31 Then
                    Suerte = 70
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 50 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 41 Then
                    Suerte = 60
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 60 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 51 Then
                    Suerte = 50
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 70 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 61 Then
                    Suerte = 40
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 80 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 71 Then
                    Suerte = 30
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 90 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 81 Then
                    Suerte = 20
ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 100 _
   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 91 Then
                    Suerte = 10
End If
'[Efestos]
'If UserList(UserIndex).Stats.UserSkills(Meditar) <= 10 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= -1 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 20 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 11 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 30 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 21 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 40 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 31 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 50 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 41 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 60 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 51 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 70 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 61 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 80 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 71 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 90 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 81 Then
'ElseIf UserList(UserIndex).Stats.UserSkills(Meditar) <= 100 _
'   And UserList(UserIndex).Stats.UserSkills(Meditar) >= 91 Then

For pinga = 1 To 5
If UserList(UserIndex).Stats.MinMAN >= UserList(UserIndex).Stats.MaxMAN Then
    Call SendData(ToIndex, UserIndex, 0, "||Has terminado de meditar." & FONTTYPE_INFO)
    Call SendData(ToIndex, UserIndex, 0, "MEDOK")
    UserList(UserIndex).Flags.Meditando = False
    UserList(UserIndex).Char.FX = 0
    UserList(UserIndex).Char.loops = 0
    Call SendData(ToPCArea, UserIndex, UserList(UserIndex).Pos.Map, "CFX" & UserList(UserIndex).Char.CharIndex & "," & 0 & "," & 0)
    Exit Sub
End If
res = RandomNumber(1, Suerte)

If res = 1 Then
    Cant = Porcentaje(UserList(UserIndex).Stats.MaxMAN, 4)
    Call AddtoVar(UserList(UserIndex).Stats.MinMAN, Cant, UserList(UserIndex).Stats.MaxMAN)
    Call SendData(ToIndex, UserIndex, 0, "||¡Has recuperado " & Cant & " puntos de mana!" & FONTTYPE_INFO)
    Call SendUserStatsBox(UserIndex)
    Call SubirSkill(UserIndex, Meditar)
End If
Next
End Sub

' ---------------- encargos con tiempo ----------------

Private Function Ahora() As Double
    Ahora = CDbl(Now) * 86400#
End Function

' Lo que tarda cada lingote; cada pieza, lo que su metal mas caro
Public Function SegundosDe(ByVal Obj As Integer) As Integer
    Select Case Obj
        Case LingoteHierro: SegundosDe = 30
        Case LingotePlata: SegundosDe = 60
        Case LingoteOro: SegundosDe = 120
        Case Else
            If NumeroReceta(Obj) > 0 Then                     ' pociones: lo dice su receta
                SegundosDe = Receta(NumeroReceta(Obj)).Segundos
                Exit Function
            End If
            With ObjData(Obj)
                If .SkSastreria > 0 And .Lana > 0 And .LingH + .LingP + .LingO + .Madera = 0 Then   ' costura: segun la lana
                    Select Case .Lana
                        Case Is <= 50: SegundosDe = 30
                        Case Is <= 500: SegundosDe = 60
                        Case Is <= 1000: SegundosDe = 120
                        Case Is <= 2500: SegundosDe = 300
                        Case Else: SegundosDe = 600
                    End Select
                ElseIf .Madera > 0 And .LingH + .LingP + .LingO = 0 Then      ' carpinteria: segun la madera
                    If .ObjType = TIPO_MUNICION Then
                        SegundosDe = 5
                    ElseIf .Madera <= 50 Then
                        SegundosDe = 30
                    ElseIf .Madera <= 500 Then
                        SegundosDe = 60
                    ElseIf .Madera <= 5000 Then
                        SegundosDe = 120
                    Else
                        SegundosDe = 600      ' los barcos
                    End If
                ElseIf .ObjType = 29 Then      ' lingotes (mercurio)
                    SegundosDe = 180
                ElseIf .LingO > 0 Then
                    SegundosDe = 120
                ElseIf .LingP > 0 Then
                    SegundosDe = 60
                Else
                    SegundosDe = 30
                End If
            End With
    End Select
End Function

' Mete en la mochila y, si no cabe, en el banco
Private Function Entregar(ByVal UserIndex As Integer, ByVal Obj As Integer, ByVal Cant As Integer) As Boolean
    Dim MiObj As Obj, i As Integer

    MiObj.ObjIndex = Obj
    MiObj.Amount = Cant
    If MeterItemEnInventario(UserIndex, MiObj) Then
        Entregar = True
        Exit Function
    End If
    With UserList(UserIndex).BancoInvent
        For i = 1 To MAX_BANCOINVENTORY_SLOTS
            If .Object(i).ObjIndex = Obj And .Object(i).Amount + Cant <= MAX_INVENTORY_OBJS Then
                .Object(i).Amount = .Object(i).Amount + Cant
                Entregar = True
                AlBanco = AlBanco + Cant
                Exit Function
            End If
        Next i
        For i = 1 To MAX_BANCOINVENTORY_SLOTS
            If .Object(i).ObjIndex = 0 Then
                .Object(i).ObjIndex = Obj
                .Object(i).Amount = Cant
                .NroItems = .NroItems + 1
                Entregar = True
                AlBanco = AlBanco + Cant
                Exit Function
            End If
        Next i
    End With
End Function

' Unidades que dan los materiales que tiene (mochila y banco)
Private Function Alcanza(ByVal UserIndex As Integer, ByVal Obj As Integer, ByVal Pide As Integer, ByVal Tope As Long) As Long
    Alcanza = Tope
    If Pide > 0 Then
        If ContarLingote(UserIndex, Obj) \ Pide < Tope Then Alcanza = ContarLingote(UserIndex, Obj) \ Pide
    End If
End Function

Public Sub EmpezarForja(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal Cantidad As Integer)
    Dim n As Long

    If UserList(UserIndex).Encargo.Tipo > 0 Or UserList(UserIndex).Flags.Muerto = 1 Then Exit Sub
    If Not EsDeHerrero(ItemIndex) Then Exit Sub
    If Not PermiteSkill(UserIndex, ItemIndex, UserList(UserIndex).Stats.UserSkills(Herreria)) Then Exit Sub
    If Cantidad > MAX_FORJA Then Cantidad = MAX_FORJA
    If Cantidad < 1 Then Exit Sub

    With ObjData(ItemIndex)
        n = Alcanza(UserIndex, LingoteHierro, .LingH, Cantidad)
        n = Alcanza(UserIndex, LingotePlata, .LingP, n)
        n = Alcanza(UserIndex, LingoteOro, .LingO, n)
        If n < 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||No tenes suficientes lingotes." & FONTTYPE_INFO)
            Exit Sub
        End If
        If .LingH > 0 Then Call GastarLingotes(UserIndex, LingoteHierro, .LingH * n)
        If .LingP > 0 Then Call GastarLingotes(UserIndex, LingotePlata, .LingP * n)
        If .LingO > 0 Then Call GastarLingotes(UserIndex, LingoteOro, .LingO * n)
    End With
    Call Empezar(UserIndex, 2, ItemIndex, 0, n)
End Sub

Public Sub EmpezarFundicion(ByVal UserIndex As Integer, ByVal Mineral As Integer, ByVal Cantidad As Integer)
    Dim n As Long

    If UserList(UserIndex).Encargo.Tipo > 0 Or UserList(UserIndex).Flags.Muerto = 1 Then Exit Sub
    If Mineral < 1 Or Mineral > UBound(ObjData) Then Exit Sub
    If ObjData(Mineral).LingoteIndex = 0 Then Exit Sub
    If Not PermiteFundir(UserIndex, Mineral, UserList(UserIndex).Stats.UserSkills(Mineria)) Then
        Call SendData(ToIndex, UserIndex, 0, "||No tienes conocimientos de mineria." & FONTTYPE_INFO)
        Exit Sub
    End If
    If Cantidad > MAX_FORJA Then Cantidad = MAX_FORJA
    If Cantidad < 1 Then Exit Sub

    n = Alcanza(UserIndex, Mineral, MINERAL_POR_LINGOTE, Cantidad)
    If n < 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||No tienes suficientes minerales para hacer un lingote." & FONTTYPE_INFO)
        Exit Sub
    End If
    Call GastarLingotes(UserIndex, Mineral, MINERAL_POR_LINGOTE * n)
    Call Empezar(UserIndex, 1, ObjData(Mineral).LingoteIndex, Mineral, n)
End Sub

Private Sub Empezar(ByVal UserIndex As Integer, ByVal Tipo As Byte, ByVal Obj As Integer, ByVal Origen As Integer, ByVal Cuantas As Integer)
    With UserList(UserIndex).Encargo
        .Tipo = Tipo: .Obj = Obj: .Origen = Origen
        .Total = Cuantas: .Restantes = Cuantas: .Logradas = 0
        .Proximo = Ahora() + SegundosDe(Obj)
    End With
    Call UpdateUserInv(True, UserIndex, 0)
    Call EnviarEncargo(UserIndex)
End Sub

Public Sub EnviarEncargo(ByVal UserIndex As Integer)
    Dim Faltan As Long

    With UserList(UserIndex).Encargo
        If .Tipo = 0 Then Exit Sub
        Faltan = .Proximo - Ahora()
        If Faltan < 0 Then Faltan = 0
        Call SendData(ToIndex, UserIndex, 0, "TRB" & .Tipo & "," & ObjData(.Obj).GrhIndex & "," & _
            (.Total - .Restantes) & "," & .Total & "," & SegundosDe(.Obj) & "," & Faltan & "," & .Logradas & "," & ObjData(.Obj).Name)
    End With
End Sub

' Una vez por segundo para cada conectado: termina las unidades cumplidas.
' Si el jugador estuvo fuera, salen todas las que dio tiempo a hacer.
Public Sub PasarEncargo(ByVal UserIndex As Integer)
    Dim Hechas As Integer, Bien As Boolean

    With UserList(UserIndex)
        If Not .Flags.UserLogged Or .Encargo.Tipo = 0 Then Exit Sub
        AlBanco = 0
        Do While .Encargo.Restantes > 0 And Ahora() >= .Encargo.Proximo
            Bien = True
            If .Encargo.Tipo = 1 Then Bien = RandomNumber(1, ObjData(.Encargo.Origen).MinSkill) < 10
            If Bien Then
                If Not Entregar(UserIndex, .Encargo.Obj, 1) Then     ' sin sitio: se reintenta
                    .Encargo.Proximo = Ahora() + SegundosDe(.Encargo.Obj)
                    Exit Do
                End If
                .Encargo.Logradas = .Encargo.Logradas + 1
            End If
            If .Encargo.Tipo = 2 Then Call SubirSkill(UserIndex, Herreria)
            If .Encargo.Tipo = 3 Then Call SubirSkill(UserIndex, Carpinteria)
            If .Encargo.Tipo = 4 Then Call SubirSkill(UserIndex, Sastreria)
            If .Encargo.Tipo = 5 Then Call SubirSkill(UserIndex, Alquimia)
            .Encargo.Restantes = .Encargo.Restantes - 1
            .Encargo.Proximo = .Encargo.Proximo + SegundosDe(.Encargo.Obj)
            Hechas = Hechas + 1
        Loop
        If Hechas = 0 Then Exit Sub
        If AlBanco > 0 Then Call SendData(ToIndex, UserIndex, 0, "||Mochila llena: " & AlBanco & " x " & ObjData(.Encargo.Obj).Name & " al banco." & FONTTYPE_INFO)

        Call UpdateUserInv(True, UserIndex, 0)
        If .Encargo.Tipo < 4 Then Call SendData(ToPCArea, UserIndex, .Pos.Map, "TW" & IIf(.Encargo.Tipo = 3, LABUROCARPINTERO, MARTILLOHERRERO))
        If .Encargo.Restantes > 0 Then
            Call EnviarEncargo(UserIndex)
        Else
            Call SendData(ToIndex, UserIndex, 0, "||Encargo terminado: " & .Encargo.Logradas & " x " & ObjData(.Encargo.Obj).Name & "." & FONTTYPE_INFO)
            .Encargo.Tipo = 0
            Call SendData(ToIndex, UserIndex, 0, "TRF")
        End If
    End With
End Sub

' Devuelve los materiales de lo que no se ha hecho. AlBanco: al morir, para no perderlos.
Public Sub CancelarEncargo(ByVal UserIndex As Integer)
    With UserList(UserIndex).Encargo
        If .Tipo = 0 Then Exit Sub
        AlBanco = 0
        If .Tipo = 1 Then
            Call Devolver(UserIndex, .Origen, MINERAL_POR_LINGOTE * .Restantes)
        ElseIf .Tipo = 5 Then
            Dim r As Integer
            r = NumeroReceta(.Obj)
            If r > 0 Then
                Call Devolver(UserIndex, OBJ_HIERBA, CLng(Receta(r).Hierbas) * .Restantes)
                Call Devolver(UserIndex, OBJ_FLORES, CLng(Receta(r).Flores) * .Restantes)
                Call Devolver(UserIndex, OBJ_BOTELLA, .Restantes)
            End If
        ElseIf .Tipo = 4 Then
            Call Devolver(UserIndex, OBJ_LANA, CLng(ObjData(.Obj).Lana) * .Restantes)
        ElseIf .Tipo = 3 Then
            Call Devolver(UserIndex, Leña, CLng(ObjData(.Obj).Madera) * .Restantes)
        Else
            Call Devolver(UserIndex, LingoteHierro, ObjData(.Obj).LingH * .Restantes)
            Call Devolver(UserIndex, LingotePlata, ObjData(.Obj).LingP * .Restantes)
            Call Devolver(UserIndex, LingoteOro, ObjData(.Obj).LingO * .Restantes)
        End If
        .Tipo = 0
    End With
    Call UpdateUserInv(True, UserIndex, 0)
    Call SendData(ToIndex, UserIndex, 0, "||Encargo cancelado: recuperas los materiales que no se usaron." & FONTTYPE_INFO)
    If AlBanco > 0 Then Call SendData(ToIndex, UserIndex, 0, "||Mochila llena: " & AlBanco & " materiales devueltos al banco." & FONTTYPE_INFO)
    Call SendData(ToIndex, UserIndex, 0, "TRF")
End Sub

Private Sub Devolver(ByVal UserIndex As Integer, ByVal Obj As Integer, ByVal Cant As Long)
    Dim MiObj As Obj, Tanda As Long

    Do While Cant > 0
        Tanda = Cant
        If Tanda > MAX_INVENTORY_OBJS Then Tanda = MAX_INVENTORY_OBJS
        If Not Entregar(UserIndex, Obj, Tanda) Then
            MiObj.ObjIndex = Obj: MiObj.Amount = Tanda
            Call TirarItemAlPiso(UserList(UserIndex).Pos, MiObj)
        End If
        Cant = Cant - Tanda
    Loop
End Sub

' ---------------- fragua ----------------

Private Function PermiteFundir(ByVal UserIndex As Integer, ByVal Mineral As Integer, ByVal Skill As Integer) As Boolean
    PermiteFundir = ObjData(Mineral).MinSkill <= Skill / ModFundicion(UserList(UserIndex).Clase)
End Function

' Lista de minerales para la ventana de la fragua
Public Sub EnviarFragua(ByVal UserIndex As Integer)
    Dim i As Integer, Skill As Integer, cad As String

    If UserList(UserIndex).Encargo.Tipo > 0 Then
        Call EnviarEncargo(UserIndex)
        Exit Sub
    End If

    cad = "FRG" & UserList(UserIndex).Stats.UserSkills(Mineria) & "," & UserList(UserIndex).Stats.GLD
    For i = 1 To UBound(ObjData)
        If ObjData(i).LingoteIndex > 0 Then
            For Skill = 0 To 100
                If PermiteFundir(UserIndex, i, Skill) Then Exit For
            Next Skill
            If Skill > 100 Then Skill = 999
            cad = cad & "~" & i & "," & ObjData(i).GrhIndex & "," & ObjData(ObjData(i).LingoteIndex).GrhIndex & "," & _
                ContarLingote(UserIndex, i) & "," & MINERAL_POR_LINGOTE & "," & Skill & "," & _
                IIf(ObjData(i).MinSkill < 9, 100, 900 \ ObjData(i).MinSkill) & "," & _
                SegundosDe(ObjData(i).LingoteIndex) & "," & ObjData(ObjData(i).LingoteIndex).Name
        End If
    Next i
    Call SendData(ToIndex, UserIndex, 0, cad)
End Sub

' ---------------- carpinteria ----------------

Private Function EsDeCarpintero(ByVal Obj As Integer) As Boolean
    Dim i As Integer
    For i = 1 To UBound(ObjCarpintero)
        If ObjCarpintero(i) = Obj Then EsDeCarpintero = True
    Next i
End Function

Private Function PermiteCarpinteria(ByVal UserIndex As Integer, ByVal Obj As Integer, ByVal Skill As Integer) As Boolean
    PermiteCarpinteria = ObjData(Obj).SkCarpinteria <= Skill / ModCarpinteria(UserList(UserIndex).Clase)
End Function

' Piezas por encargo: la municion va por cientos
Private Function TopeCarpinteria(ByVal Obj As Integer) As Integer
    TopeCarpinteria = IIf(ObjData(Obj).ObjType = TIPO_MUNICION, MAX_MUNICION, MAX_FORJA)
End Function

Public Sub EmpezarCarpinteria(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal Cantidad As Integer)
    Dim n As Long

    If UserList(UserIndex).Encargo.Tipo > 0 Or UserList(UserIndex).Flags.Muerto = 1 Then Exit Sub
    If Not EsDeCarpintero(ItemIndex) Then Exit Sub
    If Not PermiteCarpinteria(UserIndex, ItemIndex, UserList(UserIndex).Stats.UserSkills(Carpinteria)) Then Exit Sub
    If Cantidad > TopeCarpinteria(ItemIndex) Then Cantidad = TopeCarpinteria(ItemIndex)
    If Cantidad < 1 Then Exit Sub

    n = Alcanza(UserIndex, Leña, ObjData(ItemIndex).Madera, Cantidad)
    If n < 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||No tenes suficientes madera." & FONTTYPE_INFO)
        Exit Sub
    End If
    Call GastarLingotes(UserIndex, Leña, ObjData(ItemIndex).Madera * n)
    Call Empezar(UserIndex, 3, ItemIndex, 0, n)
End Sub

' Lista para la ventana de carpinteria. La pasa de 2048 bytes, asi que va a trozos.
Public Sub EnviarCarpinteria(ByVal UserIndex As Integer)
    Dim i As Integer, Obj As Integer, Skill As Integer, Grupo As Integer
    Dim cad As String, Trozo As String

    If UserList(UserIndex).Encargo.Tipo > 0 Then
        Call EnviarEncargo(UserIndex)
        Exit Sub
    End If

    cad = "CRP" & UserList(UserIndex).Stats.UserSkills(Carpinteria) & "," & UserList(UserIndex).Stats.GLD & "," & _
        ContarLingote(UserIndex, Leña) & "," & ObjData(Leña).GrhIndex
    For i = 1 To UBound(ObjCarpintero)
        Obj = ObjCarpintero(i)
        With ObjData(Obj)
            ' 0 armas, 1 municion, 2 barcos, 3 instrumentos, 4 muebles, 5 utiles
            Select Case .ObjType
                Case OBJTYPE_WEAPON: Grupo = 0
                Case TIPO_MUNICION: Grupo = 1
                Case 31: Grupo = 2
                Case 26: Grupo = 3
                Case 21: Grupo = 4
                Case Else: Grupo = 5
            End Select
            For Skill = 0 To 100
                If PermiteCarpinteria(UserIndex, Obj, Skill) Then Exit For
            Next Skill
            If Skill > 100 Then Skill = 999
            cad = cad & "~" & Obj & "," & Grupo & "," & .GrhIndex & "," & .Madera & "," & Skill & "," & _
                IIf(.ObjType = OBJTYPE_ARMOUR, .MinDef, .MinHIT) & "," & IIf(.ObjType = OBJTYPE_ARMOUR, .MaxDef, .MaxHIT) & "," & _
                SegundosDe(Obj) & "," & TopeCarpinteria(Obj) & "," & .Name
        End With
    Next i

    cad = cad & ENDC
    If UserList(UserIndex).ConnID = -1 Then Exit Sub
    For i = 1 To Len(cad) Step 1024
        Trozo = Mid$(cad, i, 1024)
        frmMain.Socket2(UserIndex).Write Trozo, Len(Trozo)
    Next i
End Sub

' ---------------- sastreria ----------------

' Prendas que se pueden coser: las que tienen skill y lana en OBJ.DAT (sin repetidas)
Private Function EsDeSastre(ByVal Obj As Integer) As Boolean
    Dim i As Integer
    If Obj < 1 Or Obj > UBound(ObjData) Then Exit Function
    If ObjData(Obj).SkSastreria < 1 Or ObjData(Obj).Lana < 1 Then Exit Function
    For i = 1 To Obj - 1
        If ObjData(i).SkSastreria = ObjData(Obj).SkSastreria And ObjData(i).Lana = ObjData(Obj).Lana Then
            If ObjData(i).Name = ObjData(Obj).Name Then Exit Function
        End If
    Next i
    EsDeSastre = True
End Function

Public Sub EmpezarSastreria(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal Cantidad As Integer)
    Dim n As Long

    If UserList(UserIndex).Encargo.Tipo > 0 Or UserList(UserIndex).Flags.Muerto = 1 Then Exit Sub
    If Not EsDeSastre(ItemIndex) Then Exit Sub
    If ObjData(ItemIndex).SkSastreria > UserList(UserIndex).Stats.UserSkills(Sastreria) Then Exit Sub
    If Cantidad > MAX_FORJA Then Cantidad = MAX_FORJA
    If Cantidad < 1 Then Exit Sub

    n = Alcanza(UserIndex, OBJ_LANA, ObjData(ItemIndex).Lana, Cantidad)
    If n < 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||No tenes suficiente lana." & FONTTYPE_INFO)
        Exit Sub
    End If
    Call GastarLingotes(UserIndex, OBJ_LANA, ObjData(ItemIndex).Lana * n)
    Call Empezar(UserIndex, 4, ItemIndex, 0, n)
End Sub

' Lista para la ventana de sastreria, a trozos como las otras
Public Sub EnviarSastreria(ByVal UserIndex As Integer)
    Dim i As Integer, Grupo As Integer
    Dim cad As String, Trozo As String

    If UserList(UserIndex).Encargo.Tipo > 0 Then
        Call EnviarEncargo(UserIndex)
        Exit Sub
    End If

    cad = "SAS" & UserList(UserIndex).Stats.UserSkills(Sastreria) & "," & UserList(UserIndex).Stats.GLD & "," & _
        ContarLingote(UserIndex, OBJ_LANA) & "," & ObjData(OBJ_LANA).GrhIndex
    For i = 1 To UBound(ObjData)
        If EsDeSastre(i) Then
            With ObjData(i)
                ' 0 ropa, 1 tunicas, 2 vestidos, 3 armaduras, 4 enanos y hobbits, 5 otros
                If InStr(1, .Name, "(Enanos)", 1) > 0 Or InStr(1, .Name, "(Hobbits)", 1) > 0 Or InStr(1, .Name, "de enano", 1) > 0 Then
                    Grupo = 4
                ElseIf InStr(1, .Name, "Armadura", 1) > 0 Then
                    Grupo = 3
                ElseIf InStr(1, .Name, "nica", 1) > 0 Then
                    Grupo = 1
                ElseIf InStr(1, .Name, "Vestido", 1) > 0 Or InStr(1, .Name, "Lady", 1) > 0 Or InStr(1, .Name, "mujer", 1) > 0 Then
                    Grupo = 2
                ElseIf InStr(1, .Name, "Ropa", 1) > 0 Or InStr(1, .Name, "Vestimenta", 1) > 0 Then
                    Grupo = 0
                Else
                    Grupo = 5
                End If
                cad = cad & "~" & i & "," & Grupo & "," & .GrhIndex & "," & .Lana & "," & .SkSastreria & "," & _
                    .MinDef & "," & .MaxDef & "," & SegundosDe(i) & "," & MAX_FORJA & "," & .Name
            End With
        End If
    Next i

    cad = cad & ENDC
    If UserList(UserIndex).ConnID = -1 Then Exit Sub
    For i = 1 To Len(cad) Step 1024
        Trozo = Mid$(cad, i, 1024)
        frmMain.Socket2(UserIndex).Write Trozo, Len(Trozo)
    Next i
End Sub

' ---------------- el campo: ovejas, matas de hierba y flores ----------------

' Pone lo de Dat\Campo.dat que falte (la copia del mundo puede traerlo ya)
Public Sub CrearCampo()
    Dim i As Integer, n As Integer, Numero As Integer
    Dim Hay(NPC_OVEJA To NPC_FLORES) As Integer
    Dim p As WorldPos, Dato As String

    For i = 1 To LastNPC
        If Npclist(i).Flags.NPCActive Then
            Numero = Npclist(i).Numero
            If Numero >= NPC_OVEJA And Numero <= NPC_FLORES Then Hay(Numero) = Hay(Numero) + 1
        End If
    Next i

    For i = 1 To MAX_BROTES
        Brote(i).Numero = 0
    Next i

    n = val(GetVar(DatPath & "Campo.dat", "INIT", "Num"))
    For i = 1 To n
        Dato = GetVar(DatPath & "Campo.dat", "INIT", "Pos" & i)
        p.Map = val(ReadField(1, Dato, 45))
        p.X = val(ReadField(2, Dato, 45))
        p.Y = val(ReadField(3, Dato, 45))
        Numero = val(ReadField(4, Dato, 45))
        If p.Map > 0 And Numero >= NPC_OVEJA And Numero <= NPC_FLORES Then
            If Numero = NPC_OVEJA And Hay(Numero) > 0 Then
                Hay(Numero) = Hay(Numero) - 1
            ElseIf Numero = NPC_OVEJA Or MapData(p.Map, p.X, p.Y).NpcIndex = 0 Then      ' las plantas no se mueven
                Call Sembrar(Numero, p)
            End If
        End If
    Next i
End Sub

' Pone la criatura justo ahi, aunque la casilla este cerrada (dentro del huerto vallado de Nix)
Private Sub Sembrar(ByVal Numero As Integer, p As WorldPos)
    Dim Cerrada As Byte
    Cerrada = MapData(p.Map, p.X, p.Y).Blocked
    MapData(p.Map, p.X, p.Y).Blocked = 0
    Call SpawnNpc(Numero, p, False, False)
    MapData(p.Map, p.X, p.Y).Blocked = Cerrada
End Sub

' Tijeras sobre una oveja u hoz sobre una planta: da material, y tarda en volver a tenerlo
Public Sub Recolectar(ByVal UserIndex As Integer, ByVal X As Integer, ByVal Y As Integer)
    Dim n As Integer, Cuanta As Long, p As WorldPos
    Dim Material As Integer, Oficio As Integer, Herramienta As Integer

    With UserList(UserIndex)
        Herramienta = .Invent.HerramientaEqpObjIndex
        If Herramienta <> TIJERAS_ESQUILAR And Herramienta <> HOZ_MANO Then Exit Sub
        Call LookatTile(UserIndex, .Pos.Map, X, Y)
        n = .Flags.TargetNpc
        If n = 0 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ahi no hay nada que cortar." & FONTTYPE_INFO)
            Exit Sub
        End If
        Select Case Npclist(n).Numero
            Case NPC_OVEJA: Material = OBJ_LANA: Oficio = Sastreria
            Case NPC_HIERBA: Material = OBJ_HIERBA: Oficio = Alquimia
            Case NPC_FLORES: Material = OBJ_FLORES: Oficio = Alquimia
            Case Else
                Call SendData(ToIndex, UserIndex, 0, "||Ahi no hay ni ovejas ni plantas." & FONTTYPE_INFO)
                Exit Sub
        End Select
        If Material = OBJ_LANA And Herramienta <> TIJERAS_ESQUILAR Then
            Call SendData(ToIndex, UserIndex, 0, "||Las ovejas se esquilan con tijeras." & FONTTYPE_INFO)
            Exit Sub
        End If
        If Material <> OBJ_LANA And Herramienta <> HOZ_MANO Then
            Call SendData(ToIndex, UserIndex, 0, "||Las plantas se cortan con la hoz." & FONTTYPE_INFO)
            Exit Sub
        End If
        p = Npclist(n).Pos
        If Distancia(p, .Pos) > IIf(Material = OBJ_LANA, 5, 3) Then
            Call SendData(ToIndex, UserIndex, 0, "||Estas demasiado lejos." & FONTTYPE_INFO)
            Exit Sub
        End If
        If Vacio(n) > Ahora() Then
            Call SendData(ToIndex, UserIndex, 0, "||Aun no ha vuelto a crecer." & FONTTYPE_INFO)
            Exit Sub
        End If

        AlBanco = 0
        If Material = OBJ_LANA Then                  ' la lana no sale de golpe
            Call EmpezarEsquila(UserIndex, n)
            Exit Sub
        End If
        Cuanta = RandomNumber(2, 4) + .Stats.UserSkills(Oficio) \ 25
        If Not Entregar(UserIndex, Material, Cuanta) Then
            Call SendData(ToIndex, UserIndex, 0, "||No te cabe ni en la mochila ni en el banco." & FONTTYPE_INFO)
            Exit Sub
        End If
        Call SendData(ToIndex, UserIndex, 0, "||Has conseguido " & Cuanta & " x " & ObjData(Material).Name & "." & IIf(AlBanco > 0, " Mochila llena: ha ido al banco.", "") & FONTTYPE_INFO)
        Call SubirSkill(UserIndex, Oficio)
        Call UpdateUserInv(True, UserIndex, 0)
    End With
    Call Cortar(n)          ' la mata desaparece y vuelve a crecer
End Sub

Private Sub EmpezarEsquila(ByVal UserIndex As Integer, ByVal n As Integer)
    With UserList(UserIndex)
        If .Esquilando = n Then Exit Sub
        If Npclist(n).Movement = 1 Then
            Call SendData(ToIndex, UserIndex, 0, "||Ya la esta esquilando alguien." & FONTTYPE_INFO)
            Exit Sub
        End If
        Call DejarEsquila(UserIndex)
        .Esquilando = n
        .EsquilaPos = .Pos
        Npclist(n).Movement = 1                  ' que se este quieta
        UltimoCorte(n) = Ahora()
        Call SendData(ToMap, 0, Npclist(n).Pos.Map, "ESQ" & Npclist(n).Char.CharIndex & ",1")
        Call SendData(ToIndex, UserIndex, 0, "||Empiezas a esquilar. No te muevas..." & FONTTYPE_INFO)
    End With
End Sub

Private Sub SoltarOveja(ByVal n As Integer)
    If n < 1 Then Exit Sub
    If Not Npclist(n).Flags.NPCActive Or Npclist(n).Numero <> NPC_OVEJA Then Exit Sub
    Npclist(n).Movement = 2
    Call SendData(ToMap, 0, Npclist(n).Pos.Map, "ESQ" & Npclist(n).Char.CharIndex & ",0")
End Sub

Private Sub DejarEsquila(ByVal UserIndex As Integer)
    Call SoltarOveja(UserList(UserIndex).Esquilando)
    UserList(UserIndex).Esquilando = 0
End Sub

' Un tijeretazo cada segundo, mientras sigas quieto y con las tijeras
Public Sub SeguirEsquilando(ByVal UserIndex As Integer)
    Dim n As Integer, Cuanta As Long

    With UserList(UserIndex)
        n = .Esquilando
        If n = 0 Then Exit Sub
        If .Flags.Muerto = 1 Or .Invent.HerramientaEqpObjIndex <> TIJERAS_ESQUILAR Or _
           .Pos.Map <> .EsquilaPos.Map Or .Pos.X <> .EsquilaPos.X Or .Pos.Y <> .EsquilaPos.Y Or _
           Not Npclist(n).Flags.NPCActive Or Npclist(n).Numero <> NPC_OVEJA Then
            Call DejarEsquila(UserIndex)
            Call SendData(ToIndex, UserIndex, 0, "||Dejas de esquilar." & FONTTYPE_INFO)
            Exit Sub
        End If

        AlBanco = 0
        Cuanta = RandomNumber(2, 4) + .Stats.UserSkills(Sastreria) \ 20
        If Not Entregar(UserIndex, OBJ_LANA, Cuanta) Then
            Call DejarEsquila(UserIndex)
            Call SendData(ToIndex, UserIndex, 0, "||No te cabe ni en la mochila ni en el banco." & FONTTYPE_INFO)
            Exit Sub
        End If
        Cortes(n) = Cortes(n) + 1
        UltimoCorte(n) = Ahora()
        Call SendData(ToIndex, UserIndex, 0, "||Tijeretazo " & Cortes(n) & "/" & CORTES_LANA & ": +" & Cuanta & " de lana." & IIf(AlBanco > 0, " Mochila llena: al banco.", "") & FONTTYPE_INFO)
        Call UpdateUserInv(True, UserIndex, 0)

        If Cortes(n) >= CORTES_LANA Then
            Cortes(n) = 0
            Vacio(n) = Ahora() + SEGUNDOS_LANA
            Call DejarEsquila(UserIndex)
            Call ChangeNPCChar(ToMap, 0, Npclist(n).Pos.Map, n, BODY_OVEJA_PELADA, 0, Npclist(n).Char.Heading)
            Call SubirSkill(UserIndex, Sastreria)
        End If
    End With
End Sub

Private Sub Cortar(ByVal NpcIndex As Integer)
    Dim i As Integer
    For i = 1 To MAX_BROTES
        If Brote(i).Numero = 0 Then
            Brote(i).Numero = Npclist(NpcIndex).Numero
            Brote(i).Pos = Npclist(NpcIndex).Pos
            Brote(i).Cuando = Ahora() + SEGUNDOS_LANA
            Call QuitarNPC(NpcIndex)
            Exit Sub
        End If
    Next i
End Sub

' Se llama cada segundo: saca las plantas que ya toca (si alguien esta encima, espera)
' y devuelve la lana a las ovejas peladas
Public Sub CrecerPlantas()
    Dim i As Integer
    For i = 1 To LastNPC
        With Npclist(i)
            If .Flags.NPCActive Then
                If .Numero = NPC_OVEJA And .Movement = 1 And Ahora() > UltimoCorte(i) + 3 Then Call SoltarOveja(i)     ' se fue quien la esquilaba
                If .Numero = NPC_OVEJA And .Char.Body = BODY_OVEJA_PELADA And Ahora() >= Vacio(i) Then
                    Call ChangeNPCChar(ToMap, 0, .Pos.Map, i, BODY_OVEJA, 0, .Char.Heading)
                End If
            End If
        End With
    Next i
    For i = 1 To MAX_BROTES
        With Brote(i)
            If .Numero > 0 Then
                If Ahora() >= .Cuando Then
                    If MapData(.Pos.Map, .Pos.X, .Pos.Y).UserIndex = 0 And MapData(.Pos.Map, .Pos.X, .Pos.Y).NpcIndex = 0 Then
                        Call Sembrar(.Numero, .Pos)
                        .Numero = 0
                    End If
                End If
            End If
        End With
    Next i
End Sub

' ---------------- alquimia ----------------

Private Sub CargarRecetas()
    Dim i As Integer, Dato As String
    If NumRecetas > 0 Then Exit Sub
    NumRecetas = val(GetVar(DatPath & "Alquimia.dat", "INIT", "Num"))
    If NumRecetas > MAX_RECETAS Then NumRecetas = MAX_RECETAS
    For i = 1 To NumRecetas
        Dato = GetVar(DatPath & "Alquimia.dat", "INIT", "R" & i)
        Receta(i).Obj = val(ReadField(1, Dato, 44))
        Receta(i).Hierbas = val(ReadField(2, Dato, 44))
        Receta(i).Flores = val(ReadField(3, Dato, 44))
        Receta(i).Skill = val(ReadField(4, Dato, 44))
        Receta(i).Segundos = val(ReadField(5, Dato, 44))
    Next i
End Sub

Private Function NumeroReceta(ByVal Obj As Integer) As Integer
    Dim i As Integer
    Call CargarRecetas
    For i = 1 To NumRecetas
        If Receta(i).Obj = Obj Then NumeroReceta = i
    Next i
End Function

Public Sub EmpezarAlquimia(ByVal UserIndex As Integer, ByVal ItemIndex As Integer, ByVal Cantidad As Integer)
    Dim r As Integer, n As Long

    If UserList(UserIndex).Encargo.Tipo > 0 Or UserList(UserIndex).Flags.Muerto = 1 Then Exit Sub
    r = NumeroReceta(ItemIndex)
    If r = 0 Then Exit Sub
    If Receta(r).Skill > UserList(UserIndex).Stats.UserSkills(Alquimia) Then Exit Sub
    If Cantidad > MAX_FORJA Then Cantidad = MAX_FORJA
    If Cantidad < 1 Then Exit Sub

    n = Alcanza(UserIndex, OBJ_BOTELLA, 1, Cantidad)
    If Receta(r).Hierbas > 0 Then n = Alcanza(UserIndex, OBJ_HIERBA, Receta(r).Hierbas, n)
    If Receta(r).Flores > 0 Then n = Alcanza(UserIndex, OBJ_FLORES, Receta(r).Flores, n)
    If n < 1 Then
        Call SendData(ToIndex, UserIndex, 0, "||Te faltan ingredientes." & FONTTYPE_INFO)
        Exit Sub
    End If
    Call GastarLingotes(UserIndex, OBJ_BOTELLA, n)
    If Receta(r).Hierbas > 0 Then Call GastarLingotes(UserIndex, OBJ_HIERBA, Receta(r).Hierbas * n)
    If Receta(r).Flores > 0 Then Call GastarLingotes(UserIndex, OBJ_FLORES, Receta(r).Flores * n)
    Call Empezar(UserIndex, 5, ItemIndex, 0, n)
End Sub

' Mismo formato que la lista del yunque: tres materiales (hierba, flores, botella)
Public Sub EnviarAlquimia(ByVal UserIndex As Integer)
    Dim i As Integer, Grupo As Integer, Obj As Integer
    Dim cad As String, Trozo As String

    If UserList(UserIndex).Encargo.Tipo > 0 Then
        Call EnviarEncargo(UserIndex)
        Exit Sub
    End If
    Call CargarRecetas

    cad = "ALQ" & UserList(UserIndex).Stats.UserSkills(Alquimia) & "," & UserList(UserIndex).Stats.GLD & "," & _
        ContarLingote(UserIndex, OBJ_HIERBA) & "," & ContarLingote(UserIndex, OBJ_FLORES) & "," & ContarLingote(UserIndex, OBJ_BOTELLA) & "," & _
        ObjData(OBJ_HIERBA).GrhIndex & "," & ObjData(OBJ_FLORES).GrhIndex & "," & ObjData(OBJ_BOTELLA).GrhIndex
    For i = 1 To NumRecetas
        Obj = Receta(i).Obj
        With ObjData(Obj)
            ' 0 vida, 1 mana, 2 fuerza, 3 agilidad, 4 veneno, 5 energia
            Select Case .TipoPocion
                Case 3: Grupo = 0
                Case 4, 15: Grupo = 1
                Case 2: Grupo = 2
                Case 1: Grupo = 3
                Case 5: Grupo = 4
                Case Else: Grupo = 5
            End Select
            cad = cad & "~" & Obj & "," & Grupo & "," & .GrhIndex & "," & Receta(i).Hierbas & "," & Receta(i).Flores & ",1," & _
                Receta(i).Skill & "," & .MinModificador & "," & .MaxModificador & "," & Receta(i).Segundos & "," & .Name
        End With
    Next i

    cad = cad & ENDC
    If UserList(UserIndex).ConnID = -1 Then Exit Sub
    For i = 1 To Len(cad) Step 1024
        Trozo = Mid$(cad, i, 1024)
        frmMain.Socket2(UserIndex).Write Trozo, Len(Trozo)
    Next i
End Sub
