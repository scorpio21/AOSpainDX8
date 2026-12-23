Attribute VB_Name = "ModClima"
Option Explicit

' Lluvia que entra y sale poco a poco, con cielo oscuro, relampagos y truenos.
' bRain dice si llueve (lo manda el servidor); FuerzaLluvia, cuanto se nota ahora mismo.

Public FuerzaLluvia As Single       ' de 0 a 1
Public FuerzaPajaros As Single      ' lo que se oyen, de 0 a 1
Public FuerzaGrillos As Single

Private Const ENTRADA As Long = 9000    ' milisegundos hasta llover del todo
Private Const DESTELLO As Single = 0.5  ' brillo maximo del relampago
Private Antes As Long
Private Rayo As Long            ' cuando cae el ultimo o el proximo relampago
Private Trueno As Long          ' cuando suena su trueno, 0 si no hay
Private Retraso As Long         ' lo que tarda en oirse: cuanto mas, mas lejos

' Se llama en cada cuadro
Public Sub ActualizarClima()
    Dim Ahora As Long, Paso As Single

    Ahora = GetTickCount
    Paso = (Ahora - Antes) / ENTRADA
    Antes = Ahora
    If Paso < 0 Or Paso > 0.1 Then Paso = 0.1
    If bRain Then
        FuerzaLluvia = FuerzaLluvia + Paso
        If FuerzaLluvia > 1 Then FuerzaLluvia = 1
    Else
        FuerzaLluvia = FuerzaLluvia - Paso
        If FuerzaLluvia < 0 Then FuerzaLluvia = 0
    End If

    Call Acercar(FuerzaPajaros, PajarosAhora, Paso * 3)
    Call Acercar(FuerzaGrillos, GrillosAhora, Paso * 3)

    If Trueno <> 0 And Ahora - Trueno >= 0 Then
        Trueno = 0
        If LlueveAqui Then Call SonarTrueno
    End If

    If FuerzaLluvia < 0.7 Or Not LlueveAqui Then
        If Rayo <> 0 And Ahora - Rayo < 0 Then Trueno = 0   ' el relampago ya no cae
        Rayo = 0
        Exit Sub
    End If
    ' ya ha pasado y ha sonado: preparar el siguiente
    If Rayo = 0 Or (Ahora - Rayo > 700 And Trueno = 0) Then
        Rayo = Ahora + 8000 + Rnd * 25000
        Retraso = 400 + Rnd * 2600
        Trueno = Rayo + Retraso
    End If
End Sub

Private Sub Acercar(ByRef Valor As Single, ByVal Meta As Single, ByVal Paso As Single)
    If Valor < Meta Then
        Valor = Valor + Paso
        If Valor > Meta Then Valor = Meta
    Else
        Valor = Valor - Paso
        If Valor < Meta Then Valor = Meta
    End If
End Sub

' Al aire libre, sin lluvia y dentro del mundo
Private Function CampoTranquilo() As Boolean
    If Not logged Or UserMap <= 0 Or bTecho Then Exit Function
    If bRain And LlueveAqui Then Exit Function
    CampoTranquilo = Not EsMazmorra(UserMap) And Not EsNevado(UserMap)
End Function

' De seis de la manana a ocho de la tarde, con mas ganas al amanecer
Private Function PajarosAhora() As Single
    Dim h As Single
    If Not CampoTranquilo Then Exit Function
    If EsDesierto(UserMap) Then Exit Function
    h = HoraDelMundo
    If h >= 6 And h < 7 Then
        PajarosAhora = h - 6
    ElseIf h >= 7 And h < 10 Then
        PajarosAhora = 1
    ElseIf h >= 10 And h < 19 Then
        PajarosAhora = 0.6
    ElseIf h >= 19 And h < 20 Then
        PajarosAhora = 0.6 * (20 - h)
    End If
End Function

' De ocho y media de la tarde a cinco y media de la manana
Private Function GrillosAhora() As Single
    Dim h As Single
    If Not CampoTranquilo Then Exit Function
    h = HoraDelMundo
    If h >= 20.5 And h < 21.5 Then
        GrillosAhora = h - 20.5
    ElseIf h >= 21.5 Or h < 4.5 Then
        GrillosAhora = 1
    ElseIf h < 5.5 Then
        GrillosAhora = 5.5 - h
    End If
End Function

' Al salir del mundo
Public Sub CortarClima()
    bRain = False
    FuerzaLluvia = 0
    FuerzaPajaros = 0
    FuerzaGrillos = 0
    Rayo = 0
    Trueno = 0
End Sub

' Llueve, y en este mapa se nota
Public Function LlueveAqui() As Boolean
    If FuerzaLluvia <= 0 Then Exit Function
    LlueveAqui = True
    If UserMap >= LBound(bLluvia) And UserMap <= UBound(bLluvia) Then LlueveAqui = (bLluvia(UserMap) <> 0)
End Function

' El cielo cubierto oscurece y enfria la luz del dia
Public Sub OscurecerPorLluvia(ByRef R As Byte, ByRef G As Byte, ByRef B As Byte)
    If Not LlueveAqui Then Exit Sub
    R = R * (1 - 0.32 * FuerzaLluvia)
    G = G * (1 - 0.27 * FuerzaLluvia)
    B = B * (1 - 0.16 * FuerzaLluvia)
End Sub

' Brillo del relampago ahora mismo, de 0 a DESTELLO: un golpe y otro mas flojo
Public Function BrilloRelampago() As Single
    Dim t As Long
    If Rayo = 0 Or Not LlueveAqui Then Exit Function
    t = GetTickCount - Rayo
    If t < 0 Or t > 600 Then Exit Function
    If t < 180 Then
        BrilloRelampago = 1 - t / 180
    Else
        BrilloRelampago = 0.7 * (1 - (t - 180) / 420)
    End If
    BrilloRelampago = BrilloRelampago * DESTELLO * (1 - Retraso / 6000)
    If bTecho Then BrilloRelampago = BrilloRelampago * 0.4
End Function

Private Sub SonarTrueno()
    Dim Cual As Integer, Volumen As Long
    If Fx = 1 Or Sound Is Nothing Then Exit Sub
    ' cercano, medio o lejano, segun lo que ha tardado
    Cual = 1 + Int(Retraso / 1001)
    Volumen = Decibelios(VolSonido(vsAmbiente)) - Retraso / 2.5
    If bTecho Then Volumen = Volumen - 700
    If Volumen < -10000 Then Volumen = -10000
    Call Sound.Wav_Play("trueno" & Cual & ".wav", Volumen, Rnd * 2000 - 1000)
End Sub
