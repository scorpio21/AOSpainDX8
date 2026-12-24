Attribute VB_Name = "Mod_Wav"
Option Explicit

' =====================================================================
' Mod_Wav - Motor de audio WAV (DX8 compatible)
' Reemplazado: DirectSound DX7 -> sndPlaySound (Win32) + clsSoundEngine
' =====================================================================

Public Const SND_SYNC       = &H0   ' SINCRONO
Public Const SND_ASYNC      = &H1   ' ASINCRONO
Public Const SND_NODEFAULT  = &H2   ' silence not default, if sound not found
Public Const SND_LOOP       = &H8   ' loop the sound until next sndPlaySound
Public Const SND_NOSTOP     = &H10  ' don't stop any currently playing sound

Public Const SND_WAV_CLICK      = "click.Wav"
Public Const SND_WAV_PASOS1     = "23.Wav"
Public Const SND_WAV_PASOS2     = "24.Wav"
Public Const SND_WAV_NAVEGANDO  = "50.wav"
Public Const SND_WAV_OVER       = "click2.Wav"
Public Const SND_WAV_DICE       = "cupdice.Wav"

Public Enum PlayLoop
    plNone = 0
    plLluviain = 1
    plLluviaout = 2
    plFogata = 3
End Enum

' Volumenes de Opciones, de 0 a 100. Se guardan en Init\sonido.ini
Public Enum eVolSonido
    vsMusica = 0
    vsEfectos = 1
    vsAmbiente = 2
    vsVoces = 3
    vsPajaros = 4
End Enum
Public VolSonido(0 To 4) As Integer

Public Sub CargarVolumenes()
    Dim i As Integer, Texto As String
    For i = 0 To 4
        Texto = GetVar(App.Path & "\Init\sonido.ini", "VOLUMEN", "Vol" & i)
        VolSonido(i) = IIf(Len(Trim$(Texto)) = 0, IIf(i = vsPajaros, 35, 100), Val(Texto))
        If VolSonido(i) < 0 Then VolSonido(i) = 0
        If VolSonido(i) > 100 Then VolSonido(i) = 100
    Next i
    Sound.Volumenes_Aplicar
End Sub

Public Sub GuardarVolumenes()
    Dim i As Integer
    For i = 0 To 4
        WriteVar App.Path & "\Init\sonido.ini", "VOLUMEN", "Vol" & i, CStr(VolSonido(i))
    Next i
End Sub

' De 0-100 a la escala de DirectSound (centesimas de decibelio)
Public Function Decibelios(ByVal Porcentaje As Integer) As Long
    If Porcentaje <= 0 Then Decibelios = -10000 Else Decibelios = 2000 * Log(Porcentaje / 100) / Log(10)
End Function

' Un sonido puede tener varias versiones: N.wav, N_2.wav, N_3.wav... Elige una al azar,
' sin repetir la ultima.
Public Function VersionWav(ByVal N As Long) As String
    Static Versiones(1 To 400) As Integer, Ultima(1 To 400) As Integer
    Dim v As Integer

    VersionWav = N & ".wav"
    If N < 1 Or N > 400 Then Exit Function
    If Versiones(N) = 0 Then
        v = 1
        Do While Len(Dir$(DirSound & N & "_" & (v + 1) & ".wav")) > 0
            v = v + 1
        Loop
        Versiones(N) = v
    End If
    If Versiones(N) = 1 Then Exit Function
    v = Int(Rnd * Versiones(N)) + 1
    If v = Ultima(N) Then v = (v Mod Versiones(N)) + 1
    Ultima(N) = v
    If v > 1 Then VersionWav = N & "_" & v & ".wav"
End Function

' Reproduce un efecto mezclado con los demas. Con X e Y, segun la distancia al jugador.
Public Sub PlayWaveDS(File As String, Optional ByVal X As Integer = 0, Optional ByVal Y As Integer = 0)
    Dim Volumen As Long, Lado As Long

    If Fx = 1 Then Exit Sub
    On Error Resume Next
    If Not Sound Is Nothing Then
        Volumen = Sound.VolumenActual
        If X > 0 And Y > 0 Then
            Volumen = Sound.Calculate_Volume(X, Y)
            Lado = Sound.Calculate_Pan(X, Y)
        End If
        ' los pajaros y grillos sueltos que manda el servidor van con su barra, no con Efectos
        Select Case Val(File)
            Case 21, 22, 34
                If VolSonido(vsPajaros) = 0 Then Exit Sub
                Volumen = Decibelios(VolSonido(vsPajaros)) - 1000
            Case 28, 29
                If VolSonido(vsAmbiente) = 0 Then Exit Sub
                Volumen = Opciones.AmbientVol - 1900
                If Val(File) = 29 Then Volumen = Volumen - 1500   ' esta grabado mucho mas alto
                If Volumen < -10000 Then Volumen = -10000
        End Select
        If Sound.Wav_Play(File, Volumen, Lado) Then Exit Sub
    End If
    ' sin DirectSound, como antes: de uno en uno
    sndPlaySound DirSound & File, SND_ASYNC Or SND_NODEFAULT
End Sub
