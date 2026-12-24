VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsSoundEngine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'*****************************************************************
'clsSoundEngine - ImperiumAO - v1.4.5 R5
'
'Sound frmMain.Engine.
'
'*****************************************************************
'Respective portions copyrighted by contributors listed below.
'
'This library is free software; you can redistribute it and/or
'modify it under the terms of the GNU Lesser General Public
'License as published by the Free Software Foundation version 2.1 of
'the License
'
'This library is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
'Lesser General Public License for more details.
'
'You should have received a copy of the GNU Lesser General Public
'License along with this library; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'*****************************************************************

'*****************************************************************
'Augusto Jos� Rando (barrin@imperiumao.com.ar)
'   - First Relase
'*****************************************************************

Option Explicit

Private Const MapExt As Byte = 0

Private dX As DirectX8

'**** Direct Sound ********
Private DS As DirectSound8
Private DS_Enum As DirectSoundEnum8

'**** Direct Music ********
Private dmLoader As DirectMusicLoader8
Private dmPerf As DirectMusicPerformance8
Private dmSeg As DirectMusicSegment8
Private dmSegState As DirectMusicSegmentState8
Private dmPath As DirectMusicAudioPath8

'**** MP3 ********
Dim IMC   As IMediaControl
Dim IBA   As IBasicAudio
Dim IME   As IMediaEvent
Dim IMPos As IMediaPosition

'**** AMBIENT ********
Dim ambient_buffer As DirectSoundSecondaryBuffer8
Private voz_buffer As DirectSoundSecondaryBuffer8

' Efectos por nombre de fichero: un modelo cargado de cada uno y copias que suenan a la vez
Private Const CANALES As Integer = 24
Private Modelos As New Collection
Private Canal(1 To CANALES) As DirectSoundSecondaryBuffer8
Private UltimoCanal As Integer
Dim ambient_rain_buffer As DirectSoundSecondaryBuffer8
Dim ambient_rain_int_buffer As DirectSoundSecondaryBuffer8
Dim pajaros_buffer As DirectSoundSecondaryBuffer8
Dim grillos_buffer As DirectSoundSecondaryBuffer8
Dim nieve_buffer As DirectSoundSecondaryBuffer8
Dim arena_buffer As DirectSoundSecondaryBuffer8
Dim ambient_fire_buffer As DirectSoundSecondaryBuffer8

Private mAmbienteActual As Integer
Private mMusActual As String
Private WavPath As String
Private MidiPath As String
Private MP3Path As String

'�Est� el engine iniciado?
Private Engine_Initialized As Boolean

'Manejador de buffers
Private Buffers As clsBufferMan
Private Buffers_Sec As clsBufferMan
Private Buffers_Ter As clsBufferMan

'El vol�men actual real (sonidos)
Private mEffectsVolume As Long

'El vol�men actual real (ambientes)
Private mEffectsVolumeAmbient As Long

'El vol�men actual real (m�sica)
Private mMusicVolume As Long

'El vol�men m�ximo en la configuraci�n (sonidos)
Private mEffectsVolumeMax As Long

'El vol�men m�ximo en la configuraci�n (ambientes)
Private mAmbientVolumeMax As Long

'El vol�men m�ximo en la configuraci�n (m�sica)
Private mMusicVolumeMax As Long

'�Estamos haciendo efecto fade?
Private mFadingStatus As Byte
Private mFadingMusicMod As Long

'�Pr�ximo MP3 o MIDI?
Private mNextMusic As String
Private mLastMusic As String

'Playing flags
Private play_fire As Boolean

'Midi de mapa
Private mLastMapMusic As Integer

Private INTERIOR_VOLUME As Long
Private EXTERIOR_VOLUME As Long

Private TimeElapsed As Long
Private mInvert_Sound As Boolean

Private Const VOLUME_DISTANCE_MOD As Long = 180 ' centesimas de dB por casilla
Private Const PAN_MOD As Long = 250
Private Const DISTANCIA_MAX As Single = 12

Private lastMid As Boolean

Private Property Let SetWavPath(ByVal inString As String)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

WavPath = inString

End Property

Private Property Let SetMP3Path(ByVal inString As String)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

MP3Path = inString
End Property

Private Property Let SetMidiPath(ByVal inString As String)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

MidiPath = inString
End Property

Public Property Get Engine_Running() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

Engine_Running = Engine_Initialized

End Property

Public Function Engine_DeInitialize()
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

'Destroy all buffers
If Not Buffers Is Nothing Then
    Call Buffers.BorrarTodo
    Set Buffers = Nothing
End If

If Not Buffers_Sec Is Nothing Then
    Call Buffers_Sec.BorrarTodo
    Set Buffers_Sec = Nothing
End If

If Not Buffers_Ter Is Nothing Then
    Call Buffers_Ter.BorrarTodo
    Set Buffers_Ter = Nothing
End If

Dim i As Integer
Set voz_buffer = Nothing
For i = 1 To CANALES
    Set Canal(i) = Nothing
Next i
Set Modelos = New Collection

Call Music_Empty

Set dmSegState = Nothing

If Not dmPath Is Nothing Then
    Call dmPath.Activate(False)
    Set dmPath = Nothing
End If

If Not dmPerf Is Nothing Then
    dmPerf.CloseDown
    Set dmPerf = Nothing
End If

Set dmLoader = Nothing
Set dmSeg = Nothing

Set DS_Enum = Nothing
Set DS = Nothing
Set dX = Nothing

End Function

Public Function Initialize_Engine(ByVal main_hwnd As String, ByVal Set_Wav_Path As String, ByVal Set_MP3_Path As String, ByVal Set_Midi_Path As String, Optional ByVal Play_only_on_focus As Boolean = True, Optional ByVal Initialize_Sounds As Boolean = True, Optional ByVal Initialize_Music As Boolean = True, Optional ByVal sound_volume As Long, Optional ByVal music_volume As Long, Optional ByVal invert_snd As Boolean) As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

On Error GoTo ErrHandler

Dim dmA As DMUS_AUDIOPARAMS

If Initialize_Sounds Or Initialize_Music Then
    Set dX = New DirectX8

    If Initialize_Sounds Then
        SetWavPath = Set_Wav_Path
        Set DS_Enum = dX.GetDSEnum
        Set DS = dX.DirectSoundCreate(DS_Enum.GetGuid(1))
        
        Set Buffers = New clsBufferMan
        Set Buffers_Sec = New clsBufferMan
        Set Buffers_Ter = New clsBufferMan
        
        Buffers.Path = Set_Wav_Path
        Buffers_Sec.Path = Set_Wav_Path
        Buffers_Ter.Path = Set_Wav_Path
        
        Call Buffers.Init(DS, 400)
        Call Buffers_Sec.Init(DS, 200)
        Call Buffers_Ter.Init(DS, 100)
        
        If Play_only_on_focus Then
            DS.SetCooperativeLevel main_hwnd, DSSCL_NORMAL
        Else
            DS.SetCooperativeLevel main_hwnd, DSSCL_PRIORITY
        End If
    
        VolumenActual = sound_volume
        mInvert_Sound = invert_snd
        
    End If
    
    Sound.VolumenActualAmbient_set Opciones.AmbientVol
    
    If Initialize_Music Then
        SetMidiPath = Set_Midi_Path
        SetMP3Path = Set_MP3_Path
        VolumenActualMusicMax = music_volume
        Set dmLoader = dX.DirectMusicLoaderCreate
        Set dmPerf = dX.DirectMusicPerformanceCreate
        dmPerf.InitAudio main_hwnd, DMUS_AUDIOF_ENVIRON + DMUS_AUDIOF_BUFFERS + DMUS_AUDIOF_3D + DMUS_AUDIOF_EAX + DMUS_AUDIOF_DMOS, dmA
        dmPerf.SetMasterVolume (music_volume)
        Set dmPath = dmPerf.CreateStandardAudioPath(DMUS_APATH_DYNAMIC_3D, 64, True)
    End If
    
    Engine_Initialized = True
    Initialize_Engine = True
Else
    Engine_Initialized = False
    Initialize_Engine = True
End If

Call Ambient_General_Load(mEffectsVolumeAmbient)

Exit Function

ErrHandler:
    If Len(Trim$(Err.Description)) Then
        Engine_Initialized = False
        Initialize_Engine = False
    End If
    
End Function

Public Property Get AmbienteActual() As Integer
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

AmbienteActual = mAmbienteActual
End Property

Public Property Get MusicActual() As String
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

MusicActual = mMusActual
End Property

Public Property Let MusicActual(ByVal vNewValue As String)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

mMusActual = vNewValue
End Property

Public Property Let Fading(ByVal vNewValue As Long)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

mFadingMusicMod = vNewValue
TimeElapsed = GetTickCount
End Property

Public Property Get Fading() As Long
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

Fading = mFadingMusicMod
End Property

Public Property Get VolumenActual() As Long
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

VolumenActual = mEffectsVolumeMax
End Property

Public Property Get VolumenActualAmbient() As Long
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

VolumenActualAmbient = mEffectsVolumeAmbient
End Property

Public Sub VolumenActualAmbient_set(ByVal vNewValue As Long)
    mEffectsVolumeAmbient = vNewValue
End Sub

Public Property Let VolumenActual(ByVal vNewValue As Long)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

Dim sglVolume As Single

If vNewValue > 0 Then vNewValue = 0
If vNewValue < -10000 Then vNewValue = -10000

mEffectsVolumeMax = vNewValue
If Buffers Is Nothing Then Exit Property
Buffers.ModificarVolumenTodo (vNewValue)
Buffers_Sec.ModificarVolumenTodo (vNewValue)
Buffers_Ter.ModificarVolumenTodo (vNewValue)

sglVolume = ((vNewValue - 1) * 100) / -4000

End Property


Public Property Get InvertirSonido() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

InvertirSonido = mInvert_Sound
End Property

Public Property Let InvertirSonido(ByVal vNewValue As Boolean)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

mInvert_Sound = vNewValue
End Property

Public Property Let VolumenActualMusicMax(ByVal vNewValue As Long)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

If vNewValue > 0 Then vNewValue = 0
If vNewValue < -4000 Then vNewValue = -4000

mMusicVolumeMax = vNewValue

End Property

Public Property Get VolumenActualMusicMax() As Long
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

VolumenActualMusicMax = mMusicVolumeMax
End Property

Public Property Get VolumenActualMusic() As Long
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

VolumenActualMusic = mMusicVolume
End Property

Public Property Get LastMapMusic() As Integer
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

LastMapMusic = mLastMapMusic
End Property

Public Property Let LastMapMusic(ByVal vNewValue As Integer)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

mLastMapMusic = vNewValue
End Property

Public Property Let VolumenActualMusic(ByVal vNewValue As Long)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

mMusicVolume = vNewValue
End Property

Public Property Let NextMusic(ByVal vNewValue As String)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

If mFadingStatus <> 2 And LenB(vNewValue) > 0 Then 'Si no estamos en fade up ya...
    mNextMusic = vNewValue
Else
    mNextMusic = vNewValue
    mFadingStatus = 0
End If

End Property

Public Function Sound_Stop_All() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

On Error GoTo Error_Handl

Buffers.DetenerTodo
Buffers_Sec.DetenerTodo
Buffers_Ter.DetenerTodo

'Ambient_Stop

Sound_Stop_All = True

Exit Function
    
Error_Handl:
    Sound_Stop_All = False

End Function

Public Function Sound_Play(ByVal Sound_File As Integer, Optional ByVal Do_Loop As Boolean = False, Optional ByVal Volume As Long = 0, Optional ByVal pan As Long = 0) As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

On Error GoTo Error_Handl
    
    If (Sound_File <= 0) Or (Opciones.Audio = 0) Or (Engine_Initialized = False) Then Exit Function
    
    If Volume = 0 Then Volume = mEffectsVolumeMax
    
    If Not Buffers.Reproducir(Sound_File, IIf(Do_Loop, DSBPLAY_LOOPING, DSBPLAY_DEFAULT), Volume, pan) Then _
        If Not Buffers_Sec.Reproducir(Sound_File, IIf(Do_Loop, DSBPLAY_LOOPING, DSBPLAY_DEFAULT), Volume, pan) Then _
            Call Buffers_Ter.Reproducir(Sound_File, IIf(Do_Loop, DSBPLAY_LOOPING, DSBPLAY_DEFAULT), Volume, pan)
    
    Sound_Play = True
    
    Exit Function
    
Error_Handl:
    Sound_Play = False
End Function

Public Function Sound_Stop(ByVal Sound_File As Integer) As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

On Error GoTo Error_Handl
    
    If (Sound_File <= 0) Or (Opciones.Audio = 0) Or (Engine_Initialized = False) Then Exit Function
    
    Call Buffers.Detener(Sound_File)
    Call Buffers_Sec.Detener(Sound_File)
    Call Buffers_Ter.Detener(Sound_File)
    
    Sound_Stop = True
    
    Exit Function

Error_Handl:
    Sound_Stop = False

End Function

Public Function Music_Empty() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl
    
    Dim ret As Long
    
    If (Opciones.sMusica = CONST_DESHABILITADA) Or (Engine_Initialized = False) Then Exit Function
    
    If lastMid = False Then
        If ObjPtr(IMC) > 0 Then
            IMC.Stop
        End If
        
        Set IBA = Nothing
        Set IME = Nothing
        Set IMPos = Nothing
        Set IMC = Nothing
    Else
        If Not dmSeg Is Nothing Then
            dmPerf.StopEx dmSeg, 0, 0
            Set dmSeg = Nothing
        End If
    End If
    
    Music_Empty = True
    Exit Function

Error_Handl:
    Music_Empty = False
End Function

Public Function Music_Load(ByVal file_str As String, Optional ByVal Volume As Long = 0, Optional ByVal balance As Long = 0) As Boolean '**** Loads a MP3 *****
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl
    
    Dim ret As Long
    
    If (LenB(file_str) <= 0) Or (Opciones.sMusica = CONST_DESHABILITADA) Or (Engine_Initialized = False) Then Exit Function

    If Opciones.sMusica = CONST_MP3 Then
        If FileExist(MP3Path & file_str & ".mp3", vbNormal) Then
            If Not Music_Empty() = True Then GoTo Error_Handl
            Set IMC = New FilgraphManager
            IMC.RenderFile MP3Path & file_str & ".mp3"
            lastMid = False
        'Lorwik> Deshabilito el midi.
        'ElseIf Extract_File(Midi, MidiPath, file_str & ".mid", Windows_Temp_Dir, False) Then
        '    If Not Music_Empty() = True Then GoTo Error_Handl
        '    Set dmSeg = dmLoader.LoadSegment(Windows_Temp_Dir & file_str & ".mid")
        '    dmSeg.SetStandardMidiFile
        '    dmSeg.Download dmPath
        '    lastMid = True
        Else
            GoTo Error_Handl
        End If
    'Lorwik> Deshabilito el midi.
    'ElseIf Opciones.sMusica = CONST_MIDI Then
    '    If Extract_File(Midi, MidiPath, file_str & ".mid", Windows_Temp_Dir, False) Then
    '        If Not Music_Empty() = True Then GoTo Error_Handl
    '        Set dmSeg = dmLoader.LoadSegment(Windows_Temp_Dir & file_str & ".mid")
    '        dmSeg.SetStandardMidiFile
    '        dmSeg.Download dmPath
    '        lastMid = True
    '    End If
    Else
        GoTo Error_Handl
    End If
    
    If Volume < -4000 Then Volume = -4000
    If balance > 5000 Then balance = 5000
    If balance < -5000 Then balance = -5000
    
    If lastMid = False Then
        Set IBA = IMC
        ' los fundidos llegan a -4000; con la musica a cero, silencio completo
        IBA.Volume = IIf(mMusicVolumeMax <= -4000, -10000, Volume)
        IBA.balance = balance
        
        Set IME = IMC
        
        Set IMPos = IMC
        If ObjPtr(IMPos) Then IMPos.Rate = 1#
        IMPos.CurrentPosition = 0
    Else
        Call dmSeg.SetRepeats(-1)
    End If
    
    mMusActual = file_str
    Music_Load = True
    Exit Function

Error_Handl:
    Music_Load = False
End Function

Public Function Music_Play() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl
    
    Dim ret As Long
    
    If (Opciones.sMusica = CONST_DESHABILITADA) Or (Engine_Initialized = False) Then Exit Function
    
    If lastMid = False Then
        IMC.Run
    Else
        Set dmSegState = dmPerf.PlaySegmentEx(dmSeg, 0, 0, Nothing, dmPath)
    End If
    
    Music_Play = True
    Exit Function

Error_Handl:
    Music_Play = False
End Function

Public Function Music_GetLoop() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl
    
    If (Opciones.sMusica = CONST_DESHABILITADA) Or (Engine_Initialized = False) Then Exit Function
    
    If lastMid = False Then
        If IMPos Is Nothing Then Exit Function
        If IMPos.StopTime = IMPos.CurrentPosition Then
            Music_Stop
            Music_Play
            Music_GetLoop = True
        End If
    End If
    
    Exit Function
    
Error_Handl:
    Music_GetLoop = False
End Function

Public Function Music_Stop() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

    On Error GoTo Error_Handl
    
    Dim ret As Long
    
    If (Opciones.sMusica = CONST_DESHABILITADA) Or (Engine_Initialized = False) Then Exit Function
    
    If lastMid = False Then
        IMC.Stop
        IMPos.CurrentPosition = 0
    Else
        dmPerf.StopEx dmSeg, 0, 0
    End If
        
    Music_Stop = True
    Exit Function

Error_Handl:
    Music_Stop = False
End Function

Public Function Music_Pause() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

    On Error GoTo Error_Handl
    
    If (Opciones.sMusica = CONST_DESHABILITADA) Or (Engine_Initialized = False) Then Exit Function
    
    IMC.Pause
    
    Music_Pause = True
    Exit Function

Error_Handl:
    Music_Pause = False
End Function

Public Function Music_Volume_Set(ByVal sound_volume As Long) As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

    On Error GoTo Error_Handl
    
    If (Opciones.sMusica = CONST_DESHABILITADA) Or (Engine_Initialized = False) Then Exit Function
    If IBA Is Nothing Then Exit Function
    
    If sound_volume > 0 Then sound_volume = 0
    If sound_volume < -4000 Then sound_volume = -4000
    
    If lastMid = False Then
        ' los fundidos llegan a -4000; con la musica a cero, silencio completo
        IBA.Volume = IIf(mMusicVolumeMax <= -4000, -10000, sound_volume)
    Else
        dmPerf.SetMasterVolume (sound_volume)
    End If

    Music_Volume_Set = True
    Exit Function

Error_Handl:
    Music_Volume_Set = False

End Function

Public Function Ambient_Load(ByVal file_name As Integer, Optional ByVal Volume As Long = 0)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl

    If (file_name <= 0) Or (Opciones.Ambient = 0) Or (Engine_Initialized = False) Then Exit Function
    
    Call Buffers.GetBuffer(file_name, ambient_buffer, Ambient)
    
    If Volume < -4000 Then Volume = -4000
    ambient_buffer.SetVolume Volume
    
    Ambient_Load = True
    Exit Function

Error_Handl:
    Ambient_Load = False

End Function

Public Function Ambient_General_Load(ByVal Volume As Long)
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl

    If (Opciones.Ambient = 0) Or (Engine_Initialized = False) Then Exit Function
    
    'Lorwik> No hay lluvia de momento.
    'Call Buffers.GetBuffer(SND_LLUVIAIN, ambient_rain_int_buffer)
    'Call Buffers.GetBuffer(SND_LLUVIAOUT, ambient_rain_buffer)
    ' el fuego: 79.amb no viene con el juego, se usa Fuego.wav
    Dim d As DSBUFFERDESC
    d.lFlags = DSBCAPS_CTRLVOLUME Or DSBCAPS_CTRLPAN
    Set ambient_fire_buffer = DS.CreateSoundBufferFromFile(WavPath & "Fuego.wav", d)
    
    If Volume < -4000 Then Volume = -4000
    'ambient_rain_buffer.SetVolume Volume
    'ambient_rain_int_buffer.SetVolume Volume
    
    Ambient_General_Load = True
    Exit Function

Error_Handl:
    Ambient_General_Load = False

End Function

Public Function Ambient_Play() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl
    
    If (Opciones.Ambient = 0) Or (Engine_Initialized = False) Then Exit Function
    ambient_buffer.Play DSBPLAY_LOOPING
    
    Ambient_Play = True
    Exit Function

Error_Handl:
    Ambient_Play = False
End Function

Public Function Ambient_Rain_Play() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl
    
    If (Opciones.Ambient = 0) Or (Engine_Initialized = False) Then Exit Function
    ambient_rain_buffer.SetVolume mEffectsVolumeAmbient
    ambient_rain_buffer.Play DSBPLAY_LOOPING
    
    Ambient_Rain_Play = True
    Exit Function

Error_Handl:
    Ambient_Rain_Play = False
End Function

Public Function Ambient_Rain_Int_Play() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************
    
    On Error GoTo Error_Handl
    
    If (Opciones.Ambient = 0) Or (Engine_Initialized = False) Then Exit Function
    ambient_rain_int_buffer.SetVolume mEffectsVolumeAmbient
    ambient_rain_int_buffer.Play DSBPLAY_LOOPING
    
    Ambient_Rain_Int_Play = True
    Exit Function

Error_Handl:
    Ambient_Rain_Int_Play = False
End Function

Public Function Ambient_Stop() As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

    On Error GoTo Error_Handl
    
    If (Opciones.Ambient = 0) Or (Engine_Initialized = False) Then Exit Function
    
    If Not ambient_buffer Is Nothing Then ambient_buffer.Stop
    If Not ambient_rain_buffer Is Nothing Then ambient_rain_buffer.Stop
    If Not ambient_rain_int_buffer Is Nothing Then ambient_rain_int_buffer.Stop
    If Not pajaros_buffer Is Nothing Then pajaros_buffer.Stop
    If Not grillos_buffer Is Nothing Then grillos_buffer.Stop
    If Not nieve_buffer Is Nothing Then nieve_buffer.Stop
    If Not arena_buffer Is Nothing Then arena_buffer.Stop
    'ambient_fire_buffer.Stop
    
    play_fire = False
    mAmbienteActual = 0
    
    Ambient_Stop = True
    Exit Function

Error_Handl:
    Ambient_Stop = False
End Function

Public Function Ambient_Volume_Set(ByVal sound_volume As Long) As Boolean
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

    On Error GoTo Error_Handl
    
    If (Opciones.Ambient = 0) Or (Engine_Initialized = False) Then Exit Function
    
    If sound_volume > 0 Then sound_volume = 0
    If sound_volume < -4000 Then sound_volume = -4000
    
    If Not ambient_buffer Is Nothing Then ambient_buffer.SetVolume sound_volume
    'ambient_rain_int_buffer.SetVolume sound_volume
    'ambient_rain_buffer.SetVolume sound_volume
    
    Ambient_Volume_Set = True
    Exit Function

Error_Handl:
    Ambient_Volume_Set = False
End Function

Public Function Sound_Render()
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 17/08/2005
'**************************************************************

On Error Resume Next

Dim TiempoActual As Long, X As Integer, Y As Integer, mAmb As Integer

Static under_roof As Boolean
Static Sound_Buffer As DirectSoundSecondaryBuffer8

If Engine_Initialized Then

    TiempoActual = GetTickCount
    
    EXTERIOR_VOLUME = Opciones.AmbientVol - 300
    INTERIOR_VOLUME = Opciones.AmbientVol - 1000

    If UserMap > 0 Then
        under_roof = bTecho
        Call Clima_Sonar
        If MapExt Then
            mAmb = Ambient_Calculate
                
            If mAmbienteActual <> mAmb Then
                Call Ambient_Stop
                mAmbienteActual = mAmb
                Call Ambient_Load(mAmbienteActual, mEffectsVolumeAmbient)
                Call Ambient_Play
            End If
                
            If under_roof Then 'En los interiores el sonido es m�s suave :)
                If mEffectsVolumeAmbient <> INTERIOR_VOLUME Then
                    Call Ambient_Volume_Set(INTERIOR_VOLUME)
                    mEffectsVolumeAmbient = INTERIOR_VOLUME
                End If
            Else
                If mEffectsVolumeAmbient <> EXTERIOR_VOLUME Then
                    Call Ambient_Volume_Set(EXTERIOR_VOLUME)
                    mEffectsVolumeAmbient = EXTERIOR_VOLUME
                End If
            End If
                
        Else 'CurrentUser.MapExt = 0
            
            If mEffectsVolumeAmbient <> INTERIOR_VOLUME Then
                Call Ambient_Volume_Set(EXTERIOR_VOLUME)
                mEffectsVolumeAmbient = EXTERIOR_VOLUME
            End If
            
            mAmb = Ambient_Calculate
            
            If mAmbienteActual <> mAmb Then
                Call Ambient_Stop
                mAmbienteActual = mAmb
                Call Ambient_Load(mAmbienteActual, mEffectsVolumeAmbient)
                Call Ambient_Play
            End If
            
        End If
    
        If Map_Item_Grh_In_Current_Area(GRH_FOGATA, X, Y) Then
            If Not play_fire Then
                ambient_fire_buffer.SetVolume Limitar(Calculate_Volume(X, Y) - mEffectsVolumeMax + Decibelios(VolSonido(vsAmbiente)))
                ambient_fire_buffer.SetPan Calculate_Pan(X, Y)
                ambient_fire_buffer.Play DSBPLAY_LOOPING
                play_fire = True
            ElseIf charlist(UserCharIndex).moved Then
                ambient_fire_buffer.SetVolume Limitar(Calculate_Volume(X, Y) - mEffectsVolumeMax + Decibelios(VolSonido(vsAmbiente)))
                ambient_fire_buffer.SetPan Calculate_Pan(X, Y)
            End If
        ElseIf play_fire Then
            play_fire = False
            ambient_fire_buffer.Stop
        End If
                
    End If
            
    If mFadingMusicMod <> 0 And Opciones.sMusica <> CONST_DESHABILITADA Then
        
        '�Fade up or fade down? Primero fade down, despu�s fade up
        If TimeElapsed + 60 < TiempoActual Then
            
            TimeElapsed = TiempoActual
            
            'Fade down
            If mMusicVolume > mMusicVolumeMax Then
                
                mMusicVolume = mMusicVolumeMax
                
                If mFadingStatus = 0 Then
                    mFadingStatus = 1
                    mFadingMusicMod = mFadingMusicMod * (-1)
                Else
                    'TERMINAMOS!!!
                    mFadingMusicMod = 0
                    mFadingStatus = 0
                End If
            'Fade up
            ElseIf mMusicVolume < -4000 Then
                mFadingStatus = 2
                mMusicVolume = -4000
                mFadingMusicMod = mFadingMusicMod * (-1)
            End If
            
            mMusicVolume = mMusicVolume + mFadingMusicMod
            
            If Val(mNextMusic) > 0 And mFadingStatus = 2 Then
                If Music_Load(mNextMusic, mMusicVolume) Then
                    'Music_Stop
                    Music_Play
                End If
                mNextMusic = 0
            Else
                Music_Volume_Set mMusicVolume
            End If
        End If
    Else
        mMusicVolume = mMusicVolumeMax
    End If

    If Opciones.sMusica <> CONST_DESHABILITADA Then Call Music_GetLoop
    If UserCharIndex > 0 Then charlist(UserCharIndex).moved = False
    
End If

End Function

Public Function Sound_Load(ByVal file_num As Integer) As Boolean
'**************************************************************
'Author: Augusto Jos� Rando
'Last Modify Date: 7/16/2005
'**************************************************************
    
    If (Opciones.Audio = 0) Or (Engine_Initialized = False) Then Exit Function
    
    If Buffers.CargarBuffer(file_num, Wav) Then
        Sound_Load = True
    End If

End Function

Public Function Calculate_Pan(ByVal map_x As Integer, ByVal map_y As Integer) As Long
' Lado por el que suena: segun las casillas a izquierda o derecha del jugador
    Dim curr_x As Integer, curr_y As Integer, Casillas As Long

    If Char_Pos_Get(UserCharIndex, curr_x, curr_y) Then
        Casillas = map_x - curr_x
        If Abs(Casillas) > DISTANCIA_MAX Then Casillas = Sgn(Casillas) * DISTANCIA_MAX
        If mInvert_Sound Then Casillas = -Casillas
        Calculate_Pan = Casillas * PAN_MOD
    End If
End Function

Public Function Calculate_Volume(ByVal map_x As Integer, ByVal map_y As Integer) As Long
' Volumen de un sonido del mapa: baja con la distancia al jugador
    Dim curr_x As Integer, curr_y As Integer, Distancia As Single

    Calculate_Volume = mEffectsVolumeMax
    If Char_Pos_Get(UserCharIndex, curr_x, curr_y) Then
        Distancia = Sqr((CSng(map_x) - curr_x) ^ 2 + (CSng(map_y) - curr_y) ^ 2)
        If Distancia > DISTANCIA_MAX Then Distancia = DISTANCIA_MAX
        Calculate_Volume = Limitar(mEffectsVolumeMax - Distancia * VOLUME_DISTANCE_MOD)
    End If
End Function

Public Sub BorraTimer()
'**************************************************************
'Author: Augusto Jos� Rando (barrin@imperiumao.com.ar)
'Last Modify Date: 2/08/2006
'**************************************************************

If Buffers Is Nothing Then Exit Sub
Buffers.BorraTimerProc

If Buffers_Sec Is Nothing Then Exit Sub
Buffers_Sec.BorraTimerProc

If Buffers_Ter Is Nothing Then Exit Sub
Buffers_Ter.BorraTimerProc

End Sub

Private Function Ambient_Calculate() As Integer

Dim intSound As Integer

If MapInfo.Ambient = "" Then MapInfo.Ambient = 0

intSound = MapInfo.Ambient

'If MapExt > 0 And intSound <> 73 Then
'    If Val(MapDat.battle_mode) = 0 Then
'        Ambient_Calculate = SND_AMBIENTE_NOCHE
'    Else
'        Ambient_Calculate = SND_AMBIENTE_NOCHE_CIU
'    End If
'Else
 '   If intSound = 73 Then intSound = 75
    Ambient_Calculate = intSound
'End If

End Function

' Reproduce un efecto sin cortar los demas. Devuelve False si no se ha podido.
Public Function Wav_Play(ByVal Archivo As String, ByVal Volumen As Long, ByVal Lado As Long) As Boolean
    Dim d As DSBUFFERDESC, Modelo As DirectSoundSecondaryBuffer8
    Dim i As Integer, n As Integer

    If Not Engine_Initialized Or DS Is Nothing Then Exit Function
    Archivo = LCase$(Archivo)

    On Error Resume Next
    Set Modelo = Modelos(Archivo)
    On Error GoTo Fallo
    If Modelo Is Nothing Then
        ' GLOBALFOCUS: que suene aunque la ventana activa no sea la principal
        d.lFlags = DSBCAPS_CTRLVOLUME Or DSBCAPS_CTRLPAN Or DSBCAPS_GLOBALFOCUS
        Set Modelo = DS.CreateSoundBufferFromFile(WavPath & Archivo, d)
        Modelos.Add Modelo, Archivo
    End If

    ' un canal libre; si no hay, el que lleva mas tiempo
    n = (UltimoCanal Mod CANALES) + 1
    For i = 1 To CANALES
        If Canal(n) Is Nothing Then Exit For
        If (Canal(n).GetStatus And DSBSTATUS_PLAYING) = 0 Then Exit For
        n = (n Mod CANALES) + 1
    Next i
    UltimoCanal = n
    If Not Canal(n) Is Nothing Then Canal(n).Stop
    Set Canal(n) = DS.DuplicateSoundBuffer(Modelo)
    Canal(n).SetVolume Volumen
    Canal(n).SetPan Lado
    Canal(n).Play DSBPLAY_DEFAULT
    Wav_Play = True
Fallo:
End Function

' Aplica los volumenes elegidos en Opciones (VolSonido, de 0 a 100)
Public Sub Volumenes_Aplicar()
    On Error Resume Next
    VolumenActual = Decibelios(VolSonido(vsEfectos))
    VolumenActualMusicMax = Decibelios(VolSonido(vsMusica))
    mMusicVolume = mMusicVolumeMax
    Call Music_Volume_Set(mMusicVolume)
    Opciones.AmbientVol = Decibelios(VolSonido(vsAmbiente)) - 500
    If Not voz_buffer Is Nothing Then voz_buffer.SetVolume Decibelios(VolSonido(vsVoces))
    play_fire = False   ' el fuego toma el volumen nuevo al volver a empezar
End Sub

Private Function Limitar(ByVal Volumen As Long) As Long
    Limitar = Volumen
    If Limitar > 0 Then Limitar = 0
    If Limitar < -10000 Then Limitar = -10000
End Function

' Frase al azar de un personaje: Wav\Voces\<Quien>1.wav, <Quien>2.wav... (las que haya).
' Tiene su propio canal: no corta los demas sonidos, y una voz nueva calla a la anterior.
Public Sub Voz_Play(ByVal Quien As String)
    Static Ultima As String
    Dim d As DSBUFFERDESC, Total As Integer, Cual As String

    On Error GoTo Fallo
    If Fx = 1 Or Not Engine_Initialized Then Exit Sub

    Do While Dir$(WavPath & "Voces\" & Quien & (Total + 1) & ".wav") <> ""
        Total = Total + 1
    Loop
    If Total = 0 Then Exit Sub
    Randomize
    Do
        Cual = Quien & (Int(Rnd * Total) + 1)
    Loop While Cual = Ultima And Total > 1
    Ultima = Cual

    If Not voz_buffer Is Nothing Then voz_buffer.Stop
    d.lFlags = DSBCAPS_CTRLVOLUME Or DSBCAPS_GLOBALFOCUS
    Set voz_buffer = DS.CreateSoundBufferFromFile(WavPath & "Voces\" & Cual & ".wav", d)
    voz_buffer.SetVolume Decibelios(VolSonido(vsVoces))
    voz_buffer.Play DSBPLAY_DEFAULT
Fallo:  ' sin voz, la ventana se abre igual
End Sub

' Sonidos del clima. La lluvia tiene uno al aire libre y otro, mas apagado, bajo techo
Private Sub Clima_Sonar()
    Dim Toca As Boolean, Volumen As Long

    On Error Resume Next
    Toca = LlueveAqui And (Fx = 0)
    Volumen = Opciones.AmbientVol + Decibelios(FuerzaLluvia * 100)

    Clima_Bucle ambient_rain_buffer, "lluviaout.wav", Toca And Not bTecho, Limitar(Volumen - 100)
    Clima_Bucle ambient_rain_int_buffer, "lluviain.wav", Toca And bTecho, Limitar(Volumen - 400)

    ' el viento se oye menos bajo techo
    If bTecho Then Volumen = Volumen - 1200
    Clima_Bucle nieve_buffer, "viento_nieve.wav", ClimaAqui = ecNieve And Fx = 0, Limitar(Volumen - 700)
    Clima_Bucle arena_buffer, "viento_arena.wav", ClimaAqui = ecArena And Fx = 0, Limitar(Volumen - 300)

    ' los pajaros tienen su propio volumen en Opciones
    Clima_Bucle pajaros_buffer, "pajaros.wav", FuerzaPajaros > 0 And Fx = 0, Limitar(Decibelios(VolSonido(vsPajaros)) + Decibelios(FuerzaPajaros * 100) - 1000)
    Clima_Bucle grillos_buffer, "grillos.wav", FuerzaGrillos > 0 And Fx = 0, Limitar(Opciones.AmbientVol + Decibelios(FuerzaGrillos * 100) - 1900)
End Sub

Private Sub Clima_Bucle(ByRef Buf As DirectSoundSecondaryBuffer8, ByVal Archivo As String, ByVal Sonar As Boolean, ByVal Volumen As Long)
    Dim d As DSBUFFERDESC

    On Error Resume Next
    If Buf Is Nothing Then
        If Not Sonar Then Exit Sub
        d.lFlags = DSBCAPS_CTRLVOLUME
        Set Buf = DS.CreateSoundBufferFromFile(WavPath & Archivo, d)
        If Buf Is Nothing Then Exit Sub
    End If

    If Sonar Then
        Buf.SetVolume Volumen   ' sube y baja poco a poco
        If (Buf.GetStatus And DSBSTATUS_PLAYING) = 0 Then Buf.Play DSBPLAY_LOOPING
    ElseIf (Buf.GetStatus And DSBSTATUS_PLAYING) <> 0 Then
        Buf.Stop
    End If
End Sub
