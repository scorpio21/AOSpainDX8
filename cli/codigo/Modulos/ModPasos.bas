Attribute VB_Name = "ModPasos"
Option Explicit

' Pasos segun el suelo de cada casilla. Init\pasos.dat y los sonidos de Wav\Pasos
' se crean con Herramientas\generar_pasos.py; hierba, arena y piedra son grabaciones
' de Fantozzi (CC0), con Herramientas\adaptar_pasos_fantozzi.py.

Private Const PASO_PIEDRA As Byte = 4
Private Const PASO_PESADO As Byte = 7       ' criaturas grandes
Private Terreno() As Byte       ' de cada grafico; 0 si no es un suelo
Private TotalTerrenos As Long
Private Ultima As Integer

Public Sub CargarTerrenos()
    Dim n As Integer, Ruta As String

    On Error GoTo Fallo
    TotalTerrenos = 0
    Ruta = App.Path & "\Init\pasos.dat"
    If Len(Dir$(Ruta)) = 0 Then Exit Sub
    n = FreeFile
    Open Ruta For Binary Access Read As #n
    If LOF(n) > 0 Then
        ReDim Terreno(1 To LOF(n)) As Byte
        Get #n, , Terreno
        TotalTerrenos = LOF(n)
    End If
    Close #n
Fallo:
End Sub

Private Function TerrenoDelGrafico(ByVal Grh As Long) As Byte
    If Grh >= 1 And Grh <= TotalTerrenos Then TerrenoDelGrafico = Terreno(Grh)
End Function

' La segunda capa tapa a la primera cuando tambien es suelo
Public Function TerrenoEn(ByVal X As Integer, ByVal Y As Integer) As Byte
    TerrenoEn = TerrenoDelGrafico(MapData(X, Y).Graphic(2).GrhIndex)
    If TerrenoEn = 0 Then TerrenoEn = TerrenoDelGrafico(MapData(X, Y).Graphic(1).GrhIndex)
    If TerrenoEn = 0 Then TerrenoEn = PASO_PIEDRA
End Function

' Sonidos propios en Wav\PasosLocal (fuera del repositorio): si hay, sustituyen a los de Wav\Pasos
Private Function VersionesLocales(ByVal Nombre As String) As Integer
    Do While Dir$(App.path & "\Wav\PasosLocal\" & Nombre & "_local" & (VersionesLocales + 1) & ".wav") <> ""
        VersionesLocales = VersionesLocales + 1
    Loop
End Function

Public Sub SonarPaso(ByVal X As Integer, ByVal Y As Integer, ByVal Pesado As Boolean, ByVal Pie As Boolean)
    Dim Que As Byte, Versiones As Integer, Volumen As Long, Lado As Long
    Dim Nombre As String, Carpeta As String
    Static Locales(1 To 7) As Integer, Mirados As Boolean

    If Fx = 1 Or Sound Is Nothing Then Exit Sub
    If Not InMapBounds(X, Y) Then Exit Sub

    Volumen = Sound.Calculate_Volume(X, Y)
    Lado = Sound.Calculate_Pan(X, Y)
    If TotalTerrenos > 0 Then
        Que = IIf(Pesado, PASO_PESADO, TerrenoEn(X, Y))
        If Not Mirados Then
            Dim i As Integer
            For i = 1 To 7
                Locales(i) = VersionesLocales(Choose(i, "hierba", "arena", "nieve", "piedra", "madera", "tierra", "pesado"))
            Next i
            Mirados = True
        End If
        Nombre = Choose(Que, "hierba", "arena", "nieve", "piedra", "madera", "tierra", "pesado")
        Carpeta = "Pasos\"
        Versiones = Choose(Que, 6, 6, 4, 6, 4, 4, 4)
        If Locales(Que) > 1 Then Carpeta = "PasosLocal\": Nombre = Nombre & "_local": Versiones = Locales(Que)
        ' una distinta de la anterior
        Ultima = (Ultima + 1 + Int(Rnd * (Versiones - 1))) Mod Versiones
        If Sound.Wav_Play(Carpeta & Nombre & (Ultima + 1) & ".wav", _
                          IIf(Volumen < -8700, -10000, Volumen - 1300), Lado) Then Exit Sub
    End If
    ' si faltan los ficheros, los pasos de siempre
    Call Sound.Sound_Play(IIf(Pie, SND_PASOS2, SND_PASOS1), , Volumen - 500, Lado)
End Sub
