Attribute VB_Name = "ModDiaNoche"
Option Explicit

' Luz del mapa segun la hora del mundo, que manda el servidor, cambiando poco a poco.
' Con /LUZ 22 se fija una hora para probar; /LUZ a secas vuelve a la del mundo.

Private Mazmorras As String     ' ",12,13,..." (Init\mazmorras.ini)
Private Cargadas As Boolean
Private HoraFija As Boolean
Private Fija As Single
Private MinutoRecibido As Single    ' ultima hora del servidor, en minutos
Private Duracion As Single          ' milisegundos reales que dura un dia; 0 si aun no ha llegado
Private Recibido As Long            ' cuando llego
Private Nieve As String, Desierto As String     ' Init\climas.ini, como Mazmorras

Public Sub FijarLuz(ByVal Texto As String)
    Texto = Trim$(Texto)
    HoraFija = (Len(Texto) > 0)
    If HoraFija Then Fija = Val(Texto)
    If Fija < 0 Or Fija >= 24 Then Fija = 0
End Sub

Public Sub PonerHora(ByVal Minuto As Single, ByVal MinutosPorDia As Single)
    If MinutosPorDia <= 0 Then Exit Sub
    MinutoRecibido = Minuto
    Duracion = MinutosPorDia * 60000
    Recibido = GetTickCount
End Sub

' Hora del mundo, de 0 a 24. Hasta que la mande el servidor, la del equipo.
Public Function HoraDelMundo() As Single
    Dim h As Double
    If HoraFija Then
        HoraDelMundo = Fija
    ElseIf Duracion <= 0 Then
        HoraDelMundo = Hour(Now) + Minute(Now) / 60
    Else
        h = MinutoRecibido / 60 + (CDbl(GetTickCount) - Recibido) / Duracion * 24
        HoraDelMundo = h - Int(h / 24) * 24
    End If
End Function

' Color que debe tener el ambiente ahora mismo
Public Sub LuzDelAmbiente(ByRef R As Byte, ByRef G As Byte, ByRef B As Byte)
    If EsMazmorra(UserMap) Then     ' bajo tierra no hay dia ni noche
        R = 205: G = 205: B = 205
    Else
        LuzDeLaHora HoraDelMundo, R, G, B
    End If
    Call OscurecerPorLluvia(R, G, B)
End Sub

Public Sub LuzDeLaHora(ByVal Hora As Single, ByRef R As Byte, ByRef G As Byte, ByRef B As Byte)
    Dim H As Variant, cR As Variant, cG As Variant, cB As Variant
    Dim i As Long, t As Single

    '         noche       amanecer      dia         atardecer     noche
    H = Array(0, 5, 7, 9, 11, 17, 19, 21, 23, 24)
    cR = Array(105, 105, 215, 245, 255, 255, 235, 130, 105, 105)
    cG = Array(110, 110, 175, 235, 255, 255, 175, 125, 110, 110)
    cB = Array(150, 150, 160, 225, 255, 255, 135, 165, 150, 150)

    For i = 0 To UBound(H) - 1
        If Hora >= H(i) And Hora <= H(i + 1) Then Exit For
    Next i
    If i >= UBound(H) Then i = 0
    t = (Hora - H(i)) / (H(i + 1) - H(i))
    R = cR(i) + (cR(i + 1) - cR(i)) * t
    G = cG(i) + (cG(i + 1) - cG(i)) * t
    B = cB(i) + (cB(i + 1) - cB(i)) * t
End Sub

Private Sub CargarListas()
    If Cargadas Then Exit Sub
    Mazmorras = "," & Trim$(GetVar(App.Path & "\Init\mazmorras.ini", "INIT", "Mapas")) & ","
    Nieve = "," & Trim$(GetVar(App.Path & "\Init\climas.ini", "INIT", "Nieve")) & ","
    Desierto = "," & Trim$(GetVar(App.Path & "\Init\climas.ini", "INIT", "Desierto")) & ","
    Cargadas = True
End Sub

Public Function EsNevado(ByVal Mapa As Integer) As Boolean
    Call CargarListas
    EsNevado = InStr(Nieve, "," & Mapa & ",") > 0
End Function

Public Function EsDesierto(ByVal Mapa As Integer) As Boolean
    Call CargarListas
    EsDesierto = InStr(Desierto, "," & Mapa & ",") > 0
End Function

Public Function EsMazmorra(ByVal Mapa As Integer) As Boolean
    Call CargarListas
    EsMazmorra = InStr(Mazmorras, "," & Mapa & ",") > 0
End Function
