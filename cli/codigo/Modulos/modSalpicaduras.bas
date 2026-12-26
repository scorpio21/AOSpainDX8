Attribute VB_Name = "modSalpicaduras"
' Marcas de las gotas al dar en el suelo cuando llueve: un anillo que se abre y se apaga.
' Se quedan pegadas al mapa. Dibujos 32035-32038 (Herramientas\generar_clima.py).
Option Explicit

Private Const MARCAS As Long = 110
Private Const GRH_PRIMERO As Long = 32035
Private Const VIDA As Long = 360        ' milisegundos que se ve cada una

Private MX(1 To MARCAS) As Long, MY(1 To MARCAS) As Long    ' pixel del mapa
Private Nace(1 To MARCAS) As Long
Private Puesta(1 To MARCAS) As Boolean
Private Antes As Long

' Llamar despues del suelo y antes de objetos y personajes.
' BaseX/BaseY: lo que hay que sumar a un pixel del mapa para tener el de pantalla
Public Sub DibujarSalpicaduras(ByVal Ahora As Long, ByVal Ancho As Long, ByVal Alto As Long, ByVal BaseX As Long, ByVal BaseY As Long)
    Dim i As Long, k As Long, Edad As Long, Activas As Long
    Dim c(0 To 3) As Long

    If ClimaAqui <> ecLluvia Then Exit Sub
    If GrhCount < GRH_PRIMERO + 3 Then Exit Sub

    If Ahora - Antes > 500 Or Ahora - Antes < 0 Then    ' acaba de empezar: cada una a su hora
        For i = 1 To MARCAS
            Puesta(i) = False
            Nace(i) = Ahora + Rnd * VIDA
        Next i
    End If
    Antes = Ahora

    For k = 0 To 3
        c(k) = D3DColorARGB(255, 165, 195, 240)
    Next k

    Activas = MARCAS * FuerzaLluvia
    For i = 1 To MARCAS
        Edad = Ahora - Nace(i)
        If Edad >= VIDA Then
            Puesta(i) = False
            Nace(i) = Ahora + Rnd * 150
            Edad = Ahora - Nace(i)
        End If
        If Edad >= 0 And i <= Activas Then
            If Not Puesta(i) Then
                MX(i) = Int(Rnd * (Ancho - 16)) - BaseX
                MY(i) = Int(Rnd * (Alto - 8)) - BaseY
                Puesta(i) = True
            End If
            Call Pintar(i, Edad, Ancho, Alto, BaseX, BaseY, c)
        End If
    Next i
End Sub

Private Sub Pintar(ByVal i As Long, ByVal Edad As Long, ByVal Ancho As Long, ByVal Alto As Long, ByVal BaseX As Long, ByVal BaseY As Long, ByRef c() As Long)
    Dim X As Long, Y As Long
    X = MX(i) + BaseX
    Y = MY(i) + BaseY
    If X < -16 Or X > Ancho Or Y < -8 Or Y > Alto Then Exit Sub
    If bTecho Then      ' desde dentro no llueve sobre las casillas cubiertas
        If Cubierta(Int((MX(i) + 8) / 32), Int((MY(i) + 4) / 32)) Then Exit Sub
    End If
    Call DDrawTransGrhIndextoSurface(GRH_PRIMERO + Edad * 4 \ VIDA, X, Y, 0, c(), True)
End Sub
