Attribute VB_Name = "modChispas"
' Aura del personaje elegido en el panel de cuentas: particulas finas a su alrededor,
' distintas segun la clase, y otra propia para los GM.
' El motor de particulas del juego solo pinta sobre el mapa.
Option Explicit

Private Const NUM As Integer = 200

Private Type tChispa
    Angulo As Single
    Giro As Single
    Radio As Single
    Alto As Single      ' pixeles subidos desde los pies
    Sube As Single
    Vida As Single      ' de 1 (recien nacida) a 0
    Gasto As Single
    Cola As Integer     ' largo de la estela
End Type

Private Type tAura
    Cuantas As Integer
    R As Integer
    G As Integer
    B As Integer
    Giro As Single      ' vueltas
    Radio As Single
    Abre As Single      ' cuanto se separa al subir
    Sube As Single
    Gasto As Single     ' cuanto antes se apaga
    Cola As Integer
End Type

Private Chispas(1 To NUM) As tChispa
Private Aura As tAura
Private Actual As String
Private Fase As Single

Private Sub Poner(ByVal Cuantas As Integer, ByVal R As Integer, ByVal G As Integer, ByVal B As Integer, _
    ByVal Giro As Single, ByVal Radio As Single, ByVal Abre As Single, ByVal Sube As Single, _
    ByVal Gasto As Single, ByVal Cola As Integer)

    Aura.Cuantas = Cuantas
    Aura.R = R: Aura.G = G: Aura.B = B
    Aura.Giro = Giro: Aura.Radio = Radio: Aura.Abre = Abre
    Aura.Sube = Sube: Aura.Gasto = Gasto: Aura.Cola = Cola
End Sub

Private Sub Elegir(ByVal Tipo As String)
    '           cuantas   color            giro  radio  abre  sube  gasto  cola
    Select Case Tipo
        Case "GM":                                  ' doble espiral dorada con destellos
            Poner 180, 255, 190, 40, 0, 16, 0.02, 0.8, 0.014, 2
        Case "MAGO":                                ' azul, el de meditar
            Poner 170, 40, 140, 255, 0.13, 14, 0.12, 0.9, 0.035, 3
        Case "CLERIGO", "PALADIN":                  ' luz sagrada: sube recta
            Poner 120, 255, 225, 130, 0.01, 15, 0, 1.3, 0.025, 7
        Case "GUERRERO", "GLADIADOR":               ' brasas rojas, rapidas
            Poner 150, 255, 60, 20, 0.04, 13, 0.3, 1.8, 0.05, 2
        Case "ASESINO", "LADRON", "BANDIDO", "PIRATA"   ' sombra morada, baja y veloz
            Poner 170, 150, 50, 220, 0.3, 17, 0, 0.35, 0.05, 1
        Case "DRUIDA", "CHAMAN", "CAZADOR", "ARQUERO"   ' hojas verdes, anchas y lentas
            Poner 90, 70, 220, 60, 0.07, 18, 0.15, 0.55, 0.02, 1
        Case "BARDO":                               ' rosa, dando vueltas
            Poner 110, 255, 80, 180, 0.2, 16, 0.08, 0.7, 0.025, 0
        Case Else:                                  ' oficios: un brillo blanco tenue
            Poner 60, 190, 200, 210, 0.05, 15, 0.05, 0.5, 0.025, 1
    End Select
End Sub

' Llamar dos veces por vuelta: Delante = False antes de dibujar el personaje
' (mueve las particulas y pinta las de detras) y True despues (las de delante).
Public Sub DibujarAura(Caja As PictureBox, ByVal Delante As Boolean, ByVal Clase As String, ByVal EsGM As Boolean)
    Dim i As Integer
    Dim Px As Single, Py As Single
    Dim X As Single, Y As Single, Luz As Single, Hondo As Single, Blanco As Single
    Dim Tipo As String

    Tipo = IIf(EsGM, "GM", UCase$(Trim$(Clase)))
    If Tipo <> Actual Then
        Actual = Tipo
        Call Elegir(Tipo)
        For i = 1 To NUM
            ' nacen escalonadas, no todas a la vez
            If i <= Aura.Cuantas Then Chispas(i).Vida = i / Aura.Cuantas
            Chispas(i).Gasto = Aura.Gasto
            Chispas(i).Radio = 0        ' sin nacer: no se pinta
        Next i
    End If
    If Not Delante Then Fase = Fase + 0.14

    Px = Screen.TwipsPerPixelX
    Py = Screen.TwipsPerPixelY
    Caja.DrawWidth = 1

    For i = 1 To Aura.Cuantas
        With Chispas(i)
            If Not Delante Then
                .Vida = .Vida - .Gasto
                If .Vida <= 0 Then
                    If Tipo = "GM" Then
                        .Angulo = Fase + (i Mod 2) * 3.14159 + Rnd * 0.3
                    Else
                        .Angulo = Rnd * 6.283
                    End If
                    .Giro = Aura.Giro * (0.7 + Rnd * 0.6)
                    .Radio = Aura.Radio - 2 + Rnd * 5
                    .Alto = Rnd * 8
                    .Sube = Aura.Sube * (0.5 + Rnd)
                    .Vida = 1
                    .Gasto = Aura.Gasto * (0.6 + Rnd * 0.8)
                    .Cola = Int(Rnd * (Aura.Cola + 1))
                    ' la espiral solo sale seguida si todas suben y duran igual
                    If Tipo = "GM" Then .Sube = Aura.Sube: .Gasto = Aura.Gasto
                End If
                .Angulo = .Angulo + .Giro
                .Alto = .Alto + .Sube
                .Radio = .Radio + Aura.Abre
            End If

            Hondo = Sin(.Angulo)
            ' delante van solo las bajas, para no tapar la cara
            If .Radio > 0 And (Hondo > 0 And .Alto < 24) = Delante Then
                X = Caja.ScaleWidth / Px / 2 + Cos(.Angulo) * .Radio
                Y = 70 + Hondo * 5 - .Alto
                Luz = .Vida
                If .Vida > 0.8 Then Luz = (1 - .Vida) * 4 + 0.2    ' aparece poco a poco
                If Tipo = "GM" Then Luz = 0.4 + 0.6 * .Vida        ' el GM brilla mas
                Blanco = 0.6 * Luz * Luz * Luz
                Caja.Line (X * Px, Y * Py)-(X * Px, (Y + 1 + .Cola) * Py), _
                    RGB(Aura.R * Luz + (255 - Aura.R) * Blanco, _
                        Aura.G * Luz + (255 - Aura.G) * Blanco, _
                        Aura.B * Luz + (255 - Aura.B) * Blanco)

                ' destellos en cruz que titilan, solo los GM
                If Tipo = "GM" And i Mod 11 = 0 And Rnd > 0.4 Then
                    Caja.Line ((X - 2) * Px, Y * Py)-((X + 3) * Px, Y * Py), RGB(255, 255, 220)
                    Caja.Line (X * Px, (Y - 2) * Py)-(X * Px, (Y + 3) * Py), RGB(255, 255, 220)
                End If
            End If
        End With
    Next i
End Sub
