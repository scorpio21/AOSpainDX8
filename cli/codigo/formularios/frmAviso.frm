VERSION 5.00
Begin VB.Form frmAviso 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   ClientHeight    =   600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1500
   ControlBox      =   0   'False
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ScaleHeight     =   40
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   0  'Manual
   Begin VB.Timer tmrOcultar 
      Interval        =   60
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "frmAviso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Aviso emergente con el estilo del juego. Se muestra sin quitar el foco y se
' descarga solo cuando el raton sale de la zona que lo pidio.
Option Explicit

Private Type tPunto
    X As Long
    Y As Long
End Type

Private Declare Function GetCursorPos Lib "user32" (p As tPunto) As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

Private Const GWL_HWNDPARENT As Long = -8
Private Const SWP_NOACTIVATE As Long = &H10
Private Const SWP_SHOWWINDOW As Long = &H40
Private Const MARGEN As Long = 9
Private Const ANCHO_LINEA As Long = 34

Private zIzq As Long, zArr As Long, zDer As Long, zAba As Long
Private Dueno As Long
Private Actual As String

' Texto: lineas separadas por vbLf; la primera es el titulo. La zona va en pixeles de pantalla.
Public Sub Mostrar(ByVal hWndDueno As Long, ByVal Texto As String, ByVal Izq As Long, ByVal Arr As Long, ByVal Der As Long, ByVal Aba As Long, Optional ByVal Debajo As Boolean = False)
    Dim Lineas() As String
    Dim i As Long, Ancho As Long, Alto As Long, Fila As Long
    Dim X As Long, Y As Long, p As Long

    zIzq = Izq: zArr = Arr: zDer = Der: zAba = Aba
    If Texto = Actual Then Exit Sub
    Actual = Texto
    Dueno = hWndDueno
    Lineas = Split(Texto, vbLf)

    Me.FontBold = True
    Ancho = Me.TextWidth(Lineas(0))
    Me.FontBold = False
    For i = 1 To UBound(Lineas)
        If Me.TextWidth(Lineas(i)) > Ancho Then Ancho = Me.TextWidth(Lineas(i))
    Next i
    Fila = Me.TextHeight("Ag") + 2
    Ancho = Ancho + MARGEN * 2
    Alto = MARGEN * 2 + Fila * (UBound(Lineas) + 1) + IIf(UBound(Lineas) > 0, 6, -2)

    Me.Width = Ancho * Screen.TwipsPerPixelX
    Me.Height = Alto * Screen.TwipsPerPixelY
    Me.Cls
    Me.Line (0, 0)-(Ancho - 1, Alto - 1), RGB(14, 14, 24), BF
    Me.Line (0, 0)-(Ancho - 1, Alto - 1), RGB(168, 170, 186), B
    Me.Line (2, 2)-(Ancho - 3, Alto - 3), RGB(58, 62, 96), B

    Me.FontBold = True
    Me.ForeColor = RGB(246, 214, 130)
    Me.CurrentX = (Ancho - Me.TextWidth(Lineas(0))) \ 2
    Me.CurrentY = MARGEN - 2
    Me.Print Lineas(0)
    Me.FontBold = False

    If UBound(Lineas) > 0 Then
        Y = MARGEN - 2 + Fila + 2
        Me.Line (MARGEN, Y)-(Ancho - MARGEN, Y), RGB(60, 110, 230)
        Y = Y + 5
        For i = 1 To UBound(Lineas)
            p = InStr(Lineas(i), ": ")
            Me.CurrentX = MARGEN
            Me.CurrentY = Y
            If p > 0 Then
                Me.ForeColor = RGB(150, 164, 214)
                Me.Print Left$(Lineas(i), p + 1);
                Me.ForeColor = RGB(236, 238, 248)
                Me.Print Mid$(Lineas(i), p + 2)
            Else
                Me.ForeColor = RGB(236, 238, 248)
                Me.Print Lineas(i)
            End If
            Y = Y + Fila
        Next i
    End If

    ' A la izquierda de la zona para no tapar el panel; si no cabe, a la derecha
    X = Izq - Ancho - 6
    If X < 0 Then X = Der + 6
    Y = Arr
    If Debajo Then   ' para las cajas anchas, como la de mensajes
        X = Izq + 8
        Y = Aba + 4
    End If
    If Y + Alto > Screen.Height \ Screen.TwipsPerPixelY Then Y = Screen.Height \ Screen.TwipsPerPixelY - Alto
    SetWindowLong Me.hWnd, GWL_HWNDPARENT, Dueno
    SetWindowPos Me.hWnd, 0, X, Y, Ancho, Alto, SWP_NOACTIVATE Or SWP_SHOWWINDOW
End Sub

' Los datos de un objeto del inventario, listos para Mostrar
Public Function TextoObjeto(ByVal Slot As Integer) As String
    Dim t As String
    With UserInventory(Slot)
        t = .Name & vbLf & "Cantidad: " & .amount & vbLf & "Valor de venta: " & .Valor & " oro"
        If .MaxHit > 0 Then t = t & vbLf & "Daño: " & .MinHit & " - " & .MaxHit
        If .Def > 0 Then t = t & vbLf & "Defensa: " & .MinDef & " - " & .Def
        If Len(.ClasesUso) > 0 Then
            t = t & vbLf & Partir("Clases: " & Replace(.ClasesUso, "/", ", "))
        ElseIf .MaxHit > 0 Or .Def > 0 Then
            t = t & vbLf & "Clases: Todas"
        End If
        If .Equipped = 1 Then t = t & vbLf & "Equipado"
    End With
    TextoObjeto = t
End Function

Private Function Partir(ByVal s As String) As String
    Dim Palabras() As String
    Dim i As Long, Linea As String, Todo As String
    Palabras = Split(s, " ")
    For i = 0 To UBound(Palabras)
        If Len(Linea) > 0 And Len(Linea) + Len(Palabras(i)) >= ANCHO_LINEA Then
            Todo = Todo & Linea & vbLf
            Linea = ""
        End If
        If Len(Linea) > 0 Then Linea = Linea & " "
        Linea = Linea & Palabras(i)
    Next i
    Partir = Todo & Linea
End Function

Private Sub tmrOcultar_Timer()
    Dim p As tPunto
    GetCursorPos p
    If p.X < zIzq Or p.X >= zDer Or p.Y < zArr Or p.Y >= zAba _
       Or GetAsyncKeyState(vbKeyLButton) < 0 Or GetForegroundWindow() <> Dueno Then Unload Me
End Sub
