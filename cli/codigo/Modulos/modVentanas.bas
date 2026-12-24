Attribute VB_Name = "modVentanas"
Option Explicit

' Aspecto comun de las ventanas del juego. Los fondos y botones salen de
' Herramientas/generar_ventanas_juego.py. El Tag de cada boton es el nombre de su imagen,
' con "_on" mientras el raton esta encima.

Private Const CARPETA As String = "\Graficos\Ventanas\"

Public Sub Vestir(F As Form)
    Dim C As Control
    F.Picture = LoadPicture(App.Path & CARPETA & F.Name & ".jpg")
    For Each C In F.Controls
        If TypeOf C Is Image Then C.Picture = LoadPicture(App.Path & CARPETA & C.Tag & ".jpg")
    Next C
End Sub

Public Sub Apagar(F As Form)
    Dim C As Control
    For Each C In F.Controls
        If TypeOf C Is Image Then
            If Right$(C.Tag, 3) = "_on" Then
                C.Tag = Left$(C.Tag, Len(C.Tag) - 3)
                C.Picture = LoadPicture(App.Path & CARPETA & C.Tag & ".jpg")
            End If
        End If
    Next C
End Sub

Public Sub Encender(F As Form, Boton As Control)
    If Right$(Boton.Tag, 3) = "_on" Then Exit Sub
    Call Apagar(F)
    Boton.Tag = Boton.Tag & "_on"
    Boton.Picture = LoadPicture(App.Path & CARPETA & Boton.Tag & ".jpg")
End Sub

' Se arrastra por el titulo
Public Sub Arrastrar(F As Form, ByVal Button As Integer, ByVal Y As Single)
    If Button = vbLeftButton And Y < 46 Then Call Auto_Drag(F.hWnd)
End Sub

' En un texto de varias lineas, Intro salta de linea en vez de aceptar
Public Function EnParrafo(F As Form) As Boolean
    If F.ActiveControl Is Nothing Then Exit Function
    If TypeOf F.ActiveControl Is TextBox Then EnParrafo = F.ActiveControl.MultiLine
End Function
