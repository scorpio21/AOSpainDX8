Attribute VB_Name = "modAvisos"
' Avisos con el diseno de AOSpain. Este MsgBox sustituye al de Windows en todo el cliente.
Option Explicit

Private Declare Function EnableWindow Lib "user32" (ByVal hWnd As Long, ByVal fEnable As Long) As Long
Private Declare Function IsWindowEnabled Lib "user32" (ByVal hWnd As Long) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, _
    ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long

' Si al cortarse la conexion se cierran todas las ventanas, el aviso se vuelve a mostrar.
Public Function MsgBox(ByVal Prompt As String, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, _
    Optional ByVal Title As String = "") As VbMsgBoxResult

    Dim f As frmMensaje
    Dim Tapadas As Collection
    Dim Ventana As Variant
    Dim i As Integer

    ' solo hay botones de Aceptar y de Si / No; lo demas, con el de Windows
    If (Buttons And 7) <> vbOKOnly And (Buttons And 7) <> vbYesNo Then
        MsgBox = VBA.MsgBox(Prompt, Buttons, Title)
        Exit Function
    End If

    On Error GoTo Clasico
    If Title = "" Then
        Select Case Buttons And 112
            Case vbCritical: Title = "Error"
            Case vbQuestion: Title = "Confirmar"
            Case Else: Title = "Aviso"
        End Select
    End If
Otra:
    On Error GoTo Clasico
    Set f = New frmMensaje
    Call f.Preparar(Prompt, Title, (Buttons And 7) = vbYesNo)

    ' Sin modal de VB, para que el servidor pueda abrir otras ventanas mientras tanto.
    ' Si ya hay una ventana modal abierta VB no lo permite, y entonces se abre modal.
    On Error Resume Next
    f.Show vbModeless
    If Err.Number <> 0 Then
        Err.Clear
        f.Show vbModal
        If Err.Number <> 0 Then GoTo Clasico
        MsgBox = f.Respuesta
        If prgRun And Not f.Pulsado Then GoTo Otra
        Exit Function
    End If

    Call SetWindowPos(f.hWnd, -1, 0, 0, 0, 0, 3)
    Set Tapadas = New Collection
    For i = 0 To Forms.Count - 1
        If Not Forms(i) Is f Then
            If Forms(i).Visible Then
                If IsWindowEnabled(Forms(i).hWnd) <> 0 Then
                    Tapadas.Add Forms(i).hWnd
                    Call EnableWindow(Forms(i).hWnd, 0)
                End If
            End If
        End If
    Next i

    Do While Not f.Contestado
        DoEvents
        Call Sleep(5)
    Loop

    For Each Ventana In Tapadas
        Call EnableWindow(CLng(Ventana), 1)
    Next Ventana
    MsgBox = f.Respuesta
    If prgRun And Not f.Pulsado Then GoTo Otra
    Exit Function

Clasico:
    MsgBox = VBA.MsgBox(Prompt, Buttons, Title)
End Function

' Mensaje del servidor durante la partida: no detiene el juego.
Public Sub Avisar(ByVal Texto As String)
    On Error Resume Next
    Call frmMensaje.Preparar(Texto, "Aviso", False)
    frmMensaje.Show
End Sub
