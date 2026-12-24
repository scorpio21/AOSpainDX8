Attribute VB_Name = "modSeguridad"
' Comprobaciones de acceso: nombres de cuenta, campos, claves e intentos fallidos.
Option Explicit

Private Declare Function RtlGenRandom Lib "advapi32.dll" Alias "SystemFunction036" (ByRef Buffer As Byte, ByVal Largo As Long) As Byte

Private Const PREFIJO As String = "S1$"
Private Const MAX_FALLOS As Integer = 5
Private Const SEGUNDOS_BLOQUEO As Long = 600
Private Const MAX_ENTRADAS As Integer = 500
Private Const SECCION As String = "BLOQUEO"

Private Type tIntento
    Clave As String
    Fallos As Integer
    Ultimo As Date
End Type

Private Intentos(1 To MAX_ENTRADAS) As tIntento

' Solo letras y espacios: el nombre acaba en una ruta de fichero.
Public Function NombreCuentaValido(ByVal Nombre As String) As Boolean
    Dim i As Integer
    If Len(Nombre) = 0 Or Len(Nombre) > 30 Or Trim$(Nombre) <> Nombre Then Exit Function
    For i = 1 To Len(Nombre)
        Select Case Asc(LCase$(Mid$(Nombre, i, 1)))
            Case 97 To 122, 32
            Case Else: Exit Function
        End Select
    Next i
    NombreCuentaValido = True
End Function

' Para lo que se escribe en un .ini: nada que abra otra linea, seccion o clave.
Public Function CampoSeguro(ByVal Texto As String) As Boolean
    Dim i As Integer, c As Integer
    If Len(Texto) > 100 Then Exit Function
    For i = 1 To Len(Texto)
        c = Asc(Mid$(Texto, i, 1))
        If c < 32 Or c = 91 Or c = 93 Or c = 61 Then Exit Function
    Next i
    CampoSeguro = True
End Function

Public Function TextoAzar(ByVal Largo As Integer) As String
    Const LETRAS As String = "abcdefghijkmnpqrstuvwxyz23456789"   ' 32, sin l, o, 0 ni 1
    Dim b() As Byte, i As Integer
    ReDim b(1 To Largo)
    Call RtlGenRandom(b(1), Largo)
    For i = 1 To Largo
        TextoAzar = TextoAzar & Mid$(LETRAS, (b(i) And 31) + 1, 1)
    Next i
End Function

' Lo que manda el cliente (el MD5 de la clave) no se guarda tal cual: se guarda con sal.
Public Function ClaveGuardar(ByVal Recibida As String) As String
    Dim Sal As String
    Sal = TextoAzar(16)
    ClaveGuardar = PREFIJO & Sal & "$" & MD5String(Sal & UCase$(Recibida))
End Function

Public Function ClaveEsAntigua(ByVal Guardada As String) As Boolean
    ClaveEsAntigua = (Left$(Guardada, Len(PREFIJO)) <> PREFIJO)
End Function

Public Function ClaveCoincide(ByVal Recibida As String, ByVal Guardada As String) As Boolean
    Dim p() As String
    If Len(Recibida) = 0 Or Len(Guardada) = 0 Then Exit Function
    If ClaveEsAntigua(Guardada) Then
        ClaveCoincide = (UCase$(Recibida) = UCase$(Guardada))
        Exit Function
    End If
    p = Split(Guardada, "$")
    If UBound(p) <> 2 Then Exit Function
    ClaveCoincide = (UCase$(MD5String(p(1) & UCase$(Recibida))) = UCase$(p(2)))
End Function

Private Function Buscar(ByVal Clave As String) As Integer
    Dim i As Integer
    For i = 1 To MAX_ENTRADAS
        If Intentos(i).Clave = Clave Then Buscar = i: Exit Function
    Next i
End Function

Private Function Frenado(ByVal Clave As String) As Boolean
    Dim i As Integer
    i = Buscar(Clave)
    If i = 0 Then Exit Function
    If DateDiff("s", Intentos(i).Ultimo, Now) >= SEGUNDOS_BLOQUEO Then
        Intentos(i).Clave = ""
        Exit Function
    End If
    Frenado = (Intentos(i).Fallos >= MAX_FALLOS)
End Function

' Hueco libre o, si no queda, el mas viejo
Private Function Apuntar(ByVal Clave As String) As Integer
    Dim i As Integer, j As Integer
    i = 1
    For j = 1 To MAX_ENTRADAS
        If Intentos(j).Clave = "" Then i = j: Exit For
        If Intentos(j).Ultimo < Intentos(i).Ultimo Then i = j
    Next j
    Intentos(i).Clave = Clave
    Intentos(i).Fallos = 0
    Apuntar = i
End Function

Private Function Sumar(ByVal Clave As String) As Integer
    Dim i As Integer
    i = Buscar(Clave)
    If i = 0 Then
        i = Apuntar(Clave)
    ElseIf DateDiff("s", Intentos(i).Ultimo, Now) >= SEGUNDOS_BLOQUEO Then
        Intentos(i).Fallos = 0
    End If
    Intentos(i).Fallos = Intentos(i).Fallos + 1
    Intentos(i).Ultimo = Now
    Sumar = Intentos(i).Fallos
End Function

' Los fallos de una cuenta se guardan tambien en su .act, para que reiniciar el servidor
' no los perdone. Devuelve "" si no hay cuenta con ese nombre.
Private Function FichaCuenta(ByVal Cuenta As String) As String
    If Not NombreCuentaValido(Cuenta) Then Exit Function
    If FileExist(AccountsPath & Cuenta & ".act", vbNormal) Then FichaCuenta = AccountsPath & Cuenta & ".act"
End Function

Private Sub RecordarFallos(ByVal Cuenta As String)
    Dim Ficha As String, Cuando As String, Fallos As Integer, i As Integer
    If Buscar("cta:" & UCase$(Cuenta)) > 0 Then Exit Sub
    Ficha = FichaCuenta(Cuenta)
    If Ficha = "" Then Exit Sub
    Fallos = val(GetVar(Ficha, SECCION, "Fallos"))
    Cuando = GetVar(Ficha, SECCION, "Ultimo")
    If Fallos <= 0 Or Not IsDate(Cuando) Then Exit Sub
    i = Apuntar("cta:" & UCase$(Cuenta))
    Intentos(i).Fallos = Fallos
    Intentos(i).Ultimo = CDate(Cuando)
    If Intentos(i).Ultimo > Now Then Intentos(i).Ultimo = Now   ' se atraso el reloj
End Sub

Public Function IntentoBloqueado(ByVal Ip As String, ByVal Cuenta As String) As Boolean
    If Frenado("ip:" & Ip) Then IntentoBloqueado = True: Exit Function
    Call RecordarFallos(Cuenta)
    IntentoBloqueado = Frenado("cta:" & UCase$(Cuenta))
End Function

Public Sub IntentoFallido(ByVal Ip As String, ByVal Cuenta As String)
    Dim Ficha As String, Fallos As Integer
    Call Sumar("ip:" & Ip)
    Call RecordarFallos(Cuenta)
    Fallos = Sumar("cta:" & UCase$(Cuenta))
    Ficha = FichaCuenta(Cuenta)
    If Ficha = "" Then Exit Sub
    Call WriteVar(Ficha, SECCION, "Fallos", CStr(Fallos))
    Call WriteVar(Ficha, SECCION, "Ultimo", Format$(Now, "yyyy-mm-dd hh:nn:ss"))
End Sub

' Solo se perdona la cuenta: perdonar la IP dejaria probar otras entrando en una propia.
Public Sub IntentoAcertado(ByVal Cuenta As String)
    Dim i As Integer, Ficha As String
    i = Buscar("cta:" & UCase$(Cuenta))
    If i > 0 Then Intentos(i).Clave = ""
    Ficha = FichaCuenta(Cuenta)
    If Ficha = "" Then Exit Sub
    If val(GetVar(Ficha, SECCION, "Fallos")) > 0 Then Call WriteVar(Ficha, SECCION, "Fallos", "0")
End Sub
