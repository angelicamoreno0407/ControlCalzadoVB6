Attribute VB_Name = "FuncionesGlobales"
Option Explicit

Public Function HoraServidor()
    Dim varFecha As String
    ' OBTENGO LA FECHA DEL SERVIDOR
    
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select convert(char(8), getdate(), 108) as hora", de.cn, adOpenKeyset, adLockReadOnly
    'varFecha = Year(rsBuscar!fecha) & Format(Month(rsBuscar!fecha), "00") & Format(Day(rsBuscar!fecha), "00")
    HoraServidor = rsBuscar!hora
End Function

Public Function ValidaLicencia()
    'Dim rs As ADODB.Recordset
    'Set rs = New ADODB.Recordset
    Dim varFechaServ As Date
    
    'rs.Open "select getdate() as fecha ", De.cn, adOpenKeyset, adLockReadOnly
    'If rs!Fecha > "15/09/2018" Then
    varFechaServ = FechaNormalServidor
    
    If varFechaServ > "30/12/2040" Then
        de.cn.Execute "insert validafactura values (10, 'FAC', 'A', 1, '" & FechaServidor & "', 15000, 2400, 17400, 'A')"
        de.cn.Execute "update fecha set fecha = '" & FechaFormatoSQL(DateAdd("d", -30, FechaNormalServidor)) & "'"
        ValidaLicencia = "Vencida"
    Else
        ValidaLicencia = "Activa"
    End If
    'rs.Close
End Function

Public Function EnLetras(ByVal Numero As String, ByVal Moneda As String)
    Dim BandBilion As Boolean
    Dim b As Integer
    Dim paso As Integer
    Dim cifra As Integer
    Dim expresion As String
    Dim entero As String
    Dim deci As String
    Dim flag As String
    Dim Valor As String
    Dim gOpcionMil As Boolean
    
    gOpcionMil = True
    flag = "N"
    
   '** AQUI REVISAMOS SI EL MONTO TIENE PARTE DECIMAL.
    For paso = 1 To Len(Numero) 'Determina cuantos caracteres tiene la cadena
        If Mid(Numero, paso, 1) = "." Or Mid(Numero, paso, 1) = "," Then 'dependiendo de la región
            flag = "S"
        Else
            If flag = "N" Then
                entero = entero + Mid(Numero, paso, 1) 'Extae la parte entera del numero
            Else
                 deci = deci + Mid(Numero, paso, 1) 'Extrae la parte decimal del numero
            End If
        End If
    Next
        
   'DEFINIMOS VALOR EN LAS VARIABLES
   'CIFRA Y VALOR PARA USARLAS COMO
   'BANDERAS CONDICIONALES.
   
   cifra = Len(entero)
   
    Select Case cifra
    Case 1
        Valor = "unidad" 'Sin usar
    Case 2
        Valor = "decenas" 'Sin usar
    Case 3
        Valor = "centenas" 'Sin usar
    Case 4, 5, 6
        Valor = "miles" 'Usado
    Case 7, 8, 9
        Valor = "milion" 'Usado
    Case 10, 11, 12
        Valor = "miliardos" 'Usado
    Case 13, 14, 15
        Valor = "biliones" 'Usado
    End Select
    
'*** SI LA CIFRA TIENE VALOR DECIMAL LO ASIGNAMOS AQUI.
    If Len(deci) >= 1 Then
        If Len(deci) = 1 Then deci = deci & "0"
        deci = deci & "/100."  'Antes tenia & "0" "/100."
    Else
        deci = "00/100."
    End If
    
   
    flag = "N"
    If Numero >= -99999999999999# And Numero <= 99999999999999# Then 'si el numero esta dentro de 0 a 999.999.999
        For paso = Len(entero) To 1 Step -1
            b = Len(entero) - (paso - 1)
            Select Case paso
            Case 3, 6, 9, 12, 15
                Select Case Mid(entero, b, 1)
                    Case "1"
                        If Mid(entero, b + 1, 1) = "0" And Mid(entero, b + 2, 1) = "0" Then
                            expresion = expresion & "cien "
                        Else
                            expresion = expresion & "ciento "
                        End If
                    Case "2"
                        expresion = expresion & "doscientos "
                    Case "3"
                        expresion = expresion & "trescientos "
                    Case "4"
                        expresion = expresion & "cuatrocientos "
                    Case "5"
                        expresion = expresion & "quinientos "
                    Case "6"
                        expresion = expresion & "seiscientos "
                    Case "7"
                        expresion = expresion & "setecientos "
                    Case "8"
                        expresion = expresion & "ochocientos "
                    Case "9"
                        expresion = expresion & "novecientos "
                    
            End Select
                
            Case 2, 5, 8, 11, 14
                Select Case Mid(entero, b, 1)
                    Case "1"
                        If Mid(entero, b + 1, 1) = "0" Then
                            flag = "S"
                            expresion = expresion & "diez "
                        End If
                        If Mid(entero, b + 1, 1) = "1" Then
                            flag = "S"
                            expresion = expresion & "once "
                        End If
                        If Mid(entero, b + 1, 1) = "2" Then
                            flag = "S"
                            expresion = expresion & "doce "
                        End If
                        If Mid(entero, b + 1, 1) = "3" Then
                            flag = "S"
                            expresion = expresion & "trece "
                        End If
                        If Mid(entero, b + 1, 1) = "4" Then
                            flag = "S"
                            expresion = expresion & "catorce "
                        End If
                        If Mid(entero, b + 1, 1) = "5" Then
                            flag = "S"
                            expresion = expresion & "quince "
                        End If
                        If Mid(entero, b + 1, 1) > "5" Then
                            flag = "N"
                            expresion = expresion & "dieci"
                        End If
                    Case "2"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "veinte "
                            flag = "S"
                        Else
                            expresion = expresion & "veinti"
                            flag = "N"
                        End If
                    Case "3"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "treinta "
                            flag = "S"
                        Else
                            expresion = expresion & "treinta y "
                            flag = "N"
                        End If
                    Case "4"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "cuarenta "
                            flag = "S"
                        Else
                            expresion = expresion & "cuarenta y "
                            flag = "N"
                        End If
                    Case "5"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "cincuenta "
                            flag = "S"
                        Else
                            expresion = expresion & "cincuenta y "
                            flag = "N"
                        End If
                    Case "6"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "sesenta "
                            flag = "S"
                        Else
                            expresion = expresion & "sesenta y "
                            flag = "N"
                        End If
                    Case "7"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "setenta "
                            flag = "S"
                        Else
                            expresion = expresion & "setenta y "
                            flag = "N"
                        End If
                    Case "8"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "ochenta "
                            flag = "S"
                        Else
                            expresion = expresion & "ochenta y "
                            flag = "N"
                        End If
                    Case "9"
                        If Mid(entero, b + 1, 1) = "0" Then
                            expresion = expresion & "noventa "
                            flag = "S"
                        Else
                            expresion = expresion & "noventa y "
                            flag = "N"
                        End If
                    
                    Case "0"
                            'expresion = expresion
                            flag = "N"
                End Select
                
                
                Case 1, 4, 7, 10, 13
                    Select Case Mid(entero, b, 1)
                        Case "1"
                    
                        If flag = "N" Then
                            If paso = 1 Then
                                expresion = expresion & "uno "
                            Else
                                expresion = expresion & "un "
                            End If
                        End If
                        
                        Case "2"
                            If flag = "N" Then
                                expresion = expresion & "dos "
                            End If
                        
                        Case "3"
                            If flag = "N" Then
                                expresion = expresion & "tres "
                            End If
                        Case "4"
                            If flag = "N" Then
                                expresion = expresion & "cuatro "
                            End If
                        Case "5"
                            If flag = "N" Then
                                expresion = expresion & "cinco "
                            End If
                        Case "6"
                            If flag = "N" Then
                                expresion = expresion & "seis "
                            End If
                        Case "7"
                            If flag = "N" Then
                                expresion = expresion & "siete "
                            End If
                        Case "8"
                            If flag = "N" Then
                                expresion = expresion & "ocho "
                            End If
                        Case "9"
                            If flag = "N" Then
                                expresion = expresion & "nueve "
                            End If
                        End Select
                End Select
'*************************************************************************
'********* MILES PARA miles
                If paso = 4 And Valor = "miles" Then
                    If Mid(entero, 6, 1) <> "0" Or Mid(entero, 5, 1) <> "0" Or Mid(entero, 4, 1) <> "0" Or _
                        (Mid(entero, 6, 1) = "0" And Mid(entero, 5, 1) = "0" And Mid(entero, 4, 1) = "0" And _
                        Len(entero) <= 6) Then
                        expresion = expresion & "mil "
                    End If
                End If

'********** MILES PARA MILLONES
                If paso = 4 And Valor = "milion" Then
                 
                    If cifra = 7 And (Mid(entero, 2, 3)) >= 1 Then
                        expresion = expresion & "mil "
                    End If
                    
                
                    If cifra = 8 And (Mid(entero, 3, 3)) >= 1 Then
                        expresion = expresion & "mil "
                    End If
                
                    If cifra = 9 And (Mid(entero, 4, 3)) >= 1 Then
                        expresion = expresion & "mil "
                    End If
                 End If
             

'********** MILES PARA MILLARDOS
                If paso = 4 And Valor = "miliardos" Then
                 
                    If cifra = 10 And (Mid(entero, 5, 3)) >= 1 Then
                        expresion = expresion & "mil "
                    End If
                    
                               
                    If cifra = 11 And (Mid(entero, 6, 3)) >= 1 Then
                        expresion = expresion & "mil "
                    End If
                                    
                    If cifra = 12 And (Mid(entero, 7, 3)) >= 1 Then
                        expresion = expresion & "mil "
                        End If
                End If
                       
'********** MILES PARA BILLONES
                If paso = 4 And Valor = "biliones" Then
                 
                    If cifra = 13 And (Mid(entero, 8, 3)) >= 1 Then
                        expresion = expresion & "mil "
                    End If
                               
                    If cifra = 14 And (Mid(entero, 9, 3)) >= 1 Then
                        expresion = expresion & "mil "
                     End If
                
                    If cifra = 15 And (Mid(entero, 10, 3)) >= 1 Then
                        expresion = expresion & "mil "
                   End If
                End If
                       
'**********"INICIAMOS CONDICIONES PARA USAR PALABRA MILES DE MILLONES"*****************
Select Case gOpcionMil
Case True 'Desea usar la palabra miles de millones
'Z********[SOLO PARA MILLARDOS] CUANDO MILLONES ES IGUAL A CERO
            If paso = 7 And Valor = "miliardos" And cifra = 10 _
            And Val(Mid(entero, 2, 3)) = 0 Then
                expresion = expresion & "millones "
            End If
            If paso = 7 And Valor = "miliardos" And cifra = 11 _
            And Val(Mid(entero, 3, 3)) = 0 Then
                expresion = expresion & "millones "
            End If
            If paso = 7 And Valor = "miliardos" And cifra = 12 _
            And Val(Mid(entero, 4, 3)) = 0 Then
                expresion = expresion & "millones "
            End If
'Z*****PONER MILLARDOS DE BILLONES ******
             If paso = 10 And Valor = "biliones" And cifra = 13 _
             And Val(Mid(entero, 2, 3)) > 0 Then
                expresion = expresion & "mil "
                BandBilion = True
            End If
            If paso = 10 And Valor = "biliones" And cifra = 14 _
            And Val(Mid(entero, 3, 3)) > 0 Then
                 expresion = expresion & "mil "
                  BandBilion = True
             End If
            If paso = 10 And Valor = "biliones" And cifra = 15 _
            And Val(Mid(entero, 4, 3)) > 0 Then
                expresion = expresion & "mil "
                 BandBilion = True
            End If
'Z******** SOLO PARA BILLONES CUANDO MILLARDOS ES MAS DE CERO
             If paso = 7 And Valor = "biliones" And cifra = 13 _
             And Val(Mid(entero, 5, 3)) = 0 And BandBilion Then
                expresion = expresion & "millones "
                BandBilion = False
             End If
 
            If paso = 7 And Valor = "biliones" And cifra = 14 _
            And Val(Mid(entero, 6, 3)) = 0 And BandBilion Then
               expresion = expresion & "millones "
               BandBilion = False
            End If
                
            If paso = 7 And Valor = "biliones" And cifra = 15 _
            And Val(Mid(entero, 7, 3)) = 0 And BandBilion Then
               expresion = expresion & "millones "
               BandBilion = False
            End If
            
'Z********** SOLO PARA MILLARDOS PRONUNCIADOS EN MILES DE MILLONES.
            If paso = 10 And Valor = "miliardos" Then
               expresion = expresion & "mil "
            End If
'**********"TERMINAMOS CONDICIONES PARA USAR PALABRA MILES DE MILLONES"**********


'**********"INICIAMOS CONDICIONES PARA USAR PALABRA MILLARDO(S)"**********
Case Else ' Desea usar  la palabra millardos

If paso = 10 And Valor = "biliones" And cifra = 13 And CInt(Mid(entero, 2, 3) & 0) > 0 Then
                If Mid(entero, 2, 3) = 1 Then
                    expresion = expresion & "millardo "
                Else
                    expresion = expresion & "millardos "
                End If
            End If
  If CInt(paso) = 10 And Valor = "biliones" And cifra = 14 And CInt(Mid(entero, 3, 3) & 0) > 0 Then
                If Mid(entero, 3, 3) = 1 Then
                    expresion = expresion & "millardo "
                Else
                    expresion = expresion & "millardos "
                End If
            End If
  If paso = 10 And Valor = "biliones" And cifra = 15 And CInt(Mid(entero, 4, 3) & 0) > 0 Then
                If Mid(entero, 4, 3) = 1 Then
                    expresion = expresion & "millardo "
                Else
                    expresion = expresion & "millardos "
                End If
            End If

'********** MILLARDOS
            
            If paso = 10 And Valor = "miliardos" Then
                If Len(entero) = 10 And Mid(entero, 1, 1) = "1" Then
                    expresion = expresion & "millardo "
                Else
                    expresion = expresion & "millardos "
                End If
            End If
'**********"TERMINAMOS CONDICIONES PARA USAR PALABRA MILLARDO(S)"**********
'**************************************************************************
End Select
            
'*******[SOLO PARA MILLARDOS] CUANDO MILLONES ES MAS DE CERO
           
            If paso = 7 And Valor = "miliardos" And cifra = 10 And CInt(Mid(entero, 2, 3) & 0) > 0 Then
                If Val(Mid(entero, 2, 3)) = 1 Then
                    expresion = expresion & "millón "
                Else
                    expresion = expresion & "millones "
                End If
            End If
 
            If paso = 7 And Valor = "miliardos" And cifra = 11 And CInt(Mid(entero, 3, 3) & 0) > 0 Then
                If Val(Mid(entero, 3, 3)) = 1 Then
                    expresion = expresion & "millón "
                Else
                    expresion = expresion & "millones "
                End If
            End If
                
            If paso = 7 And Valor = "miliardos" And cifra = 12 And CInt(Mid(entero, 4, 3) & 0) > 0 Then
                If Mid(entero, 4, 3) = 1 Then
                    expresion = expresion & "millón "
                Else
                    expresion = expresion & "millones "
                End If
            End If
                        
'*************************************************

   
'******** SOLO BILLONES

           If paso = 7 And Valor = "biliones" And cifra = 13 And CInt(Mid(entero, 5, 3) & 0) > 0 Then
                If Val(Mid(entero, 5, 3)) = 1 Then
                    expresion = expresion & "millón "
                Else
                    expresion = expresion & "millones "
                End If
            End If
 
            If paso = 7 And Valor = "biliones" And cifra = 14 And CInt(Mid(entero, 6, 3) & 0) > 0 Then
               If Val(Mid(entero, 6, 3)) = 1 Then
                    expresion = expresion & "millón "
                Else
                    expresion = expresion & "millones "
                End If
             End If
                
            If paso = 7 And Valor = "biliones" And cifra = 15 And CInt(Mid(entero, 7, 3) & 0) > 0 Then
               If Mid(entero, 7, 3) = 1 Then
                    expresion = expresion & "millón "
                Else
                    expresion = expresion & "millones "
                End If
           End If
'****************************************************
'********** SOLO PARA MILLONES
            If paso = 7 And Valor = "milion" Then
                If Len(entero) = 7 And Mid(entero, 1, 1) = "1" Then
                    expresion = expresion & "millón "
                Else
                    expresion = expresion & "millones "
                End If
           End If
'******** SOLO PARA BILLONES
            If paso = 13 Then
                If Len(entero) = 13 And Mid(entero, 1, 1) = "1" Then
                    expresion = expresion & "billón "
                Else
                    expresion = expresion & "billones "
                End If
            End If
     Next
     
'*** EVALUAR QUE ESCRIBIR
        If deci <> "" Then 'SI EL VALOR RESULTANTE ES NEGATIVO CON DECIMAL
            If Mid(entero, 1, 1) = "-" Or Mid(entero, 1, 1) = "(" Then
                EnLetras = "Menos " & expresion
            Else
                EnLetras = expresion
            End If
            If UCase(Moneda) <> "DOLARES" Then
               EnLetras = EnLetras & " " & Moneda & " " & " " & deci      'ANTES & "/100"
            Else
               EnLetras = EnLetras & " DOLARES " & " " & deci   'ANTES & "/100"
            End If
        Else 'SI EL VALOR RESULTANTE ES NEGATIVO SIN DECIMAL
            If Mid(entero, 1, 1) = "-" Or Mid(entero, 1, 1) = "(" Then
                EnLetras = "Menos " & expresion
            Else
                EnLetras = expresion 'si no tiene decimal
            End If
        End If
            If Numero = 0 Then EnLetras = "Monto es igual a cero." 'NO DEBERÍA LLEAGR AQUI
    Else 'si el numero a convertir está fuera del rango superior o inferior
        EnLetras = "Error en el dato introducido"
    End If
End Function


Public Function FechaServidor()
    Dim varFecha As String
    ' OBTENGO LA FECHA DEL SERVIDOR
    
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select getdate() as fecha", de.cn, adOpenKeyset, adLockReadOnly
    varFecha = Year(rsBuscar!Fecha) & Format(Month(rsBuscar!Fecha), "00") & Format(Day(rsBuscar!Fecha), "00")
    FechaServidor = varFecha
End Function

Public Function FechaFormatoSQL(varFecha As String)
    FechaFormatoSQL = Year(varFecha) & Format(Month(varFecha), "00") & Format(Day(varFecha), "00")
End Function

Public Function FechaYHoraFormatoSQL(varFecha As String, varHora As String)
    ' para cuando se desea insertar fecha y hora capturadas por el usuario en los formularios, sin importar la configuración de la fecha y hora de los equipos
    FechaYHoraFormatoSQL = Year(varFecha) & Format(Month(varFecha), "00") & Format(Day(varFecha), "00") & " " & Format(Hour(varHora), "00") & ":" & Format(Minute(varHora), "00") & ":" & Format(Second(varHora), "00") & ":000"
End Function

Public Function FechaNormalServidor()
    ' OBTENGO LA HORA DEL SERVIDOR
    Dim varFechaHora As String
    Dim varFecha As String
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select getdate() as fecha", de.cn, adOpenKeyset, adLockReadOnly
    FechaNormalServidor = Left(rsBuscar!Fecha, 10)
End Function

Public Function FechaYHoraNormalServidor()
    ' OBTENGO LA HORA DEL SERVIDOR
    Dim varFechaHora As String
    Dim varFecha As String
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select getdate() as fecha, CONVERT ( VARCHAR ( 8 ), GETDATE (), 108 )   AS Hora ", de.cn, adOpenKeyset, adLockReadOnly
    FechaYHoraNormalServidor = rsBuscar!Fecha
End Function

Public Function MesServidor()
    ' OBTENGO EL MES DEL SERVIDOR
    
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select datepart(month,getdate()) as mes", de.cn, adOpenKeyset, adLockReadOnly
    MesServidor = rsBuscar!Mes
End Function

Public Function FechaYHoraServidor()
    ' OBTENGO LA HORA DEL SERVIDOR
    Dim varFechaHora As String
    Dim varFecha As String
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select getdate() as fecha, CONVERT ( VARCHAR ( 8 ), GETDATE (), 108 )   AS Hora ", de.cn, adOpenKeyset, adLockReadOnly
    varFecha = Year(rsBuscar!Fecha) & Format(Month(rsBuscar!Fecha), "00") & Format(Day(rsBuscar!Fecha), "00")
    varFechaHora = varFecha & " " & (rsBuscar!hora)
    FechaYHoraServidor = varFechaHora
    
End Function


Public Function AñoServidor()
    Dim varAño As String
    ' OBTENGO LA FECHA DEL SERVIDOR
    
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select year(getdate()) as año", de.cn, adOpenKeyset, adLockReadOnly
    varAño = rsBuscar!año
    AñoServidor = varAño
End Function

Public Function SemanaServidor()
    'Dim varAño As String
    ' OBTENGO LA FECHA DEL SERVIDOR
    
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "select datepart(week, getdate()) as semana", de.cn, adOpenKeyset, adLockReadOnly
    'varAño = rsBuscar!semana
    SemanaServidor = rsBuscar!semana
End Function

Public Sub ValidaDoblePunto(varCadena As String, ByRef KeyAscii As Integer)
    ' valido que no se repita el punto decimal si ya se ha escrito
    Dim varBuscaPunto, i As Integer
    If KeyAscii = 46 Then
        varBuscaPunto = 0
        For i = 1 To Len(varCadena)
            varBuscaPunto = InStr(1, varCadena, ".")  ' la funsion instr busca un valor dado en la cadena indicada
            If varBuscaPunto > 0 Then KeyAscii = 0: Exit Sub
        Next
    End If
    
    ' como el valor de keyascii lo estoy pasando por referencia, ya no es necesario indicar que lo quiero regresar
    'ValidaDoblePunto = keyascii
End Sub

Public Sub ValidaSoloNumero(ByRef KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 And KeyAscii <> 46 And KeyAscii <> 13 And KeyAscii <> 45 Then
        MsgBox "Solo puede introducir datos numéricos", vbCritical, "Mensaje"
        KeyAscii = 0
        Exit Sub
    End If
End Sub

Public Sub ValidaSoloEntero(ByRef KeyAscii As Integer)
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 And KeyAscii <> 13 Then
        MsgBox "Solo puede introducir datos numéricos enteros", vbCritical, "Mensaje"
        KeyAscii = 0
        Exit Sub
    End If
End Sub

Public Sub SeleccionaTexto(ctl As TextBox)
    With ctl
        .SelStart = 0
        .SelLength = Len(.Text)
    End With
End Sub

Public Sub CerrarSesiones()

Dim bd
Dim rsSesiones As adodb.Recordset
Set rsSesiones = New adodb.Recordset
rsSesiones.Open "SELECT DB_NAME() AS bd;  ", de.cn, adOpenKeyset, adLockPessimistic
bd = rsSesiones!bd
rsSesiones.Close
rsSesiones.Open "Select @@SPID as s", de.cn, adOpenKeyset, adLockPessimistic
Dim Sesion
Sesion = rsSesiones!s

rsSesiones.Close
rsSesiones.Open "SELECT   * From sys.dm_exec_sessions WHERE    DB_NAME(database_id) = '" & bd & "' and (program_name='ControlCalzado' or program_name='Visual Basic' or program_name='Avances' ) and session_id<> " & Sesion & "", de.cn, adOpenKeyset, adLockPessimistic
Dim x
For x = 1 To rsSesiones.RecordCount
    de.cn.Execute "kill " & rsSesiones!session_id & ""
    rsSesiones.MoveNext
Next x
rsSesiones.Close


Dim cnLicencia As adodb.Connection
    Set cnLicencia = New adodb.Connection
    cnLicencia.ConnectionString = CnNube '"Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=DESKTOP-4FC7PVV"
    'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=mssql-124753-0.cloudclusters.net,17954;Database=Licencias;UID=Infoserv;PWD=Sa180570*;"
    
    cnLicencia.Open
  
cnLicencia.Execute "update estatuslicencias set conexionesactivas=0 where cvesistema=1 and cveempresa=" & varEmpresaNube & ""
de.cn.Execute "UPDATE SESIONESABIERTAS SET SALIDA='" & FechaYHoraServidor & "', CIERRE='FORZADO' WHERE SALIDA IS NULL"
cnLicencia.Close
de.cn.Close


MsgBox "Sesiones cerradas satisfactoriamente, Abra nuevamente el sistema", vbInformation, "Configuraciones"
End


End Sub
