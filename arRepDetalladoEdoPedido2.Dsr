VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepDetalladoEdoPedido 
   Caption         =   "Reporte detallado de estado de pedidos"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arRepDetalladoEdoPedido2.dsx":0000
End
Attribute VB_Name = "arRepDetalladoEdoPedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Detail_BeforePrint()
       Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsPares As ADODB.Recordset
    Set rsPares = New ADODB.Recordset
    If Val(Field83) = 0 Then
        Field13.Text = "Sin Programar"
     ElseIf Val(Field83) <> 0 And Field88.DataValue = 0 Then
        Field13.Text = "Programación"
    ElseIf Field18 <> 0 Then
        Field13.Text = "Vendido"
    ElseIf Field88 <> 0 Then
        rs.Open "select ap.lote, pp.Proceso, ap.FechaAvance from AvancesProd ap inner join ProcesosProd pp on ap.cveProceso = pp.cveProceso where ap.Lote = " & Field83.DataValue & " and ap.cveProceso = " & Field88.DataValue & "", de.cn, adOpenStatic, adLockReadOnly
        Field13.Text = rs!proceso
        'Field14.Text = rs!fechaavance
        rs.Close
    End If
'    If Field19.DataValue <> 0 And Field20.DataValue = 0 Then
'        Field9.DataValue = Field19.DataValue
'    ElseIf Field19.DataValue = 0 And Field20.DataValue <> 0 Then
'        Field9.DataValue = Field20.DataValue
'    End If
    If fldInvLot <> 0 Then
        Field13.Text = "Almacen PT"
    End If
    If Trim(Field22.Text) <> "01/01/2001" Then Field13.Text = "Cancelado"
'********************************************************************************************************
'    Dim espacios As Integer
'    Dim arrPuntos(1 To 14) As Double
'    Dim i As Integer
'    espacios = ((Val(PuntoF.DataValue) - Val(puntoI.DataValue)) * 2) + 1
'    For i = 1 To 14
'        arrPuntos(i) = 0
'    Next i
'    arrPuntos(1) = Val(puntoI.DataValue)
'    For i = 1 To espacios
'        If arrPuntos(i) <> Val(puntoI.DataValue) Then
'            arrPuntos(i) = arrPuntos(i - 1) + 0.5
'        End If
'    Next i
'    p1.DataValue = arrPuntos(1)
'    p2.DataValue = arrPuntos(2)
'    p3.DataValue = arrPuntos(3)
'    p4.DataValue = arrPuntos(4)
'    p5.DataValue = arrPuntos(5)
'    p6.DataValue = arrPuntos(6)
'    p7.DataValue = arrPuntos(7)
'    p8.DataValue = arrPuntos(8)
'    p9.DataValue = arrPuntos(9)
'    p10.DataValue = arrPuntos(10)
'    p11.DataValue = arrPuntos(11)
'    p12.DataValue = arrPuntos(12)
'    p13.DataValue = arrPuntos(13)
'    p14.DataValue = arrPuntos(14)
'
'
'   '***********************************************************************************
'    rsPares.Open "Select l.*, '0' as P0, c.PuntoI, c.PuntoF from lotes l inner join detpedidos dp on l.Pedido = dp.Pedido inner join Productos p on dp.Producto = p.cveProducto inner join Corridas c on p.Corrida = c.cveCorrida where lote = " & Field83.DataValue, de.cn, adOpenStatic, adLockReadOnly
'    a1 = rsPares.Fields("p" & arrPuntos(1))
'    a2 = rsPares.Fields("p" & (arrPuntos(2) * 10))
'    a3 = rsPares.Fields("p" & arrPuntos(3))
'    a4 = rsPares.Fields("p" & (arrPuntos(4) * 10))
'    a5 = rsPares.Fields("p" & arrPuntos(5))
'    a6 = rsPares.Fields("p" & (arrPuntos(6) * 10))
'    a7 = rsPares.Fields("p" & arrPuntos(7))
'    a8 = rsPares.Fields("p" & (arrPuntos(8) * 10))
'    a9 = rsPares.Fields("p" & arrPuntos(9))
'    a10 = rsPares.Fields("p" & (arrPuntos(10) * 10))
'    a11 = rsPares.Fields("p" & arrPuntos(11))
'    a12 = rsPares.Fields("p" & (arrPuntos(12) * 10))
'    a13 = rsPares.Fields("p" & arrPuntos(13))
'    a14 = rsPares.Fields("p" & (arrPuntos(14) * 10))
'
'    If p1.DataValue = 0 Then p1.Text = ""
'    If p2.DataValue = 0 Then p2.Text = ""
'    If p3.DataValue = 0 Then p3.Text = ""
'    If p4.DataValue = 0 Then p4.Text = ""
'    If p5.DataValue = 0 Then p5.Text = ""
'    If p6.DataValue = 0 Then p6.Text = ""
'    If p7.DataValue = 0 Then p7.Text = ""
'    If p8.DataValue = 0 Then p8.Text = ""
'    If p9.DataValue = 0 Then p9.Text = ""
'    If p10.DataValue = 0 Then p10.Text = ""
'    If p11.DataValue = 0 Then p11.Text = ""
'    If p12.DataValue = 0 Then p12.Text = ""
'    If p13.DataValue = 0 Then p13.Text = ""
'    If p14.DataValue = 0 Then p14.Text = ""
'
'    If a1 = "0" Then a1.Text = ""
'    If a2 = "0" Then a2.Text = ""
'    If a3 = "0" Then a3.Text = ""
'    If a4 = "0" Then a4.Text = ""
'    If a5 = "0" Then a5.Text = ""
'    If a6 = "0" Then a6.Text = ""
'    If a7 = "0" Then a7.Text = ""
'    If a8 = "0" Then a8.Text = ""
'    If a9 = "0" Then a9.Text = ""
'    If a10 = "0" Then a10.Text = ""
'    If a11 = "0" Then a11.Text = ""
'    If a12 = "0" Then a12.Text = ""
'    If a13 = "0" Then a13.Text = ""
'    If a14 = "0" Then a14.Text = ""
'
'    rsPares.Close
End Sub

Private Sub GroupHeader1_Format()
    If Trim(Field22.Text) = "01/01/2001" Then Field5.Text = "--":
End Sub

Private Sub GroupHeader2_BeforePrint()
   
End Sub

Private Sub ReportFooter_Format()
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'    rs.Open "Select * from (SELECT pp.Proceso, Detalle.Departamento, Sum(totprsprogramados) AS pares FROM   (SELECT ap.lote, Max(cveproceso) AS Departamento, l.totprsprogramados FROM   (Select * from AvancesProd where cveProceso <> 7) ap INNER JOIN lotes l ON ap.lote = l.lote  WHERE  ap.lote NOT IN (SELECT lote FROM   inventarioptporlotes)  GROUP  BY ap.lote, l.totprsprogramados) AS Detalle inner join ProcesosProd pp on Detalle.Departamento = pp.cveProceso GROUP  BY pp.Proceso,  Detalle.Departamento) as tabla1 Union (Select Proceso, Departamento, SUM(Pares) from (Select 'Programación' as Proceso, 100 as Departamento, TotPrsProgramados as Pares from Lotes where lote not in (Select lote from AvancesProd)) as avance Group by Proceso, Departamento ) ORDER  BY departamento ", de.cn, adOpenStatic, adLockReadOnly
'
'    Label22.Caption = "PARES EN PROCESO" & Chr(13) & Chr(13)
'    Label23.Caption = Chr(13) & Chr(13)
'    rs.MoveFirst
'
End Sub
