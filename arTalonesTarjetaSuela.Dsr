VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arTalonesTArjetaSuela 
   Caption         =   "Talones de lotes para Suela"
   ClientHeight    =   11010
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   19420
   SectionData     =   "arTalonesTarjetaSuela.dsx":0000
End
Attribute VB_Name = "arTalonesTArjetaSuela"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

    


Private Sub Detail_BeforePrint()
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    If rs.State = 1 Then rs.Close
'    rs.Open "select distinct c.cliente " & _
'        "from lotes l " & _
'        "inner join encpedidos e on l.pedido = e.pedido " & _
'        "inner join clientes c on e.cliente = c.cvecliente " & _
'        "where l.lote = " & Val(txtLoteSuela), de.cn, adOpenKeyset, adLockReadOnly
'
'    If rs.RecordCount = 1 Then lblCliente = rs!cliente Else lblCliente = "VARIOS CLIENTES"
'    rs.Close
End Sub

Private Sub Detail_Format()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select c.produCto, m.cvematerial, m.Material, p.proveedor " & _
        "from consumosxpieza c " & _
        "inner join materiales m on c.material = m.cvematerial " & _
        "inner join proveedores p on m.proveedor = p.cveproveedor " & _
        "where m.suela = 1 and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
'    If rs.RecordCount > 0 Then
'        If rs.RecordCount > 1 Then MsgBox "El producto :  " & rs!producto & "   tiene asignado mas de un consumo de suela. ", vbExclamation, "¡¡  A T E N C I O N  !!"
'
'        lblSuela = rs!material
'        lblProvSuela = rs!Proveedor
'    Else
'        lblSuela = " "
'        lblProvSuela = ""
'    End If
    
    ' verifico si el lote contiene mas de un cliente
    If rs.State = 1 Then rs.Close
    rs.Open "select distinct c.cliente, c.desccorta " & _
        "from lotes l " & _
        "inner join encpedidos e on l.pedido = e.pedido " & _
        "inner join clientes c on e.cliente = c.cvecliente " & _
        "where l.lote = " & Val(txtLoteSuela), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount = 1 Then
        If frmImpTarjetasProd.optConNombre Then lblCliente = rs!cliente
        If frmImpTarjetasProd.optDescCorta Then lblCliente = rs!DESCCORTA
    Else
        txtCliente = ""
    End If
    rs.Close
        
    If Val(txtP12) = 0 Then txtP12 = "": lbl12.Visible = Fals Else lbl12.Visible = True
    If Val(txtP125) = 0 Then txtP125 = "": lbl125.Visible = False Else lbl125.Visible = True
    If Val(txtP13) = 0 Then txtP13 = "": lbl13.Visible = False Else lbl13.Visible = True
    If Val(txtP135) = 0 Then txtP135 = "": lbl135.Visible = False Else lbl135.Visible = True
    If Val(txtP14) = 0 Then txtP14 = "": lbl14.Visible = False Else lbl14.Visible = True
    If Val(txtP145) = 0 Then txtP145 = "": lbl145.Visible = False Else lbl145.Visible = True
    If Val(txtP15) = 0 Then txtP15 = "": lbl15.Visible = False Else lbl15.Visible = True
    If Val(txtP155) = 0 Then txtP155 = "": lbl155.Visible = False Else lbl155.Visible = True
    If Val(txtP16) = 0 Then txtP16 = "": lbl16.Visible = False Else lbl16.Visible = True
    If Val(txtP165) = 0 Then txtP165 = "": lbl165.Visible = False Else lbl165.Visible = True
    If Val(txtP17) = 0 Then txtP17 = "": lbl17.Visible = False Else lbl17.Visible = True
    If Val(txtP175) = 0 Then txtP175 = "": lbl175.Visible = False Else lbl175.Visible = True
    If Val(TXTP18) = 0 Then TXTP18 = "": lbl18.Visible = False Else lbl18.Visible = True
    If Val(txtP185) = 0 Then txtP185 = "": lbl185.Visible = False Else lbl185.Visible = True
    If Val(txtP19) = 0 Then txtP19 = "": lbl19.Visible = False Else lbl19.Visible = True
    If Val(txtP195) = 0 Then txtP195 = "": lbl195.Visible = False Else lbl195.Visible = True
    If Val(txtP20) = 0 Then txtP20 = "": lbl20.Visible = False Else lbl20.Visible = True
    If Val(txtP205) = 0 Then txtP205 = "": lbl205.Visible = False Else lbl205.Visible = True
    If Val(txtP21) = 0 Then txtP21 = "": lbl21.Visible = False Else lbl21.Visible = True
    If Val(txtP215) = 0 Then txtP215 = "": lbl215.Visible = False Else lbl215.Visible = True
    If Val(txtP22) = 0 Then txtP22 = "": lbl22.Visible = False Else lbl22.Visible = True
    If Val(txtP225) = 0 Then txtP225 = "": lbl225.Visible = False Else lbl225.Visible = True
    If Val(txtP23) = 0 Then txtP23 = "": lbl23.Visible = False Else lbl23.Visible = True
    If Val(txtP235) = 0 Then txtP235 = "": lbl235.Visible = False Else lbl235.Visible = True
    If Val(txtP24) = 0 Then txtP24 = "": lbl24.Visible = False Else lbl24.Visible = True
    If Val(txtP245) = 0 Then txtP245 = "": lbl245.Visible = False Else lbl245.Visible = True
    If Val(txtP25) = 0 Then txtP25 = "": lbl25.Visible = False Else lbl25.Visible = True
    If Val(txtP255) = 0 Then txtP255 = "": lbl255.Visible = False Else lbl255.Visible = True
    If Val(txtP26) = 0 Then txtP26 = "": lbl26.Visible = False Else lbl26.Visible = True
    If Val(txtP265) = 0 Then txtP265 = "": lbl265.Visible = False Else lbl265.Visible = True
    If Val(txtP27) = 0 Then txtP27 = "": lbl27.Visible = False Else lbl27.Visible = True
    If Val(txtP275) = 0 Then txtP275 = "": lbl275.Visible = False Else lbl275.Visible = True
    If Val(txtP28) = 0 Then txtP28 = "": lbl28.Visible = False Else lbl28.Visible = True
    If Val(txtP285) = 0 Then txtP285 = "": lbl285.Visible = False Else lbl285.Visible = True
    If Val(txtP29) = 0 Then txtP29 = "": lbl29.Visible = False Else lbl29.Visible = True
    If Val(txtP295) = 0 Then txtP295 = "": lbl295.Visible = False Else lbl295.Visible = True
    If Val(txtP30) = 0 Then txtP30 = "": lbl30.Visible = False Else lbl30.Visible = True
    If Val(txtP305) = 0 Then txtP305 = "": lbl305.Visible = False Else lbl305.Visible = True
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
        
End Sub

