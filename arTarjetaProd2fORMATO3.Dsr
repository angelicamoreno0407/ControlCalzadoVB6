VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arTarjetaProd2Formato3 
   Caption         =   "Tarjeta de producción"
   ClientHeight    =   12105
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   21352
   SectionData     =   "arTarjetaProd2fORMATO3.dsx":0000
End
Attribute VB_Name = "arTarjetaProd2Formato3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rs As ADODB.Recordset
        
Private Sub ActiveReport_ReportStart()
    'Me.WatermarkAlignment = ddPATopRight
'    Me.WatermarkAlignment = ddPACenter
'    Me.WatermarkPrintOnPages = "1, 2"
'    Me.WatermarkSizeMode = ddSMClip
'    Me.Watermark = LoadPicture("C:\Compartir\102-1.jpg")

    Set rs = New ADODB.Recordset
End Sub



Private Sub GroupFooter1_Format()
Set SubReportNumeracion = New arTarjMaterialconNumeracion


SubReportNumeracion.object.Dc.ConnectionString = de.cn.ConnectionString
SubReportNumeracion.object.Dc.Source = "select distinct l.lote, l.año, l.semana, l.programa, dp.producto, c.tipocons, c.Departamento, c.cvePieza, c.Pieza, c.cveMaterial, c.Material, c.cveUnidad, c.Unidad,c.cveunidad2," & _
"c.unidad2, c.Consumo, c.EquivalenciaUCosteo, c.EquivalenciaUCpa, ((c.consumo * c.EquivalenciaUCpa) / c.EquivalenciaUCosteo) as Consumo2,c.NumTarjeta,c.Orden,vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion,  isnull(dl.p10, 0) as p10, isnull(dl.p105, 0) as p105, isnull(dl.p11, 0) as p11, isnull(dl.p115, 0) as p115,isnull(dl.p12, 0) as p12, isnull(dl.p125, 0) as p125, isnull(dl.p13, 0) as p13, isnull(dl.p135, 0) as p135,isnull(dl.p14, 0) as p14, isnull(dl.p145, 0) as p145, isnull(dl.p15, 0) as p15, isnull(dl.p155, 0) as p155, " & _
"isnull(dl.p16, 0) as p16, isnull(dl.p165, 0) as p165, isnull(dl.p17, 0) as p17, isnull(dl.p175, 0) as p175,isnull(dl.p18, 0) as p18, isnull(dl.p185, 0) as p185, isnull(dl.p19, 0) as p19,isnull(dl.p195, 0) as p195,isnull(dl.p20, 0) as p20, isnull(dl.p205, 0) as p205, isnull(dl.p21, 0) as p21, isnull(dl.p215, 0) as p215,isnull(dl.p22, 0) as p22, isnull(dl.p225, 0) as p225, isnull(dl.p23, 0) as p23, isnull(dl.p235, 0) as p235,isnull(dl.p24, 0) as p24, isnull(dl.p245, 0) as p245, isnull(dl.p25, 0) as p25, isnull(dl.p255, 0) as p255, " & _
"isnull(dl.p26, 0) as p26, isnull(dl.p265, 0) as p265, isnull(dl.p27, 0) as p27, isnull(dl.p275, 0) as p275,isnull(dl.p28, 0) as p28, isnull(dl.p285, 0) as p285, isnull(dl.p29, 0) as p29, isnull(dl.p295, 0) as p295,isnull(dl.p30, 0) as p30, isnull(dl.p305, 0) as p305, isnull(dl.p31, 0) as p31, isnull(dl.p315, 0) as p315,isnull(dl.totprslote, 0) as totprslote,c.Consumo*(isnull(dl.totprslote, 0)) as TotalConsumo1,((c.consumo * c.EquivalenciaUCpa) / c.EquivalenciaUCosteo)*(isnull(dl.totprslote, 0)) as TotalConsumo2 " & _
"from lotes l Inner Join ( select lote, sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12) as p12, sum(p125) as p125, sum(p13) as p13, sum(p135) as p135, sum(p14) as p14, sum(p145) as p145, sum(p15) as p15, sum(p155) as p155, sum(p16) as p16, sum(p165) as p165, sum(p17) as p17, sum(p175) as p175 , sum(p18) as p18, sum(p185) as p185, sum(p19) as p19, sum(p195) as p195, sum(p20) as p20, sum(p205) as p205, sum(p21) as p21, sum(p215) as p215, sum(p22) as p22, sum(p225) as p225, sum(p23) as p23, sum(p235) as p235, sum(p24) as p24, sum(p245) as p245, sum(p25) as p25, sum(p255) as p255, sum(p26) as p26,sum(p265) as p265, sum(p27) as p27, sum(p275) as p275, sum(p28) as p28, sum(p285) as p285, sum(p29) as p29, sum(p295) as p295, sum(p30) as p30, sum(p305) as p305, sum(P31) as p31, sum(P315) as p315, sum(totprsprogramados) as totprslote " & _
"From lotes group by  lote ) dl on l.Lote = dl.Lote inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
"inner join vwProductos vwP on dp.Producto = vwP.cveProducto left join ( select cxp.producto, 'CONSUMO' AS TipoCons, dpto.departamento, pc.cvepieza, pc.pieza, m.cvematerial, m.material, ump.cveunidad,ump.unidad,ump2.cveunidad as cveunidad2, ump2.unidad as unidad2, cxp.consumo, m.equivalenciaucosteo, m.equivalenciaucpa ,m.NumTarjeta,dpto.Orden from (select * from consumosxpieza where imprimir = 1) cxp inner join piezasconsumos pc on cxp.pieza = pc.cvepieza " & _
"inner join materiales m on cxp.material = m.cvematerial " & _
"inner join UnidadesMP ump on m.UnidadCosteo = ump.cveUnidad " & _
"inner join UnidadesMP ump2 on m.Unidadcpa = ump2.cveUnidad " & _
"inner join DeptosProd dpto on cxp.departamento = dpto.cvedepartamento ) c on dp.Producto = c.Producto where l.lote in(" & txtLote.Text & ") and c.NumTarjeta=1 " & _
"group by l.lote, l.año, l.semana, l.programa, dp.producto, c.tipocons, c.Departamento, c.cvePieza, c.Pieza, c.cveMaterial, c.Material, c.cveUnidad, c.Unidad, " & _
"c.consumo , c.cveunidad2, c.unidad2, c.EquivalenciaUCosteo, c.EquivalenciaUCpa, c.NumTarjeta, c.orden,vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion, " & _
"isnull(dl.p10, 0), isnull(dl.p105, 0), isnull(dl.p11, 0), isnull(dl.p115, 0), isnull(dl.p12, 0), isnull(dl.p125, 0), isnull(dl.p13, 0), " & _
"isnull(dl.p135, 0), isnull(dl.p14, 0), isnull(dl.p145, 0), isnull(dl.p15, 0), isnull(dl.p155, 0), isnull(dl.p16, 0), isnull(dl.p165, 0), " & _
"isnull(dl.p17, 0), isnull(dl.p175, 0), isnull(dl.p18, 0), isnull(dl.p185, 0), isnull(dl.p19, 0), isnull(dl.p195, 0), isnull(dl.p20, 0), " & _
"isnull(dl.p205, 0), isnull(dl.p21, 0), isnull(dl.p215, 0), isnull(dl.p22, 0), isnull(dl.p225, 0), isnull(dl.p23, 0), isnull(dl.p235, 0), " & _
"isnull(dl.p24, 0), isnull(dl.p245, 0), isnull(dl.p25, 0), isnull(dl.p255, 0), isnull(dl.p26, 0), isnull(dl.p265, 0), isnull(dl.p27, 0), " & _
"isnull(dl.p275, 0), isnull(dl.p28, 0), isnull(dl.p285, 0), isnull(dl.p29, 0), isnull(dl.p295, 0), isnull(dl.p30, 0), isnull(dl.p305, 0), " & _
"isnull(dl.p31, 0), isnull(dl.p315, 0), isnull(dl.totprslote, 0) order by l.Lote, tipocons, c.Orden, pieza,  material"


End Sub

Private Sub GroupHeader1_BeforePrint()
On Error Resume Next
    
    'If adoDatos.Recordset.EOF Then Exit Sub
    ' 2020/07/17  Isra
    ' el siguiente código quitar para empresas difetentes a apoort, solo es pq mayela se equivocó en una combinacion de yucribe
    '  estilo 96, combinación = 1 y cliente = yucribe. ---------------------------------------------------------------------------------
    'If adoDatos.Recordset!cliente = "Yucribe" And adoDatos.Recordset!Estilo = "MY-126" And adoDatos.Recordset!Combinacion = "Piel Blanco Marino" Then lblDatoBorrarApoort.Visible = True Else lblDatoBorrarApoort.Visible = False
    '   ----------------------------------------------------------------------------------------------------------------------
    Dim rsProd As ADODB.Recordset
    Set rsProd = New ADODB.Recordset
    If IsNull(varImgBct) Or varImgBct <> "B" Then
        rsProd.Open "Select rutafoto from productos where cveProducto = " & txtProducto, de.cn, adOpenStatic, adLockReadOnly
    Else
        rsProd.Open "Select rutaboceto as rutafoto from productos where cveProducto = " & txtProducto, de.cn, adOpenStatic, adLockReadOnly
    End If
    imgFoto.Picture = Nothing
    imgFoto.Picture = LoadPicture(rsProd!rutafoto)
    
    'dato de suela
    'Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select c.produCto, m.cvematerial, m.Material, p.proveedor " & _
        "from consumosxpieza c " & _
        "inner join materiales m on c.material = m.cvematerial " & _
        "inner join proveedores p on m.proveedor = p.cveproveedor " & _
        "where m.suela = 1 and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If rs.RecordCount > 1 Then MsgBox "El producto :  " & rs!producto & "   tiene asignado mas de un consumo de suela. ", vbExclamation, "¡¡  A T E N C I O N  !!"
        
        txtCveSuela.Text = rs!cvematerial
        txtsuela.Text = rs!Material
    Else
        txtCveSuela.Text = "0"
        txtsuela.Text = "No asignada"
    End If
    
    
    
    
    
    
    
    If Val(txtP12) = 0 Then txtP12 = "": lblP12 = "" Else lblP12 = "12"
    If Val(txtP125) = 0 Then txtP125 = "": lblP125 = "" Else lblP125 = "12½"
    If Val(txtP13) = 0 Then txtP13 = "": lblP13 = "" Else lblP13 = "13"
    If Val(txtP135) = 0 Then txtP135 = "": lblP135 = "" Else lblP135 = "13½"
    If Val(txtP14) = 0 Then txtP14 = "": lblP14 = "" Else lblP14 = "14"
    If Val(txtP145) = 0 Then txtP145 = "": lblP145 = "" Else lblP145 = "14½"
    If Val(txtP15) = 0 Then txtP15 = "": lblP15 = "" Else lblP15 = "15"
    If Val(txtP155) = 0 Then txtP155 = "": lblP155 = "" Else lblP155 = "15½"
    If Val(txtP16) = 0 Then txtP16 = "": lblP16 = "" Else lblP16 = "16"
    If Val(txtP165) = 0 Then txtP165 = "": lblP165 = "" Else lblP165 = "16½"
    If Val(txtP17) = 0 Then txtP17 = "": lblP17 = "" Else lblP17 = "17"
    If Val(txtP175) = 0 Then txtP175 = "": lblP175 = "" Else lblP175 = "17½"
    If Val(txtP18) = 0 Then txtP18 = "": lblP18 = "" Else lblP18 = "18"
    If Val(txtP185) = 0 Then txtP185 = "": lblP185 = "" Else lblP185 = "18½"
    If Val(txtP19) = 0 Then txtP19 = "": lblP19 = "" Else lblP19 = "19"
    If Val(txtP195) = 0 Then txtP195 = "": lblP195 = "" Else lblP195 = "19½"
    If Val(txtP20) = 0 Then txtP20 = "": lblP20 = "" Else lblP20 = "20"
    If Val(txtP205) = 0 Then txtP205 = "": lblP205 = "" Else lblP205 = "20½"
    If Val(txtP21) = 0 Then txtP21 = "": lblP21 = "" Else lblP21 = "21"
    If Val(txtP215) = 0 Then txtP215 = "": lblP215 = "" Else lblP215 = "21½"
    If Val(txtP22) = 0 Then txtP22 = "": lblP22 = "" Else lblP22 = "22"
    If Val(txtP225) = 0 Then txtP225 = "": lblP225 = "" Else lblP225 = "22½"
    If Val(txtP23) = 0 Then txtP23 = "": lblP23 = "" Else lblP23 = "23"
    If Val(txtP235) = 0 Then txtP235 = "": lblP235 = "" Else lblP235 = "23½"
    If Val(txtP24) = 0 Then txtP24 = "": lblP24 = "" Else lblP24 = "24"
    If Val(txtP245) = 0 Then txtP245 = "": lblP245 = "" Else lblP245 = "24½"
    If Val(txtP25) = 0 Then txtP25 = "": lblP25 = "" Else lblP25 = "25"
    If Val(txtP255) = 0 Then txtP255 = "": lblP255 = "" Else lblP255 = "25½"
    If Val(txtP26) = 0 Then txtP26 = "": lblP26 = "" Else lblP26 = "26"
    If Val(txtP265) = 0 Then txtP265 = "": lblP265 = "" Else lblP265 = "26½"
    If Val(txtP27) = 0 Then txtP27 = "": lblP27 = "" Else lblP27 = "27"
    If Val(txtP275) = 0 Then txtP275 = "": lblP275 = "" Else lblP275 = "27½"
    If Val(txtP28) = 0 Then txtP28 = "": lblP28 = "" Else lblP28 = "28"
    If Val(txtP285) = 0 Then txtP285 = "": lblP285 = "" Else lblP285 = "28½"
    If Val(txtP29) = 0 Then txtP29 = "": lblP29 = "" Else lblP29 = "29"
    If Val(txtP295) = 0 Then txtP295 = "": lblP295 = "" Else lblP295 = "29½"
    If Val(txtP30) = 0 Then txtP30 = "": lblP30 = "" Else lblP30 = "30"
    If Val(txtP305) = 0 Then txtP305 = "": lblP305 = "" Else lblP305 = "30½"
    lblAgrupado.Visible = False
    lblAgrupado = ""
    If txtagrupado = "SI" Then
        lblAgrupado.Visible = True
      lblAgrupado = "AGRUPADO"
    End If
    
    ' para cuando el lote es agrupado
    'If Me.adoDatos.Recordset.EOF = False Then
    'If Me.adoDatos.Recordset!agrupado = "SI" Then
    
     '   lblAgrupado.Visible = True
     '   lblAgrupado = "AGRUPADO"
        
        'txtcveCliente = ""
        'txtCliente = ""
        'txtcveRazonSocial = ""
        'txtRazonSocial = ""
        'txtPedido = ""
        'txtReferenciaCte = ""
        
        ' verifico si el lote contiene mas de un cliente
'        If rs.State = 1 Then rs.Close
'        rs.Open "select distinct c.cvecliente, c.cliente, c.desccorta " & _
'            "from lotes l " & _
'            "inner join encpedidos e on l.pedido = e.pedido " & _
'            "inner join clientes c on e.cliente = c.cvecliente " & _
'            "where l.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
'        If rs.RecordCount = 1 Then
'            If frmImpTarjetasProd.optDescCorta Then
'                txtCliente = rs!DESCCORTA: txtcveCliente = rs!cvecliente
'            Else
'                txtCliente = rs!cliente: txtcveCliente = rs!cvecliente
'            End If
'        Else
'            txtCliente = "": txtcveCliente = ""
'        End If
'        rs.Close
'
'        If frmImpTarjetasProd.optDescCorta = False Then
'            ' verifico si el lote tiene mas de una razón social
'            rs.Open "select distinct r.cverazonsocial,  r.razonsocial " & _
'                "from lotes l " & _
'                "inner join encpedidos e on l.pedido = e.pedido " & _
'                "inner join razonessociales r on e.razonsocial = r.cverazonsocial " & _
'                "where l.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
'            If rs.RecordCount = 1 Then txtRazonSocial = rs!RazonSocial: txtcveRazonSocial = rs!CveRazonSocial Else txtRazonSocial = "": txtcveRazonSocial = ""
'            rs.Close
'        End If
'
'        ' verifico si el lote tiene mas de un pedido y oc del cliente
'        rs.Open "select distinct e.pedido, e.referenciacte " & _
'            "from lotes l " & _
'            "inner join encpedidos e on l.pedido = e.pedido " & _
'            "inner join razonessociales r on e.razonsocial = r.cverazonsocial " & _
'            "where l.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
'        If rs.RecordCount = 1 Then
'            txtPedido = rs!pedido
'            txtReferenciaCte = rs!referenciacte
'        Else
'            txtPedido = ""
'            txtReferenciaCte = ""
'        End If
'        rs.Close
'
'        ' pongo la fecha mínima para entregar de los pedidos que se esten agrupando
'        rs.Open "select min(e.FEntrega) as FechaMinoma " & _
'            "from lotes l " & _
'            "inner join encpedidos e on l.pedido = e.pedido " & _
'            "where l.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
'        If rs.RecordCount > 0 Then txtFEntrega = rs!fechaminima
'        rs.Close
'    Else
'        lblAgrupado = ""
'        lblAgrupado.Visible = False
'
'        If frmImpTarjetasProd.optDescCorta Then
'            If rs.State = 1 Then rs.Close
'            rs.Open "select distinct c.desccorta " & _
'                "from lotes l " & _
'                "inner join encpedidos e on l.pedido = e.pedido " & _
'                "inner join clientes c on e.cliente = c.cvecliente " & _
'                "where l.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
'            If rs.RecordCount = 1 Then txtCliente = rs!DESCCORTA: txtcveCliente = rs!cvecliente
'
'            rs.Close
'        End If
    'End If
    'End If
    rsProd.Close
End Sub

Private Sub GroupHeader3_BeforePrint()
     On Error GoTo error
    If txtTipoCons = "COMPLEMENTOS" Then
    lblMaterial = "COMPLEMENTO"
   ' Label64 = "COMPLEMENTO"
    Else
    lblMaterial = "Material"
   ' Label64 = "Material"
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub GroupHeader4_BeforePrint()
        On Error GoTo error
    If Trim(txtDepto) = "" Then GroupHeader3.Height = 0 Else GroupHeader3.Height = 200
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
