VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arTarjetaProd2 
   Caption         =   "Tarjeta de producción"
   ClientHeight    =   9345
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16484
   SectionData     =   "arTarjetaProd2.dsx":0000
End
Attribute VB_Name = "arTarjetaProd2"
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




Private Sub GroupFooter1_BeforePrint()
    On Error GoTo error
  
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select c.produCto, m.cvematerial, m.Material, p.proveedor " & _
        "from consumosxpieza c " & _
        "inner join materiales m on c.material = m.cvematerial " & _
        "inner join proveedores p on m.proveedor = p.cveproveedor " & _
        "where m.suela = 1 and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If rs.RecordCount > 1 Then MsgBox "El producto :  " & rs!producto & "   tiene asignado mas de un consumo de suela. ", vbExclamation, "¡¡  A T E N C I O N  !!"
        
        lblSuela = rs!Material
        lblProvSuela = rs!Proveedor
    Else
        lblSuela = " "
        lblProvSuela = ""
    End If
    
    ' para cuando el lote es agrupado
    If lblAgrupado = "AGRUPADO" Then
        txtObsRen = ""
        
        If rs.State = 1 Then rs.Close
        ' verifico si el lote contiene mas de un pedido
        rs.Open "select distinct e.observaciones " & _
            "from lotes l " & _
            "inner join encpedidos e on l.pedido = e.pedido " & _
            "where l.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount = 1 Then txtObsPed = rs!OBServaciones Else txtObsPed = ""
        rs.Close
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
        rsProd.Open "Select rutafoto,ISNULL(NOMCORTE,' ')AS NOMCORTE ,ISNULL(NOMFORRO,' ')AS NOMFORRO,ISNULL(NOMSUELA,' ')AS NOMSUELA,ISNULL(NOMRFC,' ')AS NOMRFC,ISNULL(NOMRS,' ')AS NOMRS from productos where cveProducto = " & txtProducto, de.cn, adOpenStatic, adLockReadOnly
    Else
        rsProd.Open "Select rutaboceto as rutafoto,ISNULL(NOMCORTE,' ')AS NOMCORTE ,ISNULL(NOMFORRO,' ')AS NOMFORRO,ISNULL(NOMSUELA,' ')AS NOMSUELA,ISNULL(NOMRFC,' ')AS NOMRFC,ISNULL(NOMRS,' ')AS NOMRS from productos where cveProducto = " & txtProducto, de.cn, adOpenStatic, adLockReadOnly
    End If
    imgFoto.Picture = Nothing
    imgFoto.Picture = LoadPicture(rsProd!rutafoto)
    If varEtiquetaNom20 Then
        Shape14.Visible = True
        LBLNOMCORTE.Visible = True
        LBLNOMFORRO.Visible = True
        LBLNOMSUELA.Visible = True
        TXTNOMCORTE.Visible = True
        TXTNOMFORRO.Visible = True
        TXTNOMSUELA.Visible = True
        TXTNOMRFC.Visible = True
        TXTNOMRS.Visible = True
    
        TXTNOMCORTE = rsProd!NOMCORTE
        TXTNOMFORRO = rsProd!NOMFORRO
        TXTNOMSUELA = rsProd!NOMSUELA
        TXTNOMRFC = rsProd!NOMRFC
        TXTNOMRS = rsProd!NOMRS
    Else
        Shape14.Visible = False
        LBLNOMCORTE.Visible = False
        LBLNOMFORRO.Visible = False
        LBLNOMSUELA.Visible = False
        TXTNOMCORTE.Visible = False
        TXTNOMFORRO.Visible = False
        TXTNOMSUELA.Visible = False
        TXTNOMRFC.Visible = False
        TXTNOMRS.Visible = False

    
    End If
    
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
    Label64 = "COMPLEMENTO"
    Else
    lblMaterial = "Material"
    Label64 = "Material"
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
