VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arTarjetaProd 
   Caption         =   "Tarjeta de producción"
   ClientHeight    =   9345
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16484
   SectionData     =   "arTarjetaProd.dsx":0000
End
Attribute VB_Name = "arTarjetaProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

    
Private Sub ActiveReport_ReportStart()
    'Me.WatermarkAlignment = ddPATopRight
'    Me.WatermarkAlignment = ddPACenter
'    Me.WatermarkPrintOnPages = "1, 2"
'    Me.WatermarkSizeMode = ddSMClip
'    Me.Watermark = LoadPicture("C:\Compartir\102-1.jpg")
End Sub

Private Sub GroupFooter1_Format()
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
End Sub

Private Sub GroupHeader1_Format()
    On Error Resume Next
    imgFoto.Picture = LoadPicture(Me.AdoDatos.Recordset!rutafoto)
    
    If Val(txtP12) = 0 Then txtP12 = ""
    If Val(txtP125) = 0 Then txtP125 = ""
    If Val(txtP13) = 0 Then txtP13 = ""
    If Val(txtP135) = 0 Then txtP135 = ""
    If Val(txtP14) = 0 Then txtP14 = ""
    If Val(txtP145) = 0 Then txtP145 = ""
    If Val(txtP15) = 0 Then txtP15 = ""
    If Val(txtP155) = 0 Then txtP155 = ""
    If Val(txtP16) = 0 Then txtP16 = ""
    If Val(txtP165) = 0 Then txtP165 = ""
    If Val(txtP17) = 0 Then txtP17 = ""
    If Val(txtP175) = 0 Then txtP175 = ""
    If Val(txtP18) = 0 Then txtP18 = ""
    If Val(txtP185) = 0 Then txtP185 = ""
    If Val(txtP19) = 0 Then txtP19 = ""
    If Val(txtP195) = 0 Then txtP195 = ""
    If Val(txtP20) = 0 Then txtP20 = ""
    If Val(txtP205) = 0 Then txtP205 = ""
    If Val(txtP21) = 0 Then txtP21 = ""
    If Val(txtP215) = 0 Then txtP215 = ""
    If Val(txtP22) = 0 Then txtP22 = ""
    If Val(txtP225) = 0 Then txtP225 = ""
    If Val(txtP23) = 0 Then txtP23 = ""
    If Val(txtP235) = 0 Then txtP235 = ""
    If Val(txtP24) = 0 Then txtP24 = ""
    If Val(txtP245) = 0 Then txtP245 = ""
    If Val(txtP25) = 0 Then txtP25 = ""
    If Val(txtP255) = 0 Then txtP255 = ""
    If Val(txtP26) = 0 Then txtP26 = ""
    If Val(txtP265) = 0 Then txtP265 = ""
    If Val(txtP27) = 0 Then txtP27 = ""
    If Val(txtP275) = 0 Then txtP275 = ""
    If Val(txtP28) = 0 Then txtP28 = ""
    If Val(txtP285) = 0 Then txtP285 = ""
    If Val(txtP29) = 0 Then txtP29 = ""
    If Val(txtP295) = 0 Then txtP295 = ""
    If Val(txtP30) = 0 Then txtP30 = ""
    If Val(txtP305) = 0 Then txtP305 = ""
    
End Sub

Private Sub GroupHeader2_Format()
    If txtTipoCons = "COMPLEMENTOS" Then lblMaterial = "Complemento" Else lblMaterial = "Material"
End Sub
