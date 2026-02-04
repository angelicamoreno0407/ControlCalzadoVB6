VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arReportedeHojaDeCostos2 
   Caption         =   "Hoja de costos de PT"
   ClientHeight    =   9345
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   15735
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   _ExtentX        =   27755
   _ExtentY        =   16484
   SectionData     =   "arReportedeHojaDeCostos2.dsx":0000
End
Attribute VB_Name = "arReportedeHojaDeCostos2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub TraeFoto()
    Dim ruta As String

    On Error GoTo errores
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        'ruta = rs!fotoproducto + Trim(txtProducto) + ".JPG"
        ruta = rs!rutafoto
        imgFoto.Picture = LoadPicture(ruta)
    End If
    Exit Sub

errores:
    imgFoto.Picture = LoadPicture("")
    MsgBox Err.Description
End Sub

Private Sub ActiveReport_ReportEnd()
'de.cn.Execute "drop table #ResumenHojaCostos"
End Sub

Private Sub ActiveReport_ReportStart()
Set SubResumen.object = New arResumenHojaCostos
'SRTotales.DataControl1.ConnectionString = de.cn.ConnectionString
'srptTop10Customers.object.dcRptData.DatabaseName = m_sDBName
SubResumen.object.DataControl1.ConnectionString = de.cn.ConnectionString
SubResumen.object.DataControl1.Source = "select * from ResumenHojaCostos order by orden"


End Sub

Private Sub Detail_Format()
    If Val(txtcvePieza) = 0 Then txtcvePieza = ""
    If Val(txtcveMaterial) = 0 Then txtcveMaterial = ""
    If Val(txtCveUnidad) = 0 Then txtCveUnidad = ""
    If Val(Format(txtConsumo, "#0.0000")) = 0 Then txtConsumo = ""
    If Val(Format(txtPrecio, "#0.0000")) = 0 Then txtPrecio = ""
    If Val(Format(txtCosto, "#0.0000")) = 0 Then txtCosto = ""
End Sub

Private Sub GroupHeader1_Format()
    If lblApartado = "Mano de obra" Then
        lblPiezaFraccion = "Fracción"
        txtcveMaterial = ""
        lblMaterial = " "
        txtMaterial = ""
        lblUnidad = ""
        txtUnidad = ""
        lblConsumo = ""
        txtConsumo = ""
        txtcveMaterial = ""
        lblCveClaveMat = ""
        txtCveUnidad = ""
        'lblCveUnidad = ""
    End If
End Sub

Private Sub PageHeader_Format()
    TraeFoto
End Sub

