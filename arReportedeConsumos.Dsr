VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arReportedeConsumos 
   Caption         =   "ActiveReport1"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arReportedeConsumos.dsx":0000
End
Attribute VB_Name = "arReportedeConsumos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub TraeFoto()
    Dim ruta As String

    On Error GoTo errores
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    empresas fotoproducto
    
    rs.Open "select * from empresas where FotoProducto = " & Val(txtProducto)

    ruta = rs!fotoproducto + Trim(txtProducto) + ".JPG"
    Foto.Picture = LoadPicture(ruta)
    
    Exit Sub

errores:
    Foto.Picture = LoadPicture("")
    MsgBox Err.Description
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
            lblCveUnidad = ""
          
           
        End If
End Sub

