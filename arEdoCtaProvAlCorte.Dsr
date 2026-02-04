VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arEdoCtaProvAlCorte 
   Caption         =   "Estado de cuenta al corte de proveedores"
   ClientHeight    =   11010
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   19420
   SectionData     =   "arEdoCtaProvAlCorte.dsx":0000
End
Attribute VB_Name = "arEdoCtaProvAlCorte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim varSICargos As Double
Dim varSIAbonos As Double


Private Sub Detail_Format()
    If txtFechaMov <= "01/01/2001" Then txtFechaMov = ""
    If Val(Format(txtCargos, "#0.00")) = 0 Then txtCargos = ""
    If Val(Format(txtAbonos, "#0.00")) = 0 Then txtAbonos = ""
End Sub

Private Sub GroupFooter1_Format()
    lblTotSI = Format(varSICargos - varSIAbonos, "#,##0.00")

    lblTotFCargos = txtTotCargos
    lblTotFAbonos = txtTotAbonos
    lblSdoFinal = Format((Val(Format(lblTotSI, "#0.00")) + Val(Format(lblTotFCargos, "#0.00"))) - Val(Format(lblTotFAbonos, "#0.00")), "#,##0.00")
End Sub

Private Sub GroupHeader1_Format()
    varSICargos = Val(Format(txtSICargos, "#0.00"))
    varSIAbonos = Val(Format(txtSIAbonos, "#0.00"))
End Sub

