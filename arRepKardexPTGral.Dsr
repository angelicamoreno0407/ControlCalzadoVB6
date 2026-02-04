VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepKardexPTGral 
   Caption         =   "Reporte de Kardex de PT"
   ClientHeight    =   11010
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   19420
   SectionData     =   "arRepKardexPTGral.dsx":0000
End
Attribute VB_Name = "arRepKardexPTGral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_Format()
    If Trim(txtEfecto) = "S" Then txtCantidad = Format(Val(Format(txtCantidad, "#0")) * -1, "#,##0")
End Sub
