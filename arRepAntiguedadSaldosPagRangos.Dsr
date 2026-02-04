VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepAntiguedadSaldosPagRangos 
   Caption         =   "Antigüedad de saldos de proveedores"
   ClientHeight    =   11010
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   19420
   SectionData     =   "arRepAntiguedadSaldosPagRangos.dsx":0000
End
Attribute VB_Name = "arRepAntiguedadSaldosPagRangos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_Format()
    If Val(txtRetraso1) = 0 Then txtRetraso1 = ""
    If Val(txtRetraso2) = 0 Then txtRetraso2 = ""
    If Val(txtRetraso3) = 0 Then txtRetraso3 = ""
    If Val(txtRetraso4) = 0 Then txtRetraso4 = ""
End Sub

Private Sub GroupFooter1_BeforePrint()
    If Val(Format(txtRetraso1G1, "#0.00")) = 0 Then txtRetraso1G1 = ""
    If Val(Format(txtRetraso2G1, "#0.00")) = 0 Then txtRetraso2G1 = ""
    If Val(Format(txtRetraso3G1, "#0.00")) = 0 Then txtRetraso3G1 = ""
    If Val(Format(txtRetraso4G1, "#0.00")) = 0 Then txtRetraso4G1 = ""
    
    lblTotalCte = Format(Val(Format(txtRetraso1G1, "#0.00")) + Val(Format(txtRetraso2G1, "#0.00")) + Val(Format(txtRetraso3G1, "#0.00")) + Val(Format(txtRetraso4G1, "#0.00")), "#,##0.00")
End Sub

Private Sub GroupFooter2_BeforePrint()
    If Val(Format(txtRetraso1G2, "#0.00")) = 0 Then txtRetraso1G2 = ""
    If Val(Format(txtRetraso2G2, "#0.00")) = 0 Then txtRetraso2G2 = ""
    If Val(Format(txtRetraso3G2, "#0.00")) = 0 Then txtRetraso3G2 = ""
    If Val(Format(txtRetraso4G2, "#0.00")) = 0 Then txtRetraso4G2 = ""
    
    lblTotalVendedor = Format(Val(Format(txtRetraso1G2, "#0.00")) + Val(Format(txtRetraso2G2, "#0.00")) + Val(Format(txtRetraso3G2, "#0.00")) + Val(Format(txtRetraso4G2, "#0.00")), "#,##0.00")
End Sub

