VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepAntiguedadSaldosCobRangos 
   Caption         =   "Antigüedad de saldos de clientes"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arRepAntiguedadSaldosCobRangos.dsx":0000
End
Attribute VB_Name = "arRepAntiguedadSaldosCobRangos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_BeforePrint()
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
    
    lblTotalVendedor = Format(Val(Format(txtRetraso1G1, "#0.00")) + Val(Format(txtRetraso2G1, "#0.00")) + Val(Format(txtRetraso3G1, "#0.00")) + Val(Format(txtRetraso4G1, "#0.00")), "#,##0.00")
End Sub

Private Sub GroupFooter2_BeforePrint()
    If Val(Format(txtRetraso1G2, "#0.00")) = 0 Then txtRetraso1G2 = ""
    If Val(Format(txtRetraso2G2, "#0.00")) = 0 Then txtRetraso2G2 = ""
    If Val(Format(txtRetraso3G2, "#0.00")) = 0 Then txtRetraso3G2 = ""
    If Val(Format(txtRetraso4G2, "#0.00")) = 0 Then txtRetraso4G2 = ""
    
    lblTotalCte = Format(Val(Format(txtRetraso1G2, "#0.00")) + Val(Format(txtRetraso2G2, "#0.00")) + Val(Format(txtRetraso3G2, "#0.00")) + Val(Format(txtRetraso4G2, "#0.00")), "#,##0.00")
End Sub

Private Sub GroupFooter3_BeforePrint()
lblTotalRS = ""
If Val(Format(txtRetraso1G3, "#0.00")) = 0 Then txtRetraso1G3 = ""
    If Val(Format(txtRetraso2G3, "#0.00")) = 0 Then txtRetraso2G3 = ""
    If Val(Format(txtRetraso3G3, "#0.00")) = 0 Then txtRetraso3G3 = ""
    If Val(Format(txtRetraso4G3, "#0.00")) = 0 Then txtRetraso4G3 = ""
    
    lblTotalRS = Format(Val(Format(txtRetraso1G3, "#0.00")) + Val(Format(txtRetraso2G3, "#0.00")) + Val(Format(txtRetraso3G3, "#0.00")) + Val(Format(txtRetraso4G3, "#0.00")), "#,##0.00")

End Sub

Private Sub ReportFooter_BeforePrint()
    If Val(Format(Field24, "#0.00")) = 0 Then Field24 = ""
    If Val(Format(Field25, "#0.00")) = 0 Then Field25 = ""
    If Val(Format(Field26, "#0.00")) = 0 Then Field26 = ""
    If Val(Format(Field27, "#0.00")) = 0 Then Field27 = ""
    
    LblTotalGeneral = Format(Val(Format(Field24, "#0.00")) + Val(Format(Field25, "#0.00")) + Val(Format(Field26, "#0.00")) + Val(Format(Field27, "#0.00")), "#,##0.00")
    

End Sub

