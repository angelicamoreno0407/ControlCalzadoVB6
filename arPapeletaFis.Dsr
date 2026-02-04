VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arPapeletaFis 
   Caption         =   "ActiveReport1"
   ClientHeight    =   9435
   ClientLeft      =   225
   ClientTop       =   570
   ClientWidth     =   20250
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35719
   _ExtentY        =   16642
   SectionData     =   "arPapeletaFis.dsx":0000
End
Attribute VB_Name = "arPapeletaFis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim percepciones, deducciones As Long


Private Sub ActiveReport_ReportStart()
 percepciones = 0
 deducciones = 0
End Sub

Private Sub Detail_BeforePrint()
    percepciones = percepciones + CDbl(Field8)
    deducciones = deducciones + CDbl(Field9)
End Sub

Private Sub GroupFooter1_BeforePrint()
    Field15 = Format(percepciones, "###,##0.00")
    fldTotDed = Format(deducciones, "###,##0.00")
    fldTotal = Val(percepciones) - Val(deducciones)
    percepciones = 0
    deducciones = 0
End Sub


Private Sub PageFooter_BeforePrint()
Field18 = Format(fldTotal.Text, "###,##0.00")
End Sub

