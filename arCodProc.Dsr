VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arCodProc 
   Caption         =   "Imprimir"
   ClientHeight    =   6630
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11835
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   20876
   _ExtentY        =   11695
   SectionData     =   "arCodProc.dsx":0000
End
Attribute VB_Name = "arCodProc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_BeforePrint()
Barcode1.Caption = Format(Field1.Text, "0000") + Format(Field3.Text, "0000")
End Sub

