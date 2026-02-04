VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arPaqueteDeDocumentos 
   Caption         =   "ActiveReport2"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arPaqueteDeDocumentos.dsx":0000
End
Attribute VB_Name = "arPaqueteDeDocumentos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ActiveReport_ReportStart()
    Dim Importe As Long
End Sub

Private Sub Detail_Format()
    If Me.Field33.Text = "0" Then Me.Field33 = ""
    'If Trim(Me.Field35.Text) <> "" Then Detail.Height = 600 Else Detail.Height = 100
End Sub

Private Sub GroupFooter1_BeforePrint()
    Importe = Importe + Val(Field7)
    Field32 = Format(Importe, "###,##0.00")
End Sub

