VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arEstadisticaSemanal 
   Caption         =   "Estadistica"
   ClientHeight    =   6615
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15855
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   27966
   _ExtentY        =   11668
   SectionData     =   "arEstadisticaSemanal.dsx":0000
End
Attribute VB_Name = "arEstadisticaSemanal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim suma
Dim ContSem

Private Sub ActiveReport_ReportStart()
suma = 0
ContSem = 0
End Sub

Private Sub Detail_BeforePrint()

 If Field8 = "" Then suma = suma + 0 Else suma = suma + CDbl(Field8)
 If Field7 <> "" Then ContSem = ContSem + 1
If ContSem > 0 Then
    promedio = suma / ContSem  'Field2
Else
    promedio = 0
End If
Label18 = "$" + Format(promedio, "###,##0.00")
End Sub

Private Sub PageHeader_BeforePrint()
Me.lblFecImp = Date
End Sub

