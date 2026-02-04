VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arTotalesNomina 
   Caption         =   "ActiveReport1"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arTotalesNomina.dsx":0000
End
Attribute VB_Name = "arTotalesNomina"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ActiveReport_ReportStart()
Set SRTotales.object = New arTotalesNominaGeneral
'SRTotales.DataControl1.ConnectionString = de.cn.ConnectionString
'srptTop10Customers.object.dcRptData.DatabaseName = m_sDBName
SRTotales.object.DataControl1.ConnectionString = de.cn.ConnectionString
End Sub

Private Sub Detail_BeforePrint()
If Val(Field35) = 0 Then
    Field35.ForeColor = &HFFFFFF
    
Else
    Field35.ForeColor = &H0&
End If
If Val(Field36) = 0 Then
    Field36.ForeColor = &HFFFFFF
    
Else
    Field36.ForeColor = &H0&
End If
End Sub

Private Sub PageHeader_BeforePrint()
Label2 = Date
End Sub

