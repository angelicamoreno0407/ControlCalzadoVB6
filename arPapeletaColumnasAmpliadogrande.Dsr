VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arPapeletaColumnasAmpliadoGrande 
   Caption         =   "ActiveReport1"
   ClientHeight    =   9465
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16695
   SectionData     =   "arPapeletaColumnasAmpliadogrande.dsx":0000
End
Attribute VB_Name = "arPapeletaColumnasAmpliadoGrande"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim percepciones As Double, deducciones As Double
Dim rsDatosREcibo As ADODB.Recordset

Private Sub ActiveReport_ReportStart()

    Set rsDatosREcibo = New ADODB.Recordset
    rsDatosREcibo.Open "Select datosrecibo from generales", de.cn, adOpenKeyset, adLockReadOnly
    Dim dator
 percepciones = 0
 deducciones = 0
 
 

End Sub

Private Sub Detail_BeforePrint()
    percepciones = percepciones + CDbl(Field8)
    deducciones = deducciones + CDbl(Field9)
'    If Val(Field8) = 0 Then
'    Field8.ForeColor = &HFFFFFF
'    Else
'    Field8.ForeColor = &H0&
'    End If
'
'    If Val(Field9) = 0 Then
'    Field9.ForeColor = &HFFFFFF
'    Else
'    Field9.ForeColor = &H0&
'    End If
'    If Val(Field6) >= 9000 Then
'        Field6.ForeColor = &HFFFFFF
'        'Field8.ForeColor = &HFFFFFF
'        'Field9.ForeColor = &HFFFFFF
'    Else
'        Field6.ForeColor = &H0&
'        'Field8.ForeColor = &H0&
'        'Field9.ForeColor = &H0&
'    End If
'
End Sub

Private Sub GroupFooter1_BeforePrint()
    Field15 = Format(percepciones, "###,###.00")
    fldTotDed = Format(deducciones, "###,###.00")
    fldTotal = Format(Val(percepciones) - Val(deducciones), "###,###.00")
    percepciones = 0
    deducciones = 0
    LblLetra = UCase(EnLetras(Format(fldTotal, "#0.00"), "PESOS"))
    
    If IsNull(rsDatosREcibo!datosrecibo) Then Label14 = "" Else Label14 = rsDatosREcibo!datosrecibo

End Sub


Private Sub GroupHeader1_BeforePrint()
Dim rsD As ADODB.Recordset
Set rsD = New ADODB.Recordset
rsD.Open "Select dias from diastrabajados where cveempleado= " & Field16.Text & "", de.cn, adOpenKeyset, adLockReadOnly
If rsD.RecordCount > 0 Then txtdias.Text = rsD!dias Else txtdias.Text = ""

End Sub

Private Sub GroupHeader1_Format()
Set SubrptPercepciones.object = New arPercepciones
Set SubRptDeducciones.object = New arDeducciones

'SRTotales.DataControl1.ConnectionString = de.cn.ConnectionString
'srptTop10Customers.object.dcRptData.DatabaseName = m_sDBName
SubrptPercepciones.object.Dc.ConnectionString = de.cn.ConnectionString
SubRptDeducciones.object.Dc.ConnectionString = de.cn.ConnectionString
SubrptPercepciones.object.Dc.Source = "select * from vwnomina where emp_nom=" & Field16.Text & " and per_nom<>0"
SubRptDeducciones.object.Dc.Source = "select * from vwnomina where emp_nom=" & Field16.Text & " and ded_nom<>0"

End Sub
