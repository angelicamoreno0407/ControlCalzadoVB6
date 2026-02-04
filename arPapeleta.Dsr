VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arPapeleta 
   Caption         =   "ActiveReport1"
   ClientHeight    =   9345
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16484
   SectionData     =   "arPapeleta.dsx":0000
End
Attribute VB_Name = "arPapeleta"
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
    If Val(Field8) = 0 Then
    Field8.ForeColor = &HFFFFFF
    Else
    Field8.ForeColor = &H0&
    End If
    
    If Val(Field9) = 0 Then
    Field9.ForeColor = &HFFFFFF
    Else
    Field9.ForeColor = &H0&
    End If
    If Val(Field6) >= 9000 Then
        Field6.ForeColor = &HFFFFFF
        'Field8.ForeColor = &HFFFFFF
        'Field9.ForeColor = &HFFFFFF
    Else
        Field6.ForeColor = &H0&
        'Field8.ForeColor = &H0&
        'Field9.ForeColor = &H0&
    End If
    
End Sub

Private Sub GroupFooter1_BeforePrint()
    Field15 = Format(percepciones, "###,###.00")
    fldTotDed = Format(deducciones, "###,###.00")
    fldTotal = Format(Val(percepciones) - Val(deducciones), "###,###.00")
    percepciones = 0
    deducciones = 0
    
    
    If IsNull(rsDatosREcibo!datosrecibo) Then Label14 = "" Else Label14 = rsDatosREcibo!datosrecibo
    
End Sub


Private Sub GroupFooter1_Format()
Set SubRepotPrestaciones = New arResumenPrestaciones



SubRepotPrestaciones.object.DataControl1.ConnectionString = de.cn.ConnectionString
SubRepotPrestaciones.object.DataControl1.Source = "select Emp_Hist as cveEmpleado,'AHORRO' as Concepto,SaldoAhorro as saldo from vwSaldoahorro where anio_hist=" & Year(Field4.Text) & " and emp_Hist=" & Field16.Text & " " & _
                                                   " Union " & _
                                                    " select cveempleado,des_con as Concepto,saldo from vwPrestaciones where saldo>0 and cveempleado=" & Field16.Text & " order by concepto, saldo "



If varMostrarSaldosFormato1 = 0 Then SubRepotPrestaciones.Visible = False Else SubRepotPrestaciones.Visible = True

End Sub
