VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arListadoNom 
   Caption         =   "Listado de nómina."
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arListadoNom.dsx":0000
End
Attribute VB_Name = "arListadoNom"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Total As Long
Dim totalGen As Long

Private Sub Detail_BeforePrint()
    If Field26.Text = "0.00" Then Field26.Text = " "
    If Field27.Text = "0.00" Then Field27.Text = " "
    If Field28.Text = "0.00" Then Field28.Text = " "
    If Field29.Text = "0.00" Then Field29.Text = " "
    If Field30.Text = "0.00" Then Field30.Text = " "
    If Field31.Text = "0.00" Then Field31.Text = " "
    If Field32.Text = "0.00" Then Field32.Text = " "
    If Field33.Text = "0.00" Then Field33.Text = " "
    If Field34.Text = "0.00" Then Field34.Text = " "
    If Field35.Text = "0.00" Then Field35.Text = " "
    If Field36.Text = "0.00" Then Field36.Text = " "
    If Field37.Text = "0.00" Then Field37.Text = " "
    If Field38.Text = "0.00" Then Field38.Text = " "
    If Field39.Text = "0.00" Then Field39.Text = " "
    If Field40.Text = "0.00" Then Field40.Text = " "
    If Field43.Text = "0.00" Then Field43.Text = " "
    If Field44.Text = "0.00" Then Field44.Text = " "
    
    Total = Total + CDbl(txtTotal)
End Sub

Private Sub GroupFooter3_BeforePrint()
    totalGen = totalGen + Total
    'Field50 = Format(Total, "#,##0.00")
End Sub

Private Sub GroupHeader2_BeforePrint()
'    Dim rsCon As ADODB.Recordset
'    Set rsCon = New ADODB.Recordset
'    Dim arrCon(1 To 15) As String
'    Dim i As Integer
'    If varSemanal = 1 Then
'        rsCon.Open "Select * from conceptos where habilitado = 1 order by orden", de.cn, adOpenStatic, adLockReadOnly
'        rsCon.MoveFirst
'        i = 1
'        If rsCon.RecordCount > 15 Then
'            Do While i < 16
'                arrCon(i) = rsCon!des_con
'                rsCon.MoveNext
'                i = i + 1
'            Loop
'        Else
'            Do While i < rsCon.RecordCount + 1
'                arrCon(i) = rsCon!des_con
'                rsCon.MoveNext
'                i = i + 1
'            Loop
'        End If
'        C1.Text = arrCon(1)
'        C2.Text = arrCon(2)
'        C3.Text = arrCon(3)
'        C4.Text = arrCon(4)
'        C5.Text = arrCon(5)
'        C6.Text = arrCon(6)
'        C7.Text = arrCon(7)
'        C8.Text = arrCon(8)
'        C9.Text = arrCon(9)
'        C10.Text = arrCon(10)
'        C11.Text = arrCon(11)
'        C12.Text = arrCon(12)
'        C13.Text = arrCon(13)
'        C14.Text = arrCon(14)
'        C15.Text = arrCon(15)
'    ElseIf varHistorico = 1 Then
'        rsCon.Open "Select distinct h.con_hist, h.orden, c.des_con from Historico h inner join conceptos c on h.con_hist = c.num_con order by h.orden", de.cn, adOpenStatic, adLockReadOnly
'        rsCon.MoveFirst
'        i = 1
'        If rsCon.RecordCount > 15 Then
'            Do While i < 16
'                arrCon(i) = rsCon!des_con
'                rsCon.MoveNext
'                i = i + 1
'            Loop
'        Else
'            Do While i < rsCon.RecordCount + 1
'                arrCon(i) = rsCon!des_con
'                rsCon.MoveNext
'                i = i + 1
'            Loop
'        End If
'        C1.Text = arrCon(1)
'        C2.Text = arrCon(2)
'        C3.Text = arrCon(3)
'        C4.Text = arrCon(4)
'        C5.Text = arrCon(5)
'        C6.Text = arrCon(6)
'        C7.Text = arrCon(7)
'        C8.Text = arrCon(8)
'        C9.Text = arrCon(9)
'        C10.Text = arrCon(10)
'        C11.Text = arrCon(11)
'        C12.Text = arrCon(12)
'        C13.Text = arrCon(13)
'        C14.Text = arrCon(14)
'        C15.Text = arrCon(15)
'    End If
End Sub



Private Sub GroupHeader3_BeforePrint()
 Dim rsCon As ADODB.Recordset
 Total = 0
    Set rsCon = New ADODB.Recordset
    Dim arrCon(1 To 15) As String
    Dim i As Integer
    'Select CONCEPTO AS NUM_CON, CONCEPTOs.orden AS ORDEN from TMPconcepto inner join conceptos on tmpconcepto.concepto=conceptos.num_con  order by CONCEPTO
    If varSemanal = 2 Then
        rsCon.Open "Select CONCEPTO AS NUM_CON,conceptos.des_con, CONCEPTOs.orden AS ORDEN from TMPconcepto inner join conceptos on tmpconcepto.concepto=conceptos.num_con order by orden", de.cn, adOpenStatic, adLockReadOnly
        rsCon.MoveFirst
        i = 1
        If rsCon.RecordCount > 15 Then
            Do While i < 16
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        Else
            Do While i < rsCon.RecordCount + 1
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        End If
        C1.Text = arrCon(1)
        C2.Text = arrCon(2)
        C3.Text = arrCon(3)
        C4.Text = arrCon(4)
        C5.Text = arrCon(5)
        C6.Text = arrCon(6)
        C7.Text = arrCon(7)
        C8.Text = arrCon(8)
        C9.Text = arrCon(9)
        C10.Text = arrCon(10)
        C11.Text = arrCon(11)
        C12.Text = arrCon(12)
        C13.Text = arrCon(13)
        C14.Text = arrCon(14)
        C15.Text = arrCon(15)
    End If
    
    If varHistorico = 2 Then
        rsCon.Open "Select distinct h.con_hist, h.orden, c.des_con from HistoricoESPECIAL h inner join conceptos c on h.con_hist = c.num_con order by h.orden", de.cn, adOpenStatic, adLockReadOnly
        rsCon.MoveFirst
        i = 1
        If rsCon.RecordCount > 15 Then
            Do While i < 16
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        Else
            Do While i < rsCon.RecordCount + 1
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        End If
        C1.Text = arrCon(1)
        C2.Text = arrCon(2)
        C3.Text = arrCon(3)
        C4.Text = arrCon(4)
        C5.Text = arrCon(5)
        C6.Text = arrCon(6)
        C7.Text = arrCon(7)
        C8.Text = arrCon(8)
        C9.Text = arrCon(9)
        C10.Text = arrCon(10)
        C11.Text = arrCon(11)
        C12.Text = arrCon(12)
        C13.Text = arrCon(13)
        C14.Text = arrCon(14)
        C15.Text = arrCon(15)
    End If
    
    
    
    If varSemanal = 1 Then
        rsCon.Open "Select * from conceptos where habilitado = 1 order by orden", de.cn, adOpenStatic, adLockReadOnly
        rsCon.MoveFirst
        i = 1
        If rsCon.RecordCount > 15 Then
            Do While i < 16
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        Else
            Do While i < rsCon.RecordCount + 1
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        End If
        C1.Text = arrCon(1)
        C2.Text = arrCon(2)
        C3.Text = arrCon(3)
        C4.Text = arrCon(4)
        C5.Text = arrCon(5)
        C6.Text = arrCon(6)
        C7.Text = arrCon(7)
        C8.Text = arrCon(8)
        C9.Text = arrCon(9)
        C10.Text = arrCon(10)
        C11.Text = arrCon(11)
        C12.Text = arrCon(12)
        C13.Text = arrCon(13)
        C14.Text = arrCon(14)
        C15.Text = arrCon(15)
    ElseIf varHistorico = 1 Then
        rsCon.Open "Select distinct h.con_hist, h.orden, c.des_con from Historico h inner join conceptos c on h.con_hist = c.num_con where Anio_hist = " & Field48.Text & " and Sem_Hist =" & Field2.Text & " order by h.orden", de.cn, adOpenStatic, adLockReadOnly
        rsCon.MoveFirst
        i = 1
        If rsCon.RecordCount > 15 Then
            Do While i < 16
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        Else
            Do While i < rsCon.RecordCount + 1
                arrCon(i) = rsCon!Des_Con
                rsCon.MoveNext
                i = i + 1
            Loop
        End If
        C1.Text = arrCon(1)
        C2.Text = arrCon(2)
        C3.Text = arrCon(3)
        C4.Text = arrCon(4)
        C5.Text = arrCon(5)
        C6.Text = arrCon(6)
        C7.Text = arrCon(7)
        C8.Text = arrCon(8)
        C9.Text = arrCon(9)
        C10.Text = arrCon(10)
        C11.Text = arrCon(11)
        C12.Text = arrCon(12)
        C13.Text = arrCon(13)
        C14.Text = arrCon(14)
        C15.Text = arrCon(15)
    End If
End Sub

Private Sub PageHeader_BeforePrint()
Label8.Caption = Now
If Field88 = "" Then Field89.Visible = False Else Field89.Visible = True
If Field90 = "" Then Field91.Visible = False Else Field91.Visible = True
End Sub

Private Sub ReportFooter_BeforePrint()
'Field51 = Format(totalGen, "#,##0.00")
End Sub

