VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arEstadisticas 
   Caption         =   "ActiveReport1"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "ActiveReport1.dsx":0000
End
Attribute VB_Name = "arEstadisticas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim totalPares As Integer
Private Sub GroupFooter1_Format()
    Field65.Text = CStr(totalPares)
End Sub

Private Sub GroupHeader1_Format()
    totalPares = 0
End Sub

Private Sub GroupHeader3_BeforePrint()
    Dim espacios As Integer
    Dim arrPuntos(1 To 14) As Double
    Dim i As Integer
    espacios = ((Val(PuntoF.DataValue) - Val(puntoI.DataValue)) * 2) + 1
    For i = 1 To 14
        arrPuntos(i) = 0
    Next i
    arrPuntos(1) = Val(puntoI.DataValue)
    For i = 1 To espacios
        If arrPuntos(i) <> Val(puntoI.DataValue) Then
            arrPuntos(i) = arrPuntos(i - 1) + 0.5
        End If
    Next i
    a1 = Me.Fields.Item("p" & arrPuntos(1)).Value
    a2 = Me.Fields.Item("p" & (arrPuntos(2) * 10)).Value
    a3 = Me.Fields.Item("p" & arrPuntos(3)).Value
    a4 = Me.Fields.Item("p" & (arrPuntos(4) * 10)).Value
    a5 = Me.Fields.Item("p" & arrPuntos(5)).Value
    a6 = Me.Fields.Item("p" & (arrPuntos(6) * 10)).Value
    a7 = Me.Fields.Item("p" & arrPuntos(7)).Value
    a8 = Me.Fields.Item("p" & (arrPuntos(8) * 10)).Value
    a9 = Me.Fields.Item("p" & arrPuntos(9)).Value
    a10 = Me.Fields.Item("p" & (arrPuntos(10) * 10)).Value
    a11 = Me.Fields.Item("p" & arrPuntos(11)).Value
    a12 = Me.Fields.Item("p" & (arrPuntos(12) * 10)).Value
    a13 = Me.Fields.Item("p" & arrPuntos(13)).Value
    a14 = Me.Fields.Item("p" & (arrPuntos(14) * 10)).Value
    
    If a1 = "0" Then a1.Text = ""
    If a2 = "0" Then a2.Text = ""
    If a3 = "0" Then a3.Text = ""
    If a4 = "0" Then a4.Text = ""
    If a5 = "0" Then a5.Text = ""
    If a6 = "0" Then a6.Text = ""
    If a7 = "0" Then a7.Text = ""
    If a8 = "0" Then a8.Text = ""
    If a9 = "0" Then a9.Text = ""
    If a10 = "0" Then a10.Text = ""
    If a11 = "0" Then a11.Text = ""
    If a12 = "0" Then a12.Text = ""
    If a13 = "0" Then a13.Text = ""
    If a14 = "0" Then a14.Text = ""
    totalPares = totalPares + Field5
End Sub

Private Sub GroupHeader2_BeforePrint()

     Dim espacios As Integer
    Dim arrPuntos(1 To 14) As Double
    Dim i As Integer
    espacios = ((Val(PuntoF.DataValue) - Val(puntoI.DataValue)) * 2) + 1
    For i = 1 To 14
        arrPuntos(i) = 0
    Next i
    arrPuntos(1) = Val(puntoI.DataValue)
    For i = 1 To espacios
        If arrPuntos(i) <> Val(puntoI.DataValue) Then
            arrPuntos(i) = arrPuntos(i - 1) + 0.5
        End If
    Next i
    p1.DataValue = arrPuntos(1)
    p2.DataValue = arrPuntos(2)
    p3.DataValue = arrPuntos(3)
    p4.DataValue = arrPuntos(4)
    p5.DataValue = arrPuntos(5)
    p6.DataValue = arrPuntos(6)
    p7.DataValue = arrPuntos(7)
    p8.DataValue = arrPuntos(8)
    p9.DataValue = arrPuntos(9)
    p10.DataValue = arrPuntos(10)
    p11.DataValue = arrPuntos(11)
    p12.DataValue = arrPuntos(12)
    p13.DataValue = arrPuntos(13)
    p14.DataValue = arrPuntos(14)
    
    If p1.DataValue = 0 Then p1.Text = ""
    If p2.DataValue = 0 Then p2.Text = ""
    If p3.DataValue = 0 Then p3.Text = ""
    If p4.DataValue = 0 Then p4.Text = ""
    If p5.DataValue = 0 Then p5.Text = ""
    If p6.DataValue = 0 Then p6.Text = ""
    If p7.DataValue = 0 Then p7.Text = ""
    If p8.DataValue = 0 Then p8.Text = ""
    If p9.DataValue = 0 Then p9.Text = ""
    If p10.DataValue = 0 Then p10.Text = ""
    If p11.DataValue = 0 Then p11.Text = ""
    If p12.DataValue = 0 Then p12.Text = ""
    If p13.DataValue = 0 Then p13.Text = ""
    If p14.DataValue = 0 Then p14.Text = ""
   
End Sub
