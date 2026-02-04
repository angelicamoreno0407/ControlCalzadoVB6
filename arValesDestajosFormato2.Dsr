VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arValesDestajosFormato2 
   Caption         =   "Vales de Corte"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arValesDestajosFormato2.dsx":0000
End
Attribute VB_Name = "arValesDestajosFormato2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_BeforePrint()
'    Barcode1.Caption = Str(Field5) + Str(Field6)
'    If p1 <> "" Then val1 = CDbl(p1.Text) Else val1 = 0
'    If p2 <> "" Then val2 = CDbl(p2.Text) Else val2 = 0
'    If p3 <> "" Then val3 = CDbl(p3.Text) Else val3 = 0
'    If p4 <> "" Then val4 = CDbl(p4.Text) Else val4 = 0
'    If p5 <> "" Then val5 = CDbl(p5.Text) Else val5 = 0
'    If p6 <> "" Then val6 = CDbl(p6.Text) Else val6 = 0
'    If p7 <> "" Then val7 = CDbl(p7.Text) Else val7 = 0
'    If p8 <> "" Then val8 = CDbl(p8.Text) Else val8 = 0
'    If p9 <> "" Then val9 = CDbl(p9.Text) Else val9 = 0
'    If p10 <> "" Then val10 = CDbl(p10.Text) Else val10 = 0
'    If p11 <> "" Then val11 = CDbl(p11.Text) Else val11 = 0
'    If p12 <> "" Then val12 = CDbl(p12.Text) Else val12 = 0
'
'    Label12 = Str(val1 + val2 + val3 + val4 + val5 + val6 + val7 + val8 + val9 + val10 + val11 + val12)
'    Label14 = Format(CDbl(Field8) * CDbl(Label12), "#,##0.0000")

End Sub

Private Sub GroupHeader1_BeforePrint()
On Error Resume Next
    
    Dim rsProd As ADODB.Recordset
    Set rsProd = New ADODB.Recordset
    If IsNull(varImgBct) Or varImgBct <> "B" Then
        rsProd.Open "Select rutafoto,ISNULL(NOMCORTE,' ')AS NOMCORTE ,ISNULL(NOMFORRO,' ')AS NOMFORRO,ISNULL(NOMSUELA,' ')AS NOMSUELA,ISNULL(NOMRFC,' ')AS NOMRFC,ISNULL(NOMRS,' ')AS NOMRS from productos where cveProducto = " & txtProducto, de.cn, adOpenStatic, adLockReadOnly
    Else
        rsProd.Open "Select rutaboceto as rutafoto,ISNULL(NOMCORTE,' ')AS NOMCORTE ,ISNULL(NOMFORRO,' ')AS NOMFORRO,ISNULL(NOMSUELA,' ')AS NOMSUELA,ISNULL(NOMRFC,' ')AS NOMRFC,ISNULL(NOMRS,' ')AS NOMRS from productos where cveProducto = " & txtProducto, de.cn, adOpenStatic, adLockReadOnly
    End If
    imgFoto.Picture = Nothing
    imgFoto.Picture = LoadPicture(rsProd!rutafoto)

If txtP12.Text = "0" Then txtP12 = ""
If txtP125.Text = "0" Then txtP125 = ""
If txtP13.Text = "0" Then txtP13 = ""
If txtP135.Text = "0" Then txtP135 = ""
If txtP14.Text = "0" Then txtP14 = ""
If txtP145.Text = "0" Then txtP145 = ""
If txtP15.Text = "0" Then txtP15 = ""
If txtP155.Text = "0" Then txtP155 = ""
If txtP16.Text = "0" Then txtP16 = ""
If txtP165.Text = "0" Then txtP165 = ""
If txtP17.Text = "0" Then txtP17 = ""
If txtP175.Text = "0" Then txtP175 = ""
If txtP18.Text = "0" Then txtP18 = ""
If txtP185.Text = "0" Then txtP185 = ""
If txtP19.Text = "0" Then txtP19 = ""
If txtP195.Text = "0" Then txtP195 = ""
If txtP20.Text = "0" Then txtP20 = ""
If txtP205.Text = "0" Then txtP205 = ""
If txtP21.Text = "0" Then txtP21 = ""
If txtP215.Text = "0" Then txtP215 = ""
If txtP22.Text = "0" Then txtP22 = ""
If txtP225.Text = "0" Then txtP225 = ""
If txtP23.Text = "0" Then txtP23 = ""
If txtP235.Text = "0" Then txtP235 = ""
If txtP24.Text = "0" Then txtP24 = ""
If txtP245.Text = "0" Then txtP245 = ""
If txtP25.Text = "0" Then txtP25 = ""
If txtP255.Text = "0" Then txtP255 = ""
If txtP26.Text = "0" Then txtP26 = ""
If txtP265.Text = "0" Then txtP265 = ""
If txtP27.Text = "0" Then txtP27 = ""
If txtP275.Text = "0" Then txtP275 = ""
If txtP28.Text = "0" Then txtP28 = ""
If txtP285.Text = "0" Then txtP285 = ""
If txtP29.Text = "0" Then txtP29 = ""
If txtP295.Text = "0" Then txtP295 = ""
If txtP30.Text = "0" Then txtP30 = ""
If txtP305.Text = "0" Then txtP305 = ""

End Sub

