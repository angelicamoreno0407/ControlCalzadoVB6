VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRemision 
   Caption         =   "Nota de venta"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arRemision.dsx":0000
End
Attribute VB_Name = "arRemision"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub PageHeader_BeforePrint()
    If txtEstatus = "C" Then txtEstatus = "CANCELADA": txtEstatus.ForeColor = vbRed Else txtEstatus = ""
    On Error Resume Next
    lblNombreCorto = NombreCorto
    Imglogoempresa.Picture = LoadPicture(Trim(LogoEmpresa))
End Sub

Private Sub ReportFooter_Format()
Label140.Caption = Field19.Text
Label144.Caption = lblImpConLetra.Caption
Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select * from configuraciones", de.cn, adOpenStatic, adLockReadOnly

    If rs.RecordCount > 0 Then
    'mostrar el dato del pagare
    Label145.Caption = rs!NombrePagare
    End If
End Sub
