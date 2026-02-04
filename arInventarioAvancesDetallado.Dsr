VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arInventarioAvancesDetallado 
   Caption         =   "Reporte Inventario Avances"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arInventarioAvancesDetallado.dsx":0000
End
Attribute VB_Name = "arInventarioAvancesDetallado"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_BeforePrint()
If Field1.Text = "998" Then
    Field16.Visible = True
    Field13.Visible = False
Else
    Field16.Visible = False
    Field13.Visible = True
End If
End Sub

Private Sub GroupFooter1_BeforePrint()
If Field1.Text = "998" Then
    Field17.Visible = True
    Field15.Visible = False
Else
    Field17.Visible = False
    Field15.Visible = True
End If
End Sub

Private Sub PageHeader_Format()
Label2.Caption = Str(Now())
End Sub
