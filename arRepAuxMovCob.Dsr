VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepAuxMovCob 
   Caption         =   "Auxiliar de movimientos de cobranza"
   ClientHeight    =   11010
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   _ExtentX        =   35930
   _ExtentY        =   19420
   SectionData     =   "arRepAuxMovCob.dsx":0000
End
Attribute VB_Name = "arRepAuxMovCob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_Format()
    On Error GoTo error
    If Val(Format(txtCargos)) = 0 Then txtCargos = ""
    If Val(Format(txtAbonos)) = 0 Then txtAbonos = ""
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error en reporte"
End Sub
