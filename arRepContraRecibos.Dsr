VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepContraRecibos 
   Caption         =   "Reporte de Contra Recibos"
   ClientHeight    =   9465
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16695
   SectionData     =   "arRepContraRecibos.dsx":0000
End
Attribute VB_Name = "arRepContraRecibos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Detail_Format()
    txtFechaGen = Left(txtFechaGen, 10)
    
    If Val(txtEstatus) = 0 Then txtEstatus = "Activo"
    If Val(txtEstatus) = 1 Then txtEstatus = "Aplicado"
    If Val(txtEstatus) = 2 Then txtEstatus = "Cancelado"
End Sub


