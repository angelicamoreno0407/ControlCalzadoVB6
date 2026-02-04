VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arResumenHojaCostos 
   Caption         =   "ActiveReport1"
   ClientHeight    =   9465
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16695
   SectionData     =   "arResumenHojaCostos.dsx":0000
End
Attribute VB_Name = "arResumenHojaCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub ReportFooter_BeforePrint()
Dim rsCos As ADODB.Recordset
        Set rsCos = New ADODB.Recordset
        rsCos.Open "Select * from concostos", de.cn, adOpenStatic, adLockReadOnly
        If rsCos.RecordCount > 0 Then
             rsCos.MoveFirst
            
            If rsCos!tipo = "porcentaje" Then
                lblTU = "%"
                lblMU = rsCos!monto
                LblUtilidad = Format((Val(fldCostoPrimo.Text) * (rsCos!monto / 100)), "#,##0.00")
                Label69 = "UTILIDAD(%)"
            Else
                LblUtilidad = Format(rsCos!monto, "#,##0.00")
                lblTU = "($)"
            End If
            rsCos.MoveNext
            
            If rsCos!tipo = "porcentaje" Then
                lblMC = rsCos!monto
                lblTC = "%"
                lblComision = Format((Val(fldCostoPrimo) * (rsCos!monto / 100)), "#,##0.00")
                Label70 = "COMISION(%)"
            Else
                lblComision = Format(rsCos!monto, "#,##0.00")
                lblTC = "($)"
            End If
        Else
            lblMU = ""
            lblMC = ""
            lblComision = 0
            LblUtilidad = 0
        End If
        Dim rsIva As ADODB.Recordset
        Set rsIva = New ADODB.Recordset
        rsIva.Open "Select isnull(iva,0)as iva from empresa", de.cn, adOpenKeyset, adLockPessimistic
            lblTI = "%"
            lblMI = rsIva!iva
        
            lblIVA = Format(Val(fldCostoPrimo) * (rsIva!iva / 100), "#,##0.00")
            lblCostoNeto = Format((Val(LblUtilidad) + Val(lblComision) + Val(fldCostoPrimo) + Val(lblIVA)), "#,##0.00")

End Sub

