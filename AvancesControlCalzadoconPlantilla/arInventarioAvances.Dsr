VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arInventarioAvances 
   Caption         =   "Reporte Inventario Avances"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arInventarioAvances.dsx":0000
End
Attribute VB_Name = "arInventarioAvances"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_BeforePrint()
Dim rsBuscaDatos As ADODB.Recordset
Set rsBuscaDatos = New ADODB.Recordset
rsBuscaDatos.Open "select * from vwlotespedidoscliente where lote= " & Field7.Text & " ", de.cn, adOpenKeyset, adLockPessimistic
If rsBuscaDatos.RecordCount > 0 Then
    If CInt(Field16.Text) > 1 Then  'quiere decir que son varios registros para ese lote
        'checo si son varios clientes
         Dim rsbuscacliente As ADODB.Recordset
         Set rsbuscacliente = New ADODB.Recordset
         rsbuscacliente.Open "select distinct cliente from vwlotespedidoscliente where lote= " & Field7.Text & " ", de.cn, adOpenKeyset, adLockPessimistic
         If rsbuscacliente.RecordCount = 1 Then
            lblCliente = rsbuscacliente!cliente
         Else
            lblCliente = "VARIOS CLIENTES"
         End If
         
         'checo si son varios pedidos
         Set rsbuscacliente = New ADODB.Recordset
         rsbuscacliente.Open "select distinct pedido from vwlotespedidoscliente where lote= " & Field7.Text & " ", de.cn, adOpenKeyset, adLockPessimistic
         If rsbuscacliente.RecordCount = 1 Then
            lblPedido = rsbuscacliente!pedido
         Else
            lblPedido = "VARIOS"
         End If
         
         'checo si son varios renglones
         Set rsbuscacliente = New ADODB.Recordset
         rsbuscacliente.Open "select distinct renpedido from vwlotespedidoscliente where lote= " & Field7.Text & " ", de.cn, adOpenKeyset, adLockPessimistic
         If rsbuscacliente.RecordCount = 1 Then
            lblREnglon = rsbuscacliente!renpedido
         Else
            lblREnglon = "V"
         End If
         
         'checo si son variAS ORDENES
         Dim rsbuscaReferencia As ADODB.Recordset
         Set rsbuscaReferencia = New ADODB.Recordset
         rsbuscaReferencia.Open "select distinct referenciacte from vwlotespedidoscliente where lote= " & Field7.Text & " ", de.cn, adOpenKeyset, adLockPessimistic
         If rsbuscaReferencia.RecordCount = 1 Then
            lblReferencia = rsbuscaReferencia!referenciacte
         Else
            lblReferencia = "VARIAS"
         End If
     Else
         lblCliente = rsBuscaDatos!cliente
         lblPedido = rsBuscaDatos!pedido
         lblREnglon = rsBuscaDatos!renpedido
         lblReferencia = rsBuscaDatos!referenciacte
     End If
End If
End Sub

Private Sub PageHeader_Format()
Label2.Caption = Str(Now())
End Sub
