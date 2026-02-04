VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAyudaBuscaPedidoDeLote 
   BackColor       =   &H00BF6624&
   Caption         =   "Busca pedidos de lote"
   ClientHeight    =   6855
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   6855
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtLote 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1275
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   1050
      Width           =   2115
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Height          =   990
      Left            =   3600
      TabIndex        =   4
      Top             =   450
      Width           =   8790
      Begin VB.TextBox txtCliente 
         Height          =   390
         Left            =   3450
         TabIndex        =   7
         Top             =   225
         Width           =   1290
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H8000000D&
         Caption         =   "Mostrar Todos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   6
         Top             =   600
         Width           =   1665
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H8000000D&
         Caption         =   "Mostrar un solo Cliente"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   5
         Top             =   225
         Value           =   -1  'True
         Width           =   2565
      End
      Begin VB.Label lblcliente 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3000
         TabIndex        =   9
         Top             =   675
         Width           =   5790
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2925
         TabIndex        =   8
         Top             =   300
         Width           =   615
      End
   End
   Begin VB.CommandButton btnEnviar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar Seleccion"
      Height          =   390
      Left            =   16950
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   750
      Width           =   1890
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmAyudaBuscaPedidoDeLotenew.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmAyudaBuscaPedidoDeLotenew.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4890
      Left            =   300
      TabIndex        =   0
      Top             =   1575
      Width           =   19590
      _Version        =   524288
      _ExtentX        =   34555
      _ExtentY        =   8625
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   17
      MaxRows         =   1
      SpreadDesigner  =   "frmAyudaBuscaPedidoDeLotenew.frx":0978
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Lote:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   525
      TabIndex        =   12
      Top             =   1125
      Width           =   615
   End
   Begin VB.Label lblAlmacen 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   12150
      TabIndex        =   10
      Top             =   225
      Width           =   5640
   End
End
Attribute VB_Name = "frmAyudaBuscaPedidoDeLote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varRenglonSel As Integer

Private Sub llenaDatos()
    de.cn.CommandTimeout = 0
    Dim almacen
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    almacen = frmFacturas.cboAlmacen.ItemData(frmFacturas.cboAlmacen.ListIndex)
    sprDet.MaxRows = 0
    Dim filLote
    Dim filPrecio
    filPrecio = 0
    filLote = ""
    If txtLote.Visible = True Then
        filLote = " and vwlotesprogvenddev.lote= " & txtLote & " "
    End If
    If frmFacturas.optLPreciosPorCte Then
        'If Trim(txtCliente) = "" Then Exit Sub
        If frmFacturas.optA Then
            filPrecio = "(select isnull(precioA,0) from ListaPreciosPTPorCte where cliente = " & Val(frmFacturas.txtCliente) & " and producto = vwlotesprogvenddev.producto) as precio "
        Else
            filPrecio = "(select isnull(precioB,0) from ListaPreciosPTPorCte where cliente = " & Val(frmFacturas.txtCliente) & " and producto = vwlotesprogvenddev.producto) as precio "
        End If
    Else
        If frmFacturas.optA Then
            filPrecio = "(select isnull(precioA,0) from ListaPreciosPTPorCte where cliente = 0 and producto = vwlotesprogvenddev.producto) as precio "
        Else
            filPrecio = "(select isnull(precioB,0) from ListaPreciosPTPorCte where cliente = 0 and producto = vwlotesprogvenddev.producto) as precio "
        End If
    End If
    
    
    If Option2 Then
            rs.Open "select vwlotesprogvenddev.* , " & _
        "(select isnull(sum(il.existencia),0) from InventarioPTPorLotes il where il.Almacen=" & frmFacturas.cboAlmacen.ItemData(frmFacturas.cboAlmacen.ListIndex) & " and il.Lote=vwlotesprogvenddev.lote and vwlotesprogvenddev.cliente=il.cveCliente) as existenciaActual, " & _
        "(select isnull(sum(il.existencia),0) from InventarioPTPorLotes il where il.Almacen<>" & frmFacturas.cboAlmacen.ItemData(frmFacturas.cboAlmacen.ListIndex) & "  and il.Lote=vwlotesprogvenddev.lote  ) as otraExistencia, " & _
        " " & filPrecio & " " & _
        "From vwlotesprogvenddev " & _
        " Where (vwlotesprogvenddev.totprsprogramados - vwlotesprogvenddev.entregados + vwlotesprogvenddev.devoluciones) > 0 " & _
        "and vwlotesprogvenddev.lote in (select lote from InventarioPTPorLotes where lote=vwlotesprogvenddev.lote " & _
        "and cveCliente =vwlotesprogvenddev.cliente and existencia>0 and Almacen=" & frmFacturas.cboAlmacen.ItemData(frmFacturas.cboAlmacen.ListIndex) & " ) " & _
        " " & filLote & " " & varFilLotBus & " " & _
        "order by vwlotesprogvenddev.lote", de.cn, adOpenKeyset, adLockReadOnly
    End If
    If Option1 Then
            rs.Open "select vwlotesprogvenddev.* , " & _
        "(select isnull(sum(il.existencia),0) from InventarioPTPorLotes il where il.Almacen=" & frmFacturas.cboAlmacen.ItemData(frmFacturas.cboAlmacen.ListIndex) & " and il.Lote=vwlotesprogvenddev.lote and vwlotesprogvenddev.cliente=il.cveCliente) as existenciaActual, " & _
        "(select isnull(sum(il.existencia),0) from InventarioPTPorLotes il where il.Almacen<>" & frmFacturas.cboAlmacen.ItemData(frmFacturas.cboAlmacen.ListIndex) & "  and il.Lote=vwlotesprogvenddev.lote  ) as otraExistencia, " & _
        " " & filPrecio & " " & _
        "From vwlotesprogvenddev " & _
        " Where (vwlotesprogvenddev.totprsprogramados - vwlotesprogvenddev.entregados + vwlotesprogvenddev.devoluciones) > 0 " & _
        "and vwlotesprogvenddev.lote in (select lote from InventarioPTPorLotes where lote=vwlotesprogvenddev.lote " & _
        "and cveCliente =vwlotesprogvenddev.cliente and existencia>0 and Almacen=" & frmFacturas.cboAlmacen.ItemData(frmFacturas.cboAlmacen.ListIndex) & " ) " & _
        "and vwlotesprogvenddev.cliente=" & txtCliente & " " & filLote & " " & varFilLotBus & "  " & _
        "order by vwlotesprogvenddev.lote", de.cn, adOpenKeyset, adLockReadOnly
    End If
    sprDet.MaxRows = 0
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                .Col = 1: .Text = rs!LOTE
                .Col = 2: .Text = rs!cliente
                .Col = 3: .Text = rs!RazonSocial
                .Col = 4: .Text = rs!pedido
                .Col = 5: .Text = rs!TotPrsProgramados
                .Col = 6: .Text = rs!entregados
                .Col = 7: .Text = rs!devoluciones
                .Col = 8: .Text = rs!TotPrsProgramados - rs!entregados + rs!devoluciones
                .Col = 9: .Text = rs!existenciaActual
                .Col = 10: .Text = rs!otraexistencia
                .Col = 11: .Text = rs!producto
                .Col = 12: .Text = rs!Estilo
                .Col = 13: .Text = rs!Corrida
                .Col = 14: .Text = rs!Combinacion
                .Col = 15: If IsNull(rs!Precio) Then .Text = "0.00" Else .Text = Format(rs!Precio, "###,##0.00")
                If CDbl(.Text) <= 0 Then
                    .Col = 16
                    .Lock = True
                Else
                    .Col = 16
                    .Lock = False
                End If
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No se localizan datos para mostrar.", vbCritical, "Mensaje"
    End If
End Sub

Private Sub btnBuscar_Click()
    llenaDatos
End Sub

Private Sub btnEnviar_Click()
Dim x
For x = 1 To sprDet.MaxRows
    varRenglonSel = x
    sprDet.Col = 16
    sprDet.Row = x
    If sprDet.Value = 1 Then
    With sprDet
            .Row = varRenglonSel
            .Col = 1
            varAyudaLoteBus = Val(.Text)
            .Col = 4
            varAyudaPedido = Val(.Text)
            frmFacturas.txtLote = varAyudaLoteBus
            frmFacturas.txtLote_Validate True
            frmFacturas.txtPedido = varAyudaPedido
            frmFacturas.txtPedido_Validate True
            frmFacturas.btnAgregaRen_Click
            
            
    End With
    End If
Next x
    Unload Me
End Sub

Private Sub btnSalir_Click()
    varAyudaPedido = 0
    Unload Me
End Sub

Private Sub Form_Activate()
    If txtCliente <> "" Then
        txtCliente_Validate True
    End If
    llenaDatos
End Sub

Private Sub Form_Load()
    'llenaDatos
    varAyudaLoteBus = 0
    varAyudaPedido = 0
End Sub

Private Sub Option1_Click()
'llenaDatos
Label2.Visible = True
txtCliente.Visible = True
txtCliente = ""
lblCliente = ""
txtCliente.SetFocus
sprDet.MaxRows = 0

End Sub

Private Sub Option2_Click()
'llenaDatos
Label2.Visible = False
txtCliente.Visible = False
lblCliente = ""
sprDet.MaxRows = 0
llenaDatos
End Sub


Private Sub sprDet_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
If Col = 17 Then
varRenglonSel = Row
With sprDet
        .Row = varRenglonSel
        .Col = 1
        varAyudaLoteBus = Val(.Text)
        .Col = 4
        varAyudaPedido = Val(.Text)
        
        Unload Me
    End With
End If

'If Col = 16 Then
''MsgBox "hola"
'sprDet.Col = 16
'sprDet.Row = Row
'
'    If sprDet.Lock = True Then
'        MsgBox "Precio 0 no puede ser seleccionado", vbInformation, "Revise"
'
'    End If
'End If
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
'If Col = 16 Then
'    sprDet.Col = 15
'    If CDbl(sprDet.Text) <= 0 Then
'        'MsgBox "Precio 0 no puede ser seleccionado", vbInformation, "Revise"
'        sprDet.Row = Row
'        sprDet.Col = 16
'        sprDet.Value = 0
'    End If
'
'End If
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    varRenglonSel = Row
    
    With sprDet
        .Row = varRenglonSel
        .Col = 1
        varAyudaLoteBus = Val(.Text)
        .Col = 4
        varAyudaPedido = Val(.Text)
        Unload Me
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    sprDet.MaxRows = 0
    
    
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    

    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
            lblCliente = varDescAyuda
        End If
        txtCliente_Validate True
        
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    Dim i As Integer
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If Val(txtCliente) = 0 Then MsgBox "Indique un cliente válido.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If rs!baja = 1 Then MsgBox "Cliente dado de baja, captura de factura no permitida.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
        
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente

    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

