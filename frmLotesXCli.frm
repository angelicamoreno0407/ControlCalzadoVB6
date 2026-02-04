VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmLotesXCli 
   BackColor       =   &H00BF6624&
   Caption         =   "Lotes por cliente"
   ClientHeight    =   5205
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10515
   LinkTopic       =   "Form1"
   ScaleHeight     =   5205
   ScaleWidth      =   10515
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnExportar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Exportar"
      Height          =   850
      Left            =   8550
      Picture         =   "frmLotesXCli.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   150
      Width           =   810
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Buscar por"
      ForeColor       =   &H8000000E&
      Height          =   540
      Left            =   150
      TabIndex        =   3
      Top             =   150
      Width           =   3990
      Begin VB.OptionButton Option2 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2850
         TabIndex        =   5
         Top             =   225
         Width           =   915
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00BF6624&
         Caption         =   "Un solo cliente"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   150
         TabIndex        =   4
         Top             =   225
         Value           =   -1  'True
         Width           =   1515
      End
   End
   Begin VB.TextBox txtCliente 
      Height          =   315
      Left            =   825
      TabIndex        =   1
      Top             =   825
      Width           =   915
   End
   Begin FPSpreadADO.fpSpread sprLotes 
      Height          =   3915
      Left            =   150
      TabIndex        =   0
      Top             =   1200
      Width           =   10215
      _Version        =   524288
      _ExtentX        =   18018
      _ExtentY        =   6906
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   7
      MaxRows         =   1
      ScrollBars      =   2
      SpreadDesigner  =   "frmLotesXCli.frx":06FF
   End
   Begin VB.Label lblDesCli 
      BackColor       =   &H00BF6624&
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   1875
      TabIndex        =   6
      Top             =   825
      Width           =   2265
   End
   Begin VB.Label lblCliente 
      BackColor       =   &H00BF6624&
      Caption         =   "Cliente"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   225
      TabIndex        =   2
      Top             =   900
      Width           =   540
   End
End
Attribute VB_Name = "frmLotesXCli"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnExportar_Click()
    If sprLotes.MaxRows = 0 Then MsgBox "No hay datos para seleccionar", vbExclamation: Exit Sub
    Dim i, contador As Integer
    Dim rsPU As ADODB.Recordset
    Set rsPU = New ADODB.Recordset
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    contador = 0
    For i = 1 To sprLotes.MaxRows
        sprLotes.Row = i
        sprLotes.Col = 7
        If sprLotes.Value = 1 Then
            contador = contador + 1
            sprLotes.Col = 1
            If Option1 Then
                rs.Open "Select dp.producto from lotes l inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon where l.lote = " & sprLotes.Text, de.cn, adOpenStatic, adLockReadOnly
                If rs.RecordCount = 0 Then MsgBox "Error al localizar el lote", vbCritical: Exit Sub
                If Trim(txtCliente) = "" Then Exit Sub
                'rsPU.Open "select * from ListaPreciosPTPorCte where cliente = " & Val(txtCliente) & " and producto = " & rs!producto, de.cn, adOpenKeyset, adLockReadOnly
            Else
                rs.Open "Select dp.producto from lotes l inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon where l.lote = " & sprLotes.Text, de.cn, adOpenStatic, adLockReadOnly
                If rs.RecordCount = 0 Then MsgBox "Error al localizar el lote", vbCritical: Exit Sub

                'rsPU.Open "select * from ListaPreciosPTPorCte where cliente = 0 and producto = " & rs!producto, de.cn, adOpenKeyset, adLockReadOnly
            End If
            If frmFacturas.optLPreciosPorCte Then
                rsPU.Open "select * from ListaPreciosPTPorCte where cliente = " & Val(frmFacturas.txtCliente) & " and producto = " & rs!producto, de.cn, adOpenKeyset, adLockReadOnly
            Else
                rsPU.Open "select * from ListaPreciosPTPorCte where cliente = 0 and producto = " & rs!producto, de.cn, adOpenKeyset, adLockReadOnly
            End If
            If varTipoDoc = "A" Then
                If rsPU.RecordCount = 0 Then
                    MsgBox "El lote " & sprLotes.Text & " no cuenta con precio capturado por lo que no se enviará"
                    Exit Sub
                Else
                    If Val(rsPU!precioA) = 0 Then
                        MsgBox "El lote " & sprLotes.Text & " no cuenta con precio capturado por lo que NO SE ENVIARÁ"
                        Exit Sub
                    End If
                End If
                frmFacturas.txtLote = sprLotes.Text
                frmFacturas.txtLote_Validate True
                frmFacturas.btnAgregaRen_Click
            ElseIf varTipoDoc = "B" Then
                If rsPU.RecordCount = 0 Then MsgBox "El lote " & sprLotes.Text & " no cuenta con precio capturado por lo que no se enviará": Exit Sub
                If Val(rsPU!precioB) = 0 Then MsgBox "El lote " & sprLotes.Text & " no cuenta con precio capturado por lo que no se enviará": Exit Sub
                frmFacturas.txtLote = sprLotes.Text
                frmFacturas.txtLote_Validate True
                frmFacturas.btnAgregaRen_Click
            End If
            rs.Close
            rsPU.Close
        End If
    Next i
    If contador = 0 Then MsgBox "No se selecionó ningun lote", vbExclamation: Exit Sub
End Sub

Private Sub Form_Load()
    sprLotes.MaxRows = 0
    txtCliente = varLotCli
    txtCliente_Validate True
End Sub

Private Sub Option1_Click()
    lblDesCli.Visible = True
    txtCliente.Visible = True
    lblCliente.Visible = True
    sprLotes.MaxRows = 0
End Sub

Private Sub Option2_Click()
    lblDesCli.Visible = False
    txtCliente.Visible = False
    lblCliente.Visible = False
    sprLotes.MaxRows = 0
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select l.lote, c.Corrida, e.Estilo, com.Combinacion, cli.Cliente, iptl.Existencia  from InventarioPTporlotes iptl " & _
            "inner join Lotes l on iptl.lote = l.lote " & _
            "inner join encpedidos ep on l.pedido = ep.Pedido " & _
            "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
            "inner join productos p on dp.Producto = p.cveProducto " & _
            "inner join Estilos e on p.Estilo = e.cveEstilo " & _
            "inner join corridas c on p.Corrida = c.cveCorrida " & _
            "inner join Combinaciones com on p.Combinacion = com.cveCombinacion " & _
            "inner join clientes cli on ep.Cliente = cli.cveCliente " & _
            "Where existencia > 0 order by iptl.lote", de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "No hay lotes disponibles para vender", vbExclamation
    rs.MoveFirst
    sprLotes.MaxRows = 0
    Do While Not rs.EOF
        sprLotes.MaxRows = sprLotes.MaxRows + 1
        sprLotes.Row = sprLotes.MaxRows
        sprLotes.Col = 1
        sprLotes.Text = rs!LOTE
        sprLotes.Col = 2
        sprLotes.Text = rs!Estilo
        sprLotes.Col = 3
        sprLotes.Text = rs!Corrida
        sprLotes.Col = 4
        sprLotes.Text = rs!Combinacion
        sprLotes.Col = 5
        sprLotes.Text = rs!cliente
        sprLotes.Col = 6
        sprLotes.Text = rs!Existencia
        rs.MoveNext
    Loop
End Sub

Private Sub txtCliente_Change()
    lblDesCli = ""
    sprLotes.MaxRows = 0
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    If Trim(txtCliente) = "" Then MsgBox "Ingrese una clave de cliente", vbExclamation: Exit Sub
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select cliente from clientes where cveCliente = " & txtCliente, de.cn, adOpenStatic, adLockReadOnly
    lblDesCli = rs!cliente
    rs.Close
    rs.Open "Select l.lote, c.Corrida, e.Estilo, com.Combinacion, cli.Cliente, iptl.Existencia  from InventarioPTporlotes iptl " & _
            "inner join Lotes l on iptl.lote = l.lote " & _
            "inner join encpedidos ep on l.pedido = ep.Pedido " & _
            "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
            "inner join productos p on dp.Producto = p.cveProducto " & _
            "inner join Estilos e on p.Estilo = e.cveEstilo " & _
            "inner join corridas c on p.Corrida = c.cveCorrida " & _
            "inner join Combinaciones com on p.Combinacion = com.cveCombinacion " & _
            "inner join clientes cli on ep.Cliente = cli.cveCliente " & _
            "Where ep.Cliente = " & txtCliente & "and existencia > 0 order by iptl.lote", de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "El cliente no cuenta con lotes disponibles para vender", vbExclamation: Exit Sub
    rs.MoveFirst
    sprLotes.MaxRows = 0
    Do While Not rs.EOF
        sprLotes.MaxRows = sprLotes.MaxRows + 1
        sprLotes.Row = sprLotes.MaxRows
        sprLotes.Col = 1
        sprLotes.Text = rs!LOTE
        sprLotes.Col = 2
        sprLotes.Text = rs!Estilo
        sprLotes.Col = 3
        sprLotes.Text = rs!Corrida
        sprLotes.Col = 4
        sprLotes.Text = rs!Combinacion
        sprLotes.Col = 5
        sprLotes.Text = rs!cliente
        sprLotes.Col = 6
        sprLotes.Text = rs!Existencia
        rs.MoveNext
    Loop
End Sub
