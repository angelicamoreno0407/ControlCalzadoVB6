VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepDetalladoEdoPedido 
   BackColor       =   &H00BF6624&
   Caption         =   "Estado del pedido"
   ClientHeight    =   8280
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6165
   LinkTopic       =   "Form1"
   ScaleHeight     =   8280
   ScaleWidth      =   6165
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame8 
      BackColor       =   &H00BF6624&
      Caption         =   "Formato"
      ForeColor       =   &H8000000E&
      Height          =   690
      Left            =   2100
      TabIndex        =   40
      Top             =   150
      Visible         =   0   'False
      Width           =   3765
      Begin VB.CheckBox chkDesgloce 
         BackColor       =   &H00BF6624&
         Caption         =   "Desgloce de pares"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   600
         TabIndex        =   42
         Top             =   300
         Width           =   2715
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin Facturar"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3825
         TabIndex        =   41
         Top             =   300
         Value           =   -1  'True
         Width           =   1665
      End
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00BF6624&
      Caption         =   "Corrida"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   915
      Left            =   225
      TabIndex        =   34
      Top             =   6375
      Width           =   5640
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3375
         TabIndex        =   37
         Top             =   225
         Visible         =   0   'False
         Width           =   1365
      End
      Begin VB.OptionButton optTodasCor 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   825
         TabIndex        =   36
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optUnaCor 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   35
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   600
         TabIndex        =   38
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Por Proceso"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   840
      Left            =   225
      TabIndex        =   30
      Top             =   7350
      Width           =   5640
      Begin VB.OptionButton optHasta 
         BackColor       =   &H00BF6624&
         Caption         =   "Hasta el proceso seleccionado"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   33
         Top             =   525
         Value           =   -1  'True
         Width           =   2565
      End
      Begin VB.OptionButton optSolo 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo el proceso seleccionado"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   32
         Top             =   225
         Width           =   2415
      End
      Begin VB.ComboBox cboProceso 
         Height          =   315
         Left            =   2775
         Style           =   2  'Dropdown List
         TabIndex        =   31
         Top             =   375
         Width           =   2640
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Estatus"
      ForeColor       =   &H8000000E&
      Height          =   690
      Left            =   225
      TabIndex        =   26
      Top             =   900
      Width           =   5640
      Begin VB.OptionButton optPedidoSinFacturar 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin Facturar"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3825
         TabIndex        =   29
         Top             =   300
         Value           =   -1  'True
         Width           =   1665
      End
      Begin VB.OptionButton optPedidoFacturado 
         BackColor       =   &H00BF6624&
         Caption         =   "Facturados"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   28
         Top             =   300
         Width           =   1665
      End
      Begin VB.OptionButton optTodosPedidos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos los pedidos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   300
         TabIndex        =   27
         Top             =   300
         Width           =   1665
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Estilo "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   915
      Left            =   225
      TabIndex        =   21
      Top             =   5475
      Width           =   5640
      Begin VB.OptionButton UnEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   24
         Top             =   225
         Width           =   990
      End
      Begin VB.OptionButton TodosEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   825
         TabIndex        =   23
         Top             =   225
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3375
         TabIndex        =   22
         Top             =   225
         Visible         =   0   'False
         Width           =   1365
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   600
         TabIndex        =   25
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   1740
      Left            =   225
      TabIndex        =   12
      Top             =   1575
      Width           =   5640
      Begin VB.OptionButton optRangoProg 
         BackColor       =   &H00BF6624&
         Caption         =   "Rango de programas"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   39
         Top             =   1200
         Width           =   1815
      End
      Begin VB.TextBox txtAl 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3975
         TabIndex        =   20
         Text            =   "9999"
         Top             =   675
         Width           =   1290
      End
      Begin VB.TextBox txtDel 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2400
         TabIndex        =   15
         Text            =   "1"
         Top             =   675
         Width           =   1290
      End
      Begin VB.OptionButton optRangoPedidos 
         BackColor       =   &H00BF6624&
         Caption         =   "Rango de pedidos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   1665
      End
      Begin VB.OptionButton optFechaCap 
         BackColor       =   &H00BF6624&
         Caption         =   "Capturados"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   13
         Top             =   750
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   2400
         TabIndex        =   16
         Top             =   675
         Visible         =   0   'False
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70451201
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   3975
         TabIndex        =   17
         Top             =   675
         Visible         =   0   'False
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70451201
         CurrentDate     =   43539
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3750
         TabIndex        =   19
         Top             =   675
         Width           =   240
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2025
         TabIndex        =   18
         Top             =   750
         Width           =   240
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Vendedores"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   840
      Left            =   225
      TabIndex        =   7
      Top             =   3525
      Width           =   5640
      Begin VB.OptionButton optSoloUnVendedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   10
         Top             =   225
         Width           =   990
      End
      Begin VB.OptionButton optTodosVendedores 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   825
         TabIndex        =   9
         Top             =   225
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.TextBox txtVendedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3375
         TabIndex        =   8
         Top             =   225
         Visible         =   0   'False
         Width           =   1365
      End
      Begin VB.Label lblVendedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   825
         TabIndex        =   11
         Top             =   525
         Visible         =   0   'False
         Width           =   3540
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1125
      Picture         =   "frmRepDetalladoEdoPedido.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   75
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   225
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepDetalladoEdoPedido.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir"
      Top             =   75
      Width           =   735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Clientes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   840
      Left            =   225
      TabIndex        =   0
      Top             =   4500
      Width           =   5640
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3375
         TabIndex        =   3
         Top             =   225
         Visible         =   0   'False
         Width           =   1365
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   825
         TabIndex        =   2
         Top             =   225
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optSoloUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   1
         Top             =   225
         Width           =   990
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   750
         TabIndex        =   4
         Top             =   525
         Visible         =   0   'False
         Width           =   3540
      End
   End
End
Attribute VB_Name = "frmRepDetalladoEdoPedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
    '-- 2020/11/05 Isra  seguir con este reporte
    Dim varFiltro As String, filtroPedido
    Dim rsProcesos As adodb.Recordset
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    Set rsProcesos = New adodb.Recordset
    Dim rsDetallePrs As adodb.Recordset
    Set rsDetallePrs = New adodb.Recordset
    filtroPedido = ""
    arRepDetalladoEdoPedido.Label20 = "Todos los estilos": arRepDetalladoEdoPedido2.Label20 = "Todos los estilos"
    arRepDetalladoEdoPedido.Label21 = "Todos los lotes": arRepDetalladoEdoPedido2.Label21 = "Todos los lotes"
    If optPedidoFacturado.Value = True Then filtroPedido = " where tipo = 1 ": arRepDetalladoEdoPedido.Label21 = "Solo Lotes Facturados": arRepDetalladoEdoPedido2.Label21 = "Solo Lotes Facturados"
    If optPedidoSinFacturar.Value = True Then filtroPedido = " where tipo is null ": arRepDetalladoEdoPedido.Label21 = "Lotes Sin Facturar": arRepDetalladoEdoPedido2.Label21 = "Lotes Sin Facturar"
    If optRangoPedidos = True Then
        If Trim(txtDel.Text) = "" Then MsgBox "ingrese el numero de pedido", vbCritical: Exit Sub
        If Trim(txtAl.Text) = "" Then MsgBox "ingrese el numero de pedido", vbCritical: Exit Sub
        varFiltro = " ep.pedido between " & txtDel.Text & " and " & txtAl.Text & " ": arRepDetalladoEdoPedido.lblParam3.Caption = "Del pedido:   " & txtDel.Text & "     Al pedido: " & txtAl.Text: arRepDetalladoEdoPedido2.lblParam3.Caption = "Del pedido:   " & txtDel.Text & "     Al pedido: " & txtAl.Text
    End If
    'If optRangoPedidos = False And optFechaCap = False Then MsgBox "Seleccione filtro por rango de pedidos o fecha de captura": Exit Sub
    If optRangoPedidos = True Then
        If Trim(txtDel.Text) = "" Or Trim(txtAl.Text) = "" Then MsgBox "ingrese información al rango de pedidos": Exit Sub
    End If
    If optFechaCap = True Then varFiltro = "(ep.fpedido>= '" & FechaFormatoSQL(dtpDel.Value) & "' and ep.fpedido <= '" & FechaFormatoSQL(dtpAl.Value) & "') ": arRepDetalladoEdoPedido.lblParam3.Caption = "Desde: " & dtpDel.Value & "     Al: " & dtpAl.Value: arRepDetalladoEdoPedido2.lblParam3.Caption = "Desde: " & dtpDel.Value & "     Al: " & dtpAl.Value
    If optRangoProg Then
        If Trim(txtDel.Text) = "" Then MsgBox "ingrese el numero de pedido", vbCritical: Exit Sub
        If Trim(txtAl.Text) = "" Then MsgBox "ingrese el numero de pedido", vbCritical: Exit Sub
        varFiltro = " l.programa between " & txtDel.Text & " and " & txtAl.Text & " ": arRepDetalladoEdoPedido.lblParam3.Caption = "Del programa:   " & txtDel.Text & "     Al programa: " & txtAl.Text: arRepDetalladoEdoPedido2.lblParam3.Caption = "Del programa:   " & txtDel.Text & "     Al programa: " & txtAl.Text
    End If
    If optSoloUnVendedor = True Then varFiltro = varFiltro & " and ef.vendedor = " & txtVendedor.Text & " ": arRepDetalladoEdoPedido.lblParam1.Caption = "Vendedor: " & lblVendedor.Caption: arRepDetalladoEdoPedido2.lblParam1.Caption = "Vendedor: " & lblVendedor.Caption Else arRepDetalladoEdoPedido.lblParam1.Caption = "Todos   los   vendedores": arRepDetalladoEdoPedido2.lblParam1.Caption = "Todos   los   vendedores"
    If optSoloUnCte = True Then varFiltro = varFiltro & " and ep.cliente = " & txtCliente.Text & " ": arRepDetalladoEdoPedido.lblParam2.Caption = lblCliente.Caption: arRepDetalladoEdoPedido2.lblParam2.Caption = lblCliente.Caption Else arRepDetalladoEdoPedido.lblParam2.Caption = "Todos   los   clientes": arRepDetalladoEdoPedido2.lblParam2.Caption = "Todos   los   clientes"
    If optUnaCor = True Then varFiltro = varFiltro & " and vwp.cvecorrida = " & txtCorrida
    If UnEst = True Then varFiltro = varFiltro & " and vwp.CveEstilo = " & txtEstilo.Text & "": arRepDetalladoEdoPedido.Label20 = "Solo Estilo " & lblEstilo: arRepDetalladoEdoPedido2.Label20 = "Solo Estilo " & lblEstilo
    If cboProceso.ItemData(cboProceso.ListIndex) <> 0 And optTodosPedidos.Value = False Then
        If optHasta = True Then
            Dim procesoAnterior, proc As Integer
            If cboProceso.Text = "Almacen PT" Then
                proc = cboProceso.ItemData(cboProceso.ListIndex) - 1
            Else
                proc = cboProceso.ItemData(cboProceso.ListIndex)
            End If
            varFiltro = varFiltro & " and (proces = " & proc
            rsProcesos.Open "Select * from asignacionProcesosProd where cveProceso = " & proc, de.cn, adOpenStatic, adLockReadOnly
            If rsProcesos!cveprocesoanterior <> 0 Then
             procesoAnterior = rsProcesos!cveprocesoanterior
             Do While procesoAnterior <> 0
                  varFiltro = varFiltro & " or proces = " & procesoAnterior
                 rsProcesos.Close
                 rsProcesos.Open "Select * from asignacionProcesosProd where cveProceso = " & procesoAnterior, de.cn, adOpenStatic, adLockReadOnly
                 procesoAnterior = rsProcesos!cveprocesoanterior
             Loop
            End If
            If cboProceso.Text <> "Almacen PT" Then
                filtroPedido = filtroPedido & " and almacen = 0" 'and Estatus <> 'X'"
            End If
            varFiltro = varFiltro & " OR proces is null )"
 
        Else
            
            If cboProceso.Text <> "Almacen PT" Then
                varFiltro = varFiltro & " and proces = " & (cboProceso.ListIndex) & " And l.Lote not in (Select lote from InventarioPTPorLotes)"
            Else
                varFiltro = varFiltro & " And l.Lote in (Select lote from InventarioPTPorLotes) And l.Lote not In (Select Lote from detfacturas)"
            End If
        End If
    'rsDetallePrs.Open ""
    End If
    If optTodosPedidos = True Then filtroPedido = " where Estatus <> 'X'"
    Dim var As String
    var = "Select * from " & _
                "(Select Distinct ef.numfactura,ef.serie,df.cantidad, ep.Pedido, ep.Estatus, isnull(ptl.lote, 0) as invLot, l.Lote, '0' as p0, cor.puntoi, cor.puntof,  l.p10,l.P105,l.p11,l.p115,l.p12,l.p125,l.p13,l.p135,l.p14,l.p145,l.p15,l.p155,l.p16,l.p165,l.p17,l.p175,l.p18,l.p185,l.p19,l.p195,l.p20,l.p205,l.p21,l.p215,l.p22,l.p225,l.p23,l.p235,l.p24,l.p245,l.p25,l.p255,l.p26,l.p265,l.p27,l.P275,l.p28,l.p285,l.p29,l.p295,l.p30,l.p305,l.p31,l.p315, isnull(lp.Lote, 0) as alm, isnull(ptl.almacen, 0) as almacen, l.fechalotificacion, isnull(lp.proces, 0) as proces, (case ef.tipo  WHEN 'A' THEN 1 WHEN 'B' then 1 ELSE null END) as tipo, ep.fCaptura,  isnull(lpc.precioA, 0) as precioA, isnull(lpc.precioB, 0) as precioB, ep.fEntrega, ep.fCancela, isnull(df.lote, 0) as lotes, isnull(ef.vendedor, 0) as vendedor, ep.Cliente as cveCliente, cli.Cliente, ep.RazonSocial as cveRazon, " & _
                "rz.RazonSocial as RazonSocial, ep.ReferenciaCte, l.programa, dp.producto, vwp.estilo, vwp.Corrida, vwp.combinacion, vwp.cveEstilo, vwp.cveCombinacion, vwp.cveCorrida, l.TotPrsProgramados as Pares, l.ExistenciaEnProd as Existencia from Lotes l left join (Select Lote, Max(av.cveProceso) as proces, pp.Suela as proceso  from AvancesProd av inner join ProcesosProd pp on av.cveProceso = pp.cveProceso where pp.Suela <> 1 group by av.Lote, pp.Suela) lp on l.Lote =  lp.Lote Left join InventarioPTPorLotes ptl on  l.Lote = ptl.Lote inner join EncPedidos ep on l.Pedido = ep.Pedido left join detFacturas df on l.lote = df.lote " & _
                "left join encfacturas ef on df.numfactura = ef.numfactura and ef.serie=df.Serie inner join RazonesSociales rz on ep.RazonSocial = rz.cveRazonSocial inner join Clientes cli on ep.Cliente = cli.cveCliente " & _
                "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon  inner join vwProductos vwp on dp.Producto = vwp.cveProducto INNER JOIN     Corridas COR ON vwp.cveCorrida = cor.cvecorrida LEFT join ListaPreciosPTPorCte lpc on ep.Cliente = lpc.Cliente and dp.producto = lpc.Producto " & _
                "where " & varFiltro & " group by ef.numfactura,ef.serie,df.cantidad,l.lote, ptl.lote, cor.puntoi, cor.puntof, l.p10,l.P105,l.p11,l.p115,l.p12,l.p125,l.p13,l.p135,l.p14,l.p145,l.p15,l.p155,l.p16,l.p165,l.p17,l.p175,l.p18,l.p185,l.p19,l.p195,l.p20,l.p205,l.p21,l.p215,l.p22,l.p225,l.p23,l.p235,l.p24,l.p245,l.p25,l.p255,l.p26,l.p265,l.p27,l.P275,l.p28,l.p285,l.p29,l.p295,l.p30,l.p305,l.p31,l.p315, lp.Lote, ep.Estatus, l.totprsprogramados, ptl.Almacen, l.ExistenciaEnProd, l.fechalotificacion, lp.proces, l.programa, ep.fCaptura, ep.fEntrega, ef.tipo, ep.fCancela, df.lote, ef.vendedor, dp.producto, ep.Cliente, cli.Cliente, ep.RazonSocial, ep.Pedido, rz.RazonSocial," & _
                "ep.ReferenciaCte , vwp.cveEstilo, lpc.precioA, lpc.precioB, vwp.cveCombinacion, vwp.cveCorrida, vwp.estilo, vwp.Corrida, vwp.combinacion" & _
                " Union " & _
                "(Select Distinct ef.numfactura,ef.serie,df.cantidad, ep.Pedido, ep.Estatus,  isnull(ptl.lote, 0) as invLot,  l.Lote, '0' as p0, cor.puntoi, cor.puntof, l.p10,l.P105,l.p11,l.p115,l.p12,l.p125,l.p13,l.p135,l.p14,l.p145,l.p15,l.p155,l.p16,l.p165,l.p17,l.p175,l.p18,l.p185,l.p19,l.p195,l.p20,l.p205,l.p21,l.p215,l.p22,l.p225,l.p23,l.p235,l.p24,l.p245,l.p25,l.p255,l.p26,l.p265,l.p27,l.P275,l.p28,l.p285,l.p29,l.p295,l.p30,l.p305,l.p31,l.p315, isnull(lp.Lote, 0) as alm, isnull(ptl.almacen, 0) as almacen, l.fechalotificacion, isnull(lp.proces, 0) as proces, (case ef.tipo  WHEN 'A' THEN 1 WHEN 'B' then 1 ELSE null END) as tipo, ep.fCaptura,  isnull(lpc.precioA, 0) as precioA, isnull(lpc.precioB, 0) as precioB, ep.fEntrega, ep.fCancela, isnull(df.lote, 0) as lotes, isnull(ef.vendedor, 0) as vendedor, ep.Cliente as cveCliente, cli.Cliente, ep.RazonSocial as cveRazon, " & _
                "rz.RazonSocial as RazonSocial, ep.ReferenciaCte, l.programa, dp.producto, vwp.estilo, vwp.Corrida, " & _
                "vwp.combinacion, vwp.cveEstilo, vwp.cveCombinacion, vwp.cveCorrida, l.TotPrsProgramados as Pares, " & _
                "l.ExistenciaEnProd as Existencia from Lotes l " & _
                "left join (Select Lote, Max(av.cveProceso) as proces, pp.Suela as proceso from AvancesProd av inner join ProcesosProd pp on av.cveProceso = pp.cveProceso where pp.Suela <> 1 group by av.Lote, pp.Suela) lp on l.Lote =  lp.Lote Left join  InventarioPTPorLotes ptl on  l.Lote = ptl.Lote " & _
                "right outer join EncPedidos ep on l.Pedido = ep.Pedido " & _
                "left join detFacturas df on l.lote = df.lote " & _
                "left join encfacturas ef on df.numfactura = ef.numfactura and ef.serie=df.Serie " & _
                "left join RazonesSociales rz on ep.RazonSocial = rz.cveRazonSocial " & _
                "left join Clientes cli on ep.Cliente = cli.cveCliente " & _
                "left join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
                "left join vwProductos vwp on dp.Producto = vwp.cveProducto INNER JOIN     Corridas COR ON vwp.cveCorrida = cor.cvecorrida " & _
                "LEFT join ListaPreciosPTPorCte lpc on ep.Cliente = lpc.Cliente and dp.producto = lpc.Producto " & _
                "where " & varFiltro & " group by ef.numfactura,ef.serie,df.cantidad,l.lote, ptl.lote, cor.puntoi, cor.puntof, l.p10,l.P105,l.p11,l.p115,l.p12,l.p125,l.p13,l.p135,l.p14,l.p145,l.p15,l.p155,l.p16,l.p165,l.p17,l.p175,l.p18,l.p185,l.p19,l.p195,l.p20,l.p205,l.p21,l.p215,l.p22,l.p225,l.p23,l.p235,l.p24,l.p245,l.p25,l.p255,l.p26,l.p265,l.p27,l.P275,l.p28,l.p285,l.p29,l.p295,l.p30,l.p305,l.p31,l.p315,lp.Lote, ptl.Almacen, ep.Estatus, l.fechalotificacion, l.totprsprogramados, l.ExistenciaEnProd, lp.proces, l.programa, ep.fCaptura, ep.fEntrega, ef.tipo, ep.fCancela, df.lote, ef.vendedor, dp.producto, ep.Cliente, cli.Cliente, ep.RazonSocial, ep.Pedido, rz.RazonSocial," & _
                "ep.ReferenciaCte , vwp.cveEstilo, lpc.precioA, lpc.precioB, vwp.cveCombinacion, vwp.cveCorrida, vwp.estilo, vwp.Corrida, vwp.combinacion))pedidos" & _
                filtroPedido
'               " order by pedido, lote"
    If chkDesgloce = 0 Then
        With arRepDetalladoEdoPedido
            .lblFecImprime = Format(Now, "dd/MMM/yyyy")
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = var & " order by pedido, lote"
            rs.Open "Select proces, (Case proces when 0 then 'Programación' when 1 then 'Entrada a Corte' when 2 then 'Salida de Corte' when 3 then 'Entrada a pespunte' when 4 then 'Salida de pespunte' when 5 then 'Entrada a Montado' when 6 then 'Salida de Adorno' End) as depto, SUM(pares)as pares from (" & var & ") pXd where Lote not in (select lote from InventarioPTPorLotes) and proces in (1, 2, 3, 4, 5, 6, 0) group by proces", de.cn, adOpenStatic, adLockReadOnly
            Dim i As Integer
            For i = 1 To rs.RecordCount
                .Label22.Caption = .Label22 & rs!depto & ":" & Chr(13)
                .Label23.Caption = .Label23 & Format(rs!Pares, "##,##0") & Chr(13)
                rs.MoveNext
            Next i
            .PageSettings.LeftMargin = 350
            .PageSettings.RightMargin = 50
            .PageSettings.TopMargin = 500
            .PageSettings.BottomMargin = 300
                    
            .Show
            
            
        End With
    Else
        With arRepDetalladoEdoPedido2
        .lblFecImprime = Format(Now, "dd/MMM/yyyy")
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = var & " order by pedido, lote"
        rs.Open "Select proces, (Case proces when 0 then 'Programación' when 1 then 'Entrada a Corte' when 2 then 'Salida de Corte' when 3 then 'Entrada a pespunte' when 4 then 'Salida de pespunte' when 5 then 'Entrada a Montado' when 6 then 'Salida de Adorno' End) as depto, SUM(pares)as pares from (" & var & ") pXd where Lote not in (select lote from InventarioPTPorLotes) and proces in (1, 2, 3, 4, 5, 6, 0) group by proces", de.cn, adOpenStatic, adLockReadOnly
        Dim j As Integer
        For j = 1 To rs.RecordCount
            .Label22.Caption = .Label22 & rs!depto & ":" & Chr(13)
            .Label23.Caption = .Label23 & Format(rs!Pares, "##,##0") & Chr(13)
            rs.MoveNext
        Next j
        .PageSettings.LeftMargin = 350
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 500
        .PageSettings.BottomMargin = 300
                
        .Show
    End With
    End If
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub LlenaProceso()
    Dim rsProc As adodb.Recordset
    Set rsProc = New adodb.Recordset
    Dim ultProceso As Integer
    Dim i

    rsProc.Open "select pp.cveProceso, pp.Proceso, ap.cveProcesoAnterior, Suela from ProcesosProd pp inner join AsignacionProcesosProd ap on pp.cveProceso = ap.cveProceso where suela <> 1 order by cveProcesoAnterior", de.cn, adOpenKeyset, adLockReadOnly
    cboProceso.Clear

    With cboProceso
        .AddItem "Todos los procesos"
        .ItemData(.NewIndex) = 0
        cboProceso.ListIndex = 0
        If rsProc.RecordCount > 0 Then
            rsProc.MoveFirst
            Do While Not rsProc.EOF
                .AddItem rsProc!proceso
                .ItemData(.NewIndex) = rsProc!cveproceso
                ultProceso = Val(rsProc!cveproceso) + 1
                rsProc.MoveNext
            Loop
        .AddItem "Almacen PT"
        .ItemData(.NewIndex) = ultProceso
        End If
    End With
End Sub

Private Sub Form_Load()
    LlenaProceso
    dtpDel.Value = Now
    dtpAl.Value = Now
End Sub

Private Sub Label2_Click()

End Sub

Private Sub optFechaCap_Click()
    txtDel.Visible = False
    txtAl.Visible = False
    dtpAl.Visible = True
    dtpDel.Visible = True
End Sub

Private Sub optPedidoFacturado_Click()
    Frame6.Visible = False
End Sub

Private Sub optPedidoSinFacturar_Click()
    Frame6.Visible = True
End Sub

Private Sub optRangoPedidos_Click()
    txtDel.Visible = True
    txtAl.Visible = True
    dtpAl.Visible = False
    dtpDel.Visible = False
End Sub

Private Sub optRangoProg_Click()
    txtAl = ""
    txtDel = ""
    txtDel.Visible = True
    txtAl.Visible = True
    dtpAl.Visible = False
    dtpDel.Visible = False
End Sub

Private Sub optSoloUnCte_Click()
    txtCliente.Visible = True
    txtCliente = ""
    lblCliente.Visible = True
    txtCliente.SetFocus
End Sub

Private Sub optSoloUnVendedor_Click()
    txtVendedor.Visible = True
    txtVendedor = ""
    lblVendedor.Visible = True
    txtVendedor.SetFocus
End Sub

Private Sub optTodasCor_Click()
    txtCorrida.Visible = False
    lblCorrida.Visible = False
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodosPedidos_Click()
    Frame6.Visible = False
End Sub

Private Sub optTodosVendedores_Click()
    txtVendedor.Visible = False
    txtVendedor.Visible = False
End Sub

Private Sub optUnaCor_Click()
    txtCorrida.Visible = True
    lblCorrida.Visible = True
End Sub

Private Sub TodosEst_Click()
    txtEstilo.Visible = False
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        btnImprimir.SetFocus: Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Change()
    lblCorrida = ""
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtCorrida) <> "" Then
        txtCorrida_Validate True
        Exit Sub
    ElseIf KeyAscii = 13 And Trim(txtCorrida) = "" Then
        varAyudaCatalogo = "Corridas"
        frmAyudaCatalogos.Show 1
        txtCorrida = varcveAyuda
        lblCorrida = varDescAyuda
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    rs.Open "Select * from corridas where cveCorrida = " & txtCorrida, de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "La corrida no existe", vbCritical: txtCorrida.SetFocus: Exit Sub
    lblCorrida = rs!Corrida
End Sub

Private Sub txtDel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtDel) <> "" Then txtAl.SetFocus
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
            lblEstilo = varDescAyuda
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVendedor_Change()
    lblVendedor = ""
End Sub

Private Sub txtVendedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtVendedor) = "" Then
            varAyudaCatalogo = "Vendedores"
            frmAyudaCatalogos.Show 1
            txtVendedor = varcveAyuda
        End If
        
        txtVendedor_Validate True
        btnImprimir.SetFocus: Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVendedor_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtVendedor) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from vendedores where cvevendedor = " & Val(txtVendedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVendedor = rs!cvevendedor
        lblVendedor = rs!vendedor
    Else
        MsgBox "No existe vendedor con la clave indicada", vbCritical, "Mensaje"
        txtVendedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub UnEst_Click()
    txtEstilo.Visible = True
End Sub
