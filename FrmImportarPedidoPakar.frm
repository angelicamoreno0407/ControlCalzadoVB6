VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmImportarPedidoPakar 
   BackColor       =   &H00BF6624&
   Caption         =   "Importar pedido"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   17685
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   17685
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1575
      MaskColor       =   &H8000000D&
      Picture         =   "FrmImportarPedidoPakar.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnLimpiarDatosPakar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Limpiar datos"
      Height          =   315
      Left            =   15375
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   450
      Width           =   1440
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   315
      Left            =   1650
      TabIndex        =   27
      Top             =   4125
      Width           =   5865
   End
   Begin VB.TextBox txtPedido 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   1200
      TabIndex        =   25
      Top             =   975
      Width           =   1935
   End
   Begin VB.TextBox txtTienda 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1710
      TabIndex        =   22
      Top             =   3690
      Width           =   3495
   End
   Begin VB.CommandButton btnProcesar 
      BackColor       =   &H00FFFF80&
      Caption         =   "PROCESAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   5175
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   5175
      Width           =   2415
   End
   Begin VB.TextBox txtRazonSocial 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1710
      TabIndex        =   17
      Top             =   2880
      Width           =   855
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   2625
      Picture         =   "FrmImportarPedidoPakar.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   0
      Picture         =   "FrmImportarPedidoPakar.frx":0DE5
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   0
      Width           =   735
   End
   Begin MSComCtl2.DTPicker dtpPedido 
      Height          =   330
      Left            =   1635
      TabIndex        =   12
      Top             =   1455
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   582
      _Version        =   393216
      Format          =   17039361
      CurrentDate     =   43868
   End
   Begin VB.TextBox txtReferencia 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1710
      TabIndex        =   9
      Top             =   3300
      Width           =   3495
   End
   Begin VB.TextBox txtTotalPares 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1830
      TabIndex        =   7
      Top             =   4500
      Width           =   975
   End
   Begin VB.TextBox txtCliente 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1710
      TabIndex        =   6
      Top             =   2475
      Width           =   855
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   720
      Picture         =   "FrmImportarPedidoPakar.frx":16AF
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   855
   End
   Begin FPSpreadADO.fpSpread sprPedidopakar 
      Height          =   5085
      Left            =   7650
      TabIndex        =   0
      Top             =   825
      Width           =   9405
      _Version        =   524288
      _ExtentX        =   16589
      _ExtentY        =   8969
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
      MaxCols         =   7
      MaxRows         =   1000
      SpreadDesigner  =   "FrmImportarPedidoPakar.frx":1C9A
   End
   Begin MSComCtl2.DTPicker dtpEntrega 
      Height          =   330
      Left            =   1635
      TabIndex        =   13
      Top             =   1935
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   582
      _Version        =   393216
      Format          =   17039361
      CurrentDate     =   43868
   End
   Begin FPSpreadADO.fpSpread sprDetalle 
      Height          =   3315
      Left            =   150
      TabIndex        =   20
      Top             =   6000
      Width           =   16905
      _Version        =   524288
      _ExtentX        =   29819
      _ExtentY        =   5847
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
      MaxCols         =   57
      MaxRows         =   1
      SpreadDesigner  =   "FrmImportarPedidoPakar.frx":22F0
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   3450
      TabIndex        =   26
      Top             =   0
      Width           =   2775
   End
   Begin VB.Label lblEstatus 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   6600
      TabIndex        =   24
      Top             =   0
      Width           =   2775
   End
   Begin VB.Label Label9 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Tienda:"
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
      Height          =   255
      Left            =   270
      TabIndex        =   23
      Top             =   3810
      Width           =   795
   End
   Begin VB.Label lblRazonSocial 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2625
      TabIndex        =   19
      Top             =   2880
      Width           =   4935
   End
   Begin VB.Label Label8 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Razon social:"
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
      Height          =   255
      Left            =   270
      TabIndex        =   18
      Top             =   3000
      Width           =   1320
   End
   Begin VB.Label lblCliente 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   2550
      TabIndex        =   14
      Top             =   2475
      Width           =   4935
   End
   Begin VB.Label Label7 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha pedido"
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
      Height          =   255
      Left            =   270
      TabIndex        =   11
      Top             =   1500
      Width           =   1695
   End
   Begin VB.Label Label6 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha entrega"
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
      Height          =   255
      Left            =   270
      TabIndex        =   10
      Top             =   1980
      Width           =   1695
   End
   Begin VB.Label Label5 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Referencia:"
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
      Height          =   225
      Left            =   270
      TabIndex        =   8
      Top             =   3405
      Width           =   1020
   End
   Begin VB.Label Label4 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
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
      Height          =   330
      Left            =   270
      TabIndex        =   5
      Top             =   4215
      Width           =   1395
   End
   Begin VB.Label Label3 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Pares a capturar:"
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
      Height          =   255
      Left            =   270
      TabIndex        =   4
      Top             =   4575
      Width           =   1545
   End
   Begin VB.Label Label2 
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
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
      Height          =   255
      Left            =   270
      TabIndex        =   3
      Top             =   2595
      Width           =   795
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00BF6624&
      BackStyle       =   0  'Transparent
      Caption         =   "Pedido:"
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
      Height          =   255
      Left            =   285
      TabIndex        =   2
      Top             =   1110
      Width           =   690
   End
End
Attribute VB_Name = "FrmImportarPedidoPakar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varPunto As Integer
Dim varPuntoSistema As Integer
Dim rsNavega  As ADODB.Recordset

Private Sub OcultaColumnas()
    Dim r As Integer
    Dim c As Integer
    Dim varOculta  As Boolean
    
    With sprDetalle
        If .MaxRows <= 0 Then Exit Sub
        
        For c = 12 To .MaxCols - 3
            .Col = c
            varOculta = True
            For r = 1 To .MaxRows
                .Row = r
                If Val(.Text) > 0 Then varOculta = False
            Next
            
            If varOculta Then .ColWidth(c) = 0 Else .ColWidth(c) = 4
        Next
    End With
End Sub

Private Sub limpiaObjetos()
    Dim c As Double
    
    lblIndica = "NUEVO"
    
    txtCliente = ""
    
    lblEstatus = ""
    sprDetalle.MaxRows = 0
    sprPedidopakar.MaxRows = 0
    sprPedidopakar.MaxRows = 1000
    txtObservaciones = ""
    txtTotalPares = ""
    txtReferencia = ""
    txtTienda = ""

    dtpPedido.Value = Date
    dtpEntrega.Value = Date
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Dim rsDet As ADODB.Recordset
    Dim rsPedido As ADODB.Recordset
    
    Dim r As Integer
    Dim c As Integer
    
    Set rs = New ADODB.Recordset
    Set rsDet = New ADODB.Recordset
    Set rsPedido = New ADODB.Recordset
    
    txtCliente = ""
    txtReferencia = ""
    txtTienda = ""
    txtObservaciones = ""
    txtTotalPares = ""
    
    sprDetalle.MaxRows = 0
    sprPedidopakar.MaxRows = 0
    
    ''muestro los datos del pedido pakar
    If txtPedido = "" Then MsgBox "Indique el pedido.", vbCritical, "Mensaje": txtPedido.SetFocus: Exit Sub
    
    rsPedido.Open "select p.*, e.referenciacte as oc, c.cveCliente, c.Cliente, e.fpedido, e.fentrega, e.estatus, e.observaciones, e.motivocancela, e.fcancela, rz.cverazonsocial, rz.razonsocial, p.tiendapakar " & _
        "from pedidospakar p " & _
        "inner join encpedidos e on p.pedido = e.pedido " & _
        "inner join clientes c on e.cliente = c.cveCliente " & _
        "inner join razonessociales rz on e.cliente = rz.cliente and e.razonsocial = rz.cverazonsocial " & _
        "where p.pedido = " & Val(txtPedido), de.cn, adOpenKeyset, adLockReadOnly
        
    If rsPedido.RecordCount > 0 Then
        rsPedido.MoveFirst
            
        ' llena encabezado
        lblIndica = "CONSULTA"
            
        If rsPedido!Estatus = "A" Then lblEstatus = "ACTIVO": lblEstatus.ForeColor = vbWhite
        If rsPedido!Estatus = "X" Then lblEstatus = "CANCELADO": lblEstatus.ForeColor = vbYellow
        txtCliente = rsPedido!cvecliente
        lblCliente = rsPedido!cliente
        
        txtRazonSocial = rsPedido!CveRazonSocial
        lblRazonSocial = rsPedido!RazonSocial
        
        dtpPedido.Value = rsPedido!fpedido
        dtpEntrega.Value = rsPedido!FEntrega
        txtReferencia = rsPedido!oc
        txtTienda = rsPedido!tiendapakar
        txtObservaciones = rsPedido!OBServaciones
                
        ' llena grid de datos de impotación de pakar
        With sprPedidopakar
            .MaxRows = rsPedido.RecordCount
            r = 1
            Do While Not rsPedido.EOF
                .Row = r
                .Col = 1: .Text = rsPedido!marca
                .Col = 2: .Text = rsPedido!FechaDeentrega
                .Col = 3: .Text = rsPedido!odc
                .Col = 4: .Text = rsPedido!llave
                .Col = 5: .Text = rsPedido!talla
                .Col = 6: .Text = rsPedido!Cantidad
                .Col = 7: .Text = Format(rsPedido!Costo, "#,#0.00")

                rsPedido.MoveNext
                r = r + 1
            Loop
        End With
            
        ' llena grid con el detalle como se guardó en detpedidos
        rsDet.Open "select d.pedido, d.renglon, d.pedcte, d.tiendacte, d.producto, e.estilo, isnull(eec.estilocte, '') as estilocte, co.cvecorrida, co.corrida, c.cvecombinacion, c.combinacion, isnull(ecc.combinacioncte, '') as combinacioncte, d.p10, d.p105, d.p11, d.p115, d.p12, d.p125, d.p13, d.p135, d.p14, d.p145, d.p15, d.p155, d.p16, d.p165, d.p17, d.p175, d.p18, d.p185, d.p19, d.p195, d.p20, d.p205, d.p21, d.p215, d.p22, d.p225, d.p23, d.p235, d.p24, d.p245, d.p25, d.p255, d.p26, d.p265, d.p27, d.p275, d.p28, d.p285, d.p29, d.p295, d.p30, d.p305, d.p31, d.p315, d.totprsren, d.estatus, d.obsren " & _
            "from detpedidos d " & _
            "inner join productos p on d.producto = p.cveproducto " & _
            "inner join corridas co on p.corrida = co.cvecorrida " & _
            "inner join estilos e on p.estilo = e.cveestilo " & _
            "inner join combinaciones c on p.combinacion = c.cvecombinacion " & _
            "left join EquivalenciaEstilosCtes eec on p.estilo = eec.estilo and eec.cliente = " & Val(txtCliente) & _
            "left join EquivalenciasCombCtes ecc on p.combinacion = ecc.combinacion and ecc.cliente = " & Val(txtCliente) & _
            " Where d.pedido =  " & Val(txtPedido) & _
            " order by d.pedido, d.renglon", de.cn, adOpenKeyset, adLockReadOnly
                
        If rsDet.RecordCount > 0 Then
            rsDet.MoveFirst
            With sprDetalle
                .MaxRows = rsDet.RecordCount
                r = 1
                Do While Not rsDet.EOF
                    .Row = r
                    .Col = 1: .Text = rsDet!renglon
                    .Col = 2: .Text = rsDet!PedCte
                    .Col = 3: .Text = rsDet!tiendacte
                    .Col = 4: .Text = rsDet!producto
                    .Col = 5: .Text = rsDet!Estilo
                    .Col = 6: .Text = rsDet!estilocte
                    .Col = 7: .Text = rsDet!cvecorrida
                    .Col = 8: .Text = rsDet!Corrida
                    .Col = 9: .Text = rsDet!cvecombinacion
                    .Col = 10: .Text = rsDet!Combinacion
                    .Col = 11: .Text = rsDet!CombinacionCte
                    
                    .Col = 12: If rsDet!p10 > 0 Then .Text = rsDet!p10 Else .Text = ""
                    .Col = 13: If rsDet!p105 > 0 Then .Text = rsDet!p105 Else .Text = ""
                    .Col = 14: If rsDet!p11 > 0 Then .Text = rsDet!p11 Else .Text = ""
                    .Col = 15: If rsDet!p115 > 0 Then .Text = rsDet!p115 Else .Text = ""
                
                    .Col = 16: If rsDet!p12 > 0 Then .Text = rsDet!p12 Else .Text = ""
                    .Col = 17: If rsDet!p125 > 0 Then .Text = rsDet!p125 Else .Text = ""
                    .Col = 18: If rsDet!p13 > 0 Then .Text = rsDet!p13 Else .Text = ""
                    .Col = 19: If rsDet!p135 > 0 Then .Text = rsDet!p135 Else .Text = ""
                    .Col = 20: If rsDet!p14 > 0 Then .Text = rsDet!p14 Else .Text = ""
                    .Col = 21: If rsDet!p145 > 0 Then .Text = rsDet!p145 Else .Text = ""
                    .Col = 22: If rsDet!p15 > 0 Then .Text = rsDet!p15 Else .Text = ""
                    .Col = 23: If rsDet!p155 > 0 Then .Text = rsDet!p155 Else .Text = ""
                    .Col = 24: If rsDet!p16 > 0 Then .Text = rsDet!p16 Else .Text = ""
                    .Col = 25: If rsDet!p165 > 0 Then .Text = rsDet!p165 Else .Text = ""
                    .Col = 26: If rsDet!p17 > 0 Then .Text = rsDet!p17 Else .Text = ""
                    .Col = 27: If rsDet!p175 > 0 Then .Text = rsDet!p175 Else .Text = ""
                    .Col = 28: If rsDet!p18 > 0 Then .Text = rsDet!p18 Else .Text = ""
                    .Col = 29: If rsDet!p185 > 0 Then .Text = rsDet!p185 Else .Text = ""
                    .Col = 30: If rsDet!p19 > 0 Then .Text = rsDet!p19 Else .Text = ""
                    .Col = 31: If rsDet!p195 > 0 Then .Text = rsDet!p195 Else .Text = ""
                    .Col = 32: If rsDet!p20 > 0 Then .Text = rsDet!p20 Else .Text = ""
                    .Col = 33: If rsDet!p205 > 0 Then .Text = rsDet!p205 Else .Text = ""
                    .Col = 34: If rsDet!p21 > 0 Then .Text = rsDet!p21 Else .Text = ""
                    .Col = 35: If rsDet!p215 > 0 Then .Text = rsDet!p215 Else .Text = ""
                    .Col = 36: If rsDet!p22 > 0 Then .Text = rsDet!p22 Else .Text = ""
                    .Col = 37: If rsDet!p225 > 0 Then .Text = rsDet!p225 Else .Text = ""
                    .Col = 38: If rsDet!p23 > 0 Then .Text = rsDet!p23 Else .Text = ""
                    .Col = 39: If rsDet!p235 > 0 Then .Text = rsDet!p235 Else .Text = ""
                    .Col = 40: If rsDet!p24 > 0 Then .Text = rsDet!p24 Else .Text = ""
                    .Col = 41: If rsDet!p245 > 0 Then .Text = rsDet!p245 Else .Text = ""
                    .Col = 42: If rsDet!p25 > 0 Then .Text = rsDet!p25 Else .Text = ""
                    .Col = 43: If rsDet!p255 > 0 Then .Text = rsDet!p255 Else .Text = ""
                    .Col = 44: If rsDet!p26 > 0 Then .Text = rsDet!p26 Else .Text = ""
                    .Col = 45: If rsDet!p265 > 0 Then .Text = rsDet!p265 Else .Text = ""
                    .Col = 46: If rsDet!p27 > 0 Then .Text = rsDet!p27 Else .Text = ""
                    .Col = 47: If rsDet!p275 > 0 Then .Text = rsDet!p275 Else .Text = ""
                    .Col = 48: If rsDet!p28 > 0 Then .Text = rsDet!p28 Else .Text = ""
                    .Col = 49: If rsDet!p285 > 0 Then .Text = rsDet!p285 Else .Text = ""
                    .Col = 50: If rsDet!p29 > 0 Then .Text = rsDet!p29 Else .Text = ""
                    .Col = 51: If rsDet!p295 > 0 Then .Text = rsDet!p295 Else .Text = ""
                    .Col = 52: If rsDet!p30 > 0 Then .Text = rsDet!p30 Else .Text = ""
                    .Col = 53: If rsDet!p305 > 0 Then .Text = rsDet!p305 Else .Text = ""
                    .Col = 54: If rsDet!p31 > 0 Then .Text = rsDet!p31 Else .Text = ""
                    .Col = 55: If rsDet!p315 > 0 Then .Text = rsDet!p315 Else .Text = ""
                
                    .Col = 56: .Text = rsDet!totprsren
                    .Col = 57: .Text = rsDet!obsren
                
                    If rsDet!Estatus = "X" Then
                        For c = 1 To .MaxCols   ' COLUMNAS
                           .Col = c
                           .BackColor = RGB(245, 126, 31)
                        Next
                    End If
                    
                    rsDet.MoveNext
                    r = r + 1
                Loop
            End With
        End If
    Else
        MsgBox "Este pedido no pertenece a Pakar o no existe.", vbCritical, "Mensaje"
    End If
    
    OcultaColumnas
End Sub

Private Sub TraerPunto()
    If varPunto = 100 Then varPuntoSistema = 10
    If varPunto = 105 Then varPuntoSistema = 10.5
    If varPunto = 110 Then varPuntoSistema = 11
    If varPunto = 115 Then varPuntoSistema = 11.5
    If varPunto = 120 Then varPuntoSistema = 12
    If varPunto = 125 Then varPuntoSistema = 12.5
    If varPunto = 130 Then varPuntoSistema = 13
    If varPunto = 135 Then varPuntoSistema = 13.5
    If varPunto = 140 Then varPuntoSistema = 14
    If varPunto = 145 Then varPuntoSistema = 14.5
    If varPunto = 150 Then varPuntoSistema = 15
    If varPunto = 155 Then varPuntoSistema = 15.5
    If varPunto = 160 Then varPuntoSistema = 16
    If varPunto = 165 Then varPuntoSistema = 16.5
    If varPunto = 170 Then varPuntoSistema = 17
    If varPunto = 175 Then varPuntoSistema = 17.5
    If varPunto = 180 Then varPuntoSistema = 18
    If varPunto = 185 Then varPuntoSistema = 18.5
    If varPunto = 190 Then varPuntoSistema = 19
    If varPunto = 195 Then varPuntoSistema = 19.5
    If varPunto = 200 Then varPuntoSistema = 20
    If varPunto = 205 Then varPuntoSistema = 20.5
    If varPunto = 210 Then varPuntoSistema = 21
    If varPunto = 215 Then varPuntoSistema = 21.5
    If varPunto = 220 Then varPuntoSistema = 22
    If varPunto = 225 Then varPuntoSistema = 22.5
    If varPunto = 230 Then varPuntoSistema = 23
    If varPunto = 235 Then varPuntoSistema = 23.5
    If varPunto = 240 Then varPuntoSistema = 24
    If varPunto = 245 Then varPuntoSistema = 24.5
    If varPunto = 250 Then varPuntoSistema = 25
    If varPunto = 255 Then varPuntoSistema = 25.5
    If varPunto = 260 Then varPuntoSistema = 26
    If varPunto = 265 Then varPuntoSistema = 26.5
    If varPunto = 270 Then varPuntoSistema = 27
    If varPunto = 275 Then varPuntoSistema = 27.5
    If varPunto = 280 Then varPuntoSistema = 28
    If varPunto = 285 Then varPuntoSistema = 28.5
    If varPunto = 290 Then varPuntoSistema = 29
    If varPunto = 295 Then varPuntoSistema = 29.5
    If varPunto = 300 Then varPuntoSistema = 30
    If varPunto = 305 Then varPuntoSistema = 30.5
    If varPunto = 310 Then varPuntoSistema = 30
    If varPunto = 315 Then varPuntoSistema = 30.5
    
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    Dim Costo As Double
    varTrans = False
    
    Dim valores As String
    Dim contador As Integer
    Dim i As Integer
    Dim varTotPares As Double
    
    Dim r As Double
    Dim rs As ADODB.Recordset
    Dim varCadena As String
    Set rs = New ADODB.Recordset
    
    Dim rsFolio As ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    
    
    valores = ""
    varCadena = ""
    
    
    If lblIndica = "CONSULTA" Then MsgBox "Pedido en modo de consulta, no se puede modificar", vbCritical, "Mensaje": Exit Sub
    If Trim(txtCliente) = "" Then MsgBox "Indique un cliente", vbCritical, "Error": Me.txtCliente.SetFocus: Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique una razon social", vbCritical, "Error": Me.txtTotalPares.SetFocus: Exit Sub
    If Trim(txtReferencia) = "" Then MsgBox "Indique una referencia", vbCritical, "Error": Me.txtReferencia.SetFocus: Exit Sub
    If Trim(txtTotalPares) = "" Or Val(Format(txtTotalPares, "#0")) <= 0 Then MsgBox "Indique el numero de pares a capturar", vbCritical, "Proceso cancelado": txtTotalPares.SetFocus: Exit Sub
    If sprDetalle.MaxRows <= 0 Then MsgBox "No existen datos para guardar. Debe procesar la información.", vbCritical, "Proceso cancelado": Exit Sub
    
    ' valida la suma de los pares del detalle contra el total de pares deseados en el txttotalpares
    With sprDetalle
        For r = 1 To .MaxRows
            .Col = 56
            .Row = r
            
            varTotPares = varTotPares + Val(Format(.Text, "#0"))
        Next
        
        If varTotPares <> Val(Format(txtTotalPares, "#0")) Then MsgBox "No coincide el total de pares en el detalle del pedido contra el total de pares indicado. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
    End With
    
    de.cn.BeginTrans
    varTrans = True
    
    ' 2020/05/22 Isra.  Verifican que no se repita la referencia con la de algún pedido previo
    rs.Open "SELECT * FROM EncPedidos WHERE cliente = " & Val(txtCliente) & " and ReferenciaCte = '" & Trim(txtReferencia) & "' AND estatus='A'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "Ya exite un pedido con la referencia " & Trim(txtReferencia) & "  para el cliente indicado. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    rs.Close
    
    ' obtienen el siguiente folio del pedido
    rsFolio.Open "SELECT isnull(MAX(Pedido),0) + 1 As foliopedido FROM encPedidos", de.cn, adOpenKeyset, adLockReadOnly
      
    ' 2020/05/25  OJO.   Isra. Checar con Luis para que hacen el siguiente ciclo a sprpedidopakar ya que al parece es un encabezado del pedido de pakar pero si asi fuera no entiendo para que el ciclo si los encabezados son solo un registro.
    With sprPedidopakar
        .Row = 1
        .Col = 3
        If Trim(.Text) = "" Then MsgBox "Asegurese de no dejar filas vacias", vbExclamation, "Proceso cancelado": Exit Sub
        For i = 1 To .MaxRows
            .Row = i
            .Col = 6
            If Val(Format(.Text, "#0")) > 0 Then
                 .Col = 3
                 If Not Trim(txtReferencia) = Trim(.Text) Then MsgBox "Asegurese de que la referencia sea igual a la orden de compra que estas capturando", vbCritical, "Proceso cancelado": de.cn.RollbackTrans: Exit Sub
                 
                 .Col = 1
                 valores = "('" & .Value & "'"
                .Col = 2
                 valores = valores & ", '" & FechaFormatoSQL(.Text) & "', '" & Trim(Me.txtReferencia) & "', '" & Trim(txtTienda) & "'"
    
                 .Col = 4
                 valores = valores & ", '" & .Value & "',"
                 .Col = 5
                 valores = valores & "'" & .Value & "',"
                 .Col = 6
                 valores = valores & "'" & .Value & "',"
                 .Col = 7
                 valores = valores & "'" & Val(.Value) & "',"
                 valores = valores & "'A'," & rsFolio!foliopedido & ")"
                 '.Col = 3
                 '.Row = i + 1
                 'contador = contador + 1
                 'If Trim(.Value = "") Then Exit For Else valores = valores & " ,"
                 
                 de.cn.Execute "INSERT INTO PedidosPakar VALUES " & valores
            End If
        Next
    End With
   ' If Not contador = Val(Me.txtCapturas) Then MsgBox "El numero de registros no coincide con los introducidos", vbCritical, "Proceso cancelado": de.cn.RollbackTrans: Exit Sub
    
    If valores = "" Then MsgBox "No hay datos para guardar", vbExclamation, "Proceso cancelado": de.cn.RollbackTrans: Exit Sub
    
        
    de.cn.Execute "INSERT INTO EncPedidos " & _
    "VALUES(" & rsFolio!foliopedido & ", " & Val(Me.txtCliente) & "," & Val(Me.txtRazonSocial) & ",'" & (FechaFormatoSQL(dtpPedido.Value)) & "','" & FechaFormatoSQL(dtpEntrega.Value) & "'" & _
    ",'" & Trim(Me.txtReferencia) & "','A','" & Me.txtObservaciones & "',''," & varUsuario & "" & _
    ",'" & FechaServidor & "',0,'20010101',0,'20010101', 0)"
    
    'de.cn.Execute "INSERT INTO PedidosPakar VALUES " & valores
    
    With sprDetalle
            For r = 1 To .MaxRows
                .Row = r
                
                varCadena = rsFolio!foliopedido & ", " & r & ", 'NO', 0, 'NO'"                                ' PEDIDO Y RENGLÓN, lote y lotetemp en cero
                .Col = 2: varCadena = varCadena & ", '" & Trim(.Text) & "'"     ' ped. cte.
                .Col = 3: varCadena = varCadena & ", '" & Trim(.Text) & "'"     ' tienda cte
                
                .Col = 4: varCadena = varCadena & ", " & Trim(.Text)            ' producto
                
                varCadena = varCadena & ", 'A'"                           ' estatus
                
                ' distribución
                .Col = 12: varCadena = varCadena & ", " & Val(.Text)            ' 10
                .Col = 13: varCadena = varCadena & ", " & Val(.Text)
                .Col = 14: varCadena = varCadena & ", " & Val(.Text)
                .Col = 15: varCadena = varCadena & ", " & Val(.Text)
                .Col = 16: varCadena = varCadena & ", " & Val(.Text)
                .Col = 17: varCadena = varCadena & ", " & Val(.Text)
                .Col = 18: varCadena = varCadena & ", " & Val(.Text)
                .Col = 19: varCadena = varCadena & ", " & Val(.Text)
                .Col = 20: varCadena = varCadena & ", " & Val(.Text)
                .Col = 21: varCadena = varCadena & ", " & Val(.Text)
                .Col = 22: varCadena = varCadena & ", " & Val(.Text)            ' 15
                .Col = 23: varCadena = varCadena & ", " & Val(.Text)
                .Col = 24: varCadena = varCadena & ", " & Val(.Text)
                .Col = 25: varCadena = varCadena & ", " & Val(.Text)
                .Col = 26: varCadena = varCadena & ", " & Val(.Text)
                .Col = 27: varCadena = varCadena & ", " & Val(.Text)
                .Col = 28: varCadena = varCadena & ", " & Val(.Text)
                .Col = 29: varCadena = varCadena & ", " & Val(.Text)
                .Col = 30: varCadena = varCadena & ", " & Val(.Text)
                .Col = 31: varCadena = varCadena & ", " & Val(.Text)
                .Col = 32: varCadena = varCadena & ", " & Val(.Text)            ' 20
                .Col = 33: varCadena = varCadena & ", " & Val(.Text)
                .Col = 34: varCadena = varCadena & ", " & Val(.Text)
                .Col = 35: varCadena = varCadena & ", " & Val(.Text)
                .Col = 36: varCadena = varCadena & ", " & Val(.Text)
                .Col = 37: varCadena = varCadena & ", " & Val(.Text)
                .Col = 38: varCadena = varCadena & ", " & Val(.Text)
                .Col = 39: varCadena = varCadena & ", " & Val(.Text)
                .Col = 40: varCadena = varCadena & ", " & Val(.Text)
                .Col = 41: varCadena = varCadena & ", " & Val(.Text)
                .Col = 42: varCadena = varCadena & ", " & Val(.Text)            '25
                .Col = 43: varCadena = varCadena & ", " & Val(.Text)
                .Col = 44: varCadena = varCadena & ", " & Val(.Text)
                .Col = 45: varCadena = varCadena & ", " & Val(.Text)
                .Col = 46: varCadena = varCadena & ", " & Val(.Text)
                .Col = 47: varCadena = varCadena & ", " & Val(.Text)
                .Col = 48: varCadena = varCadena & ", " & Val(.Text)
                .Col = 49: varCadena = varCadena & ", " & Val(.Text)
                .Col = 50: varCadena = varCadena & ", " & Val(.Text)
                .Col = 51: varCadena = varCadena & ", " & Val(.Text)
                .Col = 52: varCadena = varCadena & ", " & Val(.Text)            ' 30
                .Col = 53: varCadena = varCadena & ", " & Val(.Text)
                .Col = 54: varCadena = varCadena & ", " & Val(.Text)
                .Col = 55: varCadena = varCadena & ", " & Val(.Text)            ' 31.5
                .Col = 56: varCadena = varCadena & ", " & Val(.Text)            ' Tot ren
                .Col = 57: varCadena = varCadena & ", '" & Trim(.Text) & "'"
                
                de.cn.Execute "insert into detpedidos values ( " & varCadena & ")"
            Next
            
            de.cn.CommitTrans
            varTrans = False
            
            rsNavega.Requery
            rsNavega.MoveLast
            
            MsgBox "Pedido almacenado correctamente con el folio : " & rsFolio!foliopedido, vbInformation, "Mensaje"
            
            txtPedido = rsFolio!foliopedido
            MuestraDatos
            btnImprimir_Click
            
            'txtPedido.SetFocus
        End With
       Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    If Trim(txtPedido) = "" Then MsgBox "Indique el pedido", vbCritical, "Mensaje": Exit Sub

    With arPedido
        '.adoDatos.ConnectionString = varConexion
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select e.pedido, cte.cveCliente, cte.Cliente, e.fpedido, e.fentrega, e.referenciacte, e.observaciones, d.renglon, es.estilo, c.cvecorrida, c.corrida, co.cvecombinacion, co.combinacion, d.p10, d.p105, d.p11, d.p115, d.p12, d.p125, d.p13, d.p135, d.p14, d.p145, d.p15, d.p155, d.p16, d.p165, d.p17, d.p175, d.p18, d.p185, d.p19, d.p195, d.p20, d.p205, d.p21, d.p215, d.p22, d.p225, d.p23, d.p235, d.p24, d.p245, d.p25, d.p255, d.p26, d.p265, d.p27, d.p275, d.p28, d.p285, d.p29, d.p295, d.p30, d.p305, d.p31,d.p315, d.totprsren, d.obsRen, d.pedcte, d.tiendacte, ee.estilocte, rz.cverazonsocial, rz.razonsocial " & _
            "from encpedidos e " & _
            "inner join detpedidos d on e.pedido = d.pedido " & _
            "inner join productos p on d.producto = p.cveproducto " & _
            "inner join estilos es on p.estilo = es.cveestilo " & _
            "inner join corridas c on p.corrida = c.cvecorrida " & _
            "inner join combinaciones co on p.combinacion = co.cvecombinacion " & _
            "inner join marcas m on p.marca = m.cvemarca " & _
            "inner join clientes cte on e.cliente = cte.cveCliente " & _
            "inner join razonessociales rz on e.cliente = rz.cliente and e.razonsocial = rz.cverazonsocial " & _
            "left join EquivalenciaEstilosCtes ee on e.cliente = ee.cliente and p.estilo = ee.estilo " & _
            "Where e.pedido = " & Val(txtPedido) & _
            " Order by e.pedido, d.renglon"

        .PageSettings.PaperSize = 1
        .PageSettings.Orientation = ddOLandscape
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 0
        .PageSettings.TopMargin = 900
        .PageSettings.BottomMargin = 200

        .lblFecImpreso = FechaYHoraNormalServidor

        .Show
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnLimpiarDatosPakar_Click()
    With sprPedidopakar
        .ClearRange 1, 1, .MaxCols, .MaxRows, True
    End With
End Sub

Private Sub btnNuevo_Click()
    txtPedido = ""
    lblEstatus = ""
    lblIndica = "NUEVO"
    Me.txtTotalPares = ""
    Me.txtReferencia = ""
    Me.txtObservaciones = ""
    Me.txtRazonSocial = ""
    sprDetalle.MaxRows = 0
    sprPedidopakar.MaxRows = 1000
    sprPedidopakar.ClearRange 1, 1, sprPedidopakar.MaxCols, sprPedidopakar.MaxRows, True
End Sub

Private Sub btnProcesar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    If lblIndica <> "NUEVO" Then MsgBox "Está en modo de consulta, no se permite procesar información.", vbCritical, "Mensaje": Exit Sub
    
    Dim varODC As String
    Dim varLlave As String
    Dim varPares
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsC As ADODB.Recordset
    Set rsC = New ADODB.Recordset
    Dim r As Double
    Dim i As Double
    Dim ProdDetalle As Integer
    sprDetalle.MaxRows = 0
    
    With sprPedidopakar
        If .MaxRows < 1 Then Exit Sub
        
        de.cn.BeginTrans
        varTrans = True
        
        de.cn.Execute "delete tmpProductosSinEquivalenciaCte"
        
        For r = 1 To .MaxRows
            .Row = r
            varPunto = 0
            varPuntoSistema = 0
            '''primero hacemos las validaciones
            .Col = 3: varODC = Trim(.Text)
            .Col = 4: varLlave = Trim(.Text)
            .Col = 5: varPunto = Val(.Text)
            .Col = 6: varPares = Val(.Text)
            
            If varPares > 0 Then
                If varODC = "" And varLlave = "" And varPunto = 0 Then MsgBox "Faltan datos de captura para el renglón  :  " & r & ". Complemente el rengón y procese nuevamente los datos. Proceso canlado.", vbCritical, "Mensaje": sprDetalle.MaxRows = 0: de.cn.RollbackTrans: Exit Sub
                If varODC <> Trim(txtReferencia) Then MsgBox "La orden de compra no corresponde a la indicada. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                .Col = 2
                If dtpEntrega.Value <> .Value Then MsgBox "La fecha de entrega no corresponde a la indicada. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                If rs.State = 1 Then rs.Close
                
                rs.Open "select cveProducto, Estilo, c.cveCorrida, c.Corrida, cb.cveCombinacion, cb.combinacion, p.Cliente,p.ConsumosLiberados, p.Descontinuado, c.PuntoI, c.PuntoF,  isnull(cbc.CombinacionCte,'')  as CombinacionCte " & _
                    "from Productos p " & _
                    "inner join (select * from EquivalenciasProdCli where cveprodcliente<>'') ep on  p.cveProducto = ep.Producto " & _
                    "inner join Corridas  c on p.Corrida = c.cveCorrida " & _
                    "inner join Combinaciones  cb on p.Combinacion = cb.cveCombinacion  " & _
                    "LEFT join  EquivalenciasCombCtes cbc on cb.cveCombinacion  = cbc.Combinacion and p.Cliente = CBC.Cliente " & _
                    "Where ep.CveProdCliente  = '" & varLlave & "' ", de.cn, adOpenKeyset, adLockReadOnly
            
                If rs.RecordCount > 0 Then
                
                    If rs!cliente <> txtCliente Then MsgBox "La llave: " & varLlave & ", producto: " & rs!Cveproducto & "  pertenece a otro cliente", vbCritical, "ERROR": de.cn.RollbackTrans: Exit Sub
                    If rs!consumosliberados <> 1 Then MsgBox "La llave: " & varLlave & ", producto: " & rs!Cveproducto & " no esta liberado para su producción. ", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    If rs!Descontinuado = 1 Then MsgBox "La llave: " & varLlave & ", producto: " & rs!Cveproducto & " esta descontinuado por lo que no se permite su producción.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                   
                    TraerPunto
                    If rs!puntoI > varPuntoSistema Then MsgBox "La llave: " & varLlave & ", no esta en el rango de la corrida del producto: " & rs!Cveproducto & ".", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    If rs!puntoF < varPuntoSistema Then MsgBox "La llave: " & varLlave & ", no esta en el rango de la corrida del producto: " & rs!Cveproducto & ".", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    
                    With sprDetalle
                        .MaxRows = .MaxRows + 1
                        .Row = .MaxRows
                        .Col = 2: .Text = ""
                        .Col = 3: .Text = Trim(txtTienda)
                        .Col = 4: .Text = rs!Cveproducto
                        .Col = 5: .Text = rs!Estilo
                        .Col = 6: .Text = ""
                        .Col = 7: .Text = rs!cvecorrida
                        .Col = 8: .Text = rs!Corrida
                        .Col = 9: .Text = rs!cvecombinacion
                        .Col = 10: .Text = rs!Combinacion
                        .Col = 11: .Text = rs!CombinacionCte
                    
                        If varPuntoSistema = 10 Then .Col = 12: .Text = varPares
                        If varPuntoSistema = 10.5 Then .Col = 13: .Text = varPares
                        If varPuntoSistema = 11 Then .Col = 14: .Text = varPares
                        If varPuntoSistema = 11.5 Then .Col = 15: .Text = varPares
                        If varPuntoSistema = 12 Then .Col = 16: .Text = varPares
                        If varPuntoSistema = 12.5 Then .Col = 17: .Text = varPares
                        If varPuntoSistema = 13 Then .Col = 18: .Text = varPares
                        If varPuntoSistema = 13.5 Then .Col = 19: .Text = varPares
                        If varPuntoSistema = 14 Then .Col = 20: .Text = varPares
                        If varPuntoSistema = 14.5 Then .Col = 21: .Text = varPares
                        If varPuntoSistema = 15 Then .Col = 22: .Text = varPares
                        If varPuntoSistema = 15.5 Then .Col = 23: .Text = varPares
                        If varPuntoSistema = 16 Then .Col = 24: .Text = varPares
                        If varPuntoSistema = 16.5 Then .Col = 25: .Text = varPares
                        If varPuntoSistema = 17 Then .Col = 26: .Text = varPares
                        If varPuntoSistema = 17.5 Then .Col = 27: .Text = varPares
                        If varPuntoSistema = 18 Then .Col = 28: .Text = varPares
                        If varPuntoSistema = 18.5 Then .Col = 29: .Text = varPares
                        If varPuntoSistema = 19 Then .Col = 30: .Text = varPares
                        If varPuntoSistema = 19.5 Then .Col = 31: .Text = varPares
                        If varPuntoSistema = 20 Then .Col = 32: .Text = varPares
                        If varPuntoSistema = 20.5 Then .Col = 33: .Text = varPares
                        If varPuntoSistema = 21 Then .Col = 34: .Text = varPares
                        If varPuntoSistema = 21.5 Then .Col = 35: .Text = varPares
                        If varPuntoSistema = 22 Then .Col = 36: .Text = varPares
                        If varPuntoSistema = 22.5 Then .Col = 37: .Text = varPares
                        If varPuntoSistema = 23 Then .Col = 38: .Text = varPares
                        If varPuntoSistema = 23.5 Then .Col = 39: .Text = varPares
                        If varPuntoSistema = 24 Then .Col = 40: .Text = varPares
                        If varPuntoSistema = 24.5 Then .Col = 41: .Text = varPares
                        If varPuntoSistema = 25 Then .Col = 42: .Text = varPares
                        If varPuntoSistema = 25.5 Then .Col = 43: .Text = varPares
                        If varPuntoSistema = 26 Then .Col = 44: .Text = varPares
                        If varPuntoSistema = 26.5 Then .Col = 45: .Text = varPares
                        If varPuntoSistema = 27 Then .Col = 46: .Text = varPares
                        If varPuntoSistema = 27.5 Then .Col = 47: .Text = varPares
                        If varPuntoSistema = 28 Then .Col = 48: .Text = varPares
                        If varPuntoSistema = 28.5 Then .Col = 49: .Text = varPares
                        If varPuntoSistema = 29 Then .Col = 50: .Text = varPares
                        If varPuntoSistema = 29.5 Then .Col = 51: .Text = varPares
                        If varPuntoSistema = 30 Then .Col = 52: .Text = varPares
                        If varPuntoSistema = 30.5 Then .Col = 53: .Text = varPares
                        If varPuntoSistema = 31 Then .Col = 54: .Text = varPares
                        If varPuntoSistema = 31.5 Then .Col = 55: .Text = varPares
                        
                        .Col = 56: .Text = varPares
                        .Col = 57: .Text = ""
                        
    '                Next
                    End With
                Else
                    'MsgBox "No se localiza el producto que corresponde a la llave  :  " & varLlave & ". Proceso cancelado.", vbCritical, "Mensaje"
                    ' inserto los productos de los que no se encuentra equivalencia de clave
                    de.cn.Execute "insert tmpProductosSinEquivalenciaCte values('" & varLlave & "')"
                    
                End If
            End If
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    If rs.State = 1 Then rs.Close
    rs.Open "select distinct * from tmpProductosSinEquivalenciaCte ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        MsgBox "Existen clave sin correspondencia con los productos de la empresa. Proceso cancelado.", vbCritical, "Mensaje"
        
        With arClavesSinEquivalenciasCtes
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select distinct * from tmpProductosSinEquivalenciaCte"
            
            .lblFechaImp = FechaYHoraNormalServidor
            .Show 1
        End With
        
        sprDetalle.MaxRows = 0
    End If
    
    
    
    OcultaColumnas
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    'Dim rs As ADODB.Recordset
    'Set rs = New ADODB.Recordset
    
    rsNavega.Open "select distinct pedido from pedidospakar order by pedido", de.cn, adOpenKeyset, adLockReadOnly
    'MuestraDatos
    
    sprDetalle.MaxRows = 0
    
    limpiaObjetos
    

    'rs.Open "SELECT cliente FROM clientes WHERE cveCliente = " & Me.txtCliente, de.cn, adOpenKeyset, adLockReadOnly
    'Me.lblCliente = rs!cliente
    'rs.Close
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCapturas_KeyPress(KeyAscii As Integer)
    If Not KeyAscii = 13 Then
        ValidaSoloEntero KeyAscii
    Else
        Me.txtReferencia.SetFocus
    End If
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDetalle.Width = Me.Width - 700
    sprDetalle.Height = Me.Height - 7000
    sprPedidopakar.Width = Me.Width - 8200
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    txtRazonSocial = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(Me.txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            Me.txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        If Trim(txtCliente) <> "" Then txtRazonSocial.SetFocus Else txtCliente.SetFocus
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
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        Me.txtCliente = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTotalPares.SetFocus
End Sub

Private Sub txtPedido_Change()
    limpiaObjetos
End Sub

Private Sub txtPedido_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtPedido) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find "pedido = " & Val(txtPedido)
                If Not rsNavega.EOF And Not rsNavega.BOF Then
                    txtPedido = rsNavega!pedido
                    MuestraDatos
                Else
                    MsgBox "No se localiza pedido.", vbCritical, "Mensaje"
                    limpiaObjetos
                End If
            Else
                MsgBox "No existen pedido para mostrar.", vbCritical, "Mensaje"
            End If
        Else
            limpiaObjetos
            txtCliente.SetFocus
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Change()
    lblRazonSocial = ""
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTienda.SetFocus
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(Me.txtRazonSocial) = "" Then
            If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
            
            varAyudaCatalogo = "RazonSocial"
            varAyudaFiltro = Trim(txtCliente)
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If
        txtRazonSocial_Validate True
        
        If Trim(txtRazonSocial) <> "" Then txtReferencia.SetFocus Else txtRazonSocial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtRazonSocial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from razonessociales where cliente = " & Val(txtCliente) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
    Else
        MsgBox "No existe razonsocial con la clave indicada o no pertenece al cliente.", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTienda_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtObservaciones.SetFocus
End Sub
