VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepKardexPTGral 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de kardex de PT"
   ClientHeight    =   8325
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16845
   LinkTopic       =   "Form1"
   ScaleHeight     =   8325
   ScaleWidth      =   16845
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame7 
      BackColor       =   &H00BF6624&
      Caption         =   "Efecto"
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
      Height          =   765
      Left            =   12600
      TabIndex        =   29
      Top             =   225
      Width           =   3915
      Begin VB.OptionButton OptT 
         BackColor       =   &H00BF6624&
         Caption         =   "Todo"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   32
         Top             =   225
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton OptS 
         BackColor       =   &H00BF6624&
         Caption         =   "Salidas"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1275
         TabIndex        =   31
         Top             =   225
         Width           =   1065
      End
      Begin VB.OptionButton optE 
         BackColor       =   &H00BF6624&
         Caption         =   "Entradas"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   30
         Top             =   225
         Width           =   1065
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Lotes"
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
      Height          =   1140
      Left            =   4275
      TabIndex        =   24
      Top             =   825
      Visible         =   0   'False
      Width           =   3915
      Begin VB.TextBox txtPedido 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   285
         Left            =   1275
         TabIndex        =   34
         Top             =   600
         Width           =   1290
      End
      Begin VB.OptionButton OptPedido 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Pedido"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   75
         TabIndex        =   33
         Top             =   675
         Value           =   -1  'True
         Width           =   1290
      End
      Begin VB.OptionButton optTL 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   75
         TabIndex        =   27
         Top             =   225
         Width           =   765
      End
      Begin VB.OptionButton OptUL 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   900
         TabIndex        =   26
         Top             =   225
         Width           =   990
      End
      Begin VB.TextBox txtLote 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   285
         Left            =   1950
         TabIndex        =   25
         Top             =   150
         Width           =   1290
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3300
         TabIndex        =   28
         Top             =   225
         Width           =   2790
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Formato"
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
      Height          =   540
      Left            =   1725
      TabIndex        =   18
      Top             =   150
      Width           =   2340
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   20
         Top             =   225
         Width           =   1065
      End
      Begin VB.OptionButton optImpreso 
         BackColor       =   &H00BF6624&
         Caption         =   "Impreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   19
         Top             =   225
         Value           =   -1  'True
         Width           =   990
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Productos"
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
      Left            =   8400
      TabIndex        =   14
      Top             =   1050
      Width           =   3315
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   360
         Left            =   2100
         TabIndex        =   17
         Top             =   300
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.OptionButton optTodosProd 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   16
         Top             =   375
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.OptionButton optUnProd 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1125
         TabIndex        =   15
         Top             =   375
         Width           =   990
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Almacén"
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
      Left            =   525
      TabIndex        =   11
      Top             =   900
      Width           =   3090
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2175
         TabIndex        =   21
         Top             =   225
         Visible         =   0   'False
         Width           =   765
      End
      Begin VB.OptionButton optUnAlmacen 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1125
         TabIndex        =   13
         Top             =   225
         Width           =   990
      End
      Begin VB.OptionButton optTodosAlmacen 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   12
         Top             =   225
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.Label lblAlmacen 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   22
         Top             =   600
         Width           =   2790
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Movimientos"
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
      Left            =   8400
      TabIndex        =   6
      Top             =   150
      Width           =   4140
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   7
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70254593
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2475
         TabIndex        =   8
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70254593
         CurrentDate     =   43539
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   10
         Top             =   375
         Width           =   240
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   9
         Top             =   375
         Width           =   315
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma"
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
      Height          =   540
      Left            =   4275
      TabIndex        =   3
      Top             =   225
      Width           =   3915
      Begin VB.OptionButton OptPorMedia 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Media"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2400
         TabIndex        =   23
         Top             =   225
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.OptionButton optPorPares 
         BackColor       =   &H00BF6624&
         Caption         =   "Por pares"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   5
         Top             =   225
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1275
         TabIndex        =   4
         Top             =   225
         Width           =   1065
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5640
      Left            =   225
      TabIndex        =   2
      Top             =   2100
      Width           =   16290
      _Version        =   524288
      _ExtentX        =   28734
      _ExtentY        =   9948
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
      MaxCols         =   14
      MaxRows         =   1
      SpreadDesigner  =   "frmRepKardexPTGral.frx":0000
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmRepKardexPTGral.frx":0711
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepKardexPTGral.frx":0C2C
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmRepKardexPTGral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub btnImprimir_Click()
    On Error GoTo error
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fehca inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": Exit Sub
    
    Dim varFiltro As String
    Dim varCadena As String
    If OptPedido Then
        varFiltro = " where (e.fechamov >= '" & FechaFormatoSQL("01/01/2001") & "' and e.fechamov <= '" & FechaFormatoSQL(Date) & "')"
    Else
        varFiltro = " where (e.fechamov >= '" & FechaFormatoSQL(dtpDel.Value) & "' and e.fechamov <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    End If
    If optE Then
    varFiltro = varFiltro + " and c.efecto='E' "
    End If
    If OptS Then
    varFiltro = varFiltro + " and c.efecto='S' "
    End If
    If OptUL Then
        If Trim(txtLote = "") Or Not IsNumeric(txtLote) Then MsgBox "Indique un lote valido", vbCritical, "Mensaje": txtLote = "": Exit Sub
        varFiltro = varFiltro + " and d.lote= " & txtLote & ""
        
        
    End If
    If optUnAlmacen Then varFiltro = varFiltro & " and e.almacen = " & Val(txtAlmacen)
    
    If optUnProd Then
        If Trim(txtProducto) = "" Then MsgBox "Indique el producto", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and vwp.cveproducto = " & Val(txtProducto)
    End If
    
    If optPorPares Then ' POR PARES
        varCadena = "select a.cvealmacen, a.almacen, e.foliokardexpt, e.referencia, c.concepto, c.efecto, e.fechamov, d.LOTE, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, sum(d.cantidad) as Cantidad, e.observaciones " & _
            "from enckardexpt e " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "inner join detkardexpt d on e.FolioKardexPT = d.FolioKardexPT " & _
            "inner join vwProductos vwp on d.producto = vwp.cveproducto " & _
            "inner join conceptosmovpt c on e.concepto = c.cveConcepto " & _
            varFiltro & _
            "group by d.lote,e.foliokardexpt, a.cvealmacen, a.almacen, e.referencia, c.concepto, c.efecto, e.fechamov, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, e.observaciones " & _
            " order by e.foliokardexpt"
    Else
    If optPorLote Then ' POR LOTES
        If OptPedido Then
            varCadena = "select a.cvealmacen, a.almacen, e.foliokardexpt, e.referencia, c.concepto, c.efecto, e.fechamov, D.LOTE, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, l.TotPrsProgramados as Cantidad, e.observaciones " & _
            "from enckardexptPORLOTES e inner join almacenes a on e.almacen = a.cvealmacen inner join detkardexptPORLOTES d on e.FolioKardexPT = d.FolioKardexPT " & _
            "inner join lotes l on d.lote = l.lote inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon and l.pedido=" & txtPedido & " " & _
            "inner join vwProductos vwp on dP.producto = vwp.cveproducto inner join conceptosmovpt c on e.concepto = c.cveConcepto and c.cveConcepto=1  " & _
            varFiltro & _
            "group by e.foliokardexpt, a.cvealmacen, a.almacen, e.referencia, c.concepto, c.efecto, e.fechamov, vwp.cveProducto, D.LOTE, vwP.estilo, vwp.corrida, vwp.combinacion,l.TotPrsProgramados, e.observaciones " & _
            "union select a.cvealmacen, a.almacen, e.foliokardexpt, e.referencia, c.concepto, c.efecto, e.fechamov, D.LOTE, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, d.cantidad as Cantidad, e.observaciones " & _
            "from enckardexptPORLOTES e inner join almacenes a on e.almacen = a.cvealmacen inner join detkardexptPORLOTES d on e.FolioKardexPT = d.FolioKardexPT " & _
            "inner join lotes l on d.lote = l.lote inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon and l.pedido=" & txtPedido & " " & _
            "inner join vwProductos vwp on dP.producto = vwp.cveproducto inner join conceptosmovpt c on e.concepto = c.cveConcepto and c.cveConcepto=5  " & _
            "inner join vwventaskardex vk on vk.foliokardexpt=e.FolioKardexPT and vk.pedido=" & txtPedido & " " & varFiltro & " group by e.foliokardexpt, a.cvealmacen, a.almacen, e.referencia, c.concepto, c.efecto, e.fechamov, vwp.cveProducto, D.LOTE, vwP.estilo, vwp.corrida, vwp.combinacion,d.cantidad, e.observaciones " & _
            "union " & _
            "select distinct a.cvealmacen, a.almacen, e.foliokardexpt,  e.referencia +' D. '+ cast(dk.NumFac as varchar(50)), c.concepto, c.efecto, e.fechamov, D.LOTE, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, d.cantidad as Cantidad, e.observaciones " & _
            "from enckardexptPORLOTES e " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "inner join detkardexptPORLOTES d on e.FolioKardexPT = d.FolioKardexPT " & _
            "inner join lotes l on d.lote = l.lote " & _
            "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon and l.pedido=" & txtPedido & " " & _
            "inner join vwProductos vwp on dP.producto = vwp.cveproducto " & _
            "inner join conceptosmovpt c on e.concepto = c.cveConcepto and c.cveConcepto=3  " & _
            "inner join vwdevkardex dk on dk.foliokardexpt=e.FolioKardexPT and dk.pedidofac=" & txtPedido & " " & _
            varFiltro & _
            "group by e.foliokardexpt, a.cvealmacen, a.almacen,  e.referencia +' D. '+ cast(dk.NumFac as varchar(50)), c.concepto, c.efecto, e.fechamov, vwp.cveProducto, D.LOTE, vwP.estilo, vwp.corrida, vwp.combinacion,d.cantidad, e.observaciones,d.renglon " & _
            " order by e.foliokardexpt"
       
            
        Else
            varCadena = "select a.cvealmacen, a.almacen, e.foliokardexpt, e.referencia, c.concepto, c.efecto, e.fechamov, D.LOTE, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, d.cantidad as Cantidad, e.observaciones " & _
            "from enckardexptPORLOTES e " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "inner join detkardexptPORLOTES d on e.FolioKardexPT = d.FolioKardexPT " & _
            "inner join lotes l on d.lote = l.lote " & _
            "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon  " & _
            "inner join vwProductos vwp on dP.producto = vwp.cveproducto " & _
            "inner join conceptosmovpt c on e.concepto = c.cveConcepto " & _
            varFiltro & _
            "group by e.foliokardexpt, a.cvealmacen, a.almacen, e.referencia, c.concepto, c.efecto, e.fechamov, vwp.cveProducto, D.LOTE, vwP.estilo, vwp.corrida, vwp.combinacion,d.cantidad, e.observaciones " & _
            " order by e.foliokardexpt"
        End If
    Else
            varCadena = "select a.cvealmacen, a.almacen, e.foliokardexpt, e.referencia, c.concepto, c.efecto, e.fechamov, d.MEDIA AS LOTE, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, sum(d.cantidad) as Cantidad, e.observaciones,d.media " & _
            "from enckardexptpormedia e " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "inner join detkardexptpormedia d on e.FolioKardexPT = d.FolioKardexPT " & _
            "inner join vwProductos vwp on d.producto = vwp.cveproducto " & _
            "inner join conceptosmovpt c on e.concepto = c.cveConcepto " & _
            varFiltro & _
            "group by d.MEDIA,e.foliokardexpt, a.cvealmacen, a.almacen, e.referencia, c.concepto, c.efecto, e.fechamov, vwp.cveProducto, vwP.estilo, vwp.corrida, vwp.combinacion, e.observaciones " & _
            " order by e.foliokardexpt"
    End If
    End If
    
    If optImpreso Then
        With arRepKardexPTGral
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = varCadena
            
            
            .PageSettings.LeftMargin = 350
            .PageSettings.RightMargin = 50
            .PageSettings.TopMargin = 500
            .PageSettings.BottomMargin = 300
            
            .lblParam1 = "Movimientos del  " & dtpDel.Value & "  al  " & dtpAl.Value
            If optTodosAlmacen Then .lblParam2 = "Todos los almacenes" Else .lblParam2 = "Almacén  :   " & lblAlmacen
            If optPorPares Then
                .lblParam3 = "Kardex  :  POR PARES"
            Else
                If optPorLote Then
                    .lblParam3 = "Kardex  :  POR LOTES"
                Else
                    .lblParam3 = "Kardex  :  POR MEDIA"
                End If
            End If
            
            If optUnProd Then .lblParam4 = "Producto  :  " & Trim(txtProducto) Else .lblParam4 = "Productos  :   TODOS"
            
            .lblFecImp = FechaYHoraNormalServidor
            .Show
        End With
    Else
        sprDet.MaxRows = 0
        
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            With sprDet
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!cvealmacen
                    .Col = 2: .Text = rs!almacen
                    .Col = 3:  .Text = rs!Foliokardexpt
                    .Col = 4:  .Text = rs!referencia
                    .Col = 5: .Text = rs!Concepto
                    .Col = 6: .Text = rs!Efecto
                    .Col = 7: .Text = rs!Fechamov
                    .Col = 8: .Text = rs!LOTE
                    .Col = 9: .Text = rs!Cveproducto
                    .Col = 10: .Text = rs!Estilo
                    .Col = 11: .Text = rs!Corrida
                    .Col = 12: .Text = rs!Combinacion
                    .Col = 13: .Text = Format(rs!Cantidad, "#,##0")
                    .Col = 14: .Text = rs!OBServaciones
                    
                    rs.MoveNext
                Loop
            End With
        Else
            MsgBox "No existen datos para mostrar", vbCritical, "Mensaje"
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    On Error GoTo error

    dtpDel.Value = Date - 30
    dtpAl.Value = Date
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Height = Me.Height - 3300
    sprDet.Width = Me.Width - 1100
End Sub

Private Sub OptPedido_Click()
txtLote = ""
txtLote.Enabled = False
txtPedido = ""
txtPedido.Enabled = True
Frame3.Enabled = False
End Sub

Private Sub optPorLote_Click()
Frame6.Visible = True
optTL.Value = True
txtLote = ""
End Sub

Private Sub OptPorMedia_Click()
Frame6.Visible = False
'optTL.Value = True
'txtLote = ""
End Sub

Private Sub optPorPares_Click()
Frame6.Visible = False
'optTL.Value = True
'txtLote = ""
End Sub

Private Sub optTL_Click()
txtLote = ""
txtLote.Enabled = False
txtPedido = ""
txtPedido.Enabled = False
Frame3.Enabled = True
sprDet.MaxRows = 0
End Sub

Private Sub optTodosAlmacen_Click()
    txtAlmacen.Visible = False
End Sub

Private Sub optTodosProd_Click()
    txtProducto.Visible = False
End Sub

Private Sub OptUL_Click()
txtLote.Enabled = True
txtLote = ""
txtPedido = ""
txtPedido.Enabled = False
Frame3.Enabled = True
sprDet.MaxRows = 0
End Sub

Private Sub optUnAlmacen_Click()
    txtAlmacen.Visible = True
End Sub

Private Sub optUnProd_Click()
    txtProducto.Visible = True
    txtProducto = ""
    txtProducto.SetFocus
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesPT"
            frmAyudaCatalogos.Show 1
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then btnImprimir.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where cvealmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
    Else
        MsgBox "No exite almacen con la clave indicada", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtLote_Change()
sprDet.MaxRows = 0
End Sub

Private Sub txtPedido_Change()
sprDet.MaxRows = 0
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            frmAyudaProductos.Show 1
            txtProducto = varProductoAyuda
        End If
        
        txtProducto_Validate True
        btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProducto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProducto = rs!Cveproducto
    Else
        MsgBox "No existe prodcuto con la clave indicada", vbCritical, "Mensaje"
        txtProducto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
