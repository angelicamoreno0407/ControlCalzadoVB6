VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmConsultaInventarioPT 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de inventario de PT"
   ClientHeight    =   9375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16605
   LinkTopic       =   "Form1"
   ScaleHeight     =   9375
   ScaleWidth      =   16605
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Marca"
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
      Height          =   945
      Left            =   10425
      TabIndex        =   38
      Top             =   2250
      Width           =   3225
      Begin VB.OptionButton optTodasMarcas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   41
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.OptionButton optUnaMarca 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   40
         Top             =   300
         Width           =   975
      End
      Begin VB.TextBox txtMarca 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2160
         MaxLength       =   8
         TabIndex        =   39
         Top             =   240
         Width           =   750
      End
      Begin VB.Label lblMarca 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   240
         TabIndex        =   42
         Top             =   600
         Width           =   2685
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Combinación"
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
      Height          =   945
      Left            =   10425
      TabIndex        =   33
      Top             =   1200
      Width           =   3225
      Begin VB.TextBox txtComb 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2160
         MaxLength       =   8
         TabIndex        =   36
         Top             =   240
         Width           =   750
      End
      Begin VB.OptionButton optUnaComb 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   35
         Top             =   300
         Width           =   975
      End
      Begin VB.OptionButton optTodasComb 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   34
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.Label lblComb 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   240
         TabIndex        =   37
         Top             =   600
         Width           =   2685
      End
   End
   Begin VB.Frame Frame4 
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
      Height          =   945
      Left            =   7125
      TabIndex        =   28
      Top             =   2250
      Width           =   3225
      Begin VB.OptionButton optTodasCorridas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   31
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.OptionButton optUnaCorrida 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   30
         Top             =   300
         Width           =   975
      End
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2160
         MaxLength       =   8
         TabIndex        =   29
         Top             =   240
         Width           =   750
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   240
         TabIndex        =   32
         Top             =   600
         Width           =   2685
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Estilo"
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
      Height          =   945
      Left            =   7125
      TabIndex        =   23
      Top             =   1200
      Width           =   3225
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2160
         MaxLength       =   8
         TabIndex        =   26
         Top             =   240
         Visible         =   0   'False
         Width           =   750
      End
      Begin VB.OptionButton optUnEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   25
         Top             =   300
         Width           =   975
      End
      Begin VB.OptionButton optTodosEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   24
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   240
         TabIndex        =   27
         Top             =   600
         Visible         =   0   'False
         Width           =   2685
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Presentación"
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
      Height          =   720
      Left            =   300
      TabIndex        =   20
      Top             =   1425
      Width           =   2670
      Begin VB.OptionButton optConcentrado 
         BackColor       =   &H00BF6624&
         Caption         =   "Concentrado"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   22
         Top             =   300
         Value           =   -1  'True
         Width           =   1290
      End
      Begin VB.OptionButton optDetallado 
         BackColor       =   &H00BF6624&
         Caption         =   "Detallado"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1500
         TabIndex        =   21
         Top             =   300
         Width           =   1020
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmConsultaInventarioPT.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   0
      Width           =   735
   End
   Begin VB.ComboBox cboAlmacen 
      Height          =   315
      Left            =   1200
      TabIndex        =   17
      Top             =   900
      Width           =   3315
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Orden"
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
      Height          =   1920
      Left            =   14100
      TabIndex        =   11
      Top             =   1275
      Width           =   2070
      Begin VB.OptionButton optOrdenPorCombina 
         BackColor       =   &H00BF6624&
         Caption         =   "Por combinación"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   16
         Top             =   1500
         Width           =   1620
      End
      Begin VB.OptionButton optOrdenPorEstilo 
         BackColor       =   &H00BF6624&
         Caption         =   "Por estilo"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   15
         Top             =   900
         Width           =   1440
      End
      Begin VB.OptionButton optOrdenPorCorrida 
         BackColor       =   &H00BF6624&
         Caption         =   "Por corrida"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   14
         Top             =   1200
         Width           =   1095
      End
      Begin VB.OptionButton optOrdenPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Lote o Media"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   13
         Top             =   300
         Value           =   -1  'True
         Width           =   1665
      End
      Begin VB.OptionButton optOrdenPorcliente 
         BackColor       =   &H00BF6624&
         Caption         =   "Por cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   12
         Top             =   600
         Width           =   1095
      End
   End
   Begin VB.Frame fraFiltro 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtro"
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
      Height          =   645
      Left            =   3075
      TabIndex        =   8
      Top             =   1500
      Width           =   3870
      Begin VB.OptionButton OptPorMedia 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Media"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   43
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton optPorPares 
         BackColor       =   &H00BF6624&
         Caption         =   "Por pares"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1275
         TabIndex        =   10
         Top             =   300
         Width           =   1095
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   9
         Top             =   300
         Value           =   -1  'True
         Width           =   915
      End
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmConsultaInventarioPT.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame fraClientes 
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
      Height          =   945
      Left            =   300
      TabIndex        =   1
      Top             =   2250
      Width           =   4800
      Begin VB.CommandButton btnBuscaCliente 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmConsultaInventarioPT.frx":0978
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   270
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   4
         Top             =   270
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.OptionButton optUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   3
         Top             =   225
         Width           =   1155
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   2
         Top             =   210
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   105
         TabIndex        =   6
         Top             =   600
         Visible         =   0   'False
         Width           =   4530
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4890
      Left            =   225
      TabIndex        =   0
      Top             =   3900
      Width           =   15990
      _Version        =   524288
      _ExtentX        =   28205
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
      MaxCols         =   10
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaInventarioPT.frx":0C48
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Total Pares:"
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
      Height          =   345
      Left            =   12225
      TabIndex        =   45
      Top             =   3375
      Width           =   1650
   End
   Begin VB.Label lblSaldo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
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
      Height          =   345
      Left            =   13875
      TabIndex        =   44
      Top             =   3375
      Width           =   2175
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacén:"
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
      Left            =   300
      TabIndex        =   18
      Top             =   975
      Width           =   795
   End
End
Attribute VB_Name = "frmConsultaInventarioPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaAlmacenes()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

    rs.Open "select * from almacenes where tipo = 'PT'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        With cboAlmacen
            .Clear
            If rs.RecordCount > 0 Then
                rs.MoveFirst
                Do While Not rs.EOF
                    .AddItem rs!almacen
                    .ItemData(.NewIndex) = rs!cvealmacen
                    rs.MoveNext
                Loop
    
                .ListIndex = 0
            End If
        End With
    Else
        MsgBox "No existen almacenes para mostrar", vbCritical, "Mensaje"
    End If
End Sub

Private Sub btnBuscaCliente_Click()
    On Error GoTo error
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varAyudaCatalogo = "Clientes"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    txtCliente = varcveAyuda
    txtCliente_Validate True
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    If optUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
    
    Dim varFiltro As String
    Dim varfiltroDet As String
    Dim varOrden As String
    Dim varOrdenDet As String
    Dim rs As ADODB.Recordset
    Dim r As Double
    Set rs = New ADODB.Recordset
    
    If optUnEst Then If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo.", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    If optUnaComb Then If Trim(txtComb) = "" Then MsgBox "Indique la combinación.", vbCritical, "Mensaje": txtComb.SetFocus: Exit Sub
    If optUnaCorrida Then If Trim(txtCorrida) = "" Then MsgBox "Indique la corrida.", vbCritical, "Mensaje": txtCorrida.SetFocus: Exit Sub
    If optUnaMarca Then If Trim(txtMarca) = "" Then MsgBox "Indique la marca.", vbCritical, "Mensaje": txtMarca.SetFocus: Exit Sub
    
    varFiltro = " Where i.almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and i.existencia > 0 "
    varfiltroDet = " Where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and existencia > 0 "
    If optUnEst Then varFiltro = varFiltro & " and vwp.cveestilo = " & Val(txtEstilo): varfiltroDet = varfiltroDet & " and cveestilo = " & Val(txtEstilo)
    If optUnaCorrida Then varFiltro = varFiltro & " and vwp.cvecorrida = " & Val(txtCorrida): varfiltroDet = varfiltroDet & " and cvecorrida = " & Val(txtCorrida)
    If optUnaComb Then varFiltro = varFiltro & " and vwp.cvecombinacion = " & Val(txtComb): varfiltroDet = varfiltroDet & " and cvecombinacion = " & Val(txtComb)
    If optUnaMarca Then varFiltro = varFiltro & " and vwp.cvemarca = " & Val(txtMarca): varfiltroDet = varfiltroDet & " and marca = " & Val(txtMarca)
    
    
    sprDet.MaxRows = 0
    lblSaldo = "0"
        Dim TotP
        TotP = 0
    
    If optPorLote Then
        If optUnCte Then
            If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
            varFiltro = varFiltro & " and enc.cliente = " & Val(txtCliente)
            varfiltroDet = varfiltroDet & " and cvecliente = " & Val(txtCliente)
        End If
        
        If optOrdenPorLote Then varOrden = "Order by i.lote": varOrdenDet = "Order by lote "
        If optOrdenPorcliente Then varOrden = "Order by cte.cliente": varOrdenDet = "Order by cliente"
        If optOrdenPorEstilo Then varOrden = "Order by vwP.estilo": varOrdenDet = "Order by estilo"
        If optOrdenPorCorrida Then varOrden = "Order by vwP.corrida": varOrdenDet = "Order by corrida"
        If optOrdenPorCombina Then varOrden = "Order by vwP.Combinacion": varOrdenDet = "Order by Combinacion"
    
'        rs.Open "select Lot_prog, est_Prog, c.cla_corr, c.Des_Corr, vwc.cvecomb, vwc.descCombinacion, Existencia, cte.nom_cli " & _
'            "from PROGRAMA p " & _
'            "inner join CORRIDAS c on p.Cor_Prog = c.Cla_Corr " & _
'            "inner join vwDescCombinaciones vwc on p.Com_Prog = vwc.cvecomb and p.Est_Prog = vwc.est_comb " & _
'            "inner join clientes cte on p.cli_prog = cte.num_cli " & _
'            varFiltro & _
'            varOrden, de.cn, adOpenKeyset, adLockReadOnly
        
        If optDetallado Then
            rs.Open "SELECT Almacen, Lote,Existencia,cvecliente as cliente, cliente as razonSocial ,Producto as cveproducto ,Estilo,Corrida,Combinacion,0 as Pedido,cveEstilo,cveCorrida,cveCombinacion,Marca FROM vwExistenciaxLoteDetallada " & varfiltroDet & "  " & varOrdenDet & " ", de.cn, adOpenKeyset, adLockReadOnly
                'lo quite para probar
                '"and (existencia-(select entregados from vwlotesentregados where vwlotesentregados.lote=i.lote and vwlotesentregados.pedido=l.pedido ))>0 " &
        Else
            rs.Open "SELECT Almacen, Lote,sum(Existencia) as existencia,0 as cliente, ' ' as razonSocial ,Producto as cveproducto ,Estilo,Corrida,Combinacion,0 as Pedido,cveEstilo,cveCorrida,cveCombinacion,Marca FROM vwExistenciaxLoteDetallada " & varfiltroDet & " group by Almacen, Lote, Producto ,Estilo,Corrida,Combinacion,cveEstilo,cveCorrida,cveCombinacion,Marca " & _
                    " " & varOrdenDet & " ", de.cn, adOpenKeyset, adLockReadOnly
        End If
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            With sprDet
                .MaxRows = rs.RecordCount
                r = 1
                 Do While Not rs.EOF
                    .Row = r
                    .Col = 1: .Text = rs!LOTE
                    .Col = 2: If IsNull(rs!pedido) Then .Text = "" Else .Text = rs!pedido
                    .Col = 3: .Text = rs!cliente
                    .Col = 4: .Text = rs!RazonSocial
                    .Col = 5: .Text = rs!Cveproducto
                    .Col = 6: .Text = rs!Estilo
                    .Col = 7: .Text = rs!Corrida
                    .Col = 8: .Text = rs!Combinacion
                    .Col = 9: .Text = 0
                    .Col = 10: .Text = Format(rs!Existencia, "#,##0")
                    TotP = TotP + rs!Existencia
                    rs.MoveNext
                    r = r + 1
                 Loop
            End With
        Else
            MsgBox "No existe información para mostrar con los parámetros indicados", vbCritical, "Mensaje"
            lblSaldo = "0"
        End If
    Else
        If optPorPares Then
        'If optOrdenPorLote Then varOrden = "Order by i.lote"
        'If optOrdenPorcliente Then varOrden = "Order by cte.cliente"
        If optOrdenPorEstilo Then varOrden = "Order by vwP.estilo"
        If optOrdenPorCorrida Then varOrden = "Order by vwP.corrida"
        If optOrdenPorCombina Then varOrden = "Order by vwP.Combinacion"

        rs.Open "select vwp.cveproducto, vwp.estilo, vwp.corrida, vwp.combinacion, i.Existencia " & _
            "from InventarioPT i " & _
            "inner join vwproductos vwP on i.producto = vwP.cveproducto " & _
            varFiltro & _
            varOrden, de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            With sprDet
                .MaxRows = rs.RecordCount
                r = 1
                Do While Not rs.EOF
                    .Row = r
                    .Col = 1: .Text = ""
                    .Col = 2: .Text = ""
                    .Col = 3: .Text = ""
                    .Col = 4: .Text = ""
                    .Col = 5: .Text = rs!Cveproducto
                    .Col = 6: .Text = rs!Estilo
                    .Col = 7: .Text = rs!Corrida
                    .Col = 8: .Text = rs!Combinacion
                    .Col = 10: .Text = Format(rs!Existencia, "#,##0")
                    TotP = TotP + rs!Existencia
                    rs.MoveNext
                    r = r + 1
                Loop
            End With
        Else
            MsgBox "No existe información para mostrar con los parámetros indicados", vbCritical, "Mensaje"
        End If
        Else ' por medias
            If optOrdenPorLote Then varOrden = "Order by i.media"
            'If optOrdenPorcliente Then varOrden = "Order by cte.cliente"
            If optOrdenPorEstilo Then varOrden = "Order by vwP.estilo"
            If optOrdenPorCorrida Then varOrden = "Order by vwP.corrida"
            If optOrdenPorCombina Then varOrden = "Order by vwP.Combinacion"

            rs.Open "select i.Media,vwp.cveproducto, vwp.estilo, vwp.corrida, vwp.combinacion, i.Existencia " & _
            "from InventarioPTpormedia i " & _
            "inner join vwproductos vwP on i.producto = vwP.cveproducto " & _
            varFiltro & _
            varOrden, de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            With sprDet
                .MaxRows = rs.RecordCount
                r = 1
                Do While Not rs.EOF
                    .Row = r
                    .Col = 1: .Text = rs!media
                    .Col = 2: .Text = ""
                    .Col = 3: .Text = ""
                    .Col = 4: .Text = ""
                    .Col = 5: .Text = rs!Cveproducto
                    .Col = 6: .Text = rs!Estilo
                    .Col = 7: .Text = rs!Corrida
                    .Col = 8: .Text = rs!Combinacion
                    .Col = 10: .Text = Format(rs!Existencia, "#,##0")
                    TotP = TotP + rs!Existencia
                    rs.MoveNext
                    r = r + 1
                Loop
            End With
        Else
            MsgBox "No existe información para mostrar con los parámetros indicados", vbCritical, "Mensaje"
        End If
        
        
        
        
        End If
    End If
    lblSaldo = Format(TotP, "###,###,##0")
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    LlenaAlmacenes
    sprDet.Col = 2
    sprDet.ColHidden = True
    'fraForma.Width = 13680
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Width = Me.Width - 700
    sprDet.Height = Me.Height - 4500
End Sub

Private Sub optOrdenPorcliente_Click()
    btnBuscar_Click
End Sub

Private Sub optOrdenPorCombina_Click()
    btnBuscar_Click
End Sub

Private Sub optOrdenPorCorrida_Click()
    btnBuscar_Click
End Sub

Private Sub optOrdenPorEstilo_Click()
    btnBuscar_Click
End Sub

Private Sub optOrdenPorLote_Click()
    btnBuscar_Click
End Sub

Private Sub optPorLote_Click()
'    lblAlmacen.Visible = False
'    cboAlmacen.Visible = False
'    fraForma.Width = 1500
'    sprDet.MaxRows = 0
End Sub

Private Sub optPorPares_Click()
'    lblAlmacen.Visible = True
'    cboAlmacen.Visible = True
'    fraForma.Width = 4300
'    sprDet.MaxRows = 0
End Sub

Private Sub optTodasComb_Click()
    txtComb.Visible = False
    lblComb.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodasCorridas_Click()
    txtCorrida.Visible = False
    lblCorrida.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodasMarcas_Click()
    txtMarca.Visible = False
    lblMarca.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
    btnBuscaCliente.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosEst_Click()
    txtEstilo.Visible = False
    lblEstilo.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optUnaComb_Click()
    txtComb.Visible = True
    lblComb.Visible = True
    txtComb = ""
    sprDet.MaxRows = 0
    txtComb.SetFocus
End Sub

Private Sub optUnaCorrida_Click()
    txtCorrida.Visible = True
    lblCorrida.Visible = True
    txtCorrida = ""
    sprDet.MaxRows = 0
    txtCorrida.SetFocus
End Sub

Private Sub optUnaMarca_Click()
    txtMarca.Visible = True
    lblMarca.Visible = True
    txtMarca = ""
    sprDet.MaxRows = 0
    txtMarca.SetFocus
End Sub

Private Sub optUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    btnBuscaCliente.Visible = True
    
    txtCliente = ""
    lblCliente = ""
    txtCliente.SetFocus
End Sub

Private Sub optUnEst_Click()
    txtEstilo.Visible = True
    lblEstilo.Visible = True
    txtEstilo = ""
    sprDet.MaxRows = 0
    txtEstilo.SetFocus
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error Resume Next
    With sprDet
        If optPorLote Then
            If frmFacturas.optPorLote Then
                .Row = Row
                .Col = 1
                frmFacturas.txtLote = Val(.Text)
                frmFacturas.txtLote.SetFocus
            Else
                MsgBox "El formato de la venta no es por LOTES", vbCritical, "Mensaje"
            End If
        Else
            If frmFacturas.optPorPares Then
                .Row = Row
'                .Col = 3: frmFacturas.txtEstilo = Trim(.Text)
'                .Col = 4: frmFacturas.txtCorrida = Trim(.Text)
'                .Col = 5: frmFacturas.lblCorrida = Trim(.Text)
'                .Col = 6: frmFacturas.txtComb = Trim(.Text)
'                .Col = 7: frmFacturas.lblComb = Trim(.Text)
                
                .Col = 5: frmFacturas.txtProducto = Val(.Text)
                
                frmFacturas.txtProducto.SetFocus
                
            Else
                MsgBox "El formato de la venta no es por PARES", vbCritical, "Mensaje"
            End If
        End If
    End With
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            btnBuscaCliente.SetFocus
            btnBuscaCliente_Click
            Exit Sub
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
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "Select cvecliente, cliente from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 And Not IsNull(rs!cliente) Then
        lblCliente.Caption = rs!cliente
    Else
        MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
        txtCliente = ""
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Change()
    On Error GoTo error
    lblComb = ""
    sprDet.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtComb) = "" Then
            varAyudaCatalogo = "Combinaciones"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtComb = varcveAyuda
        End If
        txtComb_Validate True
        If Trim(txtComb) <> "" Then btnBuscar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtComb) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from combinaciones where cvecombinacion = " & Val(txtComb), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtComb = rs!cvecombinacion
        lblComb = rs!Combinacion
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtComb = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub




Private Sub txtCorrida_Change()
    On Error GoTo error
    lblCorrida = ""
    sprDet.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If
        txtCorrida_Validate True
        If Trim(txtCorrida) <> "" Then btnBuscar.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCorrida) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from corridas where cvecorrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtEstilo_Change()
    On Error GoTo error
    lblEstilo = ""
    sprDet.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If
        txtEstilo_Validate True
        If Trim(txtEstilo) <> "" Then btnBuscar.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Change()
    On Error GoTo error
    lblMarca = ""
    sprDet.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMarca) = "" Then
            varAyudaCatalogo = "Marcas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtMarca = varcveAyuda
        End If
        txtMarca_Validate True
        If Trim(txtMarca) <> "" Then btnBuscar.SetFocus
        Exit Sub
    End If
 
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMarca) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from marcas where cvemarca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMarca = rs!cvemarca
        lblMarca = rs!marca
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtMarca = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

