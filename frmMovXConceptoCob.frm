VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMovXConceptoCob 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de movimientos por concepto"
   ClientHeight    =   6675
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7065
   LinkTopic       =   "Form1"
   ScaleHeight     =   6675
   ScaleWidth      =   7065
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread spr 
      Height          =   5265
      Left            =   7425
      TabIndex        =   36
      Top             =   150
      Width           =   11715
      _Version        =   524288
      _ExtentX        =   20664
      _ExtentY        =   9287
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
      SpreadDesigner  =   "frmMovXConceptoCob.frx":0000
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo"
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
      Height          =   735
      Left            =   1650
      TabIndex        =   33
      Top             =   0
      Width           =   3435
      Begin VB.OptionButton optImp 
         BackColor       =   &H00BF6624&
         Caption         =   "Impreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   35
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optPan 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta en Pantalla"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1425
         TabIndex        =   34
         Top             =   300
         Width           =   1875
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1200
      TabIndex        =   31
      Top             =   975
      Width           =   2175
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmMovXConceptoCob.frx":06BD
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmMovXConceptoCob.frx":0F87
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame2 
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
      Height          =   1020
      Left            =   375
      TabIndex        =   23
      Top             =   2475
      Width           =   4875
      Begin VB.OptionButton optTodosVen 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   27
         Top             =   285
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optUnVen 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   26
         Top             =   285
         Width           =   1155
      End
      Begin VB.TextBox txtVendedor 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   25
         Top             =   345
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.CommandButton btnBuscaVen 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmMovXConceptoCob.frx":14A2
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   345
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblVendedor 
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
         Left            =   180
         TabIndex        =   28
         Top             =   675
         Visible         =   0   'False
         Width           =   4455
      End
   End
   Begin VB.Frame fraConceptos 
      BackColor       =   &H00BF6624&
      Caption         =   "Conceptos"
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
      Height          =   735
      Left            =   375
      TabIndex        =   15
      Top             =   5625
      Width           =   6585
      Begin VB.CommandButton btnNinguno 
         Caption         =   "Ninguno"
         Height          =   315
         Left            =   5550
         TabIndex        =   22
         Top             =   1275
         Visible         =   0   'False
         Width           =   840
      End
      Begin VB.CommandButton btnTodos 
         Caption         =   "Todos"
         Height          =   315
         Left            =   5550
         TabIndex        =   21
         Top             =   900
         Visible         =   0   'False
         Width           =   840
      End
      Begin FPSpreadADO.fpSpread sprConceptos 
         Height          =   3165
         Left            =   225
         TabIndex        =   20
         Top             =   825
         Visible         =   0   'False
         Width           =   5265
         _Version        =   524288
         _ExtentX        =   9287
         _ExtentY        =   5583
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
         MaxCols         =   3
         MaxRows         =   1
         SpreadDesigner  =   "frmMovXConceptoCob.frx":1772
      End
      Begin VB.OptionButton optAlgunosCon 
         BackColor       =   &H00BF6624&
         Caption         =   "Algunos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   4650
         TabIndex        =   19
         Top             =   300
         Width           =   900
      End
      Begin VB.OptionButton optTodosConceptos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   18
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optAbonos 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo abonos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3075
         TabIndex        =   17
         Top             =   300
         Width           =   1200
      End
      Begin VB.OptionButton optCargos 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo cargos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1425
         TabIndex        =   16
         Top             =   300
         Width           =   1200
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Movimientos "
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
      Left            =   375
      TabIndex        =   10
      Top             =   1425
      Width           =   4185
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   345
         Left            =   690
         TabIndex        =   11
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   609
         _Version        =   393216
         Format          =   70320129
         CurrentDate     =   41120
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   345
         Left            =   2520
         TabIndex        =   12
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   609
         _Version        =   393216
         Format          =   70320129
         CurrentDate     =   41120
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   14
         Top             =   390
         Width           =   435
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2190
         TabIndex        =   13
         Top             =   390
         Width           =   285
      End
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
      Height          =   1020
      Left            =   375
      TabIndex        =   4
      Top             =   3675
      Width           =   4875
      Begin VB.CommandButton btnBuscaCliente 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmMovXConceptoCob.frx":1C62
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   345
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   7
         Top             =   345
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.OptionButton optUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   6
         Top             =   285
         Width           =   1155
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   5
         Top             =   285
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
         Left            =   180
         TabIndex        =   9
         Top             =   675
         Visible         =   0   'False
         Width           =   4455
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo"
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
      Height          =   735
      Left            =   375
      TabIndex        =   0
      Top             =   4800
      Width           =   2835
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Top             =   300
         Width           =   675
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2040
         TabIndex        =   2
         Top             =   300
         Width           =   675
      End
      Begin VB.OptionButton optTodos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   1
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Moneda:"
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
      Height          =   195
      Left            =   375
      TabIndex        =   32
      Top             =   1050
      Width           =   750
   End
End
Attribute VB_Name = "frmMovXConceptoCob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaMonedas()
    Dim rsMoneda As ADODB.Recordset
    Set rsMoneda = New ADODB.Recordset

    Dim i

    rsMoneda.Open "select * from monedas", de.cn, adOpenKeyset, adLockReadOnly
    cboMonedas.Clear

    With cboMonedas
        If rsMoneda.RecordCount > 0 Then
            rsMoneda.MoveFirst
            Do While Not rsMoneda.EOF
                .AddItem rsMoneda!Moneda
                .ItemData(.NewIndex) = rsMoneda!cvemoneda
                rsMoneda.MoveNext
            Loop
            cboMonedas.ListIndex = 0
        End If
    End With
End Sub

Private Sub LlenaConceptos()
    Dim rs As ADODB.Recordset
    Dim r As Integer
    
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from conceptoscob order by cveconcepto", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        With sprConceptos
            .MaxRows = 0
            .MaxRows = rs.RecordCount
            r = 1
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!cveconcepto
                .Col = 2: .Text = rs!Concepto
                .Col = 3: .Value = True
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
End Sub

Private Sub btnBuscaCliente_Click()
    On Error GoTo error

    varAyudaCatalogo = "Clientes"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    
    txtCliente = varcveAyuda
    txtCliente_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscaVen_Click()
    On Error GoTo error
    varAyudaCatalogo = "Vendedores"
    frmAyudaCatalogos.Show 1
    txtVendedor = varcveAyuda
    txtVendedor_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varFiltro As String
    Dim varConceptos As String
    Dim r As Double
    
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": Exit Sub
    
    varFiltro = " where d.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex) & " and (d.fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and d.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    If optUnCte Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        txtCliente_Validate True
        varFiltro = varFiltro & " and d.cliente = " & Val(txtCliente)
    End If
    
    If optA Then varFiltro = varFiltro & " and d.tipodoc = 'A'"
    If optB Then varFiltro = varFiltro & " and d.tipodoc = 'B'"
    
    If optCargos Then varFiltro = varFiltro & " and cc.efecto = 'Cargo' "
    If optAbonos Then varFiltro = varFiltro & " and cc.efecto = 'Abono' "
    
    If optUnVen Then
        If Trim(txtVendedor) = "" Then MsgBox "Indique el vendedor", vbCritical, "Mensaje": Exit Sub
        txtVendedor_Validate True
        varFiltro = varFiltro & " and d.vendedor = " & Val(txtVendedor)
    End If
    
    If optAlgunosCon Then
        With sprConceptos
            If .MaxRows > 0 Then
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3
                    If .Value = True Then
                        .Col = 1
                        If Trim(varConceptos) = "" Then
                            varConceptos = " and d.concepto in(" & Val(.Text)
                        Else
                            varConceptos = varConceptos & ", " & Val(.Text)
                        End If
                    End If
                Next
            End If
        End With
        
        If varConceptos <> "" Then varConceptos = varConceptos & ")" Else MsgBox "Debe seleccionar por lo menos un concepto. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    End If
    
    With arRepMovXConceptoCob
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select d.tipomov, cc.concepto, d.folio,d.fecha, v.cvevendedor, v.vendedor, cte.cvecliente, cte.cliente, rz.cverazonsocial, rz.razonsocial, d.TipoDoc, d.referencia, d.monto, d.Observaciones " & _
            "from ( " & _
                "select 'Cargos' as TipoMov, foliocargo as folio, cliente, razonsocial, fecha, conceptocargo as concepto, referencia, monto, moneda, vendedor, tipodoc, observaciones from CargosCli " & _
                "Union " & _
                "select 'Abonos' as TipoMov, ac.FolioAbono as Folio, cc.cliente, rz.cverazonsocial, ac.fecha, ac.conceptoabono as concepto, ac.referencias as referencia, ac.abonototal as Monto, cc.moneda, 0 as vendedor, cc.tipodoc, ac.observaciones " & _
                "from AbonosCli ac " & _
                "inner join AbonosCliDet acd on ac.folioabono = acd.FolioAbono " & _
                "inner join CargosCli cc on acd.foliocargo = cc.foliocargo " & _
                "inner join RazonesSociales rz on cc.cliente = rz.cliente and cc.RazonSocial = rz.cverazonsocial " & _
                ") d " & _
            "inner join ConceptosCob cc on d.concepto = cc.cveConcepto " & _
            "inner join Clientes cte on d.Cliente = cte.cveCliente " & _
            "inner join razonessociales rz on d.cliente = rz.Cliente and d.razonsocial = rz.cverazonsocial " & _
            "inner join vendedores v on d.vendedor = v.cvevendedor " & _
            varFiltro & varConceptos & _
            " order by d.tipomov, cc.concepto, cte.cliente, d.folio "
                
        .PageSettings.TopMargin = 800
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.BottomMargin = 300
        
        .lblParam1 = "Movimientos del  " & dtpDel.Value & "  al  " & dtpAl.Value
        
        If optUnVen Then .lblParam2 = "Vendedor  :   " & lblVendedor Else .lblParam2 = "Vendedores  :  TODOS"
        
        If optUnCte Then .lblParam3 = "Cliente  :   " & lblCliente Else .lblParam3 = "Clientes  :  TODOS"
        
        If optA Then .lblParam4 = "Tipo  :  Solo A"
        If optB Then .lblParam4 = "Tipo  :  Solo B"
        If optTodos Then .lblParam4 = "Tipo documento :  TODOS"
        
        If optTodosConceptos Then .lblParam5 = "Conceptos:  Todos"
        If optCargos Then .lblParam5 = "Conceptos : Solo cargos"
        If optAbonos Then .lblParam5 = "Concpetos : Solo abonos"
        If optAlgunosCon Then .lblParam5 = "Conceptos : Solo algunos"
        
        .lblParam6 = "Moneda  :   " & cboMonedas.Text
        
        .lblFecImp = FechaYHoraNormalServidor
        If optImp Then
                .Show
        Else
            Dim rsGrid As ADODB.Recordset
            Set rsGrid = New ADODB.Recordset
            rsGrid.Open .adoDatos.Source, de.cn, adOpenKeyset, adLockReadOnly
            spr.MaxRows = 0
            spr.MaxRows = rsGrid.RecordCount
            Dim i
            For i = 1 To rsGrid.RecordCount
                spr.Row = i
                spr.Col = 1
                spr.Text = rsGrid!tipomov
                spr.Col = 2
                spr.Text = rsGrid!Concepto
                spr.Col = 3
                spr.Text = rsGrid!folio
                spr.Col = 4
                spr.Text = rsGrid!Fecha
                spr.Col = 5
                spr.Text = rsGrid!cveVendedor
                spr.Col = 6
                spr.Text = rsGrid!vendedor
                spr.Col = 7
                spr.Text = rsGrid!cveCliente
                spr.Col = 8
                spr.Text = rsGrid!cliente
                spr.Col = 9
                spr.Text = rsGrid!cveRazonSocial
                spr.Col = 10
                spr.Text = rsGrid!razonsocial
                spr.Col = 11
                spr.Text = rsGrid!tipodoc
                spr.Col = 12
                spr.Text = rsGrid!Referencia
                spr.Col = 13
                spr.Text = Format(rsGrid!monto, "###,##0.00")
                spr.Col = 14
                spr.Text = rsGrid!observaciones
                rsGrid.MoveNext
            Next i
            
            
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNinguno_Click()
    Dim r As Integer
    
    With sprConceptos
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = False
            Next
        End If
    End With
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTodos_Click()
    Dim r As Integer
    
    With sprConceptos
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = True
            Next
        End If
    End With
End Sub

Private Sub Form_Load()
    dtpDel.Value = Date
    dtpAl.Value = Date
    
    LlenaMonedas
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    If optAlgunosCon Then
        fraConceptos.Height = Me.Height - 6300
        sprConceptos.Height = Me.Height - 7400
    End If
End Sub

Private Sub optAbonos_Click()
    On Error GoTo error
    
    sprConceptos.Visible = False
    btnTodos.Visible = False
    btnNinguno.Visible = False
    fraConceptos.Height = 810
    Me.Height = 7020
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optAlgunosCon_Click()
    On Error GoTo error
    
    sprConceptos.Visible = True
    btnTodos.Visible = True
    btnNinguno.Visible = True
    Me.Height = 9100
'    fraConceptos.Height = Me.Height - 3000
'    sprConceptos.Height = Me.Height - 3500
    LlenaConceptos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optCargos_Click()
    On Error GoTo error
    
    sprConceptos.Visible = False
    btnTodos.Visible = False
    btnNinguno.Visible = False
    fraConceptos.Height = 810
    Me.Height = 7020
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Option1_Click()

End Sub

Private Sub optImp_Click()
spr.Visible = False
Me.Width = 7185

End Sub

Private Sub optPan_Click()
spr.Visible = True
Me.Width = 19230

End Sub

Private Sub optTodosConceptos_Click()
    On Error GoTo error
    
    sprConceptos.Visible = False
    btnTodos.Visible = False
    btnNinguno.Visible = False
    fraConceptos.Height = 810
    Me.Height = 7020
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
    btnBuscaCliente.Visible = False
End Sub

Private Sub optTodosVen_Click()
    txtVendedor.Visible = False
    lblVendedor.Visible = False
    btnBuscaVen.Visible = False
End Sub

Private Sub optUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    btnBuscaCliente.Visible = True
    
    txtCliente = ""
    lblCliente = ""
    txtCliente.SetFocus
End Sub

Private Sub optUnVen_Click()
    txtVendedor.Visible = True
    lblVendedor.Visible = True
    btnBuscaVen.Visible = True
    txtVendedor = ""
    txtVendedor.SetFocus
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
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
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    
    If Trim(txtCliente) <> "" Then
        If Not IsNumeric(txtCliente) Then
            MsgBox "La clave del cliente debe ser numérica", vbExclamation, "Mensaje"
            txtCliente.SetFocus
            Exit Sub
        End If
        
        rsBuscar.Open "Select cvecliente, cliente from clientes where cvecliente = " & Trim(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar) Then
            lblCliente.Caption = rsBuscar!cliente
            'btnBuscar.SetFocus
        Else
            MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
            txtCliente = ""
            txtCliente.SetFocus
            Exit Sub
        End If
    End If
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
        btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVendedor_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtVendedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from vendedores where cvevendedor = " & Val(txtVendedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVendedor = rs!cveVendedor
        lblVendedor = rs!vendedor
    Else
        MsgBox "No existe vendedor con la clave indicada", vbCritical, "Mensaje"
        txtVendedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
