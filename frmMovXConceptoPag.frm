VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmMovXConceptoPag 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de movimientos por concepto (Pagos)"
   ClientHeight    =   5940
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7305
   LinkTopic       =   "Form1"
   ScaleHeight     =   5940
   ScaleWidth      =   7305
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1125
      TabIndex        =   25
      Top             =   1050
      Width           =   2175
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmMovXConceptoPag.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   24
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
      Picture         =   "frmMovXConceptoPag.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   0
      Width           =   735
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
      Height          =   810
      Left            =   225
      TabIndex        =   15
      Top             =   4575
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
         SpreadDesigner  =   "frmMovXConceptoPag.frx":0DE5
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
      Left            =   300
      TabIndex        =   10
      Top             =   1575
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
         Format          =   67960833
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
         Format          =   67960833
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
   Begin VB.Frame fraProveedores 
      BackColor       =   &H00BF6624&
      Caption         =   "Proveedores"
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
      Left            =   300
      TabIndex        =   4
      Top             =   2625
      Width           =   4875
      Begin VB.CommandButton btnBuscaProv 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmMovXConceptoPag.frx":12D5
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   345
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   7
         Top             =   345
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.OptionButton optUnProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   6
         Top             =   285
         Width           =   1155
      End
      Begin VB.OptionButton optTodosProv 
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
      Begin VB.Label lblProveedor 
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
      Left            =   300
      TabIndex        =   0
      Top             =   3750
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
      Left            =   300
      TabIndex        =   26
      Top             =   1125
      Width           =   750
   End
End
Attribute VB_Name = "frmMovXConceptoPag"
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
    
    rs.Open "select * from conceptosPag order by cveconcepto", de.cn, adOpenKeyset, adLockReadOnly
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

Private Sub btnBuscaProv_Click()
    On Error GoTo error

    varAyudaCatalogo = "Proveedores"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    
    txtProveedor = varcveAyuda
    txtProveedor_Validate True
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
    
    If optUnProv Then
        If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
        txtProveedor_Validate True
        varFiltro = varFiltro & " and d.proveedor = " & Val(txtProveedor)
    End If
    
    If optA Then varFiltro = varFiltro & " and d.tipodoc = 'A'"
    If optB Then varFiltro = varFiltro & " and d.tipodoc = 'B'"
    
    If optCargos Then varFiltro = varFiltro & " and cc.efecto = 'Cargo' "
    If optAbonos Then varFiltro = varFiltro & " and cc.efecto = 'Abono' "
    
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
    
    With arRepMovXConceptoPag
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select d.tipomov, cc.concepto, d.folio,d.fecha, cte.cveProveedor, cte.Proveedor, d.TipoDoc, d.referencia, d.monto, d.Observaciones " & _
            "from ( " & _
                "select 'Cargos' as TipoMov, foliocargo as folio, Proveedor, fecha, conceptocargo as concepto, referencia, monto, moneda, tipodoc, observaciones " & _
                "from CargosProv " & _
                "Union " & _
                "select 'Abonos' as TipoMov, ac.FolioAbono as Folio, cc.Proveedor, ac.fecha, ac.conceptoabono as concepto, ac.referencias as referencia, ac.abonototal as Monto, cc.moneda, cc.tipodoc, ac.observaciones " & _
                "from AbonosProv ac " & _
                "inner join AbonosProvDet acd on ac.folioabono = acd.FolioAbono " & _
                "inner join CargosProv cc on acd.foliocargo = cc.foliocargo " & _
                ") d " & _
            "inner join conceptosPag cc on d.concepto = cc.cveConcepto " & _
            "inner join proveedores cte on d.Proveedor = cte.cveProveedor " & _
            varFiltro & varConceptos & _
            " order by d.tipomov, cc.concepto, cte.Proveedor, d.folio "
                
        .PageSettings.TopMargin = 800
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.BottomMargin = 300
        
        .lblParam1 = "Movimientos del  " & dtpDel.Value & "  al  " & dtpAl.Value
        
        If optUnProv Then .lblParam2 = "Proveedor  :   " & lblProveedor Else .lblParam2 = "Proveedores  :  TODOS"
        
        If optA Then .lblParam3 = "Tipo  :  Solo A"
        If optB Then .lblParam3 = "Tipo  :  Solo B"
        If optTodos Then .lblParam3 = "Tipo documento :  TODOS"
        
        If optTodosConceptos Then .lblParam4 = "Conceptos:  Todos"
        If optCargos Then .lblParam4 = "Conceptos : Solo cargos"
        If optAbonos Then .lblParam4 = "Concpetos : Solo abonos"
        If optAlgunosCon Then .lblParam4 = "Conceptos : Solo algunos"
        
        .lblParam5 = "Moneda  :  " & cboMonedas.Text
        
        .lblFecImp = FechaYHoraNormalServidor
        
        .Show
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

Private Sub optTodosProv_Click()
    txtProveedor.Visible = False
    lblProveedor.Visible = False
    btnBuscaProv.Visible = False
End Sub


Private Sub optUnProv_Click()
    txtProveedor.Visible = True
    lblProveedor.Visible = True
    btnBuscaProv.Visible = True
    
    txtProveedor = ""
    lblProveedor = ""
    txtProveedor.SetFocus
End Sub


Private Sub txtProveedor_Change()
    lblProveedor = ""
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            btnBuscaProv.SetFocus
            btnBuscaProv_Click
            Exit Sub
        End If
        txtProveedor_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    
    If Trim(txtProveedor) <> "" Then
        If Not IsNumeric(txtProveedor) Then
            MsgBox "La clave del proveedor debe ser numérica", vbExclamation, "Mensaje"
            txtProveedor.SetFocus
            Exit Sub
        End If
        
        rsBuscar.Open "Select cveProveedor, Proveedor from proveedores where cveProveedor = " & Trim(txtProveedor), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar) Then
            lblProveedor.Caption = rsBuscar!Proveedor
            'btnBuscar.SetFocus
        Else
            MsgBox "No existe proveedor con esta clave", vbExclamation, "Mensaje"
            txtProveedor = ""
            txtProveedor.SetFocus
            Exit Sub
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

