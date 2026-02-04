VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmAuxDeMovimientosCob 
   BackColor       =   &H00BF6624&
   Caption         =   "Auxuliar de movimientos"
   ClientHeight    =   4680
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5790
   LinkTopic       =   "Form1"
   ScaleHeight     =   4680
   ScaleWidth      =   5790
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1125
      TabIndex        =   23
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
      Picture         =   "frmAuxDeMovimientosCob.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   22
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
      Picture         =   "frmAuxDeMovimientosCob.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   21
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
      Left            =   4875
      TabIndex        =   15
      Top             =   375
      Visible         =   0   'False
      Width           =   4875
      Begin VB.OptionButton optTodosVen 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   19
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
         TabIndex        =   18
         Top             =   285
         Width           =   1155
      End
      Begin VB.TextBox txtVendedor 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   17
         Top             =   345
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.CommandButton btnBuscaVen 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmAuxDeMovimientosCob.frx":0DE5
         Style           =   1  'Graphical
         TabIndex        =   16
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
         TabIndex        =   20
         Top             =   675
         Visible         =   0   'False
         Width           =   4455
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
         Format          =   79429633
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
         Format          =   79429633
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
      Left            =   300
      TabIndex        =   4
      Top             =   2475
      Width           =   4875
      Begin VB.CommandButton btnBuscaCliente 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmAuxDeMovimientosCob.frx":10B5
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
      Left            =   300
      TabIndex        =   0
      Top             =   3600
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
      TabIndex        =   24
      Top             =   1050
      Width           =   750
   End
End
Attribute VB_Name = "frmAuxDeMovimientosCob"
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
                .ItemData(.NewIndex) = rsMoneda!cveMoneda
                rsMoneda.MoveNext
            Loop
            cboMonedas.ListIndex = 0
        End If
    End With
End Sub

'Private Sub LlenaConceptos()
'    Dim rs As ADODB.Recordset
'    Dim r As Integer
'
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from conceptoscob order by cveconcepto", de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        With sprConceptos
'            .MaxRows = 0
'            .MaxRows = rs.RecordCount
'            r = 1
'            Do While Not rs.EOF
'                .Row = r
'                .Col = 1: .Text = rs!cveconcepto
'                .Col = 2: .Text = rs!concepto
'                .Col = 3: .Value = True
'
'                r = r + 1
'                rs.MoveNext
'            Loop
'        End With
'    End If
'End Sub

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
    
    varFiltro = " where d.cvemoneda = " & cboMonedas.ItemData(cboMonedas.ListIndex) & " and (fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    If optUnCte Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        txtCliente_Validate True
        varFiltro = varFiltro & " and cvecliente = " & Val(txtCliente)
    End If
    
    If optA Then varFiltro = varFiltro & " and tipodoc = 'A'"
    If optB Then varFiltro = varFiltro & " and tipodoc = 'B'"

    
'    If optUnVen Then
'        If Trim(txtVendedor) = "" Then MsgBox "Indique el vendedor", vbCritical, "Mensaje": Exit Sub
'        txtVendedor_Validate True
'        varFiltro = varFiltro & " and d.vendedor = " & Val(txtVendedor)
'    End If
    
'    If optAlgunosCon Then
'        With sprConceptos
'            If .MaxRows > 0 Then
'                For r = 1 To .MaxRows
'                    .Row = r
'                    .Col = 3
'                    If .Value = True Then
'                        .Col = 1
'                        If Trim(varConceptos) = "" Then
'                            varConceptos = " and d.concepto in(" & Val(.Text)
'                        Else
'                            varConceptos = varConceptos & ", " & Val(.Text)
'                        End If
'                    End If
'                Next
'            End If
'        End With
'
'        If varConceptos <> "" Then varConceptos = varConceptos & ")" Else MsgBox "Debe seleccionar por lo menos un concepto. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
'    End If
    
    With arRepAuxMovCob
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select * " & _
            "from ( " & _
                "select cc.foliocargo as FolioMov, c.cveCliente, c.Cliente, rs.cveRazonSocial, rs.RazonSocial, cco.cveConcepto, cco.Concepto, cc.Fecha, cc.Referencia, cc.Monto as Cargos, 0 as Abonos, m.cvemoneda, m.moneda, cc.TipoDoc, cc.Observaciones, cc.FechaMov " & _
                "from cargoscli cc " & _
                "inner join Clientes c on cc.Cliente = c.cveCliente " & _
                "inner join RazonesSociales rs on cc.RazonSocial = rs.cveRazonSocial " & _
                "inner join ConceptosCob cco on cc.ConceptoCargo = cco.cveConcepto " & _
                "inner join monedas m on cc.moneda = m.cveMoneda " & _
                "Union " & _
                "select ac.folioabono as FolioMov, c.cveCliente, c.Cliente, rs.cveRazonSocial, rs.RazonSocial, cco.cveConcepto, cco.Concepto, ac.fecha, ac.referencias as referencia, 0 as Cargos, ac.abonototal as Abonos,m.cvemoneda, m.Moneda, cc.TipoDoc, ac.Observaciones, ac.fecharegistro " & _
                "from AbonosCli ac " & _
                "inner join AbonosCliDet acd on ac.FolioAbono = acd.FolioAbono " & _
                "inner join CargosCli cc on acd.FolioCargo = cc.FolioCargo " & _
                "inner join Clientes c on cc.Cliente = c.cveCliente " & _
                "inner join RazonesSociales rs on cc.RazonSocial = rs.cveRazonSocial " & _
                "inner join Monedas m on cc.Moneda = m.cveMoneda " & _
                "inner join ConceptosCob cco on ac.conceptoabono = cco.cveconcepto " & _
                ") d " & _
            varFiltro & _
            "order by cliente, razonsocial, Fecha, fechamov "
                
        .PageSettings.TopMargin = 800
        .PageSettings.LeftMargin = 250
        .PageSettings.RightMargin = 50
        .PageSettings.BottomMargin = 300
        
        .lblParam1 = "Movimientos del  " & dtpDel.Value & "  al  " & dtpAl.Value
        
'        If optUnVen Then .lblParam2 = "Vendedor  :   " & lblVendedor Else .lblParam2 = "Vendedores  :  TODOS"
        
        If optUnCte Then .lblParam2 = "Cliente  :   " & lblCliente Else .lblParam2 = "Clientes  :  TODOS"
        
        If optA Then .lblParam3 = "Tipo  :  Solo A"
        If optB Then .lblParam3 = "Tipo  :  Solo B"
        If optTodos Then .lblParam3 = "Tipo documento :  TODOS"
        
        .lblParam4 = "Moneda  :  " & cboMonedas.Text
        
'        If optTodosConceptos Then .lblParam4 = "Conceptos:  Todos"
'        If optCargos Then .lblParam4 = "Conceptos : Solo cargos"
'        If optAbonos Then .lblParam4 = "Concpetos : Solo abonos"
'        If optAlgunosCon Then .lblParam4 = "Conceptos : Solo algunos"
'
        .lblFecImp = FechaYHoraNormalServidor
        
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub btnNinguno_Click()
'    Dim r As Integer
'
'    With sprConceptos
'        If .MaxRows > 0 Then
'            For r = 1 To .MaxRows
'                .Row = r
'                .Col = 3: .Value = False
'            Next
'        End If
'    End With
'End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

'Private Sub btnTodos_Click()
'    Dim r As Integer
'
'    With sprConceptos
'        If .MaxRows > 0 Then
'            For r = 1 To .MaxRows
'                .Row = r
'                .Col = 3: .Value = True
'            Next
'        End If
'    End With
'End Sub

Private Sub Form_Load()
    dtpDel.Value = Date
    dtpAl.Value = Date
    
    LlenaMonedas
End Sub

Private Sub optAbonos_Click()
'    On Error GoTo error
'
'    sprConceptos.Visible = False
'    btnTodos.Visible = False
'    btnNinguno.Visible = False
'    fraConceptos.Height = 810
'    Me.Height = 7020
'
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optAlgunosCon_Click()
'    On Error GoTo error
'
'    sprConceptos.Visible = True
'    btnTodos.Visible = True
'    btnNinguno.Visible = True
'    Me.Height = 9100
''    fraConceptos.Height = Me.Height - 3000
''    sprConceptos.Height = Me.Height - 3500
'    LlenaConceptos
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optCargos_Click()
'    On Error GoTo error
'
'    sprConceptos.Visible = False
'    btnTodos.Visible = False
'    btnNinguno.Visible = False
'    fraConceptos.Height = 810
'    Me.Height = 7020
'
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optTodosConceptos_Click()
'    On Error GoTo error
'
'    sprConceptos.Visible = False
'    btnTodos.Visible = False
'    btnNinguno.Visible = False
'    fraConceptos.Height = 810
'    Me.Height = 7020
'
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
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
