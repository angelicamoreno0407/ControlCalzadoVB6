VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaRelacionVtas 
   BackColor       =   &H00BF6624&
   Caption         =   "Relación de ventas"
   ClientHeight    =   9120
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14130
   LinkTopic       =   "Form1"
   ScaleHeight     =   9120
   ScaleWidth      =   14130
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   760
      Picture         =   "frmConsultaRelacionVtas.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaRelacionVtas.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMomstrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar Fac."
      CausesValidation=   0   'False
      Height          =   810
      Left            =   12300
      Picture         =   "frmConsultaRelacionVtas.frx":0DE5
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   2250
      Width           =   1035
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   8475
      Picture         =   "frmConsultaRelacionVtas.frx":1242
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   2325
      Width           =   735
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H8000000D&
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
      Height          =   765
      Left            =   300
      TabIndex        =   12
      Top             =   915
      Width           =   4185
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   320
         Left            =   690
         TabIndex        =   13
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67043329
         CurrentDate     =   41120
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   320
         Left            =   2520
         TabIndex        =   14
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67043329
         CurrentDate     =   41120
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   255
         TabIndex        =   16
         Top             =   375
         Width           =   360
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2190
         TabIndex        =   15
         Top             =   390
         Width           =   285
      End
   End
   Begin VB.Frame fraClientes 
      BackColor       =   &H8000000D&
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
      Height          =   1095
      Left            =   300
      TabIndex        =   6
      Top             =   1800
      Width           =   4875
      Begin VB.CommandButton btnBuscaCliente 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmConsultaRelacionVtas.frx":169F
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   420
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   9
         Top             =   420
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.OptionButton optUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   8
         Top             =   360
         Width           =   1005
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   7
         Top             =   360
         Value           =   -1  'True
         Width           =   780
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
         TabIndex        =   11
         Top             =   780
         Visible         =   0   'False
         Width           =   4455
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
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
      Height          =   765
      Left            =   4650
      TabIndex        =   2
      Top             =   915
      Width           =   2835
      Begin VB.OptionButton optA 
         BackColor       =   &H8000000D&
         Caption         =   "A"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1200
         TabIndex        =   5
         Top             =   300
         Width           =   675
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H8000000D&
         Caption         =   "B"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2040
         TabIndex        =   4
         Top             =   300
         Width           =   675
      End
      Begin VB.OptionButton optTodos 
         BackColor       =   &H8000000D&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   5550
      TabIndex        =   1
      Top             =   2175
      Width           =   1875
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5340
      Left            =   75
      TabIndex        =   0
      Top             =   3150
      Width           =   13440
      _Version        =   524288
      _ExtentX        =   23707
      _ExtentY        =   9419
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
      SpreadDesigner  =   "frmConsultaRelacionVtas.frx":196F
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
      Height          =   255
      Left            =   5550
      TabIndex        =   17
      Top             =   1875
      Width           =   675
   End
End
Attribute VB_Name = "frmConsultaRelacionVtas"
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

Private Sub btnBuscaCliente_Click()
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varAyudaCatalogo = "Clientes"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    rsBuscar.Open "select cvecliente as num_cli, cliente as nom_Cli from clientes where cvecliente = " & varcveAyuda, de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar!nom_cli) Then
        txtCliente = rsBuscar!num_cli
        lblCliente.Caption = rsBuscar!nom_cli
        'btnBuscar.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
        txtCliente = ""
        txtCliente.SetFocus
        Exit Sub
    End If
End Sub

Private Sub btnBuscar_Click()
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha fonal", vbCritical, "Mensaje": Exit Sub
    If optUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    varFiltro = " where (e.fechaemision >= '" & FechaFormatoSQL(dtpDel.Value) & "' and e.fechaemision <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    varFiltro = varFiltro & " and e.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    
    If optA Then varFiltro = varFiltro & " and e.tipo = 'A'"
    If optB Then varFiltro = varFiltro & " and e.tipo = 'B'"
    
    If optUnCte Then varFiltro = varFiltro & " and e.cliente = " & Val(txtCliente)
    
    rs.Open "select e.FechaEmision, e.Tipo, e.Serie, e.NumFactura, cte.cvecliente, cte.cliente, c.monto, c.Saldo, m.Moneda, e.estatus " & _
        "from EncFacturas e " & _
        "inner join clientes cte on e.Cliente = cte.cvecliente " & _
        "inner join monedas m on e.Moneda = m.cveMoneda " & _
        "inner join CargosCli c on e.FolioCob = c.foliocargo " & _
        varFiltro & _
        "order by e.FechaEmision", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!Fechaemision
                .Col = 2: .Text = rs!tipo
                .Col = 3: .Text = rs!serie
                .Col = 4: .Text = rs!numfactura
                .Col = 5: .Text = rs!cvecliente
                .Col = 6: .Text = rs!cliente
                .Col = 7: .Text = Format(rs!monto, "#,##0.00")
                .Col = 8: .Text = Format(rs!saldo, "#,##0.00")
                .Col = 9: .Text = rs!Moneda
                .Col = 10
                If rs!Estatus = "A" Then .Text = "Activa": .ForeColor = vbBlack
                If rs!Estatus = "C" Then .Text = "Cancelada": .ForeColor = vbRed
                
                rs.MoveNext
                r = r + 1
            Loop
        End With
    End If
End Sub

Private Sub btnImprimir_Click()
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha fonal", vbCritical, "Mensaje": Exit Sub
    If optUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
       
    Dim varFiltro As String
    
    varFiltro = " where (e.fechaemision >= '" & FechaFormatoSQL(dtpDel.Value) & "' and e.fechaemision <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    varFiltro = varFiltro & " and e.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    
    If optA Then varFiltro = varFiltro & " and e.tipo = 'A'"
    If optB Then varFiltro = varFiltro & " and e.tipo = 'B'"
    
    If optUnCte Then varFiltro = varFiltro & " and e.cliente = " & Val(txtCliente)
    
    With arConsultaRelacionVtas
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select e.FechaEmision, e.Tipo, e.Serie, e.NumFactura, cte.cvecliente, cte.cliente, c.importe, c.saldo, m.Moneda, e.estatus " & _
        "from EncFacturas e " & _
        "inner join clientes cte on e.Cliente = cte.cvecliente " & _
        "inner join monedas m on e.Moneda = m.cveMoneda " & _
        "inner join CargosCli c on e.FolioCob = c.folioCargo " & _
        varFiltro & _
        "order by e.FechaEmision"
        
        .lblParam1 = "Movimientos del  " & dtpDel.Value & "  al  " & dtpAl.Value
        If optA Then
            .lblParam2 = "Documentos :  Solo  A"
        ElseIf optB Then
            .lblParam2 = "Documentos :  Solo  B"
        Else
            .lblParam2 = "Documentos :  Solo  A y B"
        End If
        
        If optUnCte Then .lblParam3 = "Cliente :  " & lblCliente Else .lblParam3 = "Cliente  :  Todos"
        
        .lblParam4 = "Moneda  :  " & cboMonedas.Text
        
        .lblFecImp = FechaYHoraNormalServidor
        
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 300
        
        .Show 1
    End With
End Sub

Private Sub btnMomstrar_Click()
    Unload Me
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    LlenaMonedas
    dtpDel.Value = Date
    dtpAl.Value = Date
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
    btnBuscaCliente.Visible = False
End Sub

Private Sub optUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    btnBuscaCliente.Visible = True
    
    txtCliente = ""
    lblCliente = ""
    txtCliente.SetFocus
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    With sprDet
        .Row = Row
        .Col = 2: varTipoAyuda = Trim(.Text)
        .Col = 3: varSerieAyuda = Trim(.Text)
        .Col = 4: varFolioAyuda = Val(.Text)
    End With
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    With sprDet
        .Row = Row
        .Col = 2: varTipoAyuda = Trim(.Text)
        .Col = 3: varSerieAyuda = Trim(.Text)
        .Col = 4: varFolioAyuda = Val(.Text)
    End With
    
    Unload Me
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
        
        rsBuscar.Open "Select cvecliente as num_cli, cliente as nom_cli from clientes where cvecliente = " & Trim(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar) Then
            lblCliente.Caption = rsBuscar!nom_cli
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

