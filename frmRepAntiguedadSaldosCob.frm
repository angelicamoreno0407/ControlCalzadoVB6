VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepAntiguedadSaldosCob 
   BackColor       =   &H00BF6624&
   Caption         =   "Antigüedad de saldos de clientes"
   ClientHeight    =   9645
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   18900
   LinkTopic       =   "Form1"
   ScaleHeight     =   9645
   ScaleWidth      =   18900
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprDatos 
      Height          =   6465
      Left            =   5475
      TabIndex        =   29
      Top             =   2325
      Width           =   12990
      _Version        =   524288
      _ExtentX        =   22913
      _ExtentY        =   11404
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
      SpreadDesigner  =   "frmRepAntiguedadSaldosCob.frx":0000
   End
   Begin VB.Frame frmMostrar 
      BackColor       =   &H00BF6624&
      Caption         =   "Mostrar"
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
      Left            =   5400
      TabIndex        =   26
      Top             =   1050
      Width           =   2865
      Begin VB.OptionButton optImpreso 
         BackColor       =   &H00BF6624&
         Caption         =   "Impreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   28
         Top             =   300
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optPantalla 
         BackColor       =   &H00BF6624&
         Caption         =   "Pantalla"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1575
         TabIndex        =   27
         Top             =   300
         Width           =   990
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
      Height          =   765
      Left            =   375
      TabIndex        =   23
      Top             =   1050
      Width           =   2265
      Begin VB.OptionButton optTabulado 
         BackColor       =   &H00BF6624&
         Caption         =   "Tabulado"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   25
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optNormal 
         BackColor       =   &H00BF6624&
         Caption         =   "Normal"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   24
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   375
      TabIndex        =   21
      Top             =   2250
      Width           =   1875
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo Doc."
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
      Left            =   375
      TabIndex        =   17
      Top             =   5025
      Width           =   4140
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   20
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   19
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optSoloA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   18
         Top             =   300
         Width           =   990
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   760
      Picture         =   "frmRepAntiguedadSaldosCob.frx":06A6
      Style           =   1  'Graphical
      TabIndex        =   16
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
      Picture         =   "frmRepAntiguedadSaldosCob.frx":0BC1
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Cargos"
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
      Left            =   2400
      TabIndex        =   10
      Top             =   1950
      Width           =   2115
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   1950
         TabIndex        =   11
         Top             =   150
         Visible         =   0   'False
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67174401
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   525
         TabIndex        =   12
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67174401
         CurrentDate     =   43539
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
         Top             =   375
         Width           =   240
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1800
         TabIndex        =   13
         Top             =   225
         Visible         =   0   'False
         Width           =   315
      End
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
      Height          =   915
      Left            =   375
      TabIndex        =   5
      Top             =   3975
      Width           =   4140
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   8
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   7
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optSoloUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   6
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   9
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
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
      Height          =   915
      Left            =   375
      TabIndex        =   0
      Top             =   2925
      Width           =   4140
      Begin VB.OptionButton optSoloUnVendedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   4
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosVendedores 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.TextBox txtVendedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   1
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label lblVendedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   2
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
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
      TabIndex        =   22
      Top             =   2025
      Width           =   750
   End
End
Attribute VB_Name = "frmRepAntiguedadSaldosCob"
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

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim varFiltro As String
    
    'If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": dtpDel.SetFocus: Exit Sub
    If optSoloUnVendedor Then If Trim(txtVendedor) = "" Then MsgBox "Indique el vendedor", vbCritical, "Mensaje": txtVendedor.SetFocus: Exit Sub
    If Trim(optSoloUnCte) Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    If Trim(cboMonedas.Text) = "" Then MsgBox "Indique una moneda", vbCritical, "Mensaje": cboMonedas.SetFocus: Exit Sub
    
    
    ' consulta con rango de fechas
    'varFiltro = "where cc.saldo > 0 and (cc.fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cc.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and cc.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    
    ' consulta solo con una fecha de corte de los cargos
    If OptNormal Then
        varFiltro = "where cc.saldo > 0 and cc.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and cc.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    Else
        varFiltro = "where cc.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and cc.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    End If
    
    If optSoloUnVendedor Then varFiltro = varFiltro & " and cc.vendedor = " & Val(txtVendedor)
    If optSoloUnCte Then varFiltro = varFiltro & " and cc.cliente = " & Val(txtCliente)
    If optSoloA Then varFiltro = varFiltro & " and cc.tipodoc = 'A'"
    If optSoloB Then varFiltro = varFiltro & " and cc.tipodoc = 'B'"
    
    If OptNormal Then
        If optImpreso Then
                With arRepAntiguedadSaldosCob
                    .adoDatos.ConnectionString = de.cn.ConnectionString
                    .adoDatos.Source = "select v.cveVendedor, v.Vendedor, c.cveCliente, c.Cliente, rs.contacto, rs.telefono, rs.cverazonsocial, rs.razonsocial, cc.FolioCargo, con.concepto, cc.fecha, cc.referencia, cc.monto, cc.saldo, cc.observaciones, abs(datediff(d, GETDATE(), cc.fecha)) as Retraso " & _
                        "from CargosCli cc " & _
                        "inner join clientes c on cc.Cliente = c.cveCliente " & _
                        "inner join razonessociales rs on cc.razonsocial = rs.cverazonsocial " & _
                        "inner join Vendedores v on cc.Vendedor = v.cveVendedor " & _
                        "inner join conceptoscob con on cc.conceptocargo = con.cveconcepto " & _
                        varFiltro & _
                        " order by v.vendedor, c.cliente, rs.razonsocial, cc.foliocargo"
                        
                
                    .PageSettings.TopMargin = 700
                    .PageSettings.RightMargin = 50
                    .PageSettings.LeftMargin = 400
                    .PageSettings.BottomMargin = 300
                    
                    '.lblParam1 = "Movimientos del  " & dtpDel.Value & "  al   " & dtpAl.Value
                    .lblParam1 = "Cargos al   " & dtpAl.Value
                    
                    If optTodosVendedores Then .lblParam2 = "Todos los vendedores" Else .lblParam2 = "Vendedor  :  " & lblVendedor
                    If optTodosCtes Then .lblParam3 = "Todos los clientes" Else .lblParam3 = "Cliente   :   " & lblCliente
                    If optTodosDoc Then .lblParam4 = "Todos los tipos de documentos"
                    If optSoloA Then .lblParam4 = "Solo A"
                    If optSoloB Then .lblParam4 = "Solo B"
                    .lblParam5 = "Moneda   :    " & cboMonedas.Text
                    
                    .lblFecImprime = FechaYHoraNormalServidor
                    
                    .Show
                End With
        Else
                Dim rsPantalla As ADODB.Recordset
                Set rsPantalla = New ADODB.Recordset
                rsPantalla.Open "select v.cveVendedor, v.Vendedor, c.cveCliente, c.Cliente, rs.contacto, rs.telefono, rs.cverazonsocial, rs.razonsocial, cc.FolioCargo, con.concepto, cc.fecha, cc.referencia, cc.monto, cc.saldo, cc.observaciones, abs(datediff(d, GETDATE(), cc.fecha)) as Retraso " & _
                "from CargosCli cc " & _
                "inner join clientes c on cc.Cliente = c.cveCliente " & _
                "inner join razonessociales rs on cc.razonsocial = rs.cverazonsocial " & _
                "inner join Vendedores v on cc.Vendedor = v.cveVendedor " & _
                "inner join conceptoscob con on cc.conceptocargo = con.cveconcepto " & _
                varFiltro & _
                " order by v.vendedor, c.cliente, rs.razonsocial, cc.foliocargo", de.cn, adOpenKeyset, adLockReadOnly
                sprDatos.MaxRows = 0
                sprDatos.MaxRows = rsPantalla.RecordCount
                Dim xi
                For xi = 1 To rsPantalla.RecordCount
                sprDatos.Row = xi
                sprDatos.Col = 1
                sprDatos.Text = rsPantalla!CVEvENDEDOR
                sprDatos.Col = 2
                sprDatos.Text = rsPantalla!vendedor
                sprDatos.Col = 3
                sprDatos.Text = rsPantalla!CVEcliente
                sprDatos.Col = 4
                sprDatos.Text = rsPantalla!Cliente
                sprDatos.Col = 5
                sprDatos.Text = rsPantalla!cverazonsocial
                sprDatos.Col = 6
                sprDatos.Text = rsPantalla!razonsocial
                sprDatos.Col = 7
                sprDatos.Text = rsPantalla!foliocargo
                sprDatos.Col = 8
                sprDatos.Text = rsPantalla!Concepto
                sprDatos.Col = 9
                sprDatos.Text = rsPantalla!Fecha
                sprDatos.Col = 10
                sprDatos.Text = rsPantalla!referencia
                sprDatos.Col = 11
                sprDatos.Text = Format(rsPantalla!monto, "###,##0.00")
                sprDatos.Col = 12
                sprDatos.Text = Format(rsPantalla!saldo, "###,##0.00")
                sprDatos.Col = 13
                sprDatos.Text = rsPantalla!observaciones
                sprDatos.Col = 14
                sprDatos.Text = rsPantalla!retraso
                
                rsPantalla.MoveNext
                Next xi
                rsPantalla.Close
        
        End If
    Else
        With arRepAntiguedadSaldosCobRangos
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select v.cveVendedor, v.Vendedor, c.cveCliente, c.Cliente, rs.cverazonsocial, rs.razonsocial, cc.FolioCargo, con.concepto, cc.fecha, cc.referencia, cc.monto, cc.Retraso1, cc.Retraso2, cc.Retraso3, cc.Retraso4, cc.observaciones, abs(datediff(d, GETDATE(), cc.fecha)) as Retraso " & _
                "from (select foliocargo, cliente, razonsocial, fecha, conceptocargo, referencia, monto, saldo as Retraso1, 0 as retraso2, 0 as retraso3, 0 as retraso4, moneda, Vendedor, TipoDoc, observaciones from cargoscli where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) <= 30 " & _
                    "Union " & _
                    "select foliocargo, cliente, razonsocial, fecha, conceptocargo, referencia, monto, 0 as Retraso1, saldo as retraso2, 0 as retraso3, 0 as retraso4, moneda, Vendedor, TipoDoc, observaciones from cargoscli   where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) between 31 and 45 " & _
                    "Union " & _
                    "select foliocargo, cliente, razonsocial, fecha, conceptocargo, referencia, monto, 0 as Retraso1, 0 as retraso2, saldo as retraso3, 0 as retraso4, moneda, Vendedor, TipoDoc, observaciones from cargoscli   where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) between 46 and 60 " & _
                    "Union " & _
                    "select foliocargo, cliente, razonsocial, fecha, conceptocargo, referencia, monto, 0 as Retraso1, 0 as retraso2, 0 as retraso3, saldo as retraso4, moneda, Vendedor, TipoDoc, observaciones from cargoscli   where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) > 60 " & _
                ") cc " & _
                "inner join clientes c on cc.Cliente = c.cveCliente " & _
                "inner join razonessociales rs on cc.razonsocial = rs.cverazonsocial " & _
                "inner join Vendedores v on cc.Vendedor = v.cveVendedor " & _
                "inner join conceptoscob con on cc.conceptocargo = con.cveconcepto " & _
                varFiltro & _
                " order by v.vendedor, c.cliente, rs.razonsocial, cc.foliocargo"
                            
        
            .PageSettings.TopMargin = 700
            .PageSettings.RightMargin = 50
            .PageSettings.LeftMargin = 400
            .PageSettings.BottomMargin = 300
            
            '.lblParam1 = "Movimientos del  " & dtpDel.Value & "  al   " & dtpAl.Value
            .lblParam1 = "Cargos al   " & dtpAl.Value
            
            If optTodosVendedores Then .lblParam2 = "Todos los vendedores" Else .lblParam2 = "Vendedor  :  " & lblVendedor
            If optTodosCtes Then .lblParam3 = "Todos los clientes" Else .lblParam3 = "Cliente   :   " & lblCliente
            If optTodosDoc Then .lblParam4 = "Todos los tipos de documentos"
            If optSoloA Then .lblParam4 = "Solo A"
            If optSoloB Then .lblParam4 = "Solo B"
            .lblParam5 = "Moneda   :    " & cboMonedas.Text
            
            .lblFecImprime = FechaYHoraNormalServidor
            
            .Show
        End With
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
    LlenaMonedas
    dtpDel.Value = Date
    dtpAl.Value = Date
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optNormal_Click()
If OptNormal.Value = True Then
    sprDatos.Visible = True
    frmMostrar.Visible = True
Else
    sprDatos.Visible = False
    frmMostrar.Visible = False
End If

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

Private Sub optTabulado_Click()
If optTabulado.Value = True Then
    sprDatos.Visible = False
    frmMostrar.Visible = False
Else
    sprDatos.Visible = True
    frmMostrar.Visible = True
End If
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodosVendedores_Click()
    txtVendedor.Visible = False
    txtVendedor.Visible = False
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
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!CVEcliente
        lblCliente = rs!Cliente
    Else
        MsgBox "No existe cliente con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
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
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from vendedores where cvevendedor = " & Val(txtVendedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVendedor = rs!CVEvENDEDOR
        lblVendedor = rs!vendedor
    Else
        MsgBox "No existe vendedor con la clave indicada", vbCritical, "Mensaje"
        txtVendedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
