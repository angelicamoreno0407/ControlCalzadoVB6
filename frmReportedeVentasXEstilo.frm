VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmReportedeVentasXEstilo 
   BackColor       =   &H00BF6624&
   Caption         =   "Ventas por estilo"
   ClientHeight    =   7830
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4980
   LinkTopic       =   "Form1"
   ScaleHeight     =   7830
   ScaleWidth      =   4980
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Serie "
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
      TabIndex        =   26
      Top             =   6675
      Width           =   4140
      Begin VB.ComboBox cboSeries 
         Height          =   315
         Left            =   375
         TabIndex        =   27
         Top             =   300
         Width           =   1620
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmReportedeVentasXEstilo.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   0
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmReportedeVentasXEstilo.frx":051B
      DownPicture     =   "frmReportedeVentasXEstilo.frx":0DE5
      DragIcon        =   "frmReportedeVentasXEstilo.frx":16AF
      Height          =   735
      Left            =   0
      MouseIcon       =   "frmReportedeVentasXEstilo.frx":1F79
      Picture         =   "frmReportedeVentasXEstilo.frx":2843
      Style           =   1  'Graphical
      TabIndex        =   24
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   760
   End
   Begin VB.Frame Frame5 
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
      TabIndex        =   20
      Top             =   5775
      Width           =   4140
      Begin VB.OptionButton optSoloA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   23
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   22
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   21
         Top             =   300
         Width           =   990
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Concentrado por"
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
      Height          =   1590
      Left            =   375
      TabIndex        =   15
      Top             =   975
      Width           =   4065
      Begin VB.OptionButton optEstCorComMar 
         BackColor       =   &H00BF6624&
         Caption         =   "Estilo, corrida, combinación y marca "
         ForeColor       =   &H00FFFFFF&
         Height          =   250
         Left            =   150
         TabIndex        =   19
         Top             =   300
         Value           =   -1  'True
         Width           =   2910
      End
      Begin VB.OptionButton optEstCorCom 
         BackColor       =   &H00BF6624&
         Caption         =   "Estilo, corrida, combinación "
         ForeColor       =   &H00FFFFFF&
         Height          =   250
         Left            =   150
         TabIndex        =   18
         Top             =   585
         Width           =   2385
      End
      Begin VB.OptionButton optEstCor 
         BackColor       =   &H00BF6624&
         Caption         =   "Estilo, corrida"
         ForeColor       =   &H00FFFFFF&
         Height          =   250
         Left            =   150
         TabIndex        =   17
         Top             =   885
         Width           =   1335
      End
      Begin VB.OptionButton optEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Estilo"
         ForeColor       =   &H00FFFFFF&
         Height          =   250
         Left            =   150
         TabIndex        =   16
         Top             =   1200
         Width           =   810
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
      TabIndex        =   10
      Top             =   3675
      Width           =   4140
      Begin VB.TextBox txtVendedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   13
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosVendedores 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   12
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optSoloUnVendedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   11
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblVendedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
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
      Top             =   4725
      Width           =   4140
      Begin VB.OptionButton optSoloUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   8
         Top             =   300
         Width           =   990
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
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   6
         Top             =   300
         Visible         =   0   'False
         Width           =   915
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
      Left            =   375
      TabIndex        =   0
      Top             =   2715
      Width           =   4140
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   1
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2475
         TabIndex        =   2
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   43539
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   4
         Top             =   375
         Width           =   315
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   3
         Top             =   375
         Width           =   240
      End
   End
End
Attribute VB_Name = "frmReportedeVentasXEstilo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varFiltro As String
    Dim varGrupo As String
    Dim varEmcabezado As String
    
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": dtpDel.SetFocus: Exit Sub
    If optSoloUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    If optSoloUnVendedor Then If Trim(txtVendedor) = "" Then MsgBox "Indique el vendedor", vbExclamation, "Mensaje": txtVendedor.SetFocus: Exit Sub
    
    
    
    varFiltro = " where ef.estatus = 'A' and ef.refacturacion = 'NO' and (ef.fechaemision >= '" & FechaFormatoSQL(dtpDel.Value) & "' and ef.fechaemision <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    If optSoloUnCte Then
        If Trim(lblCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and  c.cveCliente = " & Val(txtCliente)
    End If
    
    If optSoloUnVendedor Then
        If Trim(lblVendedor) = "" Then MsgBox "Indique el vendedor", vbCritical, "Mensaje": txtVendedor.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and  v.cvevendedor = " & Val(txtVendedor)
    End If
    
    If optEstCorComMar = True Then
        varGrupo = ", p.cvecorrida, p.corrida, p.cveCombinacion, p.combinacion, p.marca"
        varEmcabezado = ", p.cvecorrida, p.corrida, p.cveCombinacion, p.combinacion, p.marca"
    End If
    If optEstCorCom = True Then
        varGrupo = ", p.cvecorrida, p.corrida, p.cveCombinacion, p.combinacion "
        varEmcabezado = ", p.cvecorrida, p.corrida, p.cveCombinacion, p.combinacion"
    End If
    If optEstCor = True Then
        varGrupo = ", p.cvecorrida, p.corrida"
        varEmcabezado = ", p.cvecorrida, p.corrida"
    End If
    
    If optSoloA Then varFiltro = varFiltro & " and ef.tipo = 'A'"
    If optSoloB Then varFiltro = varFiltro & " and ef.tipo = 'B'"
    
If cboSeries.Text <> "" And cboSeries <> "TODOS" Then
        varFiltro = varFiltro & " and ef.SERIE = '" & cboSeries.Text & "'"
    End If
    With arRepVentasPorEstilo
        .adoDatos.ConnectionString = de.cn.ConnectionString
'        .adoDatos.Source = "select v.cveEstilo, v.Estilo, pd.cvecorrida, pd.corrida, pd.cveCombinacion, pd.combinacion, pd.marca, sum(v.pares) as pares, " & varEmcabezado & " " & _
'        "from " & _
'        "( " & _
'        "select  p.estilo, p.cveestilo, p.cvecorrida, p.corrida, p.cveCombinacion, p.combinacion, p.marca, df.cantidad as pares  " & _
'        "from detfacturas df " & _
'        "inner join vwproductos p on df.producto = p.cveproducto " & _
'        ") " & _
'        "v " & _
'        "inner join vwproductos pd on v.Estilo = pd.estilo " & _
'        "group by  v.Estilo, v.cveEstilo, pd.cvecorrida, pd.corrida, pd.cveCombinacion, pd.combinacion, pd.marca, " & varGrupo & " "

        .adoDatos.Source = "select c.cveCliente, c.Cliente, v.cveVendedor, v.vendedor, p.estilo, p.cveestilo, sum(df.cantidad) as pares " & varEmcabezado & "  " & _
            "from detfacturas df " & _
            "inner join EncFacturas  ef on df.NumFactura = ef.NumFactura and ef.serie=df.Serie " & _
            "inner join vwproductos p on df.producto = p.cveproducto " & _
            "inner join clientes c on ef.Cliente = c.cveCliente " & _
            "inner join Vendedores v on  ef.Vendedor = v.cveVendedor  " & _
             varFiltro & _
            "group by   c.cveCliente, c.Cliente, v.cveVendedor, v.vendedor, p.Estilo, p.cveEstilo " & varGrupo & " "
        
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 300
        
        .lblFecImp = FechaYHoraNormalServidor
        
        .lblParam1 = "Ventas del dia :   " & dtpDel.Value & "   al   " & dtpAl.Value
        If optSoloUnVendedor Then .lblParam2 = "Vendedor  :  " & lblVendedor Else .lblParam2 = "Vendedor  :  TODOS"
        If optSoloUnCte Then .lblParam3 = "Cliente  :  " & lblCliente Else .lblParam3 = "Cliente  :  TODOS"
        
        
        If optEstCorComMar = True Then .lblParam4 = "Concentrado por : Estilo, Coriida, Combinación y Marca "
        If optEstCorCom = True Then .lblParam4 = "Concentrado por : Estilo, Coriida y Combinación "
        If optEstCor = True Then .lblParam4 = "Concentrado por : Estilo y Coriida "
        If optEst = True Then .lblParam4 = "Concentrado por : Estilo"

        .Show
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    dtpDel = Date
    dtpAl = Date
End Sub

Private Sub optSoloA_Click()
LlenaSeries
End Sub
Private Sub LlenaSeries()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

'    If optA Then rs.Open "select * from seriesfolios where tiposerie = 'FACTURA'", De.cn, adOpenKeyset, adLockReadOnly
'    If optB Then rs.Open "select * from seriesfolios where tipo = 'B'", De.cn, adOpenKeyset, adLockReadOnly

    If optSoloA Then rs.Open "select * from SeriesyFolios where documento = 'FACTURA' and tipo = 'A' ", de.cn, adOpenKeyset, adLockReadOnly
    If optSoloB Then rs.Open "select * from SeriesyFolios where documento = 'FACTURA' and tipo = 'B' ", de.cn, adOpenKeyset, adLockReadOnly

    With cboSeries
        .Clear
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                .AddItem rs!serie
                rs.MoveNext
            Loop
            .AddItem "TODOS"
            .ListIndex = 0
        End If
    End With
End Sub

Private Sub optSoloB_Click()
LlenaSeries
End Sub

Private Sub optSoloUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    txtCliente.SetFocus
End Sub

Private Sub optSoloUnVendedor_Click()
    txtVendedor.Visible = True
    lblVendedor.Visible = True
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodosDoc_Click()
cboSeries.Clear
End Sub

Private Sub optTodosVendedores_Click()
    txtVendedor.Visible = False
    lblVendedor.Visible = False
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

Private Sub txtCliente_LostFocus()
    txtCliente_Validate True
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

Private Sub txtVendedor_LostFocus()
    txtVendedor_Validate True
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
