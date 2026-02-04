VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmSaldosVencidosProv 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de saldos vencidos"
   ClientHeight    =   9030
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14430
   LinkTopic       =   "Form1"
   ScaleHeight     =   9030
   ScaleWidth      =   14430
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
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
      Height          =   1290
      Left            =   10350
      TabIndex        =   17
      Top             =   450
      Width           =   1665
      Begin VB.OptionButton optOrdenFolioCargo 
         BackColor       =   &H00BF6624&
         Caption         =   "Folio cargo"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   20
         Top             =   900
         Width           =   1215
      End
      Begin VB.OptionButton optOrdenPorVencimiento 
         BackColor       =   &H00BF6624&
         Caption         =   "Vencimiento"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   19
         Top             =   300
         Value           =   -1  'True
         Width           =   1215
      End
      Begin VB.OptionButton optOrdenPorProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Proveedor"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   18
         Top             =   600
         Width           =   1215
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6540
      Left            =   300
      TabIndex        =   16
      Top             =   1875
      Width           =   13665
      _Version        =   524288
      _ExtentX        =   24104
      _ExtentY        =   11536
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
      MaxCols         =   12
      MaxRows         =   1
      SpreadDesigner  =   "frmSaldosVencidosProv.frx":0000
   End
   Begin VB.Frame Frame1 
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
      Height          =   765
      Left            =   300
      TabIndex        =   13
      Top             =   975
      Width           =   2415
      Begin VB.OptionButton optImpreso 
         BackColor       =   &H00BF6624&
         Caption         =   "Imopreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1275
         TabIndex        =   15
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   1140
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   915
      Left            =   4800
      TabIndex        =   7
      Top             =   825
      Width           =   4140
      Begin VB.OptionButton optSoloUnProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   10
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   9
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.TextBox txtProv 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   8
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label lblProveedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   11
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmSaldosVencidosProv.frx":0677
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   740
      Picture         =   "frmSaldosVencidosProv.frx":0F41
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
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
      Height          =   1290
      Left            =   9000
      TabIndex        =   1
      Top             =   450
      Width           =   1290
      Begin VB.OptionButton optSoloA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   4
         Top             =   600
         Width           =   990
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   2
         Top             =   900
         Width           =   990
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   2850
      TabIndex        =   0
      Top             =   1425
      Width           =   1875
   End
   Begin VB.Label lblTotSaldo 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   12150
      TabIndex        =   22
      Top             =   1500
      Width           =   1800
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Tot. Saldo"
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
      Height          =   240
      Left            =   12150
      TabIndex        =   21
      Top             =   1200
      Width           =   1800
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
      Left            =   2850
      TabIndex        =   12
      Top             =   1200
      Width           =   750
   End
End
Attribute VB_Name = "frmSaldosVencidosProv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub SumaSaldo()
    Dim varSaldo As Double
    Dim r As Double
    varSaldo = 0
    With sprDet
        If .MaxRows > 0 Then
       
            For r = 1 To .MaxRows
                 .Row = r
                .Col = .MaxCols
                
                varSaldo = varSaldo + CDbl(Format(.Text, "#0.00"))
            Next
            
            lblTotSaldo = Format(varSaldo, "#,##0.00")
        End If
    End With
End Sub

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
    Dim varOrden As String
    Dim varCadena As String
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    varFiltro = " where cp.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    
    If optSoloUnProv Then
        If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
        varFiltro = varFiltro & " and p.cveproveedor = " & Val(txtProv)
    End If
    
    If optOrdenPorVencimiento Then varOrden = " order by plazovencido asc, p.proveedor, rs.razonsocial "
    If optOrdenPorProv Then varOrden = " order by p.proveedor, rs.razonsocial "
    If optOrdenFolioCargo Then varOrden = " order by cp.foliocargo"
    
    varCadena = "select cp.FolioCargo, p.cveProveedor, p.Proveedor, rs.cveRazonSocial, rs.RazonSocial, cp.Referencia, cp.Fecha, datediff(d, cp.fecha, getdate()) as Antiguedad, p.Plazo, p.plazo - datediff(d, cp.fecha, getdate()) as PlazoVencido, cp.Monto, cp.Saldo " & _
        "from (select * from CargosProv where Saldo > 0) cp " & _
        "inner join Proveedores p on cp.Proveedor = p.cveProveedor " & _
        "inner join RazonesSocialesProv rs on cp.Razonsocial = rs.cveRazonSocial " & _
        varFiltro & varOrden
    
    sprDet.MaxRows = 0
    
    If optImpreso Then
        MsgBox "Reporte en construcción.", vbCritical, "Mensaje"
    Else
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            
            With sprDet
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!foliocargo
                    .Col = 2: .Text = rs!cveProveedor
                    .Col = 3: .Text = rs!Proveedor
                    .Col = 4: .Text = rs!CveRazonSocial
                    .Col = 5: .Text = rs!RazonSocial
                    .Col = 6: .Text = rs!referencia
                    .Col = 7: .Text = rs!Fecha
                    .Col = 8: .Text = rs!antiguedad
                    .Col = 9: .Text = rs!plazo
                    .Col = 10: If rs!plazovencido < 0 Then .Text = rs!plazovencido Else .Text = ""
                    .Col = 11: .Text = Format(rs!monto, "#,##0.00")
                    .Col = 12: .Text = Format(rs!saldo, "#,##0.00")
                    
                    rs.MoveNext
                    
                Loop
            End With
            
            SumaSaldo
        Else
            MsgBox "No existen datos para mostrar.", vbCritical, "Mensaje"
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
    
    LlenaMonedas
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Width = Me.Width - 900
    sprDet.Height = Me.Height - 3000
End Sub

Private Sub optOrdenFolioCargo_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optOrdenPorProv_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optOrdenPorVencimiento_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optSoloA_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optSoloB_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optSoloUnProv_Click()
    txtProv.Visible = True
    lblProveedor.Visible = True
    txtProv = ""
    sprDet.MaxRows = 0
    txtProv.SetFocus
End Sub

Private Sub optTodosDoc_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosProv_Click()
    txtProv.Visible = False
    lblProveedor.Visible = False
    
    sprDet.MaxRows = 0
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtProv_Change()
    lblProveedor = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtprov_Validate True
        If Trim(txtProv) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtprov_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProv) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from proveedores where cveproveedor = " & Val(txtProv), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cveProveedor
        lblProveedor = rs!Proveedor
    Else
        MsgBox "No existe proveedor con la clave indicada", vbCritical, "Mensaje"
        txtProv = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

