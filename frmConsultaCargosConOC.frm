VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaCargosConOC 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de cargos con OC"
   ClientHeight    =   9285
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16395
   LinkTopic       =   "Form1"
   ScaleHeight     =   9285
   ScaleWidth      =   16395
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Óden de compra"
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
      Height          =   615
      Left            =   9300
      TabIndex        =   26
      Top             =   0
      Width           =   3840
      Begin VB.OptionButton optUnaOC 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo una"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1200
         TabIndex        =   29
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodasOC 
         BackColor       =   &H00BF6624&
         Caption         =   "Todas"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   28
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.TextBox txtOC 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2250
         TabIndex        =   27
         Top             =   225
         Visible         =   0   'False
         Width           =   1440
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Ordenar por"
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
      Height          =   1215
      Left            =   13200
      TabIndex        =   22
      Top             =   375
      Width           =   1740
      Begin VB.OptionButton optOrdenFecha 
         BackColor       =   &H00BF6624&
         Caption         =   "Fecha cargo"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   25
         Top             =   590
         Width           =   1440
      End
      Begin VB.OptionButton optOrdenProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Proveedor"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   24
         Top             =   300
         Value           =   -1  'True
         Width           =   1515
      End
      Begin VB.OptionButton optOrdenReferencia 
         BackColor       =   &H00BF6624&
         Caption         =   "Referencia"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   23
         Top             =   835
         Width           =   1515
      End
   End
   Begin VB.Frame Frame3 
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
      Height          =   840
      Left            =   4050
      TabIndex        =   17
      Top             =   750
      Width           =   3810
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   345
         Left            =   525
         TabIndex        =   18
         Top             =   300
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   609
         _Version        =   393216
         Format          =   78643201
         CurrentDate     =   41120
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   345
         Left            =   2220
         TabIndex        =   19
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   609
         _Version        =   393216
         Format          =   78643201
         CurrentDate     =   41120
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   21
         Top             =   390
         Width           =   435
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2040
         TabIndex        =   20
         Top             =   390
         Width           =   285
      End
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
      Height          =   1065
      Left            =   2475
      TabIndex        =   14
      Top             =   525
      Width           =   1515
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   16
         Top             =   600
         Width           =   990
      End
      Begin VB.OptionButton optImpresa 
         BackColor       =   &H00BF6624&
         Caption         =   "Impresa"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   15
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   7440
      Left            =   375
      TabIndex        =   13
      Top             =   1650
      Width           =   15540
      _Version        =   524288
      _ExtentX        =   27411
      _ExtentY        =   13123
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
      MaxCols         =   13
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaCargosConOC.frx":0000
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   375
      TabIndex        =   11
      Top             =   1275
      Width           =   1950
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   750
      Picture         =   "frmConsultaCargosConOC.frx":0728
      Style           =   1  'Graphical
      TabIndex        =   10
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
      Picture         =   "frmConsultaCargosConOC.frx":0C43
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Imprimir"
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
      Height          =   1215
      Left            =   7950
      TabIndex        =   5
      Top             =   375
      Width           =   1290
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   8
         Top             =   835
         Width           =   840
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   7
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optSoloA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   6
         Top             =   590
         Width           =   840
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
      Height          =   840
      Left            =   9300
      TabIndex        =   0
      Top             =   750
      Width           =   3840
      Begin VB.TextBox txtProv 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         TabIndex        =   3
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optSoloUnProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1350
         TabIndex        =   1
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblProv 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   4
         Top             =   600
         Visible         =   0   'False
         Width           =   3390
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
      TabIndex        =   12
      Top             =   975
      Width           =   750
   End
End
Attribute VB_Name = "frmConsultaCargosConOC"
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
    
    If optSoloUnProv Then If Val(txtProv) = 0 Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
    If optUnaOC Then If Trim(txtOC) = "" Then MsgBox "Indique la OC.", vbCritical, "Mensaje": Exit Sub
    
    Dim varCadena As String
    Dim varFiltro As String
    Dim varOrden As String
    
    varFiltro = " where (cast(cp.fecha as date) >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cast(cp.fecha as date) <= '" & FechaFormatoSQL(dtpAl.Value) & "') and cp.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    If optSoloA Then varFiltro = varFiltro & " and cp.tipodoc = 'A'"
    If optSoloB Then varFiltro = varFiltro & " and cp.tipodoc = 'B'"
    If optUnaOC Then varFiltro = varFiltro & " and ek.oc = " & Val(txtOC)
    
    If optSoloUnProv Then varFiltro = varFiltro & " and cp.proveedor = " & Val(txtProv)
    
    If optOrdenProv Then varOrden = " order by p.proveedor, rs.razonsocial, cp.fecha "
    If optOrdenFecha Then varOrden = " order by cp.fecha, p.proveedor, rs.razonsocial "
    If optOrdenReferencia Then varOrden = " order by cp.referencia "
    
    
    varCadena = "select p.cveProveedor, p.Proveedor, rs.cveRazonSocial, rs.RazonSocial, cp.FolioCargo, cp.Fecha, cp.Referencia, cp.Monto, cp.Saldo, m.Moneda, cp.TipoDoc, ek.OC, ek.FolioKardexMP as FolioEntrada " & _
        "from CargosProv cp " & _
        "inner join Proveedores p on cp.Proveedor = p.cveProveedor " & _
        "inner join RazonesSocialesProv rs on cp.Razonsocial = rs.cveRazonSocial " & _
        "inner join Monedas m on cp.Moneda = m.cveMoneda " & _
        "inner join EncKardexMP ek on cp.FolioCargo = ek.FolioCargo " & _
        varFiltro & varOrden
    
    sprDet.MaxRows = 0
    
    If optConsulta Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            
            With sprDet
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!cveproveedor
                    .Col = 2: .Text = rs!Proveedor
                    .Col = 3: .Text = rs!cveRazonSocial
                    .Col = 4: .Text = rs!RazonSocial
                    .Col = 5: .Text = rs!foliocargo
                    .Col = 6: .Text = rs!Fecha
                    .Col = 7: .Text = rs!referencia
                    .Col = 8: .Text = Format(rs!MONTO, "#,##0.00")
                    .Col = 9: .Text = Format(rs!saldo, "#,##0.00")
                    .Col = 10: .Text = rs!Moneda
                    .Col = 11: .Text = rs!tipodoc
                    .Col = 12: If rs!oc <> 0 Then .Text = rs!oc Else .Text = ""
                    .Col = 13: .Text = rs!folioentrada
                    
                    rs.MoveNext
                Loop
            End With
        Else
            MsgBox "No existe información con los parámetros indicados.", vbCritical, "Mensaje"
        End If
    Else
        MsgBox "Reporte en construcción.", vbCritical, "Mensaje"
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

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Width = Me.Width - 800
    sprDet.Height = Me.Height - 2500
End Sub

Private Sub optSoloUnProv_Click()
    txtProv.Visible = True
    txtProv = ""
    lblProv.Visible = True

    txtProv.SetFocus
End Sub

Private Sub optTodasOC_Click()
    txtOC.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosProv_Click()
    lblProv.Visible = False
    txtProv.Visible = False
End Sub

Private Sub optUnaOC_Click()
    txtOC.Visible = True
    sprDet.MaxRows = 0
    txtOC.SetFocus
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtOC_Change()
    sprDet.MaxRows = 0
End Sub

Private Sub txtProv_Change()
    lblProv = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If

        txtProv_Validate True
        btnImprimir.SetFocus: Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProv_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProv) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from Proveedores where cveProveedor = " & Val(txtProv), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cveproveedor
        lblProv = rs!Proveedor
    Else
        MsgBox "No existe proveedor con la clave indicada", vbCritical, "Mensaje"
        txtProv = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


