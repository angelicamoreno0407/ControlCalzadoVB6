VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepVtasPorCteYProd 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de ventas por cliente y producto"
   ClientHeight    =   5325
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5280
   LinkTopic       =   "Form1"
   ScaleHeight     =   5325
   ScaleWidth      =   5280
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
      Left            =   450
      TabIndex        =   16
      Top             =   4050
      Width           =   4140
      Begin VB.ComboBox cboSeries 
         Height          =   315
         Left            =   375
         TabIndex        =   17
         Top             =   300
         Width           =   1620
      End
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
      Left            =   450
      TabIndex        =   12
      Top             =   3150
      Width           =   4140
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   15
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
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
         TabIndex        =   13
         Top             =   300
         Width           =   990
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
      Left            =   450
      TabIndex        =   7
      Top             =   2100
      Width           =   4140
      Begin VB.OptionButton optSoloUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   10
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosCtes 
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
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   8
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
         TabIndex        =   11
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Ventas"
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
      Left            =   450
      TabIndex        =   2
      Top             =   1125
      Width           =   4140
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   3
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
         TabIndex        =   4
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
         TabIndex        =   6
         Top             =   375
         Width           =   315
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   5
         Top             =   375
         Width           =   240
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepVtasPorCteYProd.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   750
      Picture         =   "frmRepVtasPorCteYProd.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmRepVtasPorCteYProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fechafinal", vbCritical, "Mensaje": dtpDel.SetFocus: Exit Sub
    
    Dim varFiltro As String
    
    varFiltro = " where e.estatus = 'A' and e.refacturacion = 'NO' and (e.fechaemision >= '" & FechaFormatoSQL(dtpDel.Value) & "' and e.fechaemision <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    If optSoloUnCte Then
        If Trim(lblCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and e.cliente = " & Val(txtCliente)
    End If

    If optSoloA Then varFiltro = varFiltro & " and e.tipo = 'A'"
    If optSoloB Then varFiltro = varFiltro & " and e.tipo = 'B'"
    
    
If cboSeries.Text <> "" And cboSeries <> "TODOS" Then
        varFiltro = varFiltro & " and e.SERIE = '" & cboSeries.Text & "'"
    End If
    
    With arRepVtasPorCteyProd
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select c.cvecliente, c.cliente, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cveCombinacion, vwp.Combinacion, vwp.cveMarca, vwp.Marca, sum(d.cantidad) as CantVendida " & _
            "from encfacturas e " & _
            "inner join detfacturas d on e.tipo = d.tipo and e.serie = d.serie and e.numfactura = d.numfactura " & _
            "inner join clientes c on e.cliente = c.cvecliente " & _
            "inner join vwproductos vwp on d.producto = vwp.cveproducto " & _
            varFiltro & _
            "group by c.cvecliente, c.cliente, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cveCombinacion, vwp.Combinacion, vwp.cveMarca, vwp.Marca " & _
            "order by c.Cliente, vwp.Corrida, vwp.combinacion"
        
        .PageSettings.LeftMargin = 700
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 300
        
        .lblFecImp = FechaYHoraNormalServidor
        
        .lblParam1 = "Ventas del dia :   " & dtpDel.Value & "   al   " & dtpAl.Value
        If optSoloUnCte Then .lblParam2 = "Cliente  :  " & lblCliente Else .lblParam2 = "Cliente  :  TODOS"
        
        .Show
    End With
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    dtpDel.Value = Date - 15
    dtpAl.Value = Date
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
    txtCliente = ""
    lblCliente.Visible = True
    txtCliente.SetFocus
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodosDoc_Click()
cboSeries.Clear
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

