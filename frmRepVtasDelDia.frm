VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepVtasDelDia 
   BackColor       =   &H00BF6624&
   Caption         =   "Ventas del día"
   ClientHeight    =   10245
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8085
   LinkTopic       =   "Form1"
   ScaleHeight     =   10245
   ScaleWidth      =   8085
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame8 
      BackColor       =   &H00BF6624&
      Caption         =   "Vendedor"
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
      Height          =   990
      Left            =   450
      TabIndex        =   33
      Top             =   1050
      Width           =   7065
      Begin VB.OptionButton optSinVendedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin Vendedor"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   4575
         TabIndex        =   38
         Top             =   300
         Value           =   -1  'True
         Width           =   1515
      End
      Begin VB.TextBox txtVen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2625
         TabIndex        =   36
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosVen 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   35
         Top             =   270
         Width           =   840
      End
      Begin VB.OptionButton optSoloUnVen 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo Uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1275
         TabIndex        =   34
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label lblVen 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   37
         Top             =   675
         Visible         =   0   'False
         Width           =   3540
      End
   End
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
      TabIndex        =   31
      Top             =   5775
      Width           =   7065
      Begin VB.ComboBox cboSeries 
         Height          =   315
         Left            =   375
         TabIndex        =   32
         Top             =   300
         Width           =   1620
      End
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma"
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
      Left            =   450
      TabIndex        =   28
      Top             =   2100
      Width           =   7065
      Begin VB.OptionButton optAgrupadoXCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Agrupado por cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1275
         TabIndex        =   30
         Top             =   300
         Width           =   2040
      End
      Begin VB.OptionButton optLista 
         BackColor       =   &H00BF6624&
         Caption         =   "Lista"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   29
         Top             =   270
         Value           =   -1  'True
         Width           =   840
      End
   End
   Begin VB.Frame fraMostrarNombre 
      BackColor       =   &H00BF6624&
      Caption         =   "Mostrar nombre de"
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
      TabIndex        =   25
      Top             =   9000
      Width           =   3390
      Begin VB.OptionButton optMostrarCliente 
         BackColor       =   &H00BF6624&
         Caption         =   "Cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   27
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optRazonSocial 
         BackColor       =   &H00BF6624&
         Caption         =   "Razón social"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1350
         TabIndex        =   26
         Top             =   300
         Width           =   1365
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1185
      TabIndex        =   23
      Top             =   8475
      Width           =   1875
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Considerar refacturación"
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
      TabIndex        =   20
      Top             =   7575
      Width           =   7065
      Begin VB.OptionButton optNoRefac 
         BackColor       =   &H00BF6624&
         Caption         =   "No"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   22
         Top             =   300
         Width           =   1365
      End
      Begin VB.OptionButton optSiRefac 
         BackColor       =   &H00BF6624&
         Caption         =   "Si"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   21
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Estatus"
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
      Top             =   6675
      Width           =   7065
      Begin VB.OptionButton optCanceladas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo canceladas"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2475
         TabIndex        =   19
         Top             =   300
         Width           =   1590
      End
      Begin VB.OptionButton optTodosEstatus 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   18
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optActivas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo activas"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   17
         Top             =   300
         Width           =   1365
      End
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
      Left            =   450
      TabIndex        =   12
      Top             =   4950
      Width           =   7065
      Begin VB.OptionButton optSoloA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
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
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   13
         Top             =   300
         Width           =   990
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   750
      Picture         =   "frmRepVtasDelDia.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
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
      Picture         =   "frmRepVtasDelDia.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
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
      TabIndex        =   5
      Top             =   2925
      Width           =   7065
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   6
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2475
         TabIndex        =   7
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   43539
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   9
         Top             =   375
         Width           =   240
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   8
         Top             =   375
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
      Left            =   450
      TabIndex        =   0
      Top             =   3900
      Width           =   7065
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   3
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
         TabIndex        =   2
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
         TabIndex        =   1
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   4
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
      Left            =   450
      TabIndex        =   24
      Top             =   8505
      Width           =   675
   End
End
Attribute VB_Name = "frmRepVtasDelDia"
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
    Dim varCadena As String
    Dim varOrden As String
    
    varFiltro = "where (e.fechaemision >= '" & FechaFormatoSQL(dtpDel.Value) & "' and e.fechaemision <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    If optSoloUnCte Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        varFiltro = varFiltro & " and e.cliente = " & Val(txtCliente)
    End If
    If optSoloUnVen Then
        If Trim(txtVen) = "" Then MsgBox "Indique el vendedor", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        varFiltro = varFiltro & " and e.Vendedor = " & Val(txtVen)
    End If
    
    If optSoloA Then varFiltro = varFiltro & " and e.tipo = 'A'"
        
    If optSoloB Then varFiltro = varFiltro & " and e.tipo = 'B'"
    If cboSeries.Text <> "" And cboSeries <> "TODOS" Then
        varFiltro = varFiltro & " and e.SERIE = '" & cboSeries.Text & "'"
    End If
    
    
    
    If optActivas Then varFiltro = varFiltro & " and e.estatus = 'A'"
    If optCanceladas Then varFiltro = varFiltro & " and e.estatus = 'C'"
    
    If optNoRefac Then varFiltro = varFiltro & " and e.refacturacion = 'NO'"
    
    varFiltro = varFiltro & " and e.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    If optLista Then
        If optSinVendedor Then
            varOrden = " order by e.tipo, e.Serie, e.NumFactura"
        Else
            varOrden = " order by e.vendedor, e.tipo, e.Serie, e.NumFactura"
        End If
    Else
        varOrden = " order by e.vendedor,c.cliente, rs.razonsocial, e.tipo, e.serie, e.numfactura "
    End If
    If optSinVendedor Then
    varCadena = "select 0 as cveVendedor,'' as vendedor,e.tipo, e.serie, e.numfactura, e.subtotal, e.IVA, c.cvecliente, c.cliente, rs.cverazonsocial, rs.razonsocial, subtotal, e.descuento, iva, total, m.moneda, e.fechaemision, e.estatus, e.motivocancel, e.refacturacion, d.TotPrs " & _
            "from encfacturas e " & _
            "inner join (select tipo, Serie, NumFactura, sum(Cantidad) as TotPrs from DetFacturas group by tipo, Serie, NumFactura) d on e.Tipo = d.Tipo and e.Serie = d.Serie and e.NumFactura = d.NumFactura " & _
            "inner join Clientes c on e.cliente = c.cvecliente " & _
            "inner join razonessociales rs on e.razonsocial = rs.cverazonsocial " & _
            "inner join monedas m on e.Moneda = m.cveMoneda " & _
             varFiltro & varOrden
    Else
    varCadena = "select e.vendedor as cveVendedor,v.vendedor,e.tipo, e.serie, e.numfactura, e.subtotal, e.IVA, c.cvecliente, c.cliente, rs.cverazonsocial, rs.razonsocial, subtotal, e.descuento, iva, total, m.moneda, e.fechaemision, e.estatus, e.motivocancel, e.refacturacion, d.TotPrs " & _
            "from encfacturas e " & _
            "inner join (select tipo, Serie, NumFactura, sum(Cantidad) as TotPrs from DetFacturas group by tipo, Serie, NumFactura) d on e.Tipo = d.Tipo and e.Serie = d.Serie and e.NumFactura = d.NumFactura " & _
            "inner join Clientes c on e.cliente = c.cvecliente " & _
            "inner join razonessociales rs on e.razonsocial = rs.cverazonsocial " & _
            "inner join monedas m on e.Moneda = m.cveMoneda " & _
            "inner join vendedores v on v.cvevendedor = e.vendedor " & _
            varFiltro & varOrden
    End If
    
    If optLista Then
        With arRepVentasDelDia
            
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = varCadena
            If optSinVendedor Then
                .Label21.Visible = False
                .Field16.Visible = False
            End If
            
            .PageSettings.TopMargin = 900
            .PageSettings.LeftMargin = 400
            .PageSettings.RightMargin = 50
            .PageSettings.BottomMargin = 300
            
            .lblParam1 = "Ventas del día   " & dtpDel.Value & "    al   " & dtpAl.Value
            If optSoloUnCte Then .lblParam2 = "Cliente  :  " & lblCliente Else .lblParam2 = "Clientes  :  TODOS"
            
            If optTodosDoc Then .lblParam3 = "Tipo documento   :  TODOS"
            If optSoloA Then .lblParam3 = "Tipo documento   :   Solo A"
            If optSoloB Then .lblParam3 = "Tipo documento   :   Solo B"
            
            If optTodosEstatus Then .lblParam4 = "Documentos activos y cancelados"
            If optActivas Then .lblParam4 = "Solo documentos activos "
            If optCanceladas Then .lblParam4 = "Solo documentos cancelados "
            
            If optSiRefac Then .lblParam5 = "Considerar refacturaciones  :   SI" Else .lblParam5 = "Considerar refacturaciones  :   NO"
            .lblParam6 = "Moneda  :   " & cboMonedas.Text
            
            If optRazonSocial Then .lblCliente = "Razón social": .txtcveCliente.DataField = "cveRazonsocial": .txtCliente.DataField = "Razonsocial"
            
            .lblFecImp = FechaYHoraNormalServidor
            
            .Show
        End With
    Else
        With arRepVentasDelDiaAgrupado
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = varCadena
            If optSinVendedor Then
                .Label24.Visible = False
                .Field20.Visible = False
                .Field21.Visible = False
            End If
            .PageSettings.TopMargin = 900
            .PageSettings.LeftMargin = 400
            .PageSettings.RightMargin = 50
            .PageSettings.BottomMargin = 300
            
            .lblParam1 = "Ventas del día   " & dtpDel.Value & "    al   " & dtpAl.Value
            If optSoloUnCte Then .lblParam2 = "Cliente  :  " & lblCliente Else .lblParam2 = "Clientes  :  TODOS"
            
            If optTodosDoc Then .lblParam3 = "Tipo documento   :  TODOS"
            If optSoloA Then .lblParam3 = "Tipo documento   :   Solo A"
            If optSoloB Then .lblParam3 = "Tipo documento   :   Solo B"
            
            If optTodosEstatus Then .lblParam4 = "Documentos activos y cancelados"
            If optActivas Then .lblParam4 = "Solo documentos activos "
            If optCanceladas Then .lblParam4 = "Solo documentos cancelados "
            
            If optSiRefac Then .lblParam5 = "Considerar refacturaciones  :   SI" Else .lblParam5 = "Considerar refacturaciones  :   NO"
            .lblParam6 = "Moneda  :   " & cboMonedas.Text
            
            'If optRazonSocial Then .lblCliente = "Razón social": .txtCveCliente.DataField = "cveRazonsocial": .txtCliente.DataField = "Razonsocial"
            
            .lblFecImp = FechaYHoraNormalServidor
            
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
Private Sub optAgrupadoXCte_Click()
    optMostrarCliente.Value = True
    fraMostrarNombre.Visible = False
End Sub

Private Sub Option1_Click()
txtVen.Visible = False
lblVen.Visible = False
End Sub

Private Sub optLista_Click()
    fraMostrarNombre.Visible = True
End Sub

Private Sub optSoloA_Click()
LlenaSeries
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

Private Sub optSoloUnVen_Click()
txtVen.Visible = True
lblVen.Visible = True
txtVen.Visible = True
lblVen.Visible = True

End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodosDoc_Click()
cboSeries.Clear
End Sub

Private Sub optTodosVen_Click()
txtVen.Visible = False
lblVen.Visible = False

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

Private Sub txtVen_Change()
lblVen = ""
End Sub

Private Sub txtVen_KeyPress(KeyAscii As Integer)
On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtVen) = "" Then
            varAyudaCatalogo = "Vendedores"
            frmAyudaCatalogos.Show 1
            txtVen = varcveAyuda
        End If
        
        txtVen_Validate True
        'btnImprimir.SetFocus: Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVen_Validate(Cancel As Boolean)
 On Error GoTo error
    If Trim(txtVen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from vendedores where cvevendedor = " & Val(txtVen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVen = rs!cvevendedor
        lblVen = rs!vendedor
    Else
        MsgBox "No existe vendedor con la clave indicada", vbCritical, "Mensaje"
        txtVen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
