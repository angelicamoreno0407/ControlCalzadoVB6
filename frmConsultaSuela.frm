VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaSuela 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de lotes con existencia de suela"
   ClientHeight    =   10230
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   10230
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "FIltros"
      ForeColor       =   &H8000000E&
      Height          =   3240
      Left            =   600
      TabIndex        =   1
      Top             =   150
      Width           =   10590
      Begin MSComCtl2.DTPicker dtpdel 
         Height          =   315
         Left            =   600
         TabIndex        =   48
         Top             =   2625
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70844417
         CurrentDate     =   45253
      End
      Begin VB.OptionButton Option3 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Fecha de Inicio de produccion"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   525
         TabIndex        =   47
         Top             =   2325
         Value           =   -1  'True
         Width           =   2790
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3975
         TabIndex        =   26
         Top             =   1725
         Width           =   1365
      End
      Begin VB.OptionButton Option2 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Clientes"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   3975
         TabIndex        =   25
         Top             =   1425
         Width           =   1140
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Cliente"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   3450
         TabIndex        =   24
         Top             =   3225
         Width           =   1215
      End
      Begin VB.ComboBox cboProceso 
         Height          =   315
         Left            =   8925
         TabIndex        =   23
         Top             =   975
         Visible         =   0   'False
         Width           =   2340
      End
      Begin VB.OptionButton optProceso 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Proceso"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   9525
         TabIndex        =   22
         Top             =   675
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtCom 
         Alignment       =   2  'Center
         Height          =   390
         Left            =   7725
         TabIndex        =   17
         Top             =   450
         Width           =   690
      End
      Begin VB.TextBox txtCorr 
         Alignment       =   2  'Center
         Height          =   390
         Left            =   5850
         TabIndex        =   16
         Top             =   450
         Width           =   690
      End
      Begin VB.TextBox txtEst 
         Alignment       =   2  'Center
         Height          =   390
         Left            =   4050
         TabIndex        =   15
         Top             =   450
         Width           =   690
      End
      Begin VB.OptionButton optEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Estilo, Corrida y Combinación"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   4200
         TabIndex        =   14
         Top             =   150
         Width           =   2940
      End
      Begin VB.OptionButton optTodos 
         BackColor       =   &H00BF6624&
         Caption         =   "Mostrar todos los lotes"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   600
         TabIndex        =   12
         Top             =   225
         Width           =   2115
      End
      Begin VB.TextBox txtDelProg 
         Alignment       =   2  'Center
         Height          =   390
         Left            =   600
         TabIndex        =   9
         Top             =   1725
         Width           =   1065
      End
      Begin VB.TextBox txtAlProg 
         Alignment       =   2  'Center
         Height          =   390
         Left            =   2250
         TabIndex        =   8
         Top             =   1725
         Width           =   1065
      End
      Begin VB.OptionButton optProg 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Programa"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   600
         TabIndex        =   7
         Top             =   1350
         Width           =   1290
      End
      Begin VB.TextBox txtAlLote 
         Alignment       =   2  'Center
         Height          =   390
         Left            =   9225
         TabIndex        =   6
         Top             =   1725
         Width           =   1065
      End
      Begin VB.TextBox txtDelLote 
         Alignment       =   2  'Center
         Height          =   390
         Left            =   7650
         TabIndex        =   4
         Top             =   1725
         Width           =   1065
      End
      Begin VB.OptionButton optLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Lotes"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   8475
         TabIndex        =   2
         Top             =   1425
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpal 
         Height          =   315
         Left            =   2475
         TabIndex        =   51
         Top             =   2625
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70844417
         CurrentDate     =   45253
      End
      Begin VB.Label Label11 
         BackColor       =   &H00BF6624&
         Caption         =   "Al"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2175
         TabIndex        =   50
         Top             =   2700
         Width           =   240
      End
      Begin VB.Label Label10 
         BackColor       =   &H00BF6624&
         Caption         =   "Del"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   49
         Top             =   2700
         Width           =   240
      End
      Begin VB.Line Line3 
         BorderColor     =   &H8000000E&
         X1              =   75
         X2              =   11550
         Y1              =   2250
         Y2              =   2250
      End
      Begin VB.Line Line5 
         BorderColor     =   &H8000000E&
         X1              =   0
         X2              =   11475
         Y1              =   1275
         Y2              =   1275
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   7425
         TabIndex        =   46
         Top             =   825
         Width           =   3015
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   5700
         TabIndex        =   45
         Top             =   825
         Width           =   1065
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         ForeColor       =   &H8000000E&
         Height          =   615
         Left            =   5550
         TabIndex        =   28
         Top             =   1500
         Width           =   1515
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   3750
         TabIndex        =   21
         Top             =   825
         Width           =   1065
      End
      Begin VB.Label Com 
         BackColor       =   &H00BF6624&
         Caption         =   "Com."
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   7350
         TabIndex        =   20
         Top             =   600
         Width           =   390
      End
      Begin VB.Label Corr 
         BackColor       =   &H00BF6624&
         Caption         =   "Corr."
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   5475
         TabIndex        =   19
         Top             =   600
         Width           =   315
      End
      Begin VB.Label Est 
         BackColor       =   &H00BF6624&
         Caption         =   "Est."
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   3675
         TabIndex        =   18
         Top             =   600
         Width           =   315
      End
      Begin VB.Line Line2 
         BorderColor     =   &H8000000E&
         X1              =   7200
         X2              =   7200
         Y1              =   1275
         Y2              =   2250
      End
      Begin VB.Label delProg 
         BackColor       =   &H00BF6624&
         Caption         =   "Del"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   11
         Top             =   1800
         Width           =   240
      End
      Begin VB.Label alProg 
         BackColor       =   &H00BF6624&
         Caption         =   "Al"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   1875
         TabIndex        =   10
         Top             =   1800
         Width           =   240
      End
      Begin VB.Line Line1 
         BorderColor     =   &H8000000E&
         X1              =   3600
         X2              =   3600
         Y1              =   75
         Y2              =   2250
      End
      Begin VB.Label AlLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Al"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   8925
         TabIndex        =   5
         Top             =   1800
         Width           =   240
      End
      Begin VB.Label delLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Del"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   7275
         TabIndex        =   3
         Top             =   1800
         Width           =   240
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Orden"
      ForeColor       =   &H8000000E&
      Height          =   1365
      Left            =   11250
      TabIndex        =   41
      Top             =   1050
      Width           =   2490
      Begin VB.OptionButton optorFecha 
         BackColor       =   &H00BF6624&
         Caption         =   "Fecha Entrada Suela"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   450
         TabIndex        =   43
         Top             =   675
         Width           =   1965
      End
      Begin VB.OptionButton optOrLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Lote"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   450
         TabIndex        =   42
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
   End
   Begin VB.TextBox txtAño 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   19125
      TabIndex        =   39
      Text            =   "2023"
      Top             =   150
      Width           =   990
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "FIltros"
      ForeColor       =   &H8000000E&
      Height          =   690
      Left            =   11325
      TabIndex        =   32
      Top             =   150
      Width           =   6615
      Begin VB.OptionButton optInventario 
         BackColor       =   &H00BF6624&
         Caption         =   "Inventario"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   4725
         TabIndex        =   44
         Top             =   300
         Width           =   1365
      End
      Begin VB.OptionButton optSinReg 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin registro de suela"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2850
         TabIndex        =   38
         Top             =   300
         Width           =   1740
      End
      Begin VB.OptionButton optConReg 
         BackColor       =   &H00BF6624&
         Caption         =   "Con registro de suela"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   975
         TabIndex        =   37
         Top             =   300
         Value           =   -1  'True
         Width           =   1890
      End
      Begin VB.OptionButton optTodosReg 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   150
         TabIndex        =   36
         Top             =   300
         Width           =   840
      End
      Begin VB.OptionButton Option7 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Cliente"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   3450
         TabIndex        =   33
         Top             =   3225
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   1500
         TabIndex        =   35
         Top             =   825
         Width           =   2790
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         ForeColor       =   &H8000000E&
         Height          =   615
         Left            =   5550
         TabIndex        =   34
         Top             =   1500
         Width           =   1515
      End
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Mostrar Detalles"
      Height          =   465
      Left            =   11550
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   900
      Visible         =   0   'False
      Width           =   1740
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   390
      Left            =   18975
      TabIndex        =   30
      Top             =   2100
      Width           =   990
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Consultar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   11325
      MaskColor       =   &H80000013&
      Picture         =   "frmConsultaSuela.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   2625
      Width           =   760
   End
   Begin FPSpreadADO.fpSpread sprLote 
      Height          =   5415
      Left            =   525
      TabIndex        =   0
      Top             =   3975
      Width           =   19815
      _Version        =   524288
      _ExtentX        =   34951
      _ExtentY        =   9551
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
      MaxCols         =   505
      SpreadDesigner  =   "frmConsultaSuela.frx":08CA
   End
   Begin VB.Label Label7 
      BackColor       =   &H00BF6624&
      Caption         =   "Año:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   240
      Left            =   18300
      TabIndex        =   40
      Top             =   375
      Width           =   690
   End
   Begin VB.Label Label6 
      BackColor       =   &H00BF6624&
      Caption         =   "Cantidad de pares:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   240
      Left            =   16800
      TabIndex        =   29
      Top             =   2175
      Width           =   2040
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00BF6624&
      ForeColor       =   &H8000000E&
      Height          =   615
      Left            =   6000
      TabIndex        =   27
      Top             =   1725
      Width           =   1665
   End
End
Attribute VB_Name = "frmConsultaSuela"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Public Sub limpiar()
    txtCliente.Text = ""
    txtEst.Text = ""
    txtCorr.Text = ""
    txtCom.Text = ""
    txtDelProg.Text = ""
    txtAlProg.Text = ""
    txtDelLote.Text = ""
    txtAlLote.Text = ""
End Sub
Private Sub Command1_Click()
    Dim Pares As Long
    Dim varProgsuela
    Dim varOrden
    varOrden = ""
    Pares = 0
    'busca el programa de suela
    Text1 = "0"
    Dim rsprogsuela As ADODB.Recordset
    Set rsprogsuela = New ADODB.Recordset
    rsprogsuela.Open "Select progsuela from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If rsprogsuela.RecordCount > 0 Then
        If IsNull(rsprogsuela!PROGSUELA) Then
            varProgsuela = 0
        Else
            varProgsuela = rsprogsuela!PROGSUELA
        End If
    Else
        MsgBox "Debe configurar primeros los parametros generales del sistema", vbCritical, "Error"
        Exit Sub
    End If
   Dim rsFill As ADODB.Recordset
   Set rsFill = New ADODB.Recordset
   Dim rs As ADODB.Recordset
   Set rs = New ADODB.Recordset
   Dim proceso As Integer
   Dim LOTE As Long
   Dim varFiltro As String
   Dim suelaFiltro As String
   If optLote = True Then
    If Trim(txtDelLote.Text) = "" Then MsgBox "Hay un campo vacío, por favor llenelo.": Exit Sub
    If Trim(txtAlLote.Text) = "" Then MsgBox "Hay un campo vacío, por favor llenelo.": Exit Sub
    varFiltro = " and l.lote between " & txtDelLote & " and " & txtAlLote & ""
   End If
   
   If optProg = True Then
     varFiltro = " and l.programa between " & txtDelProg & " and " & txtAlProg & ""
     If Trim(txtDelProg.Text) = "" Then MsgBox "Hay un campo vacío, por favor llenelo.": Exit Sub
     If Trim(txtAlProg.Text) = "" Then MsgBox "Hay un campo vacío, por favor llenelo.": Exit Sub
   End If
   If Option2 = True Then
    varFiltro = " and ep.cliente = " & txtCliente.Text & ""
    If Trim(txtCliente.Text) = "" Then MsgBox "Hay un campo vacío, por favor llenelo.": Exit Sub
   End If
   If Option3 = True Then
    
    varFiltro = " and l.fechainicioprod between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "'"
   End If
   If optEst = True Then
        If Trim(txtEst.Text) = "" And Trim(txtCorr.Text) = "" And Trim(txtCom.Text) = "" Then MsgBox "Los Campos están vacíos por favor llénelos": Exit Sub
        If Trim(txtEst.Text) = "" And Trim(txtCorr.Text) = "" And Trim(txtCom.Text) <> "" Then
            varFiltro = " and vwp.cveCombinacion = " & txtCom & ""
        End If
        If Trim(txtEst.Text) = "" And Trim(txtCorr.Text) <> "" And Trim(txtCom.Text) <> "" Then
            varFiltro = " and vwp.cveCombinacion = " & txtCom & " And vwp.cvecorrida = " & txtCorr & ""
        End If
        If Trim(txtEst.Text) <> "" And Trim(txtCorr.Text) <> "" And Trim(txtCom.Text) <> "" Then
            varFiltro = " and vwp.cveestilo = " & txtEst & " And vwp.cvecorrida = " & txtCorr & " And vwp.cveCombinacion = " & txtCom & ""
        End If
        If Trim(txtEst.Text) <> "" And Trim(txtCorr.Text) = "" And Trim(txtCom.Text) = "" Then
            varFiltro = " and vwp.cveestilo = " & txtEst & ""
        End If
        If Trim(txtEst.Text) <> "" And Trim(txtCorr.Text) <> "" And Trim(txtCom.Text) = "" Then
            varFiltro = " and vwp.cveestilo = " & txtEst & " And vwp.cvecorrida = " & txtCorr & ""
        End If
        If Trim(txtEst.Text) = "" And Trim(txtCorr.Text) <> "" And Trim(txtCom.Text) = "" Then
            varFiltro = " And vwp.cvecorrida = " & txtCorr & ""
        End If
        If Trim(txtEst.Text) <> "" And Trim(txtCorr.Text) = "" And Trim(txtCom.Text) <> "" Then
            varFiltro = " and vwp.cveestilo = " & txtEst & " And vwp.cveCombinacion = " & txtCom & ""
        End If
   End If
   Dim filtre As String
   filtre = ""
  If optConReg Then
        filtre = "  where lote in(Select l.Lote from Lotes l inner join AvancesProd ap on l.Lote = ap.Lote  inner join ProcesosProd pp on ap.cveProceso = pp.cveProceso where pp.Suela = 1 group by l.Lote, pp.Suela)"
    End If
    If optSinReg Then
        filtre = " where  lote  not in(Select l.Lote from Lotes l inner join AvancesProd ap on l.Lote = ap.Lote  inner join ProcesosProd pp on ap.cveProceso = pp.cveProceso where pp.Suela = 1 group by l.Lote, pp.Suela)"
    End If
   If optTodos = True Then varFiltro = ""
   If optInventario Then
        filtre = "  where lote in(Select l.Lote from Lotes l inner join AvancesProd ap on l.Lote = ap.Lote  inner join ProcesosProd pp on ap.cveProceso = pp.cveProceso where pp.Suela = 1 group by l.Lote, pp.Suela) and lote not in(Select l.Lote from Lotes l inner join AvancesProd ap on l.Lote = ap.Lote  inner join ProcesosProd pp on ap.cveProceso = pp.cveProceso where pp.Suelasal = 1 group by l.Lote, pp.Suela) "
    End If
   sprLote.MaxRows = 0
   rs.Open "Select * from avancesprod where lote in (Select distinct lote from Lotes)", de.cn, adOpenStatic, adLockReadOnly
'   rsFill.Open " Select l.lote, MAX(ap.cveProceso) as proceso, ep.Cliente as cveCliente, cli.Cliente, ep.RazonSocial, rz.RazonSocial, ep.ReferenciaCte, ep.Pedido,  l.programa, dp.producto, vwp.estilo, vwp.Corrida, vwp.combinacion, vwp.cveEstilo, vwp.cveCombinacion," & _
 '" vwp.cveCorrida, sum(l.TotPrsProgramados) as Pares, sum(l.ExistenciaEnProd) as Existencia from Lotes l " & _
 '" left join AvancesProd ap on l.Lote = ap.Lote" & _
 '" inner join EncPedidos ep on l.Pedido = ep.Pedido" & _
 '" inner join RazonesSociales rz on ep.RazonSocial = rz.cveRazonSocial" & _
 '" inner join Clientes cli on ep.Cliente = cli.cveCliente " & _
 '" inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
 ' " inner join vwProductos vwp on dp.Producto = vwp.cveProducto " & _
 '" where l.ExistenciaEnProd > 0 and l.Estatus = 'A' " & varFiltro & "" & _
 '" group by l.lote, l.programa, dp.producto, ep.Cliente, cli.Cliente, ep.RazonSocial, ep.Pedido, rz.RazonSocial, ep.ReferenciaCte,  vwp.cveEstilo, vwp.cveCombinacion, vwp.cveCorrida, vwp.estilo, vwp.Corrida, vwp.combinacion", de.cn, adOpenStatic, adLockReadOnly
 
 If optOrLote Then
 varOrden = " order by Lote"
 End If
 
 If optorFecha Then
    varOrden = " order by fecEsuela,lote"
 End If
   rsFill.Open "Select * from (Select Distinct l.año,l.fechaInicioProd, s.nombresuela,s.costoA,s.costoB,l.Lote, lp.proces,lp.fecESuela, ep.Cliente as cveCliente, cli.Cliente, rz.cveRazonSocial, " & _
                "rz.RazonSocial, ep.ReferenciaCte, ep.Pedido,  l.programa, dp.producto, vwp.estilo, vwp.Corrida, " & _
                "vwp.combinacion, vwp.cveEstilo, vwp.cveCombinacion, vwp.cveCorrida, sum(l.TotPrsProgramados) as Pares, " & _
                "sum(l.ExistenciaEnProd) as Existencia from Lotes l " & _
                "left join (Select Lote, Max(av.cveProceso) as proces, max(av.fechaavance) as fecESuela,  pp.Suela as proceso from AvancesProd av inner join ProcesosProd pp on av.cveProceso = pp.cveProceso where pp.Suela = 1 group by av.Lote, pp.Suela) lp on l.Lote =  lp.Lote " & _
                "inner join EncPedidos ep on l.Pedido = ep.Pedido " & _
                "inner join RazonesSociales rz on ep.RazonSocial = rz.cveRazonSocial " & _
                "inner join Clientes cli on ep.Cliente = cli.cveCliente " & _
                "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
                "inner join vwProductos vwp on dp.Producto = vwp.cveProducto " & _
                "left join vwproductossuela s on dp.producto=s.producto " & _
                "where l.año=" & txtAño & " and l.programa>= " & varProgsuela & " and l.Estatus = 'A' " & varFiltro & "" & _
                "group by l.año,l.fechainicioprod,s.nombresuela,s.costoA,s.costob,l.lote, lp.proces,lp.fecEsuela, l.programa,  dp.producto, ep.Cliente, cli.Cliente, rz.cveRazonSocial, ep.Pedido, rz.RazonSocial," & _
                "ep.ReferenciaCte , vwp.cveEstilo, vwp.cveCombinacion, vwp.cveCorrida, vwp.estilo, vwp.Corrida, vwp.combinacion) as lotes " & filtre & " " & varOrden & "", de.cn, adOpenStatic, adLockReadOnly
   If optProceso = True Then
    If cboProceso.ItemData(cboProceso.ListIndex) <> 0 Then
        rsFill.Filter = "Proces = " & cboProceso.ItemData(cboProceso.ListIndex) & ""
    Else
        rsFill.Filter = "Proces = null"
    End If
   End If
   If rsFill.RecordCount = 0 Then MsgBox "No hay lotes para mostrar, o bien Los lotes ya no tienen pares pendientes en proceso de producción.": Exit Sub
   rsFill.MoveFirst
   Do While Not rsFill.EOF
        sprLote.MaxRows = sprLote.MaxRows + 1
        sprLote.Row = sprLote.MaxRows
        sprLote.Col = 1
        sprLote.Text = rsFill!LOTE
        sprLote.Col = 2
        sprLote.Text = rsFill!pedido
        sprLote.Col = 3
        sprLote.Text = rsFill!cvecliente
        sprLote.Col = 4
        sprLote.Text = rsFill!cliente
        sprLote.Col = 5
        sprLote.Text = rsFill!RazonSocial
        sprLote.Col = 6
        sprLote.Text = rsFill!referenciacte
        sprLote.Col = 7
        If IsNull(rsFill!nombresuela) Then sprLote.Text = "" Else sprLote.Text = rsFill!nombresuela
        sprLote.Col = 8
        sprLote.Text = rsFill!Programa
        sprLote.Col = 9
        sprLote.Text = rsFill!producto
        sprLote.Col = 10
        sprLote.Text = rsFill!Estilo
        sprLote.Col = 11
        sprLote.Text = rsFill!Corrida
        sprLote.Col = 12
        sprLote.Text = rsFill!Combinacion
        sprLote.Col = 13
        sprLote.Text = rsFill!Pares
        sprLote.Col = 14
        If IsNull(rsFill!FecESuela) Then sprLote.Text = "" Else sprLote.Text = rsFill!FecESuela
        sprLote.Col = 15
        If IsNull(rsFill!costoA) Then sprLote.Text = "0.00" Else sprLote.Text = Format(rsFill!costoA, "###,###.00")
        sprLote.Col = 16
        If IsNull(rsFill!costoA) Then sprLote.Text = "0.00" Else sprLote.Text = Format(rsFill!costoA * rsFill!Pares, "###,###.00")
        sprLote.Col = 17
        If IsNull(rsFill!costoB) Then sprLote.Text = "0.00" Else sprLote.Text = Format(rsFill!costoB, "###,###.00")
        sprLote.Col = 18
        If IsNull(rsFill!costoB) Then sprLote.Text = "0.00" Else sprLote.Text = Format(rsFill!costoB * rsFill!Pares, "###,###.00")
        
        
'        For i = 14 To sprLote.MaxCols
'        LOTE = rsFill!LOTE
'        sprLote.Col = i
'        sprLote.Row = 0: proceso = CInt(sprLote.Text)
'        rs.Filter = "lote = " & LOTE & " And cveProceso = " & proceso & ""
'        If rs.RecordCount <> 0 And Not rs.EOF And Not rs.BOF Then
'            sprLote.Row = sprLote.MaxRows
'            sprLote.Col = i
'            sprLote.Text = rs!fechaavance
'        End If
'        Next i
        rsFill.MoveNext
   Loop
   Dim x As Integer
   For x = 1 To sprLote.MaxRows
        sprLote.Row = x
        sprLote.Col = 13
        Pares = Pares + CInt(sprLote.Text)
   Next x
   Text1.Text = Format(Pares, "#,###,##0")
End Sub

Private Sub LlenaProceso()
    Dim rsProc As ADODB.Recordset
    Set rsProc = New ADODB.Recordset

    Dim i

    rsProc.Open "select pp.cveProceso, pp.Proceso, ap.cveProcesoAnterior, Suela from ProcesosProd pp inner join AsignacionProcesosProd ap on pp.cveProceso = ap.cveProceso where suela <> 1 order by cveProcesoAnterior", de.cn, adOpenKeyset, adLockReadOnly
    cboProceso.Clear

    With cboProceso
        If rsProc.RecordCount > 0 Then
            rsProc.MoveFirst
            Do While Not rsProc.EOF
                .AddItem rsProc!proceso
                .ItemData(.NewIndex) = rsProc!cveproceso
                rsProc.MoveNext
            Loop
            .AddItem "Sin Proceso"
            .ItemData(.NewIndex) = 0
            cboProceso.ListIndex = 0
        End If
    End With
End Sub

Private Sub Command2_Click()
    Dim j As Integer
    If Command2.Caption = "Mostrar Detalles" Then
        For j = 14 To sprLote.MaxCols - 1
            sprLote.Col = j
            sprLote.ColHidden = False
        Next j
        Command2.Caption = "Ocultar Detalles"
    Else
        For j = 14 To sprLote.MaxCols - 1
            sprLote.Col = j
            sprLote.ColHidden = True
        Next j
        Command2.Caption = "Mostrar Detalles"
    End If
End Sub

Private Sub Form_Load()
    LlenaProceso
    txtAño = Year(Date)
    DelLote.Visible = False
    AlLote.Visible = False
    Label5.Visible = False
    txtDelLote.Visible = False
    txtCliente.Visible = False
    txtAlLote.Visible = False
    txtAlProg.Visible = False
    DelProg.Visible = False
    cboProceso.Visible = False
    AlProg.Visible = False
    txtDelProg.Visible = False
    txtAlProg.Visible = False
    txtEst.Visible = False
    txtCom.Visible = False
    txtCorr.Visible = False
    optTodos = True
    Est.Visible = False
    Corr.Visible = False
    Com.Visible = False
    sprLote.MaxCols = 0
    sprLote.MaxRows = 0
    sprLote.MaxCols = 13
    sprLote.ColHeaderRows = 2
    dtpDel = Date
    dtpAl = Date
    
    sprLote.Row = 1
    sprLote.Col = 1
    sprLote.Text = "Lote"
     sprLote.Col = 2
    sprLote.Text = "Pedido"
     sprLote.Col = 3
    sprLote.Text = "Clave Cte"
     sprLote.Col = 4
    sprLote.Text = "Cliente"
     sprLote.Col = 5
    sprLote.Text = "Razon Social"
     sprLote.Col = 6
    sprLote.Text = "Referencia"
     sprLote.Col = 7
    sprLote.Text = "Suela"
    sprLote.Col = 8
    sprLote.Text = "Programa"
    sprLote.Col = 9
    sprLote.Text = "Producto"
    sprLote.Col = 10
    sprLote.Text = "Estilo"
    sprLote.Col = 11
    sprLote.Text = "Corrida"
    sprLote.Col = 12
    sprLote.Text = "Combinación"
    sprLote.Col = 13
    sprLote.Text = "Pares"
    Dim rsLote As ADODB.Recordset
    Set rsLote = New ADODB.Recordset
'    rsLote.Open "Select distinct ap.cveproceso,p.proceso from detplantilladeAsignacionProcesosProd ap inner join ProcesosProd p on ap.cveProceso = p.cveProceso where p.suela <> 1 ", de.cn, adOpenKeyset, adLockReadOnly
'    rsLote.MoveFirst
'
'     Do While Not rsLote.EOF
'        sprLote.MaxCols = sprLote.MaxCols + 1
'        sprLote.Col = sprLote.MaxCols
'        sprLote.Row = 0
'        sprLote.Text = rsLote!cveproceso
'        sprLote.Row = 1
'        sprLote.Text = rsLote!proceso
'        rsLote.MoveNext
'    Loop
'    rsLote.Close
    'rsLote.Open "Select * from AsignacionProcesosProd ap inner join ProcesosProd p on ap.cveProceso = p.cveProceso where ap.cveProcesoAnterior = 0 and p.Suela = 1", de.cn, adOpenKeyset, adLockReadOnly
     rsLote.Open "Select distinct ap.cveproceso,p.proceso from DetplantilladeAsignacionProcesosProd ap inner join ProcesosProd p on ap.cveProceso = p.cveProceso where ap.cveProcesoAnterior = 0 and p.Suela = 1", de.cn, adOpenKeyset, adLockReadOnly
    If rsLote.RecordCount = 0 Then MsgBox "No hay registros para mostrar", vbExclamation: Exit Sub
    sprLote.MaxCols = sprLote.MaxCols + 1
    sprLote.Col = sprLote.MaxCols
    sprLote.Row = 0
    sprLote.Text = rsLote!cveproceso
    sprLote.Row = 1
    sprLote.Text = "Fec. Ent " + rsLote!proceso
    sprLote.Row = 0
    sprLote.RowHidden = True
    Dim j As Integer
    For j = 13 To sprLote.MaxCols
        sprLote.ColWidth(j) = 15
    Next j
    sprLote.Col = 9
    sprLote.ColHidden = True
    sprLote.Col = 5
    sprLote.ColHidden = True
    For j = 14 To sprLote.MaxCols - 1
        sprLote.Col = j
        sprLote.ColHidden = True
    Next j
    sprLote.ColWidth(4) = 30
    sprLote.ColsFrozen = 7
    sprLote.MaxCols = sprLote.MaxCols + 4
    sprLote.Row = 1
    sprLote.Col = 15
    sprLote.Text = "Costo A"
    sprLote.Col = 16
    sprLote.Text = "Importe A"
    sprLote.Col = 17
    sprLote.Text = "Costo B"
    sprLote.Col = 18
    sprLote.Text = "Importe B"
    
End Sub

Private Sub optEst_Click()
  If optEst = True Then
        DelLote.Visible = False
        txtCliente.Visible = False
        AlLote.Visible = False
        txtAlLote.Visible = False
        txtDelLote.Visible = False
        txtAlProg.Visible = False
        DelProg.Visible = False
        AlProg.Visible = False
        txtDelProg.Visible = False
        txtAlProg.Visible = False
        txtEst.Visible = True
        txtCom.Visible = True
        cboProceso.Visible = False
        txtCorr.Visible = True
        Est.Visible = True
        Corr.Visible = True
        Com.Visible = True
        'Label1.Visible = True
        'Label2.Visible = True
        Label3.Visible = True
        Label3 = ""
        Label8.Visible = True
        Label8 = ""
        Label9.Visible = True
        Label9 = ""
        Label5.Visible = False
        dtpAl.Visible = False
        Label10.Visible = False
        Label11.Visible = False
        dtpDel.Visible = False

    End If
    limpiar
End Sub

Private Sub Option2_Click()
    If Option2 = True Then
        txtCliente.Visible = True
        DelLote.Visible = False
        AlLote.Visible = False
        txtDelLote.Visible = False
        txtAlLote.Visible = False
        txtAlProg.Visible = False
        DelProg.Visible = False
        AlProg.Visible = False
        txtDelProg.Visible = False
        txtAlProg.Visible = False
        txtEst.Visible = False
        txtCom.Visible = False
        txtCorr.Visible = False
        cboProceso.Visible = False
        Est.Visible = False
        Corr.Visible = False
        Com.Visible = False
        'Label1.Visible = False
        'Label2.Visible = False
        Label3.Visible = False
        Label8.Visible = False
        Label9.Visible = False
        Label5.Visible = True
        dtpAl.Visible = False
        Label10.Visible = False
        Label11.Visible = False
        dtpDel.Visible = False

    End If
    limpiar
End Sub

Private Sub Option3_Click()
 If Option3 = True Then
        txtCliente.Visible = False
        DelLote.Visible = False
        AlLote.Visible = False
        txtDelLote.Visible = False
        txtAlLote.Visible = False
        DelProg.Visible = False
        AlProg.Visible = False
        txtDelProg.Visible = False
        txtAlProg.Visible = False
        dtpAl.Visible = True
        Label10.Visible = True
        Label11.Visible = True
        dtpDel.Visible = True
        'txtAlProg.Visible = True
        txtEst.Visible = False
        txtCom.Visible = False
        txtCorr.Visible = False
        Est.Visible = False
        Corr.Visible = False
        cboProceso.Visible = False
        Com.Visible = False
        'Label1.Visible = False
        'Label2.Visible = False
        Label3.Visible = False
        Label9.Visible = False
        Label8.Visible = False
        Label5.Visible = False
    End If
    limpiar
End Sub

Private Sub optLote_Click()
    If optLote = True Then
        DelLote.Visible = True
        txtCliente.Visible = False
        AlLote.Visible = True
        txtAlLote.Visible = True
        txtDelLote.Visible = True
        txtAlProg.Visible = True
        DelProg.Visible = False
        AlProg.Visible = False
        txtDelProg.Visible = False
        txtAlProg.Visible = False
        txtEst.Visible = False
        txtCom.Visible = False
        txtCorr.Visible = False
        Est.Visible = False
        Corr.Visible = False
        Com.Visible = False
        cboProceso.Visible = False
        'Label1.Visible = False
        'Label2.Visible = False
        Label3.Visible = False
        Label8.Visible = False
        Label9.Visible = False
        Label5.Visible = False
        dtpAl.Visible = False
        Label10.Visible = False
        Label11.Visible = False
        dtpDel.Visible = False

    End If
    limpiar
End Sub


Private Sub optProceso_Click()
    If optProceso = True Then
        txtCliente.Visible = False
        DelLote.Visible = False
        AlLote.Visible = False
        txtDelLote.Visible = False
        txtAlLote.Visible = False
        txtAlProg.Visible = True
        DelProg.Visible = False
        AlProg.Visible = False
        txtDelProg.Visible = False
        txtAlProg.Visible = False
        txtEst.Visible = False
        txtCom.Visible = False
        txtCorr.Visible = False
        cboProceso.Visible = True
        Est.Visible = False
        Corr.Visible = False
        Com.Visible = False
        'Label1.Visible = False
        'Label2.Visible = False
        Label3.Visible = False
        Label8.Visible = False
        Label9.Visible = False
        Label5.Visible = False
    End If
    limpiar
End Sub

Private Sub optProg_Click()
    If optProg = True Then
        txtCliente.Visible = False
        DelLote.Visible = False
        AlLote.Visible = False
        txtDelLote.Visible = False
        txtAlLote.Visible = False
        txtAlProg.Visible = True
        DelProg.Visible = True
        AlProg.Visible = True
        txtDelProg.Visible = True
        txtAlProg.Visible = True
        txtEst.Visible = False
        txtCom.Visible = False
        txtCorr.Visible = False
        Est.Visible = False
        Corr.Visible = False
        cboProceso.Visible = False
        Com.Visible = False
        'Label1.Visible = False
        'Label2.Visible = False
        Label3.Visible = False
        Label9.Visible = False
        Label8.Visible = False
        Label5.Visible = False
        dtpAl.Visible = False
        Label10.Visible = False
        Label11.Visible = False
        dtpDel.Visible = False

    End If
    limpiar
End Sub

Private Sub optTodos_Click()
    If optTodos = True Then
        txtCliente.Visible = False
        DelLote.Visible = False
        AlLote.Visible = False
        txtDelLote.Visible = False
        txtAlLote.Visible = False
        txtAlProg.Visible = False
        DelProg.Visible = False
        AlProg.Visible = False
        txtDelProg.Visible = False
        txtAlProg.Visible = False
        txtEst.Visible = False
        txtCom.Visible = False
        txtCorr.Visible = False
        cboProceso.Visible = False
        Est.Visible = False
        Corr.Visible = False
        Com.Visible = False
        'Label1.Visible = False
        'Label2.Visible = False
        Label3.Visible = False
        Label8.Visible = False
        Label9.Visible = False
        Label5.Visible = False
        dtpAl.Visible = False
        Label10.Visible = False
        Label11.Visible = False
        dtpDel.Visible = False
    End If
    limpiar
End Sub


Private Sub txtAlLote_KeyPress(KeyAscii As Integer)
    ValidaSoloNumero KeyAscii
End Sub


Private Sub txtAlProg_KeyPress(KeyAscii As Integer)
ValidaSoloNumero KeyAscii
If KeyAscii = 13 Then Command1.SetFocus
End Sub



Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 And Trim(txtCliente) = "" Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
            Label5.Caption = varDescAyuda
        End If
    ElseIf KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then MsgBox "Ingrese la clave del cliente", vbExclamation: Exit Sub
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        rs.Open "Select cveCliente, cliente from clientes where cveCliente = " & txtCliente & "", de.cn, adOpenStatic, adLockReadOnly
        Label5.Caption = rs!cliente
    Else
        ValidaSoloNumero KeyAscii
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCom_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Combinaciones"
            frmAyudaCatalogos.Show 1
            txtCom = varcveAyuda
            Label9.Caption = varDescAyuda
        End If
    Else
        ValidaSoloNumero KeyAscii
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorr_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Corridas"
            frmAyudaCatalogos.Show 1
            txtCorr = varcveAyuda
            Label8.Caption = varDescAyuda
        End If
    Else
        ValidaSoloNumero KeyAscii
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtDelLote_KeyPress(KeyAscii As Integer)
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtDelProg_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtAlProg = txtDelProg
    txtDelProg.SetFocus
Else
    ValidaSoloNumero KeyAscii
End If
End Sub

Private Sub txtEst_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Estilos"
            frmAyudaCatalogos.Show 1
            txtEst = varcveAyuda
            Label3.Caption = varDescAyuda
        End If
    Else
        ValidaSoloNumero KeyAscii
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
