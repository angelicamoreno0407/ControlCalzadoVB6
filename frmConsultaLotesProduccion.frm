VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaLotesProduccion 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta: Lotes sin entrada a producción"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13110
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   13110
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Consultar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   11100
      MaskColor       =   &H80000013&
      Picture         =   "frmConsultaLotesProduccion.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   450
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   705
      Left            =   12075
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaLotesProduccion.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir"
      Top             =   450
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtros"
      ForeColor       =   &H8000000E&
      Height          =   1290
      Left            =   375
      TabIndex        =   1
      Top             =   225
      Width           =   10515
      Begin VB.OptionButton optxLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Lote"
         ForeColor       =   &H80000014&
         Height          =   315
         Left            =   150
         TabIndex        =   18
         Top             =   825
         Width           =   990
      End
      Begin VB.OptionButton optTodos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   150
         TabIndex        =   17
         Top             =   300
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   9000
         TabIndex        =   10
         Top             =   675
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   17235969
         CurrentDate     =   44158
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   7200
         TabIndex        =   9
         Top             =   675
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   17235969
         CurrentDate     =   44158
      End
      Begin VB.OptionButton optxFProgramacion 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Fecha de Programación"
         ForeColor       =   &H80000014&
         Height          =   315
         Left            =   7500
         TabIndex        =   8
         Top             =   300
         Width           =   2640
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5175
         TabIndex        =   7
         Top             =   825
         Width           =   1215
      End
      Begin VB.TextBox loteAl 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2625
         TabIndex        =   6
         Top             =   825
         Width           =   765
      End
      Begin VB.TextBox loteDel 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1500
         TabIndex        =   5
         Top             =   825
         Width           =   765
      End
      Begin VB.TextBox txtPedido 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5175
         TabIndex        =   4
         Top             =   225
         Width           =   1215
      End
      Begin VB.OptionButton optxCliente 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Cliente"
         ForeColor       =   &H80000014&
         Height          =   315
         Left            =   3750
         TabIndex        =   3
         Top             =   825
         Width           =   1815
      End
      Begin VB.OptionButton optxPedido 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Pedido"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   3750
         TabIndex        =   2
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label lblCliente 
         BackColor       =   &H00BF6624&
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   5175
         TabIndex        =   21
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label4 
         BackColor       =   &H00BF6624&
         Caption         =   "Al"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   2400
         TabIndex        =   16
         Top             =   900
         Width           =   390
      End
      Begin VB.Label Label3 
         BackColor       =   &H00BF6624&
         Caption         =   "Del"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   1200
         TabIndex        =   15
         Top             =   900
         Width           =   390
      End
      Begin VB.Line Line3 
         BorderColor     =   &H8000000E&
         X1              =   6525
         X2              =   6525
         Y1              =   300
         Y2              =   1125
      End
      Begin VB.Line Line1 
         BorderColor     =   &H8000000E&
         X1              =   3600
         X2              =   3600
         Y1              =   300
         Y2              =   1125
      End
      Begin VB.Label Label2 
         BackColor       =   &H00BF6624&
         Caption         =   "Al"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   8775
         TabIndex        =   12
         Top             =   750
         Width           =   390
      End
      Begin VB.Label Label1 
         BackColor       =   &H00BF6624&
         Caption         =   "Del"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   6750
         TabIndex        =   11
         Top             =   750
         Width           =   390
      End
   End
   Begin FPSpreadADO.fpSpread sprLotes 
      Height          =   4965
      Left            =   300
      TabIndex        =   0
      Top             =   1650
      Width           =   12615
      _Version        =   524288
      _ExtentX        =   22251
      _ExtentY        =   8758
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
      SpreadDesigner  =   "frmConsultaLotesProduccion.frx":1194
   End
   Begin VB.Label lblPares 
      BackColor       =   &H00BF6624&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   11025
      TabIndex        =   20
      Top             =   6750
      Width           =   1740
   End
   Begin VB.Label Label5 
      BackColor       =   &H00BF6624&
      Caption         =   "Total de Pares:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   8850
      TabIndex        =   19
      Top             =   6750
      Width           =   2040
   End
   Begin VB.Line Line2 
      X1              =   6900
      X2              =   6900
      Y1              =   375
      Y2              =   1200
   End
End
Attribute VB_Name = "frmConsultaLotesProduccion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
    MsgBox "El reporte aun no existe", vbExclamation
End Sub

Private Sub btnSiguiente_Click()
    Dim rsLote As ADODB.Recordset
    Dim Pares As Long
    Pares = 0
    Set rsLote = New ADODB.Recordset
    Dim varFiltro As String
    If optxPedido = True Then
        varFiltro = " where ep.pedido = " & txtPedido.Text & ""
    ElseIf optxCliente = True Then
        varFiltro = " Where cveCliente = " & txtCliente.Text & ""
    ElseIf optxLote = True Then
        varFiltro = " Where lote between " & loteDel.Text & " And " & loteAl.Text & ""
    ElseIf optxFProgramacion = True Then
        varFiltro = " Where fCaptura between '" & FechaFormatoSQL(dtpDel.Value) & "' and '" & FechaFormatoSQL(dtpAl.Value) & "'"
    End If
    rsLote.Open "select d.Lote, ep.pedido, cte.cveCliente, cte.Cliente, rz.RazonSocial, ep.FCaptura, ep.FEntrega, d.Estilo, d.Corrida, d.Combinacion, d.Marca, sum(d.ParesProg) as ParesProg from (select l.Lote, dp.Pedido, vwp.Estilo, vwp.Corrida, vwp.Combinacion, vwp.Marca, l.ParesProg " & _
                "from (select lote, pedido, renpedido, sum(TotPrsProgramados) as ParesProg  from lotes  where lote not in(select distinct lote from AvancesProd)    group by lote, pedido, renpedido    ) l inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon   " & _
                "inner join vwProductos vwp on dp.Producto = vwp.cveProducto ) d " & _
                "inner join EncPedidos ep on d.Pedido = ep.Pedido " & _
                "inner join Clientes cte on ep.Cliente = cte.cveCliente " & _
                "inner join RazonesSociales rz on ep.RazonSocial = rz.cveRazonSocial " & _
                varFiltro & _
                " group by d.Lote, ep.pedido, cte.cveCliente, cte.Cliente, rz.RazonSocial, ep.FCaptura, ep.FEntrega, d.Estilo, d.Corrida, d.Combinacion, d.Marca", de.cn, adOpenKeyset, adLockReadOnly
    sprLotes.MaxRows = 0
    While Not rsLote.EOF
        sprLotes.MaxRows = sprLotes.MaxRows + 1
        sprLotes.Row = sprLotes.MaxRows
        sprLotes.Col = 1
        sprLotes.Text = rsLote!LOTE
        sprLotes.Col = 2
        sprLotes.Text = rsLote!pedido
        sprLotes.Col = 3
        sprLotes.Text = rsLote!cvecliente
        sprLotes.Col = 4
        sprLotes.Text = rsLote!cliente
        sprLotes.Col = 5
        sprLotes.Text = rsLote!RazonSocial
        sprLotes.Col = 6
        sprLotes.Text = rsLote!Estilo
        sprLotes.Col = 7
        sprLotes.Text = rsLote!Corrida
        sprLotes.Col = 8
        sprLotes.Text = rsLote!Combinacion
        sprLotes.Col = 9
        sprLotes.Text = rsLote!marca
        sprLotes.Col = 10
        sprLotes.Text = rsLote!ParesProg
        sprLotes.Col = 11
        sprLotes.Text = rsLote!fCaptura
        sprLotes.Col = 12
        sprLotes.Text = rsLote!FEntrega
    rsLote.MoveNext
    Wend
    For i = 1 To sprLotes.MaxRows
         sprLotes.Row = i
        sprLotes.Col = 10
        Pares = Pares + CInt(sprLotes.Text)
    Next i
    lblPares.Caption = CStr(Pares)
End Sub

Private Sub fpSpread1_Advance(ByVal AdvanceNext As Boolean)

End Sub

Private Sub Form_Load()
    sprLotes.MaxCols = 12
    optTodos = True
    optxPedido = False
    optxCliente = False
    optxFProgramacion = False
    optxLote = False
    loteDel.Visible = False
    loteAl.Visible = False
    txtCliente.Visible = False
    txtPedido.Visible = False
    dtpDel.Visible = False
    dtpDel = Date
    
    dtpAl.Visible = False
    dtpAl = Date
    lblCliente.Visible = False
    lblPares.Caption = "0"
End Sub

Private Sub loteAl_KeyPress(KeyAscii As Integer)
    ValidaSoloNumero KeyAscii
End Sub

Private Sub loteDel_KeyPress(KeyAscii As Integer)
    ValidaSoloNumero KeyAscii
End Sub

Private Sub optTodos_Click()
    loteDel.Visible = False
    loteAl.Visible = False
    txtCliente.Visible = False
    txtPedido.Visible = False
    dtpDel.Visible = False
    dtpAl.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodos_LostFocus()
    limpiaObjetos
End Sub

Private Sub optxCliente_Click()
    loteDel.Visible = False
    loteAl.Visible = False
    txtCliente.Visible = True
    txtPedido.Visible = False
    dtpDel.Visible = False
    dtpAl.Visible = False
    lblCliente.Visible = True
End Sub

Private Sub optxCliente_LostFocus()
    limpiaObjetos
End Sub

Private Sub optxFProgramacion_Click()
    loteDel.Visible = False
    loteAl.Visible = False
    txtCliente.Visible = False
    txtPedido.Visible = False
    dtpDel.Visible = True
    dtpAl.Visible = True
    lblCliente.Visible = False
End Sub

Private Sub optxFProgramacion_LostFocus()
    limpiaObjetos
End Sub

Private Sub optxLote_Click()
    loteDel.Visible = True
    loteAl.Visible = True
    txtCliente.Visible = False
    txtPedido.Visible = False
    dtpDel.Visible = False
    dtpAl.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optxLote_LostFocus()
    limpiaObjetos
End Sub

Private Sub optxPedido_Click()
    loteDel.Visible = False
    loteAl.Visible = False
    txtCliente.Visible = False
    txtPedido.Visible = True
    dtpDel.Visible = False
    dtpAl.Visible = False
    lblCliente.Visible = False
End Sub
Public Sub limpiaObjetos()
    txtCliente.Text = ""
    txtPedido.Text = ""
    loteDel.Text = ""
    loteAl.Text = ""
    'dtpDel = D
    'dtpAl = Today
    lblCliente.Caption = ""
End Sub

Private Sub optxPedido_LostFocus()
    limpiaObjetos
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtCliente.Text) = "" Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            If Trim(varcveAyuda) <> "" Then
                txtCliente = varcveAyuda
                lblCliente = varDescAyuda
                Exit Sub
            End If
        End If
    ElseIf KeyAscii = 13 And Trim(txtCliente.Text) <> "" Then
        Dim rsCli As ADODB.Recordset
        Set rsCli = New ADODB.Recordset
        rsCli.Open "Select cliente from clientes where cveCliente = " & txtCliente & "", de.cn, adOpenKeyset, adLockReadOnly
        If rsCli.RecordCount = 0 Then MsgBox "El cliente tecleado no existe", vbCritical: Exit Sub
        lblCliente.Caption = rsCli!cliente
        Exit Sub
    End If
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    If Trim(txtCliente.Text) <> "" Then
        Dim rsCli As ADODB.Recordset
        Set rsCli = New ADODB.Recordset
        rsCli.Open "Select cliente from clientes where cveCliente = " & txtCliente & "", de.cn, adOpenKeyset, adLockReadOnly
        If rsCli.RecordCount = 0 Then MsgBox "El cliente tecleado no existe", vbCritical: Exit Sub
        lblCliente.Caption = rsCli!cliente
        Exit Sub
    End If
End Sub

Private Sub txtPedido_KeyPress(KeyAscii As Integer)
    ValidaSoloNumero KeyAscii
End Sub
