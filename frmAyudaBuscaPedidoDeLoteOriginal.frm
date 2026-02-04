VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAyudaBuscaPedidoDeLote 
   BackColor       =   &H00BF6624&
   Caption         =   "Busca pedidos de lote"
   ClientHeight    =   5385
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13035
   LinkTopic       =   "Form1"
   ScaleHeight     =   5385
   ScaleWidth      =   13035
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Height          =   990
      Left            =   4200
      TabIndex        =   6
      Top             =   450
      Width           =   3015
      Begin VB.OptionButton Option2 
         BackColor       =   &H8000000D&
         Caption         =   "Mostrar Todos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   8
         Top             =   600
         Value           =   -1  'True
         Width           =   2565
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H8000000D&
         Caption         =   "Mostrar Solo los del Cliente"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   7
         Top             =   225
         Width           =   2565
      End
   End
   Begin VB.CommandButton btnEnviar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar"
      Height          =   390
      Left            =   8850
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   525
      Width           =   1515
   End
   Begin VB.TextBox txtLote 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   1125
      Width           =   2115
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmAyudaBuscaPedidoDeLoteOriginal.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmAyudaBuscaPedidoDeLoteOriginal.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3390
      Left            =   300
      TabIndex        =   0
      Top             =   1575
      Width           =   11565
      _Version        =   524288
      _ExtentX        =   20399
      _ExtentY        =   5980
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
      MaxCols         =   6
      MaxRows         =   1
      SpreadDesigner  =   "frmAyudaBuscaPedidoDeLoteOriginal.frx":0978
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Lote:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   450
      TabIndex        =   4
      Top             =   1200
      Width           =   615
   End
End
Attribute VB_Name = "frmAyudaBuscaPedidoDeLote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varRenglonSel As Integer

Private Sub llenaDatos()
    If Trim(txtLote) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    If Option2 Then
    rs.Open "select Rs.cveRazonSocial,rs.razonSocial,l.lote, l.pedido, sum(l.TotPrsProgramados) as TotPrsProgramados, isnull(Entregados.Entregados, 0) as Entregados, sum(l.TotPrsProgramados) - isnull(Entregados.Entregados, 0) as pendientes " & _
        "from lotes l " & _
        "left join(select d.pedido, d.lote, sum(d.Cantidad) as Entregados " & _
                "from encfacturas e " & _
                "inner join detfacturas d on e.tipo = d.tipo and e.Serie = d.Serie and e.NumFactura = d.NumFactura " & _
                "where e.estatus = 'A' and d.lote = " & Val(txtLote) & _
                "group by d.pedido, d.Lote) Entregados on l.lote = entregados.lote and l.pedido = entregados.pedido " & _
        " inner join encpedidos encP on l.pedido=encp.pedido " & _
        " inner join RazonesSociales Rs on Rs.cveRazonSocial=encp.razonSocial " & _
        "Where l.Lote = " & Val(txtLote) & _
        "group by Rs.cveRazonSocial,rs.razonSocial,l.lote, l.pedido, Entregados.Entregados " & _
        " order by l.pedido", de.cn, adOpenKeyset, adLockReadOnly
    End If
    If Option1 Then
    rs.Open "select Rs.cveRazonSocial,rs.razonSocial,l.lote, l.pedido, sum(l.TotPrsProgramados) as TotPrsProgramados, isnull(Entregados.Entregados, 0) as Entregados, sum(l.TotPrsProgramados) - isnull(Entregados.Entregados, 0) as pendientes " & _
        "from lotes l " & _
        "left join(select d.pedido, d.lote, sum(d.Cantidad) as Entregados " & _
                "from encfacturas e " & _
                "inner join detfacturas d on e.tipo = d.tipo and e.Serie = d.Serie and e.NumFactura = d.NumFactura " & _
                "where e.estatus = 'A' and d.lote = " & Val(txtLote) & _
                "group by d.pedido, d.Lote) Entregados on l.lote = entregados.lote and l.pedido = entregados.pedido " & _
        " inner join encpedidos encP on l.pedido=encp.pedido " & _
        " inner join RazonesSociales Rs on Rs.cveRazonSocial=encp.razonSocial " & _
        "Where l.Lote = " & Val(txtLote) & " and Rs.cveRazonSocial = " & Val(frmFacturas.txtRazonSocial) & _
        "group by Rs.cveRazonSocial,rs.razonSocial,l.lote, l.pedido, Entregados.Entregados " & _
        " order by l.pedido", de.cn, adOpenKeyset, adLockReadOnly
    End If
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                .Col = 1: .Text = rs!CveRazonSocial
                .Col = 2: .Text = rs!RazonSocial
                .Col = 3: .Text = rs!pedido
                .Col = 4: .Text = rs!TotPrsProgramados
                .Col = 5: .Text = rs!entregados
                .Col = 6: .Text = rs!pendientes
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No se localizan datos para mostrar.", vbCritical, "Mensaje"
    End If
End Sub

Private Sub btnBuscar_Click()
    llenaDatos
End Sub

Private Sub btnEnviar_Click()
    With sprDet
        .Row = varRenglonSel
        .Col = 3
        varAyudaPedido = Val(.Text)
        Unload Me
    End With
End Sub

Private Sub btnSalir_Click()
    varAyudaPedido = 0
    Unload Me
End Sub

Private Sub Form_Activate()
    llenaDatos
End Sub

Private Sub Form_Load()
    llenaDatos
End Sub

Private Sub Option1_Click()
llenaDatos
End Sub

Private Sub Option2_Click()
llenaDatos
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    varRenglonSel = Row
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    varRenglonSel = Row
    
    btnEnviar_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

