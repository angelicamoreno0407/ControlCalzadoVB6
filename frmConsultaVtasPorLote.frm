VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaVtasPorLote 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de ventas por lote"
   ClientHeight    =   12585
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   18765
   LinkTopic       =   "Form1"
   ScaleHeight     =   12585
   ScaleWidth      =   18765
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame4 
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
      Height          =   1410
      Left            =   12975
      TabIndex        =   23
      Top             =   450
      Width           =   1785
      Begin VB.OptionButton optPorFactura 
         BackColor       =   &H00BF6624&
         Caption         =   "Por factura"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   26
         Top             =   225
         Value           =   -1  'True
         Width           =   1080
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   25
         Top             =   600
         Width           =   1350
      End
      Begin VB.OptionButton optPorCliente 
         BackColor       =   &H00BF6624&
         Caption         =   "Por cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   24
         Top             =   975
         Width           =   1575
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   1410
      Left            =   11100
      TabIndex        =   19
      Top             =   450
      Width           =   1785
      Begin VB.OptionButton optCanceladas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo canceladas"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   22
         Top             =   975
         Width           =   1575
      End
      Begin VB.OptionButton optActivas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo activas"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   21
         Top             =   600
         Width           =   1350
      End
      Begin VB.OptionButton optTodosEstatus 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   20
         Top             =   225
         Value           =   -1  'True
         Width           =   1080
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   10140
      Left            =   450
      TabIndex        =   13
      Top             =   2250
      Width           =   15990
      _Version        =   524288
      _ExtentX        =   28205
      _ExtentY        =   17886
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
      SpreadDesigner  =   "frmConsultaVtasPorLote.frx":0000
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtrar ventas"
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
      Height          =   1035
      Left            =   2100
      TabIndex        =   5
      Top             =   825
      Width           =   6135
      Begin VB.Frame fraLotes 
         BackColor       =   &H00BF6624&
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
         Height          =   690
         Left            =   1725
         TabIndex        =   14
         Top             =   225
         Width           =   4035
         Begin VB.TextBox txtLoteI 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   450
            TabIndex        =   16
            Top             =   225
            Width           =   1440
         End
         Begin VB.TextBox txtLoteF 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2250
            TabIndex        =   15
            Top             =   225
            Width           =   1440
         End
         Begin VB.Label Label3 
            BackStyle       =   0  'Transparent
            Caption         =   "del"
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   150
            TabIndex        =   18
            Top             =   300
            Width           =   315
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "al"
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   2025
            TabIndex        =   17
            Top             =   300
            Width           =   240
         End
      End
      Begin VB.OptionButton optVtasPorFecha 
         BackColor       =   &H00BF6624&
         Caption         =   "Por fecha"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   7
         Top             =   600
         Width           =   1050
      End
      Begin VB.OptionButton optVtasPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Value           =   -1  'True
         Width           =   1080
      End
      Begin VB.Frame fraFechas 
         BackColor       =   &H00BF6624&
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
         Left            =   1725
         TabIndex        =   8
         Top             =   150
         Visible         =   0   'False
         Width           =   4035
         Begin MSComCtl2.DTPicker dtpDel 
            Height          =   345
            Left            =   525
            TabIndex        =   9
            Top             =   300
            Width           =   1440
            _ExtentX        =   2540
            _ExtentY        =   609
            _Version        =   393216
            Format          =   67698689
            CurrentDate     =   41120
         End
         Begin MSComCtl2.DTPicker dtpAl 
            Height          =   345
            Left            =   2370
            TabIndex        =   10
            Top             =   330
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   609
            _Version        =   393216
            Format          =   67698689
            CurrentDate     =   41120
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "al"
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   2190
            TabIndex        =   12
            Top             =   390
            Width           =   285
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "del"
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   180
            TabIndex        =   11
            Top             =   390
            Width           =   435
         End
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmConsultaVtasPorLote.frx":0665
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaVtasPorLote.frx":0B80
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame3 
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
      Height          =   1035
      Left            =   450
      TabIndex        =   0
      Top             =   825
      Width           =   1560
      Begin VB.OptionButton optImpreso 
         BackColor       =   &H00BF6624&
         Caption         =   "Impreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   1080
      End
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   1
         Top             =   600
         Width           =   1050
      End
   End
End
Attribute VB_Name = "frmConsultaVtasPorLote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varCadena As String
    Dim varFiltro As String
    Dim varOrden As String
    
    If optVtasPorLote Then
        If Trim(txtLoteI) = "" Then MsgBox "Indique el lote inicial.", vbCritical, "Mensaje": txtLoteI.SetFocus: Exit Sub
        If Trim(txtLoteF) = "" Then MsgBox "Indique el lote final.", vbCritical, "Mensaje": txtLoteF.SetFocus: Exit Sub
        If Val(txtLoteI) > Val(txtLoteF) Then MsgBox "El lote inicial debe ser menor o igual que el lote final.", vbCritical, "Mensaje": txtLoteI.SetFocus
        
        varFiltro = " where d.lote between " & Val(txtLoteI) & " and " & Val(txtLoteF)
    End If
    
    If optVtasPorFecha Then
        If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final.", vbCritical, "Mensaje": dtpDel.SetFocus: Exit Sub
        
        varFiltro = " where (cast(e.fechaemision as date) >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cast(e.fechaemision as date) <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    End If
    
    If optActivas Then varFiltro = varFiltro & " and e.estatus = 'A'"
    If optCanceladas Then varFiltro = varFiltro & " and e.estatus = 'C'"
    
    If optPorFactura Then varOrden = " order by e.tipo, e.serie, e.numfactura "
    If optPorLote Then varOrden = " order by d.lote "
    If optPorCliente Then varOrden = " order by c.cliente "
    
    '"inner join Lotes l on d.Lote = l.Lote " & _

    varCadena = "select e.Tipo, e.Serie, e.NumFactura, e.fechaemision, c.cveCliente, c.Cliente, e.Estatus, d.Lote, l.programados, sum(d.Cantidad) as ParesVendidos " & _
        "from EncFacturas e " & _
        "inner join Clientes c on e.Cliente =  c.cvecliente " & _
        "inner join DetFacturas d on e.tipo = d.Tipo and e.Serie = d.Serie and e.NumFactura = d.NumFactura " & _
        "inner join (select lote, sum(totprsprogramados) as Programados from lotes group by lote) l on d.lote = l.lote " & _
        varFiltro & _
        " group by e.Tipo, e.Serie, e.NumFactura, e.fechaemision, c.cveCliente, c.Cliente, e.Estatus, d.Lote, l.programados " & _
        varOrden
        
    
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
                    
                    .Col = 1: .Text = rs!tipo
                    .Col = 2: .Text = rs!serie
                    .Col = 3: .Text = rs!NUMFACTURA
                    .Col = 4: .Text = rs!Fechaemision
                    .Col = 5: .Text = rs!cvecliente
                    .Col = 6: .Text = rs!cliente
                    
                    .Col = 7:
                    If rs!Estatus = "A" Then
                        .Text = "Activa"
                    ElseIf rs!Estatus = "C" Then
                        .Text = "Cancelada"
                    End If
                    
                    .Col = 8: .Text = rs!LOTE
                    .Col = 9: .Text = Format(rs!paresvendidos, "#,##0")
                    .Col = 10: .Text = Format(rs!programados, "#,##0")
                    rs.MoveNext
                Loop
            End With
        Else
            MsgBox "No existen datos para motrar.", vbCritical, "Mensaje"
        End If
    Else
        With arConsultaVtasPorLote
            .AdoDatos.ConnectionString = de.cn.ConnectionString
            .AdoDatos.Source = varCadena
            
            .PageSettings.TopMargin = 900
            .PageSettings.LeftMargin = 1100
            .PageSettings.RightMargin = 50
            .PageSettings.BottomMargin = 300
            
            .lblFecImp = FechaYHoraNormalServidor
            
            If optVtasPorFecha Then .lblParam1 = "Ventas del  " & dtpDel.Value & "   al   " & dtpAl.Value
            If optVtasPorLote Then .lblParam1 = "Lotes del  " & txtLoteI & "   al   " & txtLoteF
            
            If optTodosEstatus Then .lblParam2 = "Estatus  :   Todos"
            If optActivas Then .lblParam2 = "Estatus :  Solo ventas activas"
            If optCanceladas Then .lblParam2 = "Estatus :  Solo ventas candeladas"
            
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
    dtpDel.Value = Date
    dtpAl.Value = Date
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
'    On Error Resume Next
'    sprDet.Height = Me.Height - 3500
'    sprDet.Width = Me.Width - 1000
End Sub

Private Sub optVtasPorFecha_Click()
    fraLotes.Visible = False
    fraFechas.Visible = True
End Sub

Private Sub optVtasPorLote_Click()
    fraLotes.Visible = True
    fraFechas.Visible = False
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtLoteF_Change()
    sprDet.MaxRows = 0
End Sub

Private Sub txtLoteF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnImprimir.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtLoteI_Change()
    txtLoteF = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtLoteI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLoteF.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub
