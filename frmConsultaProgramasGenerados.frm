VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmConsultaProgramasGenerados 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de programas generados"
   ClientHeight    =   7215
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12480
   LinkTopic       =   "Form1"
   ScaleHeight     =   7215
   ScaleWidth      =   12480
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmConsultaProgramasGenerados.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmConsultaProgramasGenerados.frx":051B
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaProgramasGenerados.frx":0DE5
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5565
      Left            =   375
      TabIndex        =   0
      Top             =   1050
      Width           =   11640
      _Version        =   524288
      _ExtentX        =   20532
      _ExtentY        =   9816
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
      MaxCols         =   8
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaProgramasGenerados.frx":16AF
   End
End
Attribute VB_Name = "frmConsultaProgramasGenerados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub btnMostrar_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    rs.Open "select distinct l.año, l.semana, l.programa, l.FechaLotificacion, l.fechainicioprod, isnull(sum(l.totprsprogramados), 0) as Pares, isnull(sum(l.totprsprogramados), 0) as Pares, min(l.lote) as LoteI, max(l.Lote) as LoteF  " & _
        "from lotes l " & _
        "inner join detpedidos d on l.pedido = d.pedido and l.renpedido = d.renglon " & _
        "group by l.año, l.semana, l.programa, l.FechaLotificacion, l.fechainicioprod " & _
        "order by año desc, programa desc", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!año
                .Col = 2: .Text = rs!semana
                .Col = 3: .Text = rs!Programa
                .Col = 4: .Text = rs!fechalotificacion
                .Col = 5: .Text = rs!fechainicioprod
                .Col = 6: .Text = rs!lotei
                .Col = 7: .Text = rs!lotef
                .Col = 8: .Text = Format(rs!Pares, "###,##0")
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen datos para mostrar", vbExclamation, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Resize()
On Error GoTo error
    sprDet.Height = Me.Height - 2300
    sprDet.Width = Me.Width - 1200
error:

End Sub
