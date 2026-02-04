VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmDetallesLote 
   BackColor       =   &H00BF6624&
   Caption         =   "Detalle Lotificado"
   ClientHeight    =   4395
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12150
   LinkTopic       =   "Form1"
   ScaleHeight     =   4395
   ScaleWidth      =   12150
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprDetalles 
      Height          =   3495
      Left            =   285
      TabIndex        =   0
      Top             =   480
      Width           =   11475
      _Version        =   524288
      _ExtentX        =   20241
      _ExtentY        =   6165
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
      SpreadDesigner  =   "frmDetallesLote.frx":0000
   End
End
Attribute VB_Name = "frmDetallesLote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    On Error GoTo error
    Dim rsLotes As ADODB.Recordset
    Set rsLotes = New ADODB.Recordset
    rsLotes.Open "select * from vwLotesPedidosCliente where lote= " & LoteDetalle & "", de.cn, adOpenKeyset, adLockPessimistic
    If rsLotes.RecordCount > 0 Then
        sprDetalles.MaxRows = 0
        sprDetalles.MaxRows = rsLotes.RecordCount
        For x = 1 To rsLotes.RecordCount
            sprDetalles.Row = x
            sprDetalles.Col = 1
            sprDetalles.Text = rsLotes!lote
            sprDetalles.Col = 2
            sprDetalles.Text = rsLotes!pedido
            sprDetalles.Col = 3
            sprDetalles.Text = rsLotes!renpedido
            sprDetalles.Col = 4
            sprDetalles.Text = rsLotes!cliente
            sprDetalles.Col = 5
            sprDetalles.Text = rsLotes!referenciacte
            sprDetalles.Col = 6
            sprDetalles.Text = rsLotes!TotPrsProgramados
            
            rsLotes.MoveNext
        Next x
    
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, "Error"
End Sub

