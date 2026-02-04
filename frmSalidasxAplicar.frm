VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmSalidasxAplicar 
   BackColor       =   &H00BF6624&
   Caption         =   "Salidas x Aplicar a Factura"
   ClientHeight    =   5205
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13275
   LinkTopic       =   "Form1"
   ScaleHeight     =   5205
   ScaleWidth      =   13275
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Buscar por"
      ForeColor       =   &H8000000E&
      Height          =   540
      Left            =   150
      TabIndex        =   3
      Top             =   150
      Width           =   3990
      Begin VB.OptionButton Option2 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2850
         TabIndex        =   5
         Top             =   225
         Width           =   915
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H00BF6624&
         Caption         =   "Un solo cliente"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   150
         TabIndex        =   4
         Top             =   225
         Value           =   -1  'True
         Width           =   1515
      End
   End
   Begin VB.TextBox txtCliente 
      Height          =   315
      Left            =   825
      TabIndex        =   1
      Top             =   825
      Width           =   915
   End
   Begin FPSpreadADO.fpSpread sprLotes 
      Height          =   3915
      Left            =   150
      TabIndex        =   0
      Top             =   1200
      Width           =   12315
      _Version        =   524288
      _ExtentX        =   21722
      _ExtentY        =   6906
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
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
      ScrollBars      =   2
      SpreadDesigner  =   "frmSalidasxAplicar.frx":0000
   End
   Begin VB.Label lblDesCli 
      BackColor       =   &H00BF6624&
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   1875
      TabIndex        =   6
      Top             =   825
      Width           =   2265
   End
   Begin VB.Label lblCliente 
      BackColor       =   &H00BF6624&
      Caption         =   "Cliente"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   225
      TabIndex        =   2
      Top             =   900
      Width           =   540
   End
End
Attribute VB_Name = "frmSalidasxAplicar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnExportar_Click()
    
End Sub

Private Sub Form_Activate()
If txtCliente <> "" Then txtCliente_Validate True
End Sub

Private Sub Form_Load()
    sprLotes.MaxRows = 0
    
End Sub

Private Sub Option1_Click()
    lblDesCli.Visible = True
    txtCliente.Visible = True
    lblCliente.Visible = True
    sprLotes.MaxRows = 0
End Sub

Private Sub Option2_Click()
    lblDesCli.Visible = False
    txtCliente.Visible = False
    lblCliente.Visible = False
    sprLotes.MaxRows = 0
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "select * from vwsalidasxaplicarafactura order by fechamov", de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "No hay salidas pendientes", vbExclamation: Exit Sub
    rs.MoveFirst
    sprLotes.MaxRows = 0
    Do While Not rs.EOF
        sprLotes.MaxRows = sprLotes.MaxRows + 1
        sprLotes.Row = sprLotes.MaxRows
        sprLotes.Col = 1
        sprLotes.Text = rs!Foliokardexpt
        sprLotes.Col = 2
        sprLotes.Text = rs!almacen
        sprLotes.Col = 3
        sprLotes.Text = rs!cliente
        sprLotes.Col = 4
        sprLotes.Text = rs!CveRazonSocial
        sprLotes.Col = 5
        sprLotes.Text = rs!RazonSocial
        sprLotes.Col = 6
        sprLotes.Text = rs!Fechamov
        sprLotes.Col = 7
        sprLotes.Text = rs!Forma
        rs.MoveNext
    Loop
End Sub

Private Sub sprLotes_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
sprLotes.Col = 1
sprLotes.Row = Row

frmFacturas.txtSalida = sprLotes.Text
sprLotes.Col = 7
If sprLotes.Text = "POR LOTES" Then frmFacturas.optPorLote = True
If sprLotes.Text = "POR PARES" Then frmFacturas.optPorPares = True
If sprLotes.Text = "POR MEDIA" Then frmFacturas.OptPorMedia = True
sprLotes.Col = 2
Dim i
With frmFacturas.cboAlmacen
    For i = 0 To .ListCount - 1
        If .ItemData(i) = sprLotes.Text Then
           .ListIndex = i
           Exit For
        End If
    Next i
End With
Unload Me


End Sub

Private Sub txtCliente_Change()
    lblDesCli = ""
    sprLotes.MaxRows = 0
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
If keyascci = 13 Then
    txtCliente_Validate True
End If
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    If Trim(txtCliente) = "" Then MsgBox "Ingrese una clave de cliente", vbExclamation: Exit Sub
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select cliente from clientes where cveCliente = " & txtCliente, de.cn, adOpenStatic, adLockReadOnly
    lblDesCli = rs!cliente
    rs.Close
    rs.Open "select * from vwsalidasxaplicarafactura Where Cliente = " & txtCliente & "", de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "El cliente no cuenta con salidas pendientes", vbExclamation: Exit Sub
    rs.MoveFirst
    sprLotes.MaxRows = 0
    Do While Not rs.EOF
        sprLotes.MaxRows = sprLotes.MaxRows + 1
        sprLotes.Row = sprLotes.MaxRows
        sprLotes.Col = 1
        sprLotes.Text = rs!Foliokardexpt
        sprLotes.Col = 2
        sprLotes.Text = rs!almacen
        sprLotes.Col = 3
        sprLotes.Text = rs!cliente
        sprLotes.Col = 4
        sprLotes.Text = rs!CveRazonSocial
        sprLotes.Col = 5
        sprLotes.Text = rs!RazonSocial
        sprLotes.Col = 6
        sprLotes.Text = rs!Fechamov
        sprLotes.Col = 6
        sprLotes.Text = rs!Forma
        rs.MoveNext
    Loop
End Sub
