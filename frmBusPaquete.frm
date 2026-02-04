VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmBusPaquete 
   BackColor       =   &H00BF6624&
   Caption         =   "Buscar Paquete Comparas"
   ClientHeight    =   7950
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10155
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   10155
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnEnviar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   7275
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   450
      Width           =   1920
   End
   Begin FPSpreadADO.fpSpread sprPaquetes 
      Height          =   6240
      Left            =   300
      TabIndex        =   0
      Top             =   1125
      Width           =   9015
      _Version        =   524288
      _ExtentX        =   15901
      _ExtentY        =   11007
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
      MaxCols         =   2
      MaxRows         =   1
      SpreadDesigner  =   "frmBusPaquete.frx":0000
   End
End
Attribute VB_Name = "frmBusPaquete"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnEnviar_Click()
varPaquete = 0
sprPaquetes.Col = 1
sprPaquetes.Row = sprPaquetes.ActiveRow
varPaquete = sprPaquetes.Text
Unload Me
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select distinct paquete,fechapaquete from vwpaquetes order by paquete desc", de.cn, adOpenKeyset, adLockReadOnly
sprPaquetes.MaxRows = rs.RecordCount
For x = 1 To rs.RecordCount
    sprPaquetes.Row = x
    sprPaquetes.Col = 1
    sprPaquetes.Text = rs!paquete
    sprPaquetes.Col = 2
    sprPaquetes.Text = rs!fechapaquete
    rs.MoveNext
Next x
End Sub
