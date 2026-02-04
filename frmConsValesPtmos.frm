VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#2.5#0"; "ss32x25.ocx"
Begin VB.Form frmConsValesPtmos 
   Caption         =   "Consulta de Vales de Prestamo."
   ClientHeight    =   5235
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8205
   LinkTopic       =   "Form1"
   ScaleHeight     =   5235
   ScaleWidth      =   8205
   StartUpPosition =   3  'Windows Default
   Begin FPSpread.vaSpread vaSpread1 
      Bindings        =   "frmConsValesPtmos.frx":0000
      Height          =   3855
      Left            =   0
      OleObjectBlob   =   "frmConsValesPtmos.frx":0014
      TabIndex        =   1
      Top             =   0
      Width           =   8055
   End
   Begin VB.Data Data1 
      Caption         =   "PRUEBA"
      Connect         =   "Access 2000;"
      DatabaseName    =   "\\SERVER\Sistemas_1\NOMINA.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   5040
      Options         =   0
      ReadOnly        =   -1  'True
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "PROVEEDO"
      Top             =   4680
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1680
      TabIndex        =   0
      Top             =   4200
      Width           =   3975
   End
   Begin VB.OptionButton Option1 
      Caption         =   "&Folio"
      Height          =   255
      Left            =   240
      TabIndex        =   4
      Top             =   4080
      Width           =   1215
   End
   Begin VB.OptionButton Option2 
      Caption         =   "&Nombre"
      Height          =   375
      Left            =   240
      TabIndex        =   3
      Top             =   4320
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   6120
      Picture         =   "frmConsValesPtmos.frx":0366
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3960
      Width           =   495
   End
   Begin VB.Line Line4 
      X1              =   120
      X2              =   120
      Y1              =   3960
      Y2              =   4800
   End
   Begin VB.Line Line3 
      X1              =   1560
      X2              =   1560
      Y1              =   3960
      Y2              =   4800
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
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
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   3840
      Width           =   735
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   480
      Y1              =   3960
      Y2              =   3960
   End
   Begin VB.Line Line5 
      X1              =   1200
      X2              =   1560
      Y1              =   3960
      Y2              =   3960
   End
   Begin VB.Label Label3 
      Caption         =   "Buscar..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   5
      Top             =   3960
      Width           =   855
   End
   Begin VB.Line Line2 
      X1              =   120
      X2              =   1560
      Y1              =   4800
      Y2              =   4800
   End
End
Attribute VB_Name = "frmConsValesPtmos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Num
Dim Des As String
Dim RSValesPtmos As ADODB.Recordset
'Dim db As Database
Private Sub cmdSalir_Click()
Unload frmConsValesPtmos
End Sub

Private Sub Form_Load()
    Set RSValesPtmos = New ADODB.Recordset
    RSValesPtmos.Open "select folio, fecha, empleado, nombre, importe from valesptmos", de.cn, adOpenKeyset, adLockReadOnly
    Set db = OpenDatabase(strAppPath & "nomina.mdb", False, False, "MS Access;PWD=molj771215le")
    
    
    

    Set Data1.Recordset = db.OpenRecordset("valesptmos")
   
    Data1.RecordSource = "select folio, fecha, empleado, nombre, importe from valesptmos ORDER BY nombre"
    vaSpread1.MaxRows = RSValesPtmos.RecordCount
    Row = 1
End Sub

Private Sub Option1_Click()
  Set Data1.Recordset = db.OpenRecordset("select folio, fecha, empleado, nombre, importe from valesptmos ORDER BY folio")
  Data1.Refresh
End Sub

Private Sub Option2_Click()
  Set Data1.Recordset = db.OpenRecordset("select folio, fecha, empleado, nombre, importe from valesptmos ORDER BY nombre")
  Data1.Refresh
End Sub
       
Private Sub Text1_Change()
    If Option1.Value = True Then
       Text1.MaxLength = 4
       If Text1.Text <> "" Then
          Num = Text1.Text
          Set Data1.Recordset = db.OpenRecordset("select select folio, fecha, empleado, nombre, importe from valesptmos from valesptmos WHERE(folio >= '" & Num & "') ORDER BY folio""")
          Data1.Refresh
       End If
    End If
    If Option2.Value = True Then
       Text1.MaxLength = 25
          Des = Text1.Text
          Set Data1.Recordset = db.OpenRecordset("select folio, fecha, empleado, nombre, importe from valesptmos WHERE(nombre >= '" & Des & "') ORDER BY nombre")
          Data1.Refresh
    End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
Dim intNumero As Integer
   If Option1.Value = True Then
       Select Case KeyAscii
           Case 8
              Exit Sub
           Case 27
               Unload Me
               frmNomina07.dtpFecha.SetFocus
       End Select
   End If
Select Case KeyAscii
    Case 13
         If Row = 0 Then Row = 1
         vaSpread1.Row = Row
         If Col = 0 Then Col = 1
         vaSpread1.Col = Col
         frmNomina07.lblFolio.Caption = vaSpread1.Text
         frmNomina07.ValidaFolio True
         Unload frmConsValesPtmos
'      End If
End Select

End Sub

Private Sub vaSpread1_DblClick(ByVal Col As Long, ByVal Row As Long)
vaSpread1.Col = 1
vaSpread1.Row = Row
frmNomina07.lblFolio.Caption = vaSpread1.Text
frmNomina07.ValidaFolio True
Unload frmConsValesPtmos
End Sub
