VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmNominc02 
   BackColor       =   &H8000000D&
   Caption         =   "Consulta de Acumulado General X Concepto"
   ClientHeight    =   6930
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10545
   LinkTopic       =   "Form1"
   ScaleHeight     =   6930
   ScaleWidth      =   10545
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtAño 
      Alignment       =   2  'Center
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
      Left            =   900
      MaxLength       =   4
      TabIndex        =   9
      Top             =   300
      Width           =   1035
   End
   Begin VB.ComboBox cmbConceptos 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1245
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   720
      Width           =   3600
   End
   Begin VB.CommandButton cmdMostrar 
      BackColor       =   &H0080FFFF&
      Caption         =   "Mostrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5100
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   675
      Width           =   1215
   End
   Begin VB.TextBox txtEmp_Hist 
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
      Left            =   4725
      MaxLength       =   8
      TabIndex        =   6
      Top             =   5625
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtCon_Hist 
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
      Left            =   6585
      MaxLength       =   2
      TabIndex        =   1
      Top             =   780
      Visible         =   0   'False
      Width           =   495
   End
   Begin FPSpreadADO.fpSpread sprHistorico 
      Height          =   4140
      Left            =   225
      TabIndex        =   12
      Top             =   1350
      Width           =   9315
      _Version        =   524288
      _ExtentX        =   16431
      _ExtentY        =   7302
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
      MaxCols         =   9
      MaxRows         =   15
      SpreadDesigner  =   "frmNominc02.frx":0000
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Año:"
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
      Height          =   225
      Left            =   225
      TabIndex        =   10
      Top             =   375
      Width           =   585
   End
   Begin VB.Label Label1 
      Caption         =   "Empleado:"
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
      Height          =   225
      Left            =   5700
      TabIndex        =   7
      Top             =   5670
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.Label lblEmp 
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
      Height          =   375
      Left            =   5535
      TabIndex        =   5
      Top             =   5625
      Visible         =   0   'False
      Width           =   1680
   End
   Begin VB.Label lblindica 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6945
      TabIndex        =   4
      Top             =   300
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Concepto :"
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
      Height          =   225
      Left            =   225
      TabIndex        =   3
      Top             =   780
      Width           =   1035
   End
   Begin VB.Label lblcon 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   7185
      TabIndex        =   2
      Top             =   780
      Visible         =   0   'False
      Width           =   1215
   End
End
Attribute VB_Name = "frmNominc02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Todas las Variables deben declararse
Option Explicit
Dim Clave As String
Dim alta As Boolean
Dim book, boo
Dim SPR
Dim rs
Dim llave
Dim rsHistorico As adodb.Recordset
Dim rsConceptos As adodb.Recordset
Dim rsEmpleados As adodb.Recordset

Private Sub cmdBusca_Click()
Dim columna
Dim renglon
End Sub


Private Sub cmdSalir_Click()
       Unload Me
End Sub

Private Sub cmdMostrar_Click()
    On Error GoTo error
    
    Dim Empl As Integer
    Dim Conc
    
    If Trim(txtAño) = "" Then MsgBox "Indique el año", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
    'If Trim(txtEmp_Hist) = "" Then MsgBox "Indique el empleado", vbCritical, "Mensaje": txtEmp_Hist.SetFocus: Exit Sub
    
    'Empl = txtEmp_Hist
    Conc = cmbConceptos.ItemData(cmbConceptos.ListIndex)
    With rsHistorico
        If .State = 1 Then .Close
        rsHistorico.Open "select * from historico where año = " & val(txtAño) & " and con_hist = " & cmbConceptos.ItemData(cmbConceptos.ListIndex) & " order by sem_hist,con_hist", De.cn, adOpenKeyset, adLockReadOnly
        If .RecordCount > 0 Then
            LimpiaText
            MostrarDatos
        Else
            MsgBox "No existe datos para mostrar con los parámetros indicados", vbCritical, "Mensaje"
        End If
'         If .RecordCount > 0 Then
'            .Filter = adFilterNone
'            .Filter = "con_hist = " & cmbConceptos.ItemData(cmbConceptos.ListIndex) & ""
'         End If
'        If .RecordCount = 0 Then
'            LimpiaText
'            MsgBox "SIN INFORMACION", vbCritical, "NOMINA"
'        Else
'            LimpiaText
'            MostrarDatos
'        End If
'    .Filter = adFilterNone
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsHistorico = New adodb.Recordset
    'rsHistorico.Open "select * from historico order by sem_hist,con_hist", De.cn, adOpenKeyset, adLockReadOnly
    Set rsEmpleados = New adodb.Recordset
    rsEmpleados.Open "select * from empleados order by num_emp", De.cn, adOpenKeyset, adLockReadOnly
    Set rsConceptos = New adodb.Recordset
    rsConceptos.Open "select * from conceptosnom order by num_con", De.cn, adOpenKeyset, adLockReadOnly
    '---------------llena combo de Vendedores ----------------------------------------
    cmbConceptos.Clear
    rsConceptos.Filter = adFilterNone
    If rsConceptos.RecordCount > 0 Then
       rsConceptos.MoveFirst
    End If
    Do While Not rsConceptos.EOF
        cmbConceptos.AddItem rsConceptos!Des_Con
        cmbConceptos.ItemData(cmbConceptos.NewIndex) = rsConceptos!Num_Con
        rsConceptos.MoveNext
    Loop
    cmbConceptos.ListIndex = 0
    '------------------------------------------------------------------------------------------------------
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub LimpiaP()
    LimpiaText
    txtEmp_Hist.SetFocus
End Sub



Private Sub sprhistorico_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
       KeyAscii = 0
       LimpiaP
    End If
End Sub

Private Sub txtAño_Change()
    LimpiaText
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmbConceptos.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtCon_Hist_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo error
    If KeyCode = 38 Then
       KeyCode = 0
       txtEmp_Hist.SetFocus
    End If
    If KeyCode = 116 Then
       KeyCode = 0
       llave = 1
       SendKeys "%{5}", True
    End If
    If KeyCode = 9 Then
       KeyCode = 0
       SendKeys "%{5}", True
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub txtCon_Hist_KeyPress(KeyAscii As Integer)
'    On Error GoTo error
'    Dim intNumero As Integer
'    Select Case KeyAscii
'        Case 8
'            Exit Sub
'        Case 13
'            Validaconcepto
'            If lblcon.Caption = "No Existe Concepto" Then
'               txtCon_Hist.SetFocus
'               Exit Sub
'            End If
'            txtcon_hist_Validate True
'        Case 27
'            Unload Me
'        Case Is < Asc("0"), Is > Asc("9")
'            MsgBox "El valor debe ser numerico", vbCritical, "nomina"
'            KeyAscii = 0
'    End Select
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub txtEmp_hist_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo error
    If KeyCode = 38 Then
       KeyCode = 0
       ValidaEmpleado
       If lblEmp.Caption = "No Existe Empleado" Then
          txtEmp_Hist.SetFocus
          Exit Sub
       End If
       txtCon_Hist.SetFocus
    End If
    If KeyCode = 40 Then
       KeyCode = 0
       ValidaEmpleado
       If lblEmp.Caption = "No Existe Empleado" Then
          txtEmp_Hist.SetFocus
          Exit Sub
       End If
       txtCon_Hist.SetFocus
    End If
    If KeyCode = 116 Then
       KeyCode = 0
       llave = 1
       SendKeys "%{5}", True
    End If
    If KeyCode = 9 Then
       KeyCode = 0
       SendKeys "%{5}", True
    End If
       If KeyCode = 33 Then
       KeyCode = 0
       SendKeys "%{R}", True
    End If
    If KeyCode = 34 Then
       KeyCode = 0
       SendKeys "%{A}", True
    End If
    If KeyCode = 115 Then
       KeyCode = 0
       SendKeys "%{4}", True
    End If
'    lblIndica.Caption = " "
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEmp_hist_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            ValidaEmpleado
            If lblEmp.Caption = "No Existe Empleado" Then
               txtEmp_Hist.SetFocus
               Exit Sub
            End If
            txtCon_Hist.SetFocus
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "nomina"
            KeyAscii = 0
    End Select
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub LimpiaText()
    Dim X
    Dim i
    sprHistorico.Row = 1
    sprHistorico.Col = 1
    sprHistorico.Row2 = 15
    sprHistorico.col2 = 9
    sprHistorico.BlockMode = True
    sprHistorico.Action = 12
    sprHistorico.BlockMode = False
    
    'For X = 1 To 15
    '    For I = 1 To 9
    '        sprHistorico.Col = I
    '        sprHistorico.Text = ""
    '    Next I
    'Next X
    sprHistorico.Row = 1
    sprHistorico.Col = 1
    'sprHistorico.Action = 2
End Sub

Private Sub MostrarDatos()
    Dim X%, i%, Conc
    Dim Cont
    Dim sem
    rsHistorico.MoveFirst
    sem = rsHistorico!sem_hist
    Cont = 1
    Dim Col1, col2
    Col1 = 1
    col2 = 2
    sprHistorico.Row = 1
    Dim Total
    Dim TotalG
    Total = 0
    TotalG = 0
    ' ----------------- muestra datos en spread  --------------------------
   With rsHistorico
     Do While .EOF = False
         If sem <> !sem_hist Then
            sprHistorico.Col = Col1
            sprHistorico.Text = sem
            sprHistorico.Col = col2
            sprHistorico.Text = Format(Total, "##,##0.00")
            sprHistorico.Row = sprHistorico.Row + 1
            sem = !sem_hist
            TotalG = TotalG + Total
            Total = 0
         End If
         If !con_hist < 50 Then
'            sprHistorico.Text = Format(!Per_hist, "##,##0.00")
            Total = Total + !per_hist
         Else
'            sprHistorico.Text = Format(!ded_hist, "##,##0.00")
            Total = Total + !ded_hist
         End If
        
         If sprHistorico.Row > 15 Then
            sprHistorico.Row = 1
            Col1 = Col1 + 2
            col2 = col2 + 2
         End If
         rsHistorico.MoveNext
     Loop
     rsHistorico.MovePrevious
     sprHistorico.Col = Col1
     sprHistorico.Text = sem
     sprHistorico.Col = col2
     sprHistorico.Text = Format(Total, "##,##0.00")
     sprHistorico.Row = sprHistorico.Row + 1
     sem = !sem_hist
     TotalG = TotalG + Total
     Total = 0
   End With
   
   sprHistorico.Col = 9
   sprHistorico.Row = 15
   sprHistorico.Text = Format(TotalG, "##,##0.00")
End Sub

Public Sub ValidaEmpleado()
    Dim Emp
    Emp = txtEmp_Hist
    rsEmpleados.MoveFirst
    If txtEmp_Hist.Text <> "" Then
       rsEmpleados.Find " num_emp = " & Emp & ""
       If rsEmpleados.EOF Then
          lblEmp.Caption = "No Existe Empleado"
       Else
          lblEmp.Caption = rsEmpleados!nom_emp
       End If
    Else
       lblEmp.Caption = "No Existe Empleado"
    End If
End Sub

Public Sub Validaconcepto()
    Dim Conc
    Conc = txtCon_Hist
       If txtCon_Hist.Text <> "" Then
          rsConceptos.MoveFirst
          rsConceptos.Find " num_con = " & txtCon_Hist & ""
          If rsConceptos.EOF Then
             lblcon = "No Existe Concepto"
          Else
             lblcon = rsConceptos!Des_Con
          End If
       End If
End Sub

'Private Sub txtcon_hist_Validate(Cancel As Boolean)
'    On Error GoTo error
'    Dim Empl As Integer
'    Dim Conc
'    If txtCon_Hist = "" Then
'        Cancel = True
'        Exit Sub
'    End If
''    empl = txtEmp_Hist
'    Conc = txtCon_Hist
'    With rsHistorico
'         If .RecordCount > 0 Then
'            .Filter = adFilterNone
'            .Filter = "con_hist = " & txtCon_Hist & ""
'         End If
'        If .RecordCount = 0 Then
'            LimpiaText
'            MsgBox "SIN INFORMACION", vbCritical, "NOMINA"
'        Else
'            LimpiaText
'            MostrarDatos
'        End If
'    .Filter = adFilterNone
'    End With
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub txtEmp_Hist_Validate(Cancel As Boolean)
    On Error GoTo error
    If txtEmp_Hist = "" Then
'        Cancel = True
        Exit Sub
    End If
    ValidaEmpleado
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

