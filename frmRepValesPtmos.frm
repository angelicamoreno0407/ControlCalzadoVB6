VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepValesPtmos 
   BackColor       =   &H8000000D&
   Caption         =   "Reporte de Vales de Prestamos."
   ClientHeight    =   4815
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7065
   LinkTopic       =   "Form1"
   ScaleHeight     =   4815
   ScaleWidth      =   7065
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Concepto"
      Height          =   1515
      Left            =   150
      TabIndex        =   11
      Top             =   2175
      Width           =   5340
      Begin VB.OptionButton Option2 
         Caption         =   "Solo uno"
         Height          =   465
         Left            =   1950
         TabIndex        =   14
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Todos los Conceptos"
         Height          =   420
         Left            =   300
         TabIndex        =   13
         Top             =   300
         Value           =   -1  'True
         Width           =   1440
      End
      Begin VB.TextBox txtConcepto 
         Height          =   540
         Left            =   3375
         TabIndex        =   12
         Top             =   225
         Visible         =   0   'False
         Width           =   1440
      End
      Begin VB.Label txtDesConcepto 
         Height          =   315
         Left            =   1050
         TabIndex        =   15
         Top             =   900
         Width           =   3390
      End
   End
   Begin VB.TextBox txtEmp 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   3120
      TabIndex        =   5
      Top             =   1155
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.OptionButton optUno 
      BackColor       =   &H8000000D&
      Caption         =   "Solo un Empleado:"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2040
      TabIndex        =   4
      Top             =   1200
      Width           =   1095
   End
   Begin VB.OptionButton optTodos 
      BackColor       =   &H8000000D&
      Caption         =   "Todos los Empleados."
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   450
      TabIndex        =   3
      Top             =   1200
      Value           =   -1  'True
      Width           =   1335
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Imprimir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   750
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   3900
      Width           =   1095
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   2295
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3900
      Width           =   1095
   End
   Begin MSComCtl2.DTPicker dtpDel 
      Height          =   375
      Left            =   600
      TabIndex        =   0
      Top             =   480
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   69992449
      CurrentDate     =   38393
   End
   Begin MSComCtl2.DTPicker dtpAl 
      Height          =   375
      Left            =   2640
      TabIndex        =   6
      Top             =   480
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   69992449
      CurrentDate     =   38393
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "REPORTE DE VALES DE PRESTACIONES"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   480
      TabIndex        =   10
      Top             =   0
      Width           =   4185
   End
   Begin VB.Label lblEmp 
      Alignment       =   2  'Center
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
      Left            =   360
      TabIndex        =   9
      Top             =   1560
      Width           =   4215
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Del:"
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
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   540
      Width           =   495
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Al:"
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
      Height          =   255
      Left            =   2280
      TabIndex        =   7
      Top             =   540
      Width           =   375
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   0
      X2              =   4800
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   0
      X2              =   4800
      Y1              =   2040
      Y2              =   2040
   End
End
Attribute VB_Name = "frmRepValesPtmos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim clave, punto As String
Dim alta As Boolean
Dim book
Dim Pun As Integer
Dim rsEmpleados As ADODB.Recordset
Dim DEL As Date
Dim Al As Date
Dim DelEmp, AlEmp

Private Sub cmdimprime_click()
'    On Error GoTo error
'    Dim Campos
'    Dim cuantos
'    'DEL = FechaFormatoSQL(dtpDel.Value)
'    'Al = FechaFormatoSQL(dtpAl.Value)
'    If Trim(txtEmp) = "" Then
'        DelEmp = 1
'        AlEmp = 999
'    Else
'        DelEmp = txtEmp
'        AlEmp = txtEmp
'    End If
'
'    'De.Commands.Item("cmValesPtmos_Grouping").CommandText = "select * from valesahorro where (fecha between '" & FechaFormatoSQL(dtpDel.Value) & "' and '" & FechaFormatoSQL(dtpAl.Value) & "') and  (Empleado between " & DelEmp & " and " & AlEmp & ") }  AS cmdFacturas COMPUTE cmdFacturas BY 'Fecha'"
'    'de.cmValesPtmos_Grouping DEL, Al, DelEmp, AlEmp
'    de.cmValesPtmos_Grouping FechaFormatoSQL(dtpDel.Value), FechaFormatoSQL(dtpAl.Value), DelEmp, AlEmp
'
'    drRepValesPtmos.Sections("PAGEHEADER").Controls("lbldel").Caption = dtpDel
'    drRepValesPtmos.Sections("PAGEHEADER").Controls("lblal").Caption = dtpAl
'    drRepValesPtmos.Show
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
arRepValesPrestaciones.DataControl1.ConnectionString = de.cn.ConnectionString

If optTodos And Option1 Then
    arRepValesPrestaciones.DataControl1.Source = "set dateformat dmy select * from vwvalesprestaciones where fecha between '" & dtpDel & "' and '" & dtpAl & "' order by fecha,empleado"
End If
If optTodos And Option2 Then
    arRepValesPrestaciones.DataControl1.Source = "set dateformat dmy select * from vwvalesprestaciones where num_con= " & txtConcepto & " and fecha between '" & dtpDel & "' and '" & dtpAl & "' order by fecha,empleado"
End If
If optUno And Option1 Then
arRepValesPrestaciones.DataControl1.Source = "set dateformat dmy select * from vwvalesprestaciones where cveempleado= " & txtEmp & " and  fecha between '" & dtpDel & "' and '" & dtpAl & "' order by fecha,empleado"
End If
If optUno And Option2 Then
arRepValesPrestaciones.DataControl1.Source = "set dateformat dmy select * from vwvalesprestaciones where num_con= " & txtConcepto & " and cveempleado= " & txtEmp & " and  fecha between '" & dtpDel & "' and '" & dtpAl & "' order by fecha,empleado"
End If
arRepValesPrestaciones.Label2 = Format(dtpDel, "dd/mm/yyyy") + " -- " + Format(dtpAl, "dd/mm/yyyy")
arRepValesPrestaciones.Show
End Sub

Private Sub cmdSalir_Click()
    Unload frmRepValesPtmos
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsEmpleados = New ADODB.Recordset
    rsEmpleados.Open "select * from EMPLEADOS order by cveEMpleado", de.cn, adOpenKeyset, adLockReadOnly
    dtpDel = Date
    dtpAl = Date
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Option1_Click()
txtConcepto.Visible = False
    txtDesConcepto = " "
    txtConcepto.Text = ""
End Sub

Private Sub Option2_Click()
txtConcepto.Visible = True
txtConcepto.SetFocus
End Sub

Private Sub optTodos_Click()
    txtEmp.Visible = False
    lblEmp = " "
    txtEmp.Text = ""
End Sub

Private Sub optUno_Click()
    txtEmp.Visible = True
    txtEmp.SetFocus
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtConcepto) = "" Then
        varAyudaCatalogo = "Prestaciones"
        frmAyudaCatalogos.Show 1
        txtConcepto = varcveAyuda
        txtDesConcepto = varDescAyuda
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtConcepto) <> "" Then
        txtConcepto_Validate True
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    If Trim(txtConcepto) = "" Then Exit Sub
    'If txtEmpleado = "" Then MsgBox "Ingrese la clave del empleado", vbExclamation: Exit Sub
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsFolio As ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    Dim rsHist As ADODB.Recordset
    Set rsHist = New ADODB.Recordset
    Dim rsCond As ADODB.Recordset
    Set rsCond = New ADODB.Recordset
    rs.Open "Select * from conceptos where reservado = 1 and num_con = " & txtConcepto, de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "El concepto con la clave ingresada no existe", vbExclamation: txtConcepto = "": Exit Sub
    txtDesConcepto = rs!des_con
    
End Sub


Private Sub txtEMP_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 13
            If Trim(txtEmp) = "" Then
                varAyudaCatalogo = "Empleados"
                frmAyudaCatalogos.Show 1
                txtEmp = varcveAyuda
            End If
            txtEMP_Validate True
        Case 27
            Unload Me
    End Select
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEMP_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim Empl
    Empl = txtEmp
    If txtEmp = "" Then
        cmdimprime.SetFocus
        Exit Sub
    Else
        rsEmpleados.MoveFirst
        rsEmpleados.Find " cveempleado = '" & Empl & "'"
        If rsEmpleados.EOF Then
            lblEmp.Caption = " "
            MsgBox "No Existe Empleados", vbCritical, "Préstamos"""
            Cancel = True
            Exit Sub
        Else
            lblEmp.Caption = rsEmpleados!empleado
            cmdimprime.SetFocus
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

