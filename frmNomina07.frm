VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmNomina07 
   BackColor       =   &H8000000D&
   Caption         =   "Altas,Bajas y Cambios de Vales de Prestamo."
   ClientHeight    =   5100
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8295
   LinkTopic       =   "Form1"
   ScaleHeight     =   5100
   ScaleWidth      =   8295
   StartUpPosition =   3  'Windows Default
   Begin VB.OptionButton optCancelado 
      BackColor       =   &H8000000D&
      Caption         =   "Cancelado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3795
      TabIndex        =   20
      Top             =   3465
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.OptionButton optActivo 
      BackColor       =   &H8000000D&
      Caption         =   "Activo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1755
      TabIndex        =   19
      Top             =   3465
      Value           =   -1  'True
      Visible         =   0   'False
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker dtpFecha 
      Height          =   495
      Left            =   1875
      TabIndex        =   17
      Top             =   945
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   873
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   92209153
      CurrentDate     =   39459
   End
   Begin VB.TextBox txtobservaciones 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2115
      MaxLength       =   40
      TabIndex        =   13
      Top             =   2865
      Width           =   5775
   End
   Begin VB.TextBox txtEmpleado 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1875
      MaxLength       =   3
      TabIndex        =   0
      Top             =   1680
      Width           =   615
   End
   Begin VB.TextBox txtImporte 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1875
      MaxLength       =   20
      TabIndex        =   1
      Top             =   2265
      Width           =   1695
   End
   Begin VB.CommandButton cmdPrevio 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&RePg"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6555
      Picture         =   "frmNomina07.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3480
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdProximo 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&AvPg"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   7275
      Picture         =   "frmNomina07.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3480
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdBusca 
      BackColor       =   &H00C0FFFF&
      CausesValidation=   0   'False
      Height          =   495
      Left            =   1875
      Picture         =   "frmNomina07.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   225
      Width           =   1095
   End
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&10"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   2595
      Picture         =   "frmNomina07.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4080
      Width           =   495
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   4275
      Picture         =   "frmNomina07.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4080
      Width           =   495
   End
   Begin VB.CommandButton cmdborra 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&8"
      Height          =   615
      Left            =   5955
      Picture         =   "frmNomina07.frx":1252
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4185
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Reporte"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3315
      Picture         =   "frmNomina07.frx":155C
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir"
      Top             =   4065
      Width           =   855
   End
   Begin VB.Label lblFolio 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   375
      Left            =   1035
      TabIndex        =   18
      Top             =   225
      Width           =   855
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:.........:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   375
      Left            =   195
      TabIndex        =   16
      Top             =   1065
      Width           =   1575
   End
   Begin VB.Label lblNombre 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   375
      Left            =   2595
      TabIndex        =   15
      Top             =   1665
      Width           =   5295
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   375
      Left            =   195
      TabIndex        =   14
      Top             =   225
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   375
      Left            =   195
      TabIndex        =   12
      Top             =   2865
      Width           =   2295
   End
   Begin VB.Label lblNum_Dep 
      BackStyle       =   0  'Transparent
      Caption         =   "Empleado....:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   375
      Left            =   195
      TabIndex        =   11
      Top             =   1785
      Width           =   1575
   End
   Begin VB.Label lblDes_Dep 
      BackStyle       =   0  'Transparent
      Caption         =   "Importe........:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   375
      Left            =   195
      TabIndex        =   10
      Top             =   2385
      Width           =   1575
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   495
      Left            =   5475
      TabIndex        =   9
      Top             =   225
      Width           =   1575
   End
End
Attribute VB_Name = "frmNomina07"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Todas las Variables deben declararse
Option Explicit
Dim Clave As String
Dim alta As Boolean
Dim book
Dim RSValesPtmos As ADODB.Recordset
Dim rsEmpleados As ADODB.Recordset
Dim rsFolio As ADODB.Recordset
Dim rsPrestamos As ADODB.Recordset

Private Sub cmdBorra_Click()
    On Error GoTo error
    Dim respuesta As String
    If lblIndica.Caption = "MODIFICAR" Then
       respuesta = MsgBox("Esta Seguro de Eliminar este Folio?", vbYesNo + vbQuestion, "Vales de Prestamo")
       If respuesta = vbYes Then
          RSValesPtmos.Delete
          RSValesPtmos.Requery
          LimpiaP
       End If
    End If
    Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdBusca_Click()
    'frmConsValesPtmos.Show
End Sub

Private Sub cmdGraba_Click()
    On Error GoTo error
    Dim Clave As String
    Dim Campos As String
    Dim CamposP As String
    Dim Estatus As String
    Dim Nada As Double
    Dim Uno As Double
    Nada = 0
    Uno = 1
    If optActivo = True Then
       Estatus = "A"
    Else
       Estatus = "C"
    End If

    If txtEmpleado.Text = "" Or txtEmpleado.Text = " " Then
       MsgBox "No Registro ningún empleado", vbCritical, "Vales"
       txtEmpleado.SetFocus
       Exit Sub
    End If
    If txtImporte.Text = "" Or txtImporte.Text = " " Then
       MsgBox "No Capturó Importe", vbCritical, "Vales"
       txtImporte.SetFocus
       Exit Sub
    End If
    If lblNombre.Caption = "" Then lblNombre.Caption = " "
    If txtobservaciones.Text = "" Then txtobservaciones.Text = " "
    If alta Then
        Campos = "" & lblFolio.Caption & ",'" & FechaFormatoSQL(dtpFecha.Value) & "'," & txtEmpleado & ",'" & lblNombre.Caption & "'," & Format(txtImporte, "#0.00") & ",'" & Trim(txtobservaciones) & "','" & Estatus & "'"
        de.cn.Execute "Insert into VALESPTMOS Values (" & Campos & ")"
        rsFolio.Requery
    '''Graba en Prestamos
        With rsPrestamos
          .Requery
          If .RecordCount > 0 Then
             .MoveFirst
             .Find "emp_pres= '" & txtEmpleado & "'"
          End If
          If .EOF Then
             CamposP = "" & txtEmpleado & "," & Format(txtImporte, "####0.00") & "," & Nada & "," & Nada & "," & Uno & "," & Nada & "," & Format(txtImporte, "####0.00") & ""
             de.cn.Execute "Insert into prestamos Values (" & CamposP & ")"
          Else
             !mon_pres = !mon_pres + txtImporte
             !sal_pres = !sal_pres + txtImporte
             .Update
             .Requery
          End If
        End With
    Else
        With RSValesPtmos
            !Fecha = dtpFecha
            !Empleado = txtEmpleado
            !Nombre = lblNombre
            !Importe = Format(txtImporte, "000000.00")
            !OBServaciones = txtobservaciones
        End With
        RSValesPtmos.Update
        RSValesPtmos.Requery
    End If
    lblIndica.Caption = " "
    RSValesPtmos.Requery
    drValesPtmos.Sections("Detalle").Controls("lblfolio").Caption = lblFolio.Caption
    drValesPtmos.Sections("Detalle").Controls("lblfecha").Caption = dtpFecha.Value
    drValesPtmos.Sections("Detalle").Controls("lblEmpleado").Caption = txtEmpleado
    drValesPtmos.Sections("Detalle").Controls("lblnombre").Caption = lblNombre
    drValesPtmos.Sections("Detalle").Controls("lblimporte").Caption = Format(txtImporte, "###,##0.00")
    drValesPtmos.Sections("Detalle").Controls("lblobservaciones").Caption = txtobservaciones
    
    drValesPtmos.Show 1
    
    LimpiaP
    dtpFecha.SetFocus
    Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdimprime_click()
  frmRepValesPtmos.Show
End Sub

Private Sub cmdSalir_Click()
   Unload frmNomina07
End Sub

Private Sub dtpFecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 13 Then
       KeyCode = 0
       If txtEmpleado.Enabled = True Then txtEmpleado.SetFocus
    End If
    If KeyCode = 33 Then
       KeyCode = 0
       SendKeys "%{R}", True
    End If
    If KeyCode = 34 Then
       KeyCode = 0
       SendKeys "%{A}", True
    End If
End Sub

Private Sub dtpFecha_Keypress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       If txtEmpleado.Enabled = True Then txtEmpleado.SetFocus
    End If
    If KeyAscii = vbKeyEscape Then
       KeyAscii = 0
       LimpiaP
    End If
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set RSValesPtmos = New ADODB.Recordset
    RSValesPtmos.Open "select * from valesptmos order by folio", de.cn, adOpenKeyset, adLockPessimistic
    Set rsEmpleados = New ADODB.Recordset
    rsEmpleados.Open "select * from empleados order by cveEMpleado", de.cn, adOpenKeyset, adLockPessimistic
    Set rsFolio = New ADODB.Recordset
    rsFolio.Open "select max(folio) as Folio from valesptmos", de.cn, adOpenKeyset, adLockReadOnly
    Set rsPrestamos = New ADODB.Recordset
    rsPrestamos.Open "select * from prestamos order by emp_pres", de.cn, adOpenKeyset, adLockPessimistic
    dtpFecha.Value = Date
    If IsNull(rsFolio!Folio) Then
       lblFolio = 1
    Else
       lblFolio = rsFolio!Folio + 1
    End If
    ValidaFolio True
    book = "X"
    Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub LimpiaP()
    rsFolio.Requery
    If IsNull(rsFolio!Folio) Then
       lblFolio = 1
    Else
       lblFolio = rsFolio!Folio + 1
    End If
    lblIndica.Caption = ""
    LimpiaText
    ValidaFolio True
    dtpFecha.SetFocus
End Sub

Private Sub txtEmpleado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       txtempleado_Validate True
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       dtpFecha.SetFocus
    End If
    If KeyCode = 119 Then
       KeyCode = 0
       SendKeys "%{8}", True
    End If
    If KeyCode = 121 Then
       KeyCode = 0
       SendKeys "%{1}", True
    End If
End Sub

Private Sub txtEmpleado_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       If txtEmpleado = "" Or txtEmpleado = " " Or txtEmpleado = "  " Then
          'frmConsEmpl5.Show 1
          txtempleado_Validate True
          Exit Sub
       End If
       txtempleado_Validate True
    End If
    If KeyAscii = vbKeyEscape Then
       KeyAscii = 0
       LimpiaP
    End If
End Sub

Private Sub txtempleado_Validate(Cancel As Boolean)
    Dim Clave As String
    If txtEmpleado.Text = "" Then Exit Sub
       
    With rsEmpleados
         If .RecordCount > 0 Then
            .MoveFirst
            .Find "cveEmpleado= '" & txtEmpleado & "'"
         End If
        If .EOF Then
            MsgBox "NO EXISTE CLIENTE", vbCritical, "NOMINA"
            txtEmpleado.SetFocus
            Exit Sub
        Else
            lblNombre = rsEmpleados!Empleado
            txtImporte.SetFocus
        End If
    End With
End Sub

Public Sub ValidaFolio(Cancel As Boolean)
    Dim Clave As Integer
    If lblFolio = "" Then
        Cancel = True
        Exit Sub
    End If
    Clave = lblFolio
    With RSValesPtmos
         If .RecordCount > 0 Then
            .MoveFirst
            .Find "folio= '" & Clave & "'"
         End If
        If .EOF Then
            'dtpFecha.SetFocus
            alta = True
            lblIndica.Caption = "ALTA"
            txtEmpleado.Enabled = True
            txtImporte.Enabled = True
            book = "X"
        Else
            MostrarDatos
            alta = False
            lblIndica.Caption = "MODIFICAR"
            txtEmpleado.Enabled = False
            txtImporte.Enabled = False
            book = .Bookmark
        End If
    End With
    
End Sub

Public Sub LimpiaText()
    txtEmpleado.Text = ""
    lblNombre.Caption = ""
    txtImporte.Text = ""
    txtobservaciones.Text = ""
End Sub

Private Sub MostrarDatos()
    With RSValesPtmos
        dtpFecha = !Fecha
        txtEmpleado = !Empleado
        lblNombre.Caption = !Nombre
        txtImporte = Format(!Importe, "###,###.00")
        txtobservaciones = !OBServaciones
    End With
    txtEmpleado.SetFocus
End Sub

Private Sub txtImporte_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       KeyCode = 0
       txtobservaciones.SetFocus
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       txtEmpleado.SetFocus
    End If
    If KeyCode = 119 Then
       KeyCode = 0
       SendKeys "%{8}", True
    End If
    If KeyCode = 121 Then
       KeyCode = 0
       SendKeys "%{1}", True
    End If
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 45 Then
       Exit Sub
    End If
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       txtobservaciones.SetFocus
    Else
        If KeyAscii = vbKeyEscape Then
           KeyAscii = 0
           LimpiaP
        Else
            If KeyAscii = 8 Then
               Exit Sub
            Else
                If KeyAscii = 46 Then
                   Exit Sub
                Else
                    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
                       MsgBox "El valor debe ser numerico", vbCritical, "NOMINA"
                       KeyAscii = 0
                    End If
                End If
            End If
        End If
    End If
End Sub

Private Sub txtimporte_LostFocus()
    txtImporte = Format(txtImporte, "#,##0.00")
End Sub

Private Sub txtObservaciones_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       KeyCode = 0
       txtobservaciones.SetFocus
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       If txtImporte.Enabled = True Then txtImporte.SetFocus
    End If
    If KeyCode = 119 Then
       KeyCode = 0
       SendKeys "%{8}", True
    End If
    If KeyCode = 121 Then
       KeyCode = 0
       SendKeys "%{1}", True
    End If
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       txtobservaciones.SetFocus
    End If
    If KeyAscii = vbKeyEscape Then
       KeyAscii = 0
       LimpiaP
    End If
End Sub

