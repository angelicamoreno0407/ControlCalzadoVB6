VERSION 5.00
Begin VB.Form frmNomina06 
   BackColor       =   &H8000000D&
   Caption         =   "Altas, Bajas y Cambios de Préstamos"
   ClientHeight    =   4200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6645
   LinkTopic       =   "Form1"
   ScaleHeight     =   4200
   ScaleWidth      =   6645
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkReb_Pres 
      BackColor       =   &H8000000D&
      Enabled         =   0   'False
      ForeColor       =   &H00C0C0FF&
      Height          =   375
      Left            =   1950
      TabIndex        =   18
      Top             =   2670
      Value           =   1  'Checked
      Width           =   270
   End
   Begin VB.TextBox txtInt_Pres 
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
      Left            =   1950
      MaxLength       =   6
      TabIndex        =   16
      Top             =   2190
      Width           =   735
   End
   Begin VB.TextBox txtDes_Pres 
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
      Left            =   1950
      MaxLength       =   9
      TabIndex        =   14
      Top             =   1710
      Width           =   1575
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&4"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   4590
      Picture         =   "frmNomina06.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Imprimir"
      Top             =   3390
      Width           =   495
   End
   Begin VB.CommandButton cmdborra 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&8"
      Height          =   615
      Left            =   3885
      Picture         =   "frmNomina06.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3390
      Width           =   495
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   5325
      Picture         =   "frmNomina06.frx":0454
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3390
      Width           =   495
   End
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&10"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3165
      Picture         =   "frmNomina06.frx":059E
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3390
      Width           =   495
   End
   Begin VB.CommandButton cmdBusca 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&5"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   2445
      Picture         =   "frmNomina06.frx":09E0
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3375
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
      Left            =   1710
      Picture         =   "frmNomina06.frx":0E22
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3390
      Width           =   495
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
      Left            =   990
      Picture         =   "frmNomina06.frx":1264
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3390
      Width           =   495
   End
   Begin VB.TextBox txtMon_Pres 
      Alignment       =   1  'Right Justify
      Enabled         =   0   'False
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
      Left            =   1950
      MaxLength       =   9
      TabIndex        =   1
      Top             =   1230
      Width           =   1575
   End
   Begin VB.TextBox txtEmp_Pres 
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
      Left            =   1590
      MaxLength       =   3
      TabIndex        =   0
      Top             =   510
      Width           =   735
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   4470
      X2              =   6510
      Y1              =   1950
      Y2              =   1950
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00FFFFFF&
      Height          =   1575
      Left            =   4470
      Top             =   1110
      Width           =   2055
   End
   Begin VB.Label lblSal_Pres 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4590
      TabIndex        =   22
      Top             =   2310
      Width           =   1815
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "SALDO"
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
      Height          =   255
      Left            =   4590
      TabIndex        =   21
      Top             =   1950
      Width           =   1815
   End
   Begin VB.Label lblAbo_Pres 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4590
      TabIndex        =   20
      Top             =   1590
      Width           =   1815
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "ABONADO"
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
      Height          =   255
      Left            =   4590
      TabIndex        =   19
      Top             =   1230
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Descontar.....:"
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
      Left            =   150
      TabIndex        =   17
      Top             =   2670
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "% Interes......:"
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
      Left            =   150
      TabIndex        =   15
      Top             =   2190
      Width           =   1815
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Descto. Sem.:"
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
      Left            =   150
      TabIndex        =   13
      Top             =   1710
      Width           =   1815
   End
   Begin VB.Label lblNombre 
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
      Left            =   2310
      TabIndex        =   12
      Top             =   510
      Width           =   4215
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
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2625
      TabIndex        =   11
      Top             =   75
      Width           =   1575
   End
   Begin VB.Label lblDes_Dep 
      BackStyle       =   0  'Transparent
      Caption         =   "Monto............:"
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
      Left            =   150
      TabIndex        =   10
      Top             =   1215
      Width           =   1815
   End
   Begin VB.Label lblNum_Dep 
      BackStyle       =   0  'Transparent
      Caption         =   "# Empleado:"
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
      Height          =   360
      Left            =   150
      TabIndex        =   9
      Top             =   615
      Width           =   1335
   End
End
Attribute VB_Name = "frmNomina06"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Todas las Variables deben declararse
Option Explicit
Dim Clave As String
Dim alta As Boolean
Dim book
Dim rsEmpleados As ADODB.Recordset
Dim rsPrestamos As ADODB.Recordset

Private Sub cmdBorra_Click()
    On Error GoTo error
    Dim respuesta As String
    
    If lblIndica.Caption = "MODIFICAR" Then
        If rsPrestamos!sal_pres > 0 Then
            respuesta = MsgBox("Empleado Tiene Saldo, Quiere Borrarlo?", vbYesNo + vbQuestion, "PRESTAMOS")
            If respuesta = vbNo Then
                LimpiaP
                txtEmp_Pres.SetFocus
                Exit Sub
            End If
        End If
        respuesta = MsgBox("Borrar Registro?", vbYesNo + vbQuestion, "PRESTAMOS")
        If respuesta = vbNo Then
            txtDes_Pres.SetFocus
            Exit Sub
        End If
        rsPrestamos.Delete
        LimpiaP
    End If
   
    lblIndica.Caption = " "
    rsPrestamos.Requery
    If rsPrestamos.RecordCount > 0 Then
        If book > 1 Then
            book = book - 1
        Else
            book = "X"
        End If
    End If
    txtEmp_Pres.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdBusca_Click()
   'frmConsEmpl3.Show
End Sub

Private Sub cmdGraba_Click()
    On Error GoTo error
    Dim Clave As String
    Dim Campos As String
    
    If txtEmp_Pres = "" Or txtEmp_Pres = " " Then
       MsgBox "No Seleccionó ningún empleado", vbCritical, "Préstamos"
       txtEmp_Pres.SetFocus
       Exit Sub
    End If
    
    If lblIndica.Caption = "" Then
       MsgBox "No Seleccionó Ningún Empleado a Grabar", vbCritical, "Prestamos"
       txtEmp_Pres.SetFocus
       Exit Sub
    End If
    
    
    CalculaSaldo
    If txtMon_Pres = "" Then txtMon_Pres = 0
    If txtDes_Pres = "" Then txtDes_Pres = 0
    If txtInt_Pres = "" Then txtInt_Pres = 0
    If lblAbo_Pres = "" Then lblAbo_Pres = 0
    If lblSal_Pres = "" Then lblSal_Pres = 0

    If alta Then
        Campos = "" & txtEmp_Pres & "," & Format(txtMon_Pres, "#0.00") & "," & Format(txtDes_Pres, "#0.00") & "," & Format(txtInt_Pres, "#0.00") & ",'" & chkReb_Pres & "'," & Format(lblAbo_Pres, "#0.00") & "," & Format(lblSal_Pres, "#0.00") & ""
        de.cn.Execute "Insert into prestamos Values (" & Campos & ")"
    
    Else
        With rsPrestamos
            !mon_pres = txtMon_Pres
            !des_pres = txtDes_Pres
            !int_pres = txtInt_Pres
            !reb_pres = chkReb_Pres
            !abo_pres = lblAbo_Pres
            !sal_pres = lblSal_Pres
        End With
        rsPrestamos.Update
    End If
    lblIndica.Caption = " "
    rsPrestamos.Requery
    LimpiaP
    txtEmp_Pres.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdimprime_click()
    On Error GoTo error
    'De.rscmPrestamos.Requery
    If de.rscmPrestamos.State = 1 Then de.rscmPrestamos.Close
    de.rscmPrestamos.Open
    
    'drNominr08.Show
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdPrevio_Click()
    On Error GoTo error
    With rsPrestamos
        If .RecordCount > 0 Then
        If book <> "X" Then .Bookmark = book
            .MovePrevious
            If .BOF Then .MoveFirst
            txtEmp_Pres = !emp_pres
            txtEmp_Pres_Validate True
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdProximo_Click()
    On Error GoTo error
    With rsPrestamos
    If .RecordCount > 0 Then
            If book <> "X" Then
                .Bookmark = book
                .MoveNext
            Else
                .MoveFirst
            End If
            If .EOF Then .MoveLast
            txtEmp_Pres = !emp_pres
            txtEmp_Pres_Validate True
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdSalir_Click()
   Unload frmNomina06
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsPrestamos = New ADODB.Recordset
    rsPrestamos.Open "select * from prestamos order by emp_pres", de.cn, adOpenKeyset, adLockPessimistic
    Set rsEmpleados = New ADODB.Recordset
    rsEmpleados.Open "select * from empleados order by cveEmpleado", de.cn, adOpenKeyset, adLockReadOnly
    
    txtEmp_Pres.ForeColor = RGB(0, 100, 200)
    txtEmp_Pres.Text = ""
    book = "X"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub LimpiaP()
    txtEmp_Pres.Enabled = True
    lblIndica.Caption = ""
    lblNombre.Caption = ""
    LimpiaText
    txtEmp_Pres.SetFocus
End Sub

Private Sub txtemp_pres_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 116 Then
       KeyCode = 0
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
End Sub

Private Sub txtEmp_Pres_KeyPress(KeyAscii As Integer)
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            ValidaEmpleado2
            If lblNombre.Caption = "No Existe Empleado" Then
               txtEmp_Pres.SetFocus
               Exit Sub
            End If
            txtEmp_Pres_Validate True
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "Prestamos"
            KeyAscii = 0
    End Select
End Sub

Private Sub txtmon_pres_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       KeyCode = 0
       CalculaSaldo
       txtDes_Pres.SetFocus
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       CalculaSaldo
       txtMon_Pres.SetFocus
    End If
    If KeyCode = 119 Then
       KeyCode = 0
       SendKeys "%{8}", True
    End If
    If KeyCode = 121 Then
       KeyCode = 0
       SendKeys "%{1}", True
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
End Sub

Private Sub txtdes_pres_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       KeyCode = 0
       txtInt_Pres.SetFocus
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       txtDes_Pres.SetFocus
    End If
    If KeyCode = 119 Then
       KeyCode = 0
       SendKeys "%{8}", True
    End If
    If KeyCode = 121 Then
       KeyCode = 0
       SendKeys "%{1}", True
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
End Sub

Private Sub txtint_pres_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       KeyCode = 0
       txtMon_Pres.SetFocus
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       txtDes_Pres.SetFocus
    End If
    If KeyCode = 119 Then
       KeyCode = 0
       SendKeys "%{8}", True
    End If
    If KeyCode = 121 Then
       KeyCode = 0
       SendKeys "%{1}", True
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
End Sub

Private Sub txtMon_Pres_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       CalculaSaldo
       txtDes_Pres.SetFocus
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
                      MsgBox "El valor debe ser numerico", vbCritical, "PRESTAMOS"
                      KeyAscii = 0
                   End If
                End If
            End If
        End If
    End If

End Sub

Private Sub txtDes_Pres_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       CalculaSaldo
       txtInt_Pres.SetFocus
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
                      MsgBox "El valor debe ser numerico", vbCritical, "PRESTAMOS"
                      KeyAscii = 0
                   End If
                End If
            End If
        End If
    End If
End Sub

Private Sub txtInt_Pres_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       CalculaSaldo
       txtDes_Pres.SetFocus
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
                      MsgBox "El valor debe ser numerico", vbCritical, "PRESTAMOS"
                      KeyAscii = 0
                   End If
                End If
            End If
        End If
    End If
    
End Sub

Public Sub txtEmp_Pres_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim Clave As Integer
    If txtEmp_Pres = "" Then
        Cancel = True
        Exit Sub
    End If
    Clave = txtEmp_Pres
    With rsPrestamos
         .Requery
         If .RecordCount > 0 Then
            .MoveFirst
            .Find "emp_pres= '" & txtEmp_Pres & "'"
         End If
        If .EOF Then
            txtEmp_Pres = Clave
   '         txtMon_Pres.SetFocus
            alta = True
            lblIndica.Caption = "ALTA"
            book = "X"
            MsgBox "Empleado Sin Saldo de Prestamo, Debe dar de Alta un Vale Primero", vbCritical, "Prestamos"
            txtEmp_Pres.SetFocus
            Cancel = True
            Exit Sub
        Else
            MostrarDatos
            ValidaEmpleado2
            alta = False
            lblIndica.Caption = "MODIFICAR"
            book = .Bookmark
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub LimpiaText()
    txtMon_Pres = ""
    txtDes_Pres = ""
    txtInt_Pres = ""
    lblAbo_Pres = 0
    lblSal_Pres = 0
    
End Sub

Private Sub MostrarDatos()
    With rsPrestamos
        txtMon_Pres = Format(!mon_pres, "##,##0.00")
        txtDes_Pres = Format(!des_pres, "##,##0.00")
        txtInt_Pres = Format(!int_pres, "#0.00")
        chkReb_Pres = !reb_pres
        lblAbo_Pres = Format(!abo_pres, "##,##0.00")
        lblSal_Pres = Format(!sal_pres, "##,##0.00")
    End With
    txtDes_Pres.SetFocus
End Sub

Public Sub ValidaEmpleado2()
    Dim Emp
    Emp = txtEmp_Pres
    rsEmpleados.MoveFirst
    If txtEmp_Pres.Text <> "" Then
       rsEmpleados.Find " cveEmpleado = " & Emp & ""
       If rsEmpleados.EOF Then
          lblNombre.Caption = "No Existe Empleado"
       Else
          lblNombre.Caption = rsEmpleados!Empleado
       End If
    Else
       lblNombre.Caption = "No Existe Empleado"
    End If
End Sub

Private Sub txtmon_pres_LostFocus()
    txtMon_Pres = Format(txtMon_Pres, "##,##0.00")
End Sub

Private Sub txtdes_pres_LostFocus()
    txtDes_Pres = Format(txtDes_Pres, "##,##0.00")
End Sub

Private Sub txtint_pres_LostFocus()
    txtInt_Pres = Format(txtInt_Pres, "#0.00")
End Sub

Private Sub CalculaSaldo()
    Dim saldo, monto, abono As Double
    If txtMon_Pres = "" Then txtMon_Pres = 0
    monto = txtMon_Pres
    If lblAbo_Pres = "" Then lblAbo_Pres = 0
    abono = lblAbo_Pres
    saldo = monto - abono
    lblSal_Pres = Format(saldo, "##,##0.00")
End Sub

