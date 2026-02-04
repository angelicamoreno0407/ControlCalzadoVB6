VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form FrmCapturaAsistencia 
   BackColor       =   &H00BF6624&
   Caption         =   "Captura de días trabajados"
   ClientHeight    =   8790
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11340
   LinkTopic       =   "Form1"
   ScaleHeight     =   8790
   ScaleWidth      =   11340
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtDias 
      Height          =   320
      Left            =   1725
      TabIndex        =   3
      Top             =   750
      Width           =   840
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "FrmCapturaAsistencia.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "FrmCapturaAsistencia.frx":05EB
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprEmp 
      Height          =   7140
      Left            =   75
      TabIndex        =   0
      Top             =   1125
      Width           =   10215
      _Version        =   524288
      _ExtentX        =   18018
      _ExtentY        =   12594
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
      MaxCols         =   5
      MaxRows         =   1
      SpreadDesigner  =   "FrmCapturaAsistencia.frx":0EB5
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Días por default:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   150
      TabIndex        =   4
      Top             =   795
      Width           =   1560
   End
End
Attribute VB_Name = "FrmCapturaAsistencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnGuardar_Click()
On Error GoTo errores
de.cn.BeginTrans
de.cn.Execute "Delete from diastrabajados"
Dim x, empleado, dias
For x = 1 To sprEmp.MaxRows
    sprEmp.Row = x
    sprEmp.Col = 1
    empleado = sprEmp.Text
    sprEmp.Col = 5
    dias = sprEmp.Text
    de.cn.Execute "insert into diastrabajados values( " & empleado & "," & dias & ")"
Next x
    de.cn.CommitTrans
    MsgBox "Datos Guardados Correctamente", vbInformation, "CCalzado"
Exit Sub
errores:

MsgBox Err.Description, vbCritical, "CCalzado"
MsgBox "No se guardo la Informacion ", vbCritical, "CCalzado"
de.cn.RollbackTrans
End Sub

Private Sub btnNuevo_Click()
Dim rslista As ADODB.Recordset
Set rslista = New ADODB.Recordset
If IsNumeric(txtDias) = False Then
    MsgBox "Agregue un valor correcto al numero de días trabajados", vbCritical, "CCalzado"
    Exit Sub
End If
rslista.Open "Select * from vwlistaasistencia order by departamento,empleado", de.cn, adOpenKeyset, adLockPessimistic
Dim x
sprEmp.MaxRows = 0
sprEmp.MaxRows = rslista.RecordCount
For x = 1 To rslista.RecordCount
    sprEmp.Row = x
    sprEmp.Col = 1
    sprEmp.Text = rslista!emp_nom
    sprEmp.Col = 2
    sprEmp.Text = rslista!empleado
    sprEmp.Col = 3
    sprEmp.Text = rslista!Departamento
    sprEmp.Col = 4
    sprEmp.Text = rslista!Dep
    sprEmp.Col = 5
    sprEmp.Text = txtDias
    rslista.MoveNext



    

Next x

End Sub

Private Sub Form_Load()
txtDias = 7
Dim rsdias As ADODB.Recordset
Set rsdias = New ADODB.Recordset
rsdias.Open "Select * from diastrabajados", de.cn, adOpenKeyset, adLockPessimistic
If rsdias.RecordCount > 0 Then
    rsdias.Close
    rsdias.Open "Select * from vwdiastrabajados order by departamento,empleado", de.cn, adOpenKeyset, adLockPessimistic
    Dim x
    sprEmp.MaxRows = 0
    sprEmp.MaxRows = rsdias.RecordCount
    For x = 1 To rsdias.RecordCount
        sprEmp.Row = x
        sprEmp.Col = 1
        sprEmp.Text = rsdias!emp_nom
        sprEmp.Col = 2
        sprEmp.Text = rsdias!empleado
        sprEmp.Col = 3
        sprEmp.Text = rsdias!Departamento
        sprEmp.Col = 4
        sprEmp.Text = rsdias!Dep
        sprEmp.Col = 5
        sprEmp.Text = rsdias!dias
        rsdias.MoveNext
    
    
    
    
        
    
    Next x
Else
MsgBox "Se generará un Listado nuevo ", vbInformation, "CCalzado"
 btnNuevo_Click


End If
rsdias.Close
End Sub
