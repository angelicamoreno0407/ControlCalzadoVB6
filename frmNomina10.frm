VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#2.5#0"; "ss32x25.ocx"
Begin VB.Form frmNomina10 
   BackColor       =   &H8000000D&
   Caption         =   "Captura Rapida de Nomina"
   ClientHeight    =   5520
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   16260
   LinkTopic       =   "Form1"
   ScaleHeight     =   5520
   ScaleWidth      =   16260
   StartUpPosition =   3  'Windows Default
   Begin FPSpread.vaSpread sprRapida 
      Height          =   4095
      Left            =   120
      OleObjectBlob   =   "frmNomina10.frx":0000
      TabIndex        =   2
      Top             =   600
      Width           =   16155
   End
   Begin VB.ComboBox cboDepartamento 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1650
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   3855
   End
   Begin VB.TextBox txtDepto 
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
      Left            =   9120
      MaxLength       =   2
      TabIndex        =   1
      Top             =   120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   6360
      Picture         =   "frmNomina10.frx":0C50
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4800
      Width           =   495
   End
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&10"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   5655
      Picture         =   "frmNomina10.frx":0D9A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4815
      Width           =   495
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "# Departamento"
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
      Left            =   120
      TabIndex        =   8
      Top             =   150
      Width           =   1455
   End
   Begin VB.Label lblindica 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   6840
      TabIndex        =   7
      Top             =   120
      Width           =   1815
   End
   Begin VB.Label lblDepto 
      BackStyle       =   0  'Transparent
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
      Left            =   9960
      TabIndex        =   6
      Top             =   120
      Visible         =   0   'False
      Width           =   3255
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   495
      Left            =   3960
      TabIndex        =   5
      Top             =   2520
      Width           =   1215
   End
End
Attribute VB_Name = "frmNomina10"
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
Dim rsNomina As ADODB.Recordset
Dim rsConceptos As ADODB.Recordset
Dim rsDepartamentos As ADODB.Recordset
Dim rsEmpleados As ADODB.Recordset
Dim rsgeneral As ADODB.Recordset
Dim rsPrestamos As ADODB.Recordset

Private Sub cmdBorra_Click()
'Dim X
'Dim reg
'Dim respuesta As String
'  If Not alta Then
'      respuesta = MsgBox("Borrar Registro?", vbYesNo + vbQuestion, "Nomina")
'      If respuesta = vbNo Then
'         sprrapida.SetFocus
'         Exit Sub
'      End If
'' ----------- borra conceptos ------------------------
'      rsNomina.MoveFirst
'      reg = rsNomina.RecordCount
'      For X = 1 To rsNomina.RecordCount
'          rsNomina.Delete
'          rsNomina.Requery
'      Next X
'  End If
'  lblindica.Caption = " "
'  LimpiaP
'  rsNomina.Requery
'  txtEmp_Nom.SetFocus
End Sub

Private Sub cmdBusca_Click()
'Dim columna
'Dim renglon
''-------------------------- abre ayuda de conceptos --------------''

'If llave = 0 Then
'   If sprrapida.ActiveCol = 1 Then
'       columna = sprrapida.ActiveCol
'       renglon = sprrapida.ActiveRow
'       If sprrapida.ActiveCol = 1 Then
'          sprrapida.Col = columna
'          sprrapida.Row = renglon
'          sprrapida.Action = 2
'          frmConsConc.Show
'       End If
'   End If
'End If
'-------------------------- abre ayuda de Empleados --------------
'If llave = 1 Then
'   frmConsEmpl2.Show
'End If

End Sub

Private Sub cboDepartamento_Click()
    Dim Dep As Integer
    Dim Emp As Integer
    
    On Error GoTo error
    
    LimpiaText
    Dim X, Cont
    Dim B
    B = "B"
'    If txtDepto = "" Then
'        Cancel = True
'        Exit Sub
'    End If
'    Dep = txtDepto
    
    
    Dep = cboDepartamento.ItemData(cboDepartamento.ListIndex)
' Filtra tabla de empleados para seleccionar solo el depto solicitado
    With rsEmpleados
        .Filter = adFilterNone
        If .RecordCount > 0 Then
           .Filter = adFilterNone
           .Filter = "departamento = " & cboDepartamento.ItemData(cboDepartamento.ListIndex) & " and estatus <> '" & B & "'"
        
        End If
        If .RecordCount = 0 Then
           MsgBox "no hay empleados en ese departamento"
           Exit Sub
        End If
    End With
    
    ' Comienza busqueda en nomina y pasa a spread
    rsEmpleados.MoveFirst
    For X = 1 To rsEmpleados.RecordCount
        Cont = 0
        sprRapida.Row = X
        Emp = rsEmpleados!cveempleado
        
        With rsNomina
            .Filter = adFilterNone
            If .RecordCount > 0 Then
               .Filter = adFilterNone
               .Filter = "emp_nom = " & Emp & ""
            End If
'            If Emp = 18 Then
'               MsgBox "va"
'            End If
            sprRapida.Col = 1
            sprRapida.Text = rsEmpleados!cveempleado
            sprRapida.Col = 2
            sprRapida.Text = rsEmpleados!empleado
            
            If .RecordCount > 0 Then
               .MoveFirst
               Do While Not .EOF()
            
                  If !con_nom = 1 Then
                     sprRapida.Col = 6
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 2 Then
                     sprRapida.Col = 5
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 3 Then
                     sprRapida.Col = 7
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 4 Then
                     sprRapida.Col = 8
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 90 Then
                     sprRapida.Col = 3
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 91 Then
                     sprRapida.Col = 4
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 53 Then
                     sprRapida.Col = 10
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 54 Then
                     sprRapida.Col = 11
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 55 Then
                     sprRapida.Col = 12
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 56 Then
                     sprRapida.Col = 13
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 57 Then
                     sprRapida.Col = 14
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 58 Then
                     sprRapida.Col = 15
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 59 Then
                     sprRapida.Col = 19
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 60 Then
                     sprRapida.Col = 17
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 61 Then
                     sprRapida.Col = 16
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 62 Then
                     sprRapida.Col = 18
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 5 Then
                     sprRapida.Col = 9
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If

                  .MoveNext
                Loop
            End If
        End With
        rsEmpleados.MoveNext
    Next X
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub cboDepartamento_Validate(Cancel As Boolean)
cboDepartamento_Click
End Sub

Private Sub cmdGraba_Click()
    Dim Clave As String
    Dim X As Integer
    Dim i As Integer
    Dim depto As Integer
    Dim Material
    Dim unidad As String
    Dim consumo As Double
    Dim Precio As Double
    Dim Campos As String
    Dim reg As Integer
    Dim Emp, Con, Fij, per, ded
    Dim varTrans As Boolean
    
    On Error GoTo error
    varTrans = False
    
    de.cn.BeginTrans
    varTrans = True
    
    ' primero borra todos los registros de los empleados en spread
    X = 1
    i = 1
    sprRapida.Col = X
    sprRapida.Row = i
    rsNomina.Filter = adFilterNone
    
    For i = 1 To 100
        sprRapida.Row = i
        If sprRapida.Text <> "" Then
           Emp = sprRapida.Text
           de.cn.Execute "delete nomina where emp_nom = " & Emp & ""
        End If
    Next
    rsNomina.Requery

    ' DESPUES YA LOS GRABA
    For i = 1 To 100
        sprRapida.Col = 1
        sprRapida.Row = i
        If sprRapida.Text <> "" Then
           sprRapida.Col = 1
           Emp = sprRapida.Text
           sprRapida.Col = 3
           
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 90
                 Fij = 0
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 4
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 91
                 Fij = 1
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 5
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 2
                 Fij = 0
                 per = Format(sprRapida.Text, "####0.00")
                 ded = 0
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 6
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 1
                 Fij = 1
                 per = Format(sprRapida.Text, "####0.00")
                 ded = 0
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 7
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 3
                 Fij = 0
                 per = Format(sprRapida.Text, "####0.00")
                 ded = 0
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 8
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 4
                 Fij = 0
                 per = Format(sprRapida.Text, "####0.00")
                 ded = 0
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 9
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 5
                 Fij = 0
                 per = Format(sprRapida.Text, "####0.00")
                 ded = 0
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 10
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 53
                 Fij = 1
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 11
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 54
                 Fij = 1
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 12
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 55
                 Fij = 1
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 13
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 56
                 Fij = 1
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 14
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 57
                 Fij = 0
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 15
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 58
                 Fij = 0
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 16
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 61
                 Fij = 0
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 17
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 60
                 Fij = 0
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 18
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 62
                 Fij = 0
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
           sprRapida.Col = 19
           If sprRapida.Text <> "" Then
              If sprRapida.Text > 0 Then
                 Con = 59
                 Fij = 0
                 per = 0
                 ded = Format(sprRapida.Text, "####0.00")
                 Campos = "" & Emp & "," & Con & "," & Fij & "," & per & "," & ded & ""
                 de.cn.Execute "Insert into nomina Values (" & Campos & ")"
              End If
           End If
        End If
    Next
    
    de.cn.CommitTrans
    varTrans = False
    MsgBox "Datos almacenados correctamente", vbInformation, "Mensaje"
    
    rsNomina.Requery
    LimpiaP
    cboDepartamento.SetFocus
'    txtDepto.SetFocus
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
        MsgBox "No se Guardaron los datos " & Err.Description, vbCritical, "Error"
    Else
        MsgBox Err.Description, vbCritical, "Error"
    End If
    
End Sub

Private Sub cmdimprime_click()
'    drCombinaciones.Show
 '   txtEst_Cons.SetFocus
End Sub

Private Sub cmdPrevio_Click()
'rsgeneral.Requery
'With rsgeneral
'        LimpiaP
'        If .RecordCount > 0 Then
'           If book <> "X" Then
'              .Bookmark = book
'              .MovePrevious
'              If .BOF Then .MoveFirst
'              boo = .Bookmark
'           Else
'              .MoveFirst
'              boo = .Bookmark
'           End If
'           txtEmp_Nom = !emp_nom
'           txtEmp_Nom_Validate True
'        End If
'    End With
End Sub

Private Sub cmdProximo_Click()
'    rsgeneral.Requery
'    With rsgeneral
'        LimpiaP
'        If .RecordCount > 0 Then
'            If book <> "X" Then
'                .Bookmark = book
'                .MoveNext
'                If .EOF Then .MoveLast
'                boo = .Bookmark
'            Else
'                .MoveFirst
'                boo = .Bookmark
'            End If
'            If .EOF Then .MoveLast
'            txtEmp_Nom = !emp_nom
'            txtEmp_Nom_Validate True
'        End If
'    End With
End Sub

Private Sub cmdSalir_Click()
'    Dim Respuesta As String
'    Respuesta = MsgBox("Realmente Desea Salir?", vbYesNo + vbQuestion, "Proveedores")
'    If Respuesta = vbYes Then
       Unload frmNomina10
'    Else
'       txtNum_prov.SetFocus
'    End If
End Sub

Private Sub Form_Load()
    On Error GoTo error
    
    Set rsNomina = New ADODB.Recordset
    rsNomina.Open "select * from nomina order by Emp_nom, con_nom", de.cn, adOpenKeyset, adLockPessimistic
    Set rsEmpleados = New ADODB.Recordset
    rsEmpleados.Open "select * from empleados order by cveEmpleado", de.cn, adOpenKeyset, adLockReadOnly
    Set rsPrestamos = New ADODB.Recordset
    rsPrestamos.Open "select * from prestamos order by emp_pres", de.cn, adOpenKeyset, adLockReadOnly
    Set rsConceptos = New ADODB.Recordset
    rsConceptos.Open "select * from conceptos order by num_con", de.cn, adOpenKeyset, adLockReadOnly
    Set rsDepartamentos = New ADODB.Recordset
    rsDepartamentos.Open "select * from deptosNom order by cveDepartamento", de.cn, adOpenKeyset, adLockReadOnly
    bus = 0
    Set rsgeneral = New ADODB.Recordset
    rsgeneral.Open "select distinct Emp_nom from nomina order by Emp_nom", de.cn, adOpenKeyset, adLockPessimistic
'    Set rsgeneral = New ADODB.Recordset
'    rsgeneral.Open "select * FROM VWGENERAL order by Est_Cons, Cor_cons, Com_Cons", De.cn, adOpenKeyset, adLockReadOnly

'---------------llena combo de departamentos ----------------------------------------
'    Dim CMBCONCEPTOS As String
'    rsConceptos.MoveFirst
'    While Not rsConceptos.EOF
'       CMBCONCEPTOS = CMBCONCEPTOS & rsConceptos.Fields("num_con") & " " & rsConceptos.Fields("des_con") & Chr$(9)
'       rsConceptos.MoveNext
'    Wend
'    With sprrapida
'       .Col = 1
'       .TypeComboBoxList = CMBCONCEPTOS
'    End With
'------------------------------------------------------------------------------------------------------
    
    Do While Not rsDepartamentos.EOF
        cboDepartamento.AddItem rsDepartamentos!departamento
        cboDepartamento.ItemData(cboDepartamento.NewIndex) = rsDepartamentos!cveDepartamento
        rsDepartamentos.MoveNext
    Loop
    
'    txtDepto.ForeColor = RGB(0, 100, 200)
'    txtDepto.Text = ""
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub LimpiaP()
    txtDepto.Enabled = True
    lblIndica.Caption = ""
    LimpiaText
    cboDepartamento.SetFocus
End Sub

Private Sub sprrapida_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
'If sprRapida.ActiveCol = 6 Then
'    sprRapida.Row = Row
'    sprRapida.Col = 1
'    sprRapida.Action = 12
'    sprRapida.Col = 2
'    sprRapida.Action = 12
'    sprRapida.Col = 4
'    sprRapida.Action = 12
'    sprRapida.Col = 5
'    sprRapida.Action = 12
'
'End If
End Sub



Private Sub sprRapida_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim columna
    Dim renglon
    
    On Error GoTo error
    
    columna = sprRapida.ActiveCol
    renglon = sprRapida.ActiveRow
    sprRapida.Row = sprRapida.ActiveRow
    sprRapida.EditModeReplace = True
    
    If sprRapida.ActiveCol = 1 Then
       If KeyCode = 13 Then
          sprRapida.Col = 3
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 2 Then
       If KeyCode = 13 Then
          sprRapida.Col = 3
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 3 Then
       If KeyCode = 13 Then
          sprRapida.Col = 4
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 4 Then
       If KeyCode = 13 Then
          sprRapida.Col = 5
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 5 Then
       If KeyCode = 13 Then
          sprRapida.Col = 6
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 6 Then
       If KeyCode = 13 Then
          sprRapida.Col = 7
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 7 Then
       If KeyCode = 13 Then
          sprRapida.Col = 8
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 8 Then
       If KeyCode = 13 Then
          sprRapida.Col = 9
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 9 Then
       If KeyCode = 13 Then
          sprRapida.Col = 10
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 10 Then
       If KeyCode = 13 Then
          sprRapida.Col = 11
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 11 Then
       If KeyCode = 13 Then
          sprRapida.Col = 12
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 12 Then
       If KeyCode = 13 Then
          sprRapida.Col = 13
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 13 Then
       If KeyCode = 13 Then
          sprRapida.Col = 14
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 14 Then
       If KeyCode = 13 Then
          sprRapida.Col = 15
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 15 Then
       If KeyCode = 13 Then
          sprRapida.Col = 16
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 16 Then
       If KeyCode = 13 Then
          sprRapida.Col = 17
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 17 Then
       If KeyCode = 13 Then
          sprRapida.Col = 18
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 18 Then
       If KeyCode = 13 Then
          sprRapida.Col = 19
          sprRapida.Action = 2
          KeyCode = 0
       End If
    End If
    If sprRapida.ActiveCol = 19 Then
       If KeyCode = 13 Then
          sprRapida.Col = 1
          sprRapida.Row = sprRapida.ActiveRow + 1
          sprRapida.Action = 2
          KeyCode = 0
       End If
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
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprrapida_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
       KeyAscii = 0
       LimpiaP
    End If
End Sub

Private Sub txtEmp_Nom_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 38 Then
'       KeyCode = 0
'       txtEmp_Nom.SetFocus
'    End If
'    If KeyCode = 116 Then
'       KeyCode = 0
'       llave = 1
'       SendKeys "%{5}", True
'    End If
'    If KeyCode = 9 Then
'       KeyCode = 0
'       SendKeys "%{5}", True
'    End If
'       If KeyCode = 33 Then
'       KeyCode = 0
'       SendKeys "%{R}", True
'    End If
'    If KeyCode = 34 Then
'       KeyCode = 0
'       SendKeys "%{A}", True
'    End If
'    If KeyCode = 115 Then
'       KeyCode = 0
'       SendKeys "%{4}", True
'    End If
''    lblIndica.Caption = " "
End Sub

Private Sub txtdepto_KeyPress(KeyAscii As Integer)
    Dim intNumero As Integer
    On Error GoTo error
    
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            ValidaDepto
            If lblDepto.Caption = "No Existe Departamento" Then
               txtDepto.SetFocus
               Exit Sub
            End If
            txtDepto_Validate True
            sprRapida.SetFocus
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


Public Sub txtDepto_Validate(Cancel As Boolean)
    Dim Dep As Integer
    Dim Emp As Integer
    
    On Error GoTo error
    
    LimpiaText
    Dim X, Cont
    Dim B
    B = "B"
    If txtDepto = "" Then
        Cancel = True
        Exit Sub
    End If
'    Dep = txtDepto
    
    
    Dep = cboDepartamento.ItemData(cboDepartamento.ListIndex)
' Filtra tabla de empleados para seleccionar solo el depto solicitado
    With rsEmpleados
        .Filter = adFilterNone
        If .RecordCount > 0 Then
           .Filter = adFilterNone
           .Filter = "dep_emp = " & cboDepartamento.ItemData(cboDepartamento.ListIndex) & " and est_emp <> '" & B & "'"
        
        End If
        If .RecordCount = 0 Then
           MsgBox "no hay empleados en ese departamento"
           Exit Sub
        End If
    End With
    
'chuy 23 Oct 14
'
'
'
'
'    ' Filtra tabla de empleados para seleccionar solo el depto solicitado
'    With rsEmpleados
'        .Filter = adFilterNone
'        If .RecordCount > 0 Then
'           .Filter = adFilterNone
'           .Filter = "dep_emp = " & txtDepto & " and est_emp <> '" & B & "'"
'
'        End If
'        If .RecordCount = 0 Then
'           MsgBox "no hay empleados en ese departamento"
'           Exit Sub
'        End If
'    End With

    ' Comienza busqueda en nomina y pasa a spread
    rsEmpleados.MoveFirst
    For X = 1 To rsEmpleados.RecordCount
        Cont = 0
        sprRapida.Row = X
        Emp = rsEmpleados!num_emp
        
        With rsNomina
            .Filter = adFilterNone
            If .RecordCount > 0 Then
               .Filter = adFilterNone
               .Filter = "emp_nom = " & Emp & ""
            End If
            sprRapida.Col = 1
            sprRapida.Text = rsEmpleados!num_emp
            sprRapida.Col = 2
            sprRapida.Text = rsEmpleados!nom_emp
'            If rsEmpleados!num_Emp = 18 Then
'               MsgBox "va el 18"
'            End If
            If .RecordCount > 0 Then
               .MoveFirst
               Do While Not .EOF()
            
                  If !con_nom = 1 Then
                     sprRapida.Col = 6
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 2 Then
                     sprRapida.Col = 5
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 3 Then
                     sprRapida.Col = 7
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 4 Then
                     sprRapida.Col = 8
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  If !con_nom = 90 Then
                     sprRapida.Col = 3
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 91 Then
                     sprRapida.Col = 4
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 53 Then
                     sprRapida.Col = 10
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 54 Then
                     sprRapida.Col = 11
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 55 Then
                     sprRapida.Col = 12
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 56 Then
                     sprRapida.Col = 13
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 57 Then
                     sprRapida.Col = 14
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 58 Then
                     sprRapida.Col = 15
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 59 Then
                     sprRapida.Col = 19
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 60 Then
                     sprRapida.Col = 17
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 61 Then
                     sprRapida.Col = 16
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 62 Then
                     sprRapida.Col = 18
                     sprRapida.Text = Format(!ded_nom, "##,##0.00")
                  End If
                  If !con_nom = 5 Then
                     sprRapida.Col = 9
                     sprRapida.Text = Format(!per_nom, "##,##0.00")
                  End If
                  

                 
                  .MoveNext
                
                Loop
            End If
        End With
        rsEmpleados.MoveNext
    Next X
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Public Sub LimpiaText()
    Dim X
    Dim i
    For X = 1 To 100
        sprRapida.Row = X
        For i = 1 To 19
            sprRapida.Col = i
            sprRapida.Text = ""
        Next i
    Next X
    sprRapida.Row = 1
    sprRapida.Col = 1
    sprRapida.Action = 2
End Sub

Private Sub MostrarDatos()
    Dim X%, i%, Conc
    Dim Cont
        
    ' -------- muestra datos en spread de nomina --------------------
    For X = 1 To rsNomina.RecordCount
        Cont = 0
        sprRapida.Row = X
        For i = 1 To 5
            sprRapida.Col = i
            
            If i <> 2 Then
                If i = 1 Then Conc = rsNomina.Fields(Cont).Value
                sprRapida.Text = rsNomina.Fields(Cont + 1).Value
                If i = 4 Then
                   If sprRapida.Text = 0 Then sprRapida.Text = ""
                End If
                If i = 5 Then
                   If sprRapida.Text = 0 Then sprRapida.Text = ""
                End If
                If i = 1 Then
                  Conc = rsNomina.Fields(Cont + 1).Value
                  With rsConceptos
                     If .RecordCount > 0 Then
                        .MoveFirst
                        .Find "num_con = " & Conc & ""
                        If .EOF Then
                           sprRapida.Text = "no existe"
                        Else
                           sprRapida.Text = !Num_Con & " " & !DES_con
                        End If
                     End If
                  End With
                End If
            Else
                With rsConceptos
                    If .RecordCount > 0 Then
                       .MoveFirst
                        .Find "num_con= " & Conc & ""
                     End If
                    If .EOF Then
                       sprRapida.Text = "No Existe"
                    Else
                       sprRapida.Text = !DES_con
                    End If
                End With
                Cont = Cont - 1
            End If
            Cont = Cont + 1
        Next i
        rsNomina.MoveNext
    Next X
End Sub

Public Sub ValidaEmpleado()
'Dim Emp
'Emp = txtEmp_Nom
'RSEMPLEADOS.MoveFirst
'If txtEmp_Nom.Text <> "" Then
'   RSEMPLEADOS.Find " num_emp = " & Emp & ""
'   If RSEMPLEADOS.EOF Then
'      lblEmp.Caption = "No Existe Empleado"
'   Else
'      lblEmp.Caption = RSEMPLEADOS!nom_emp
'   End If
'Else
'   lblEmp.Caption = "No Existe Empleado"
'End If

End Sub
Public Sub ValidaDepto()
    Dim Dep
    Dep = txtDepto
    rsDepartamentos.MoveFirst
    If txtDepto.Text <> "" Then
       rsDepartamentos.Find " num_dep = " & Dep & ""
       If rsDepartamentos.EOF Then
          lblDepto.Caption = "No Existe Departamento"
       Else
          lblDepto.Caption = rsDepartamentos!des_dep
       End If
    Else
       lblDepto.Caption = "No Existe Departamento"
    End If
End Sub


Public Sub Validaconcepto()
    Dim Conc
    Conc = sprRapida.Text
       If sprRapida.Text <> "" Then
          rsConceptos.MoveFirst
          rsConceptos.Find " num_con = " & Conc & ""
          If rsConceptos.EOF Then
             sprRapida.Col = 3
             sprRapida.Text = "No Existe Concepto"
          Else
             sprRapida.Col = 2
             sprRapida.Text = rsConceptos!DES_con
          End If
       End If
End Sub
