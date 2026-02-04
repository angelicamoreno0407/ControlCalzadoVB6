VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmNomDinamicaOriginal 
   BackColor       =   &H8000000D&
   Caption         =   "Nómina"
   ClientHeight    =   7290
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14640
   LinkTopic       =   "Form1"
   ScaleHeight     =   7290
   ScaleWidth      =   14640
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame frEspecial 
      BackColor       =   &H8000000D&
      Caption         =   "Captura especial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000014&
      Height          =   1065
      Left            =   225
      TabIndex        =   10
      Top             =   825
      Visible         =   0   'False
      Width           =   14115
      Begin VB.CommandButton Command2 
         BackColor       =   &H0080C0FF&
         Caption         =   "Seleccionar conceptos."
         Height          =   465
         Left            =   12300
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   375
         Width           =   1590
      End
      Begin VB.ComboBox cboDepto2 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1500
         TabIndex        =   11
         Top             =   450
         Width           =   2415
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "Departamento"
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
         Height          =   465
         Left            =   75
         TabIndex        =   13
         Top             =   525
         Width           =   1440
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Tipo de captura."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000014&
      Height          =   690
      Left            =   225
      TabIndex        =   7
      Top             =   0
      Width           =   3615
      Begin VB.OptionButton Option2 
         BackColor       =   &H8000000D&
         Caption         =   "Periodo especial"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   1950
         TabIndex        =   9
         Top             =   300
         Width           =   1590
      End
      Begin VB.OptionButton Option1 
         BackColor       =   &H8000000D&
         Caption         =   "Periodo ordinario"
         ForeColor       =   &H80000014&
         Height          =   240
         Left            =   150
         TabIndex        =   8
         Top             =   300
         Value           =   -1  'True
         Width           =   1590
      End
   End
   Begin VB.Frame frOrdinario 
      BackColor       =   &H8000000D&
      Caption         =   "Captura ordinaria"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000014&
      Height          =   1065
      Left            =   225
      TabIndex        =   3
      Top             =   825
      Width           =   14115
      Begin VB.ComboBox cboDepto 
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   5
         Top             =   525
         Width           =   2415
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H0080C0FF&
         Caption         =   "Ordenar Conceptos"
         Height          =   465
         Left            =   12300
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   375
         Width           =   1590
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "Departamento"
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
         Height          =   465
         Left            =   450
         TabIndex        =   6
         Top             =   300
         Width           =   1965
      End
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   690
      Left            =   13500
      Picture         =   "frmNomDinamicaoriginal.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   75
      Width           =   645
   End
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&10"
      CausesValidation=   0   'False
      Height          =   690
      Left            =   12600
      Picture         =   "frmNomDinamicaoriginal.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   75
      Width           =   645
   End
   Begin FPSpreadADO.fpSpread sprNom 
      Height          =   5190
      Left            =   225
      TabIndex        =   0
      Top             =   1950
      Width           =   14115
      _Version        =   524288
      _ExtentX        =   24897
      _ExtentY        =   9155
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
      SpreadDesigner  =   "frmNomDinamicaoriginal.frx":058C
   End
End
Attribute VB_Name = "frmNomDinamicaOriginal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public Sub llenaDeptos()
    Dim rsProc As ADODB.Recordset
    Set rsProc = New ADODB.Recordset

    Dim i

    rsProc.Open "Select cvedepartamento, departamento from Deptosnom", de.cn, adOpenKeyset, adLockReadOnly
    cboDepto.Clear

    With cboDepto
        If rsProc.RecordCount > 0 Then
            rsProc.MoveFirst
            Do While Not rsProc.EOF
                .AddItem rsProc!departamento
                .ItemData(.NewIndex) = rsProc!cvedepartamento
                rsProc.MoveNext
            Loop
        End If
    End With
    With cboDepto2
        If rsProc.RecordCount > 0 Then
            rsProc.MoveFirst
            Do While Not rsProc.EOF
                .AddItem rsProc!departamento
                .ItemData(.NewIndex) = rsProc!cvedepartamento
                rsProc.MoveNext
            Loop
        End If
    End With
End Sub
Private Sub llenaDatos()
        Dim rsEmp As ADODB.Recordset
    Dim rsNomina As ADODB.Recordset
    Set rsEmp = New ADODB.Recordset
    Set rsNomina = New ADODB.Recordset
   ' varCadena = "Select num_emp, nom_emp from empleados where dep_emp = " & cboDepto.ItemData(cboDepto.ListIndex)
    If Option1 Then
        rsEmp.Open "Select cveempleado, empleado from empleados where departamento = " & cboDepto.ItemData(cboDepto.ListIndex) & " and estatus <> 'B'", de.cn, adOpenStatic, adLockReadOnly
    Else
        rsEmp.Open "Select cveempleado, empleado from empleados where departamento = " & cboDepto.ItemData(cboDepto2.ListIndex) & " and estatus <> 'B'", de.cn, adOpenStatic, adLockReadOnly
    End If
    sprNom.MaxRows = 0
    'Falta agregar el ciclo para rellenar los conceptos de las nominas
    Dim i As Integer, Emp, Concepto
    If Option1 Then
        Do While Not rsEmp.EOF
            sprNom.MaxRows = sprNom.MaxRows + 1
            sprNom.Row = sprNom.MaxRows
            sprNom.Col = 1
            sprNom.Text = rsEmp!cveempleado
            sprNom.Col = 2
            sprNom.Text = rsEmp!empleado
            For i = 3 To sprNom.MaxCols
                sprNom.Col = i
                sprNom.Row = 0
                Concepto = sprNom.Text
                sprNom.Col = 1
                sprNom.Row = sprNom.MaxRows
                Emp = sprNom.Text
                rsNomina.Open "Select * from nomina where emp_nom = " & Emp & " and con_nom = " & Concepto & "", de.cn, adOpenStatic, adLockReadOnly
                If rsNomina.RecordCount > 0 Then
                    If rsNomina!con_nom < 50 Then
                        'If rsNomina!fij_nom = 1 Then
                            sprNom.Row = sprNom.MaxRows
                            sprNom.Col = i
                            sprNom.CellType = CellTypeNumber
                            sprNom.TypeNumberDecPlaces = 2
                            sprNom.TypeNumberSeparator = ","
                            sprNom.TypeNumberShowSep = True
                            sprNom.Text = rsNomina!per_nom
                        'End If
                    Else
                        'If rsNomina!fij_nom = 1 Then
                            sprNom.Row = sprNom.MaxRows
                            sprNom.Col = i
                            sprNom.CellType = CellTypeNumber
                            sprNom.TypeNumberDecPlaces = 2
                            sprNom.TypeNumberSeparator = ","
                            sprNom.TypeNumberShowSep = True
                            sprNom.Text = rsNomina!ded_nom
                        'End If
                    End If
                End If
                rsNomina.Close
            Next i
            rsEmp.MoveNext
            Loop
            Dim j As Integer
            For i = 1 To sprNom.MaxRows
                sprNom.Row = i
                For j = 3 To sprNom.MaxCols
                    sprNom.Col = j
                    sprNom.CellType = CellTypeNumber
                    sprNom.TypeNumberDecPlaces = 2
                    sprNom.TypeNumberSeparator = ","
                    sprNom.TypeNumberShowSep = True
                Next j
            Next i
    Else
        Do While Not rsEmp.EOF
            sprNom.MaxRows = sprNom.MaxRows + 1
            sprNom.Row = sprNom.MaxRows
            sprNom.Col = 1
            sprNom.Text = rsEmp!cveempleado
            sprNom.Col = 2
            sprNom.Text = rsEmp!empleado
        For i = 3 To sprNom.MaxCols
            sprNom.Col = i
            sprNom.Row = 0
            Concepto = sprNom.Text
            sprNom.Col = 1
            sprNom.Row = sprNom.MaxRows
            Emp = sprNom.Text
            rsNomina.Open "Select * from nominaEspecial where emp_nom = " & Emp & " and con_nom = " & Concepto & "", de.cn, adOpenStatic, adLockReadOnly
            If rsNomina.RecordCount > 0 Then
                If rsNomina!con_nom < 50 Then
                    'If rsNomina!fij_nom = 1 Then
                        sprNom.Row = sprNom.MaxRows
                        sprNom.Col = i
                        sprNom.CellType = CellTypeNumber
                        sprNom.TypeNumberDecPlaces = 2
                        sprNom.TypeNumberSeparator = ","
                        sprNom.TypeNumberShowSep = True
                        sprNom.Text = rsNomina!per_nom
                    'End If
                Else
                    'If rsNomina!fij_nom = 1 Then
                        sprNom.Row = sprNom.MaxRows
                        sprNom.Col = i
                        sprNom.CellType = CellTypeNumber
                        sprNom.TypeNumberDecPlaces = 2
                        sprNom.TypeNumberSeparator = ","
                        sprNom.TypeNumberShowSep = True
                        sprNom.Text = rsNomina!ded_nom
                    'End If
                End If
            End If
            rsNomina.Close
        Next i
        rsEmp.MoveNext
        Loop
        'Dim j As Integer
        For i = 1 To sprNom.MaxRows
            sprNom.Row = i
            For j = 3 To sprNom.MaxCols
                sprNom.Col = j
                sprNom.CellType = CellTypeNumber
                sprNom.TypeNumberDecPlaces = 2
                sprNom.TypeNumberSeparator = ","
                sprNom.TypeNumberShowSep = True
            Next j
        Next i
    End If
End Sub
Private Sub cboDepto_Click()
    llenaDatos
End Sub



Private Sub cboDepto2_Click()
    llenaDatos
End Sub

Private Sub cmdGraba_Click()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rs2 As ADODB.Recordset
    Set rs2 = New ADODB.Recordset
    Dim rsPrestacion As ADODB.Recordset
    Set rsPrestacion = New ADODB.Recordset
    If sprNom.MaxRows = 0 Then MsgBox "No hay datos capturados", vbExclamation: Exit Sub
    Dim i As Integer, j, empleado, Concepto, Cantidad
    Dim interes, porcentaje As Double
    If Option1 Then
        For i = 1 To sprNom.MaxRows
            sprNom.Row = i
            For j = 3 To sprNom.MaxCols
                sprNom.Row = 0
                sprNom.Col = j
                Concepto = sprNom.Text
                sprNom.Col = 1
                sprNom.Row = i
                empleado = sprNom.Text
                sprNom.Col = j
                If sprNom.Text = "" Then
                    Cantidad = 0
                Else
                    Cantidad = CCur(sprNom.Text)
                End If
                    If Cantidad <> 0 Or Trim(sprNom.Text) = "0.00" Then
                        rs.Open "Select * from conceptos where  num_con = " & Concepto & "", de.cn, adOpenStatic, adLockReadOnly
                        rs2.Open "Select * from nomina where emp_nom = " & empleado & " and con_nom = " & Concepto & "", de.cn, dOpenStatic, adLockReadOnly
                        de.cn.BeginTrans
                        If rs2.RecordCount > 0 Then
                            de.cn.Execute "delete from nomina where emp_nom = " & empleado & " and con_nom = " & Concepto & ""
                        End If
                        If Cantidad > 0 Then
                            If rs!Num_Con < 50 Then
                                de.cn.Execute "Insert into nomina values (" & empleado & ", " & Concepto & ", " & rs!fijo & ", " & Cantidad & ", 0 )"
                            Else
                                de.cn.Execute "Insert into nomina values (" & empleado & ", " & Concepto & ", " & rs!fijo & ", 0, " & Cantidad & " )"
                            End If
                        End If
                        rs2.Close
                        rs.Close
                        de.cn.CommitTrans
                    End If
            Next j
            'Guardar datos de las prestaciones en la tabla de nomina
            rsPrestacion.Open "Select p.*, c.ConInt from Prestaciones p left join conceptos c on p.concepto = c.Num_Con where empleado = " & empleado, de.cn, adOpenStatic, adLockReadOnly
            If rsPrestacion.RecordCount > 0 Then
                rsPrestacion.MoveFirst
                Do While Not rsPrestacion.EOF
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!Concepto & " and emp_nom = " & empleado
                de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!ConInt & " and emp_nom = " & empleado
                    
                If rsPrestacion!deducir = 1 Then
'                    de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!Concepto & " and emp_nom = " & empleado
'                    de.cn.Execute "delete from nomina where con_nom = " & rsPrestacion!ConInt & " and emp_nom = " & empleado
                    
                        If rsPrestacion!saldo > 0 Then
                            Dim descuento
                            If rsPrestacion!descuento > rsPrestacion!saldo Then
                                descuento = rsPrestacion!saldo
                            Else
                                descuento = rsPrestacion!descuento
                            End If
                            de.cn.Execute "insert into nomina values(" & empleado & ", " & rsPrestacion!Concepto & ", 0, 0, " & descuento & ")"
'                            If rsPrestacion!ConInt <> 0 Then
'                                porcentaje = (rsPrestacion!interes / 100)
'                                interes = rsPrestacion!saldo * porcentaje
'                                de.cn.Execute "insert into nomina values(" & empleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
'                            End If
                        End If
                        
                
                
                 End If
                 If rsPrestacion!deducirinteres = 1 Then
                    If rsPrestacion!saldo > 0 Then
                    
                       If rsPrestacion!ConInt <> 0 Then
                           porcentaje = (rsPrestacion!interes / 100)
                           interes = rsPrestacion!saldo * porcentaje
                           de.cn.Execute "insert into nomina values(" & empleado & ", " & rsPrestacion!ConInt & ", 0, 0, " & interes & ")"
                       End If
                    
                    End If
                 End If
                 rsPrestacion.MoveNext
                Loop
               
            End If
            rsPrestacion.Close
        Next i
    Else
        Dim rsEsp As ADODB.Recordset
        Set rsEsp = New ADODB.Recordset
        rsEsp.Open "Select * from nominaEspecial", de.cn, adOpenStatic, adLockReadOnly
        If rsEsp.RecordCount > 0 Then
                Dim respuesta As String
                respuesta = MsgBox("Existe una captura especial sin cerrar, " & vbCrLf & " ¿Desea actualizar los datos de captura? ", vbYesNo + vbQuestion)
                If respuesta <> vbYes Then Exit Sub
        End If
    '    de.cn.Execute "delete from nominaEspecial"
        For i = 1 To sprNom.MaxRows
        sprNom.Row = i
            For j = 3 To sprNom.MaxCols
                sprNom.Row = 0
                sprNom.Col = j
                Concepto = sprNom.Text
                sprNom.Col = 1
                sprNom.Row = i
                empleado = sprNom.Text
                sprNom.Col = j
                
                If sprNom.Text = "" Then
                    Cantidad = 0
                Else
                    Cantidad = CCur(sprNom.Text)
                End If
'            If Concepto < 50 Then
'                de.cn.Execute "Insert into nominaEspecial values (" & empleado & ", " & Concepto & ", 0, " & Cantidad & ", 0 )"
'            Else
'                de.cn.Execute "Insert into nominaEspecial values (" & empleado & ", " & Concepto & ", 0, 0, " & Cantidad & " )"
'            End If
            If Cantidad <> 0 Or Trim(sprNom.Text) = "0.00" Then
                rs.Open "Select * from conceptos where  num_con = " & Concepto & "", de.cn, adOpenStatic, adLockReadOnly
                rs2.Open "Select * from nominaespecial where emp_nom = " & empleado & " and con_nom = " & Concepto & "", de.cn, dOpenStatic, adLockReadOnly
                de.cn.BeginTrans
                If rs2.RecordCount > 0 Then
                    de.cn.Execute "delete from nominaespecial where emp_nom = " & empleado & " and con_nom = " & Concepto & ""
                End If
                If Cantidad > 0 Then
                    If rs!Num_Con < 50 Then
                        'de.cn.Execute "Insert into nomina values (" & empleado & ", " & Concepto & ", " & rs!fijo & ", " & Cantidad & ", 0 )"
                        de.cn.Execute "Insert into nominaEspecial values (" & empleado & ", " & Concepto & ", 0, " & Cantidad & ", 0 )"
                    Else
                        'de.cn.Execute "Insert into nomina values (" & empleado & ", " & Concepto & ", " & rs!fijo & ", 0, " & Cantidad & " )"
                        de.cn.Execute "Insert into nominaEspecial values (" & empleado & ", " & Concepto & ", 0, 0, " & Cantidad & " )"
                    End If
                End If
                rs2.Close
                rs.Close
                de.cn.CommitTrans
            End If

            
            
        Next j
    Next i
    End If
    
    MsgBox "Datos registrados con exito", vbInformation
End Sub

Private Sub cmdSalir_Click()
    Unload frmNomDinamica
End Sub

Private Sub Command1_Click()
    frmOrdenaCon.Show 1
    reordena
End Sub
Public Sub reordena()
    llenaDeptos
    Dim rsNom As ADODB.Recordset
    Set rsNom = New ADODB.Recordset
    sprNom.ColHeaderRows = 2
    rsNom.Open "Select * from CONCEPTOS where reservado = 0 and habilitado = 1 order by Orden", de.cn, adOpenStatic, adLockReadOnly
    sprNom.MaxCols = 0
    sprNom.MaxRows = 0
     sprNom.MaxCols = 2
    sprNom.ColHeaderRows = 2
    sprNom.Row = 1
    sprNom.Col = 1
    sprNom.Text = "CLAVE"
    sprNom.Col = 2
    sprNom.Text = "EMPLEADO"
    Do While Not rsNom.EOF
        sprNom.MaxCols = sprNom.MaxCols + 1
        sprNom.Col = sprNom.MaxCols
        sprNom.Row = 0
        sprNom.Text = rsNom!Num_Con
        sprNom.Row = 1
        sprNom.Text = rsNom!Des_Con
        If Len(rsNom!Des_Con) > 6 Then sprNom.ColWidth(sprNom.Col) = Len(rsNom!Des_Con)
        sprNom.Text = rsNom!Des_Con
        rsNom.MoveNext
    Loop
    rsNom.Close
    sprNom.Row = 0
    sprNom.RowHidden = True
End Sub

Private Sub Command2_Click()
    frmSeleccionaCon.Show 1
    Option2_Click
End Sub
Private Sub llenaSpread()
    Dim rsNom As ADODB.Recordset
    Set rsNom = New ADODB.Recordset
    sprNom.ColHeaderRows = 2
    rsNom.Open "Select * from CONCEPTOS where reservado = 0 and habilitado = 1  order by Orden", de.cn, adOpenStatic, adLockReadOnly
    sprNom.MaxCols = 0
    sprNom.MaxRows = 0
    sprNom.MaxCols = 2
    sprNom.ColHeaderRows = 2
    sprNom.Row = 1
    sprNom.Col = 1
    sprNom.Text = "CLAVE"
    sprNom.Col = 2
    sprNom.Text = "EMPLEADO"
    sprNom.ColWidth(2) = 30
    Do While Not rsNom.EOF
        sprNom.MaxCols = sprNom.MaxCols + 1
        sprNom.Col = sprNom.MaxCols
        sprNom.Row = 0
        sprNom.Text = rsNom!Num_Con
        sprNom.Row = 1
        If Len(rsNom!Des_Con) > 6 Then sprNom.ColWidth(sprNom.Col) = Len(rsNom!Des_Con)
        sprNom.Text = rsNom!Des_Con
        rsNom.MoveNext
    Loop
    rsNom.Close
    sprNom.Row = 0
    sprNom.RowHidden = True
End Sub
Private Sub Form_Load()
    llenaSpread
    llenaDeptos
    sprNom.ColsFrozen = 2
End Sub

Private Sub Option1_Click()
    frOrdinario.Visible = True
    frEspecial.Visible = False
    llenaSpread
End Sub

Private Sub Option2_Click()
    frOrdinario.Visible = False
    frEspecial.Visible = True
    Dim rsNom As ADODB.Recordset
    Set rsNom = New ADODB.Recordset
    sprNom.ColHeaderRows = 2
    rsNom.Open "Select c.* from tmpConcepto t inner join conceptos c on t.concepto = c.num_con order by Orden", de.cn, adOpenStatic, adLockReadOnly
    sprNom.MaxCols = 0
    sprNom.MaxRows = 0
    sprNom.MaxCols = 2
    sprNom.ColHeaderRows = 2
    sprNom.Row = 1
    sprNom.Col = 1
    sprNom.Text = "CLAVE"
    sprNom.Col = 2
    sprNom.Text = "EMPLEADO"
    sprNom.ColWidth(2) = 30
    Do While Not rsNom.EOF
        sprNom.MaxCols = sprNom.MaxCols + 1
        sprNom.Col = sprNom.MaxCols
        sprNom.Row = 0
        sprNom.Text = rsNom!Num_Con
        sprNom.Row = 1
        If Len(rsNom!Des_Con) > 6 Then sprNom.ColWidth(sprNom.Col) = Len(rsNom!Des_Con)
        sprNom.Text = rsNom!Des_Con
        rsNom.MoveNext
    Loop
    rsNom.Close
    sprNom.Row = 0
    sprNom.RowHidden = True
End Sub
