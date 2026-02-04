VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmRepValesDestajosPagados 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de vales de destajos pagados"
   ClientHeight    =   8820
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13770
   LinkTopic       =   "Form1"
   ScaleHeight     =   8820
   ScaleWidth      =   13770
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Lotes"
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
      Height          =   840
      Left            =   6825
      TabIndex        =   21
      Top             =   900
      Width           =   6315
      Begin VB.OptionButton optUnLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1800
         TabIndex        =   24
         Top             =   300
         Width           =   1065
      End
      Begin VB.OptionButton optTodosLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   23
         Top             =   300
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.TextBox txtLote 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2925
         TabIndex        =   22
         Top             =   300
         Visible         =   0   'False
         Width           =   2115
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   150
         TabIndex        =   25
         Top             =   600
         Visible         =   0   'False
         Width           =   4140
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Empleados"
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
      Height          =   1140
      Left            =   8775
      TabIndex        =   16
      Top             =   1800
      Width           =   4365
      Begin VB.TextBox txtEmpleado 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2925
         TabIndex        =   19
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosEmp 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   18
         Top             =   300
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.OptionButton optUnEmp 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1800
         TabIndex        =   17
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label lblEmpleado 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   150
         TabIndex        =   20
         Top             =   600
         Visible         =   0   'False
         Width           =   4140
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5490
      Left            =   300
      TabIndex        =   15
      Top             =   3000
      Width           =   12840
      _Version        =   524288
      _ExtentX        =   22648
      _ExtentY        =   9684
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
      MaxCols         =   1
      MaxRows         =   1
      SpreadDesigner  =   "frmRepValesDestajosPagados.frx":0000
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Presentación"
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
      Height          =   840
      Left            =   4050
      TabIndex        =   12
      Top             =   900
      Width           =   2565
      Begin VB.OptionButton optImpresa 
         BackColor       =   &H00BF6624&
         Caption         =   "Impresa"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1425
         TabIndex        =   13
         Top             =   300
         Width           =   1065
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma"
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
      Height          =   840
      Left            =   300
      TabIndex        =   9
      Top             =   900
      Width           =   3615
      Begin VB.OptionButton optDetallada 
         BackColor       =   &H00BF6624&
         Caption         =   "Detallada x Lote y Fracción"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   1875
         TabIndex        =   11
         Top             =   300
         Width           =   1590
      End
      Begin VB.OptionButton optConcentrada 
         BackColor       =   &H00BF6624&
         Caption         =   "Concentrada x Empleado"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   225
         TabIndex        =   10
         Top             =   300
         Value           =   -1  'True
         Width           =   1440
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Datos"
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
      Height          =   1140
      Left            =   300
      TabIndex        =   2
      Top             =   1800
      Width           =   8265
      Begin VB.OptionButton optAmbos 
         BackColor       =   &H00BF6624&
         Caption         =   "Ambos (Actua y Cerrada)"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   5925
         TabIndex        =   26
         Top             =   300
         Value           =   -1  'True
         Width           =   2190
      End
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3600
         MaxLength       =   4
         TabIndex        =   6
         Top             =   675
         Width           =   840
      End
      Begin VB.TextBox txtSemana 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5400
         TabIndex        =   5
         Top             =   675
         Visible         =   0   'False
         Width           =   840
      End
      Begin VB.OptionButton optPrevio 
         BackColor       =   &H00BF6624&
         Caption         =   "Reporte previo (Semana Actual)"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   4
         Top             =   300
         Width           =   2715
      End
      Begin VB.OptionButton optSemaCerrada 
         BackColor       =   &H00BF6624&
         Caption         =   "Semana cerrada"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3675
         TabIndex        =   3
         Top             =   300
         Width           =   2415
      End
      Begin VB.Label lblAño 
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
         Height          =   240
         Left            =   3150
         TabIndex        =   8
         Top             =   750
         Width           =   390
      End
      Begin VB.Label lblSemana 
         BackStyle       =   0  'Transparent
         Caption         =   "Semana:"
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
         Height          =   240
         Left            =   4575
         TabIndex        =   7
         Top             =   750
         Visible         =   0   'False
         Width           =   765
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepValesDestajosPagados.frx":0431
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmRepValesDestajosPagados.frx":0CFB
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmRepValesDestajosPagados"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varCadena As String
    Dim varFiltro As String
    

    
    If optPrevio Then
        varFiltro = "Where v.año = 0 And v.semana = 0 "
    Else
        If optSemaCerrada Then
            If Trim(txtAño) = "" Then MsgBox "Indique el año.", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
            If Trim(txtSemana) = "" Then MsgBox "Indique la semana.", vbCritical, "Mensaje": txtSemana.SetFocus: Exit Sub
            
            If Val(txtAño) < 2020 Or Val(txtAño) > 2500 Then MsgBox "Indique un año válido", vbCritical, "Mensaje": txtSemana = "": Exit Sub
            If Val(txtSemana) < 1 Or Val(txtSemana) > 100 Then MsgBox "Indique una semana válida", vbCritical, "Mensaje": txtSemana = "": Exit Sub
            
            varFiltro = "Where v.año = " & Val(txtAño) & " And v.semana = " & Val(txtSemana)
        Else
            varFiltro = "Where (v.año = " & Val(txtAño) & " or v.año = 0)  "
        End If
    End If
    
    If optUnEmp Then
        If Trim(txtEmpleado) = "" Then MsgBox "Indique el empleado.", vbCritical, "Mensaje": txtEmpleado.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and v.empleado = " & Val(txtEmpleado)
    End If
    
    If optUnLote Then
        If Trim(txtLote) = "" Then MsgBox "Indique el Lote.", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and v.lote = " & Val(txtLote)
    End If
    
    If optConcentrada Then
        varCadena = "select d.cvedepartamento, d.departamento, e.cveempleado, e.empleado, sum(l.totprsprogramados) as pares, sum(Importe) as Importe,v.año,v.semana  " & _
            "from ValesDestajosPagados v " & _
            " inner join lotes l on v.lote = l.lote " & _
            "inner join empleados e on v.empleado = e.cveempleado " & _
            "inner join deptosnom d on e.departamento = d.cvedepartamento " & _
            varFiltro & _
            " group by d.cvedepartamento, d.departamento, e.cveempleado, e.empleado,v.año,v.semana " & _
            "order by d.departamento, e.empleado,v.semana "
    Else
        varCadena = "select d.cvedepartamento, d.departamento, e.cveempleado, e.empleado, v.lote, V.pares, f.cvefraccion, f.fraccion, V.Importe,v.año,v.semana   " & _
            "from ValesDestajosPagados v " & _
            "inner join empleados e on v.empleado = e.cveempleado " & _
            "inner join deptosnom d on v.departamento = d.cvedepartamento " & _
            "inner join fracciones f on v.fraccion = f.cvefraccion " & _
            varFiltro & _
            " group by d.cvedepartamento, d.departamento, e.cveempleado, e.empleado, v.lote, V.PARES, f.cvefraccion, f.fraccion,V.IMPORTE,v.año,v.semana " & _
            "order by d.departamento, e.empleado, v.lote, f.fraccion,v.semana "
    End If
    
    If optImpresa Then
        With arRepValesDestajosPagados
            .AdoDatos.ConnectionString = de.cn.ConnectionString
            .AdoDatos.Source = varCadena
            
            .PageSettings.LeftMargin = 800
            .PageSettings.RightMargin = 50
            .PageSettings.TopMargin = 800
            .PageSettings.BottomMargin = 200
            
            If optConcentrada Then
                .lblLote.Visible = False
                .lblFraccion.Visible = False
                .txtLote.Visible = False
                .txtFraccion.Visible = False
                
                .txtcveEmpleado.Visible = False
                .txtEmpleado.Visible = False
                .lblTotEmpleado.Visible = False
                '.linEmpleado.Visible = False
                .txtTotEmpleado.Visible = False
                
                .txtcveEmpleadoDet.Visible = True
                .txtEmpleadoDet.Visible = True
                
                .GroupHeader2.Height = 0
                .GroupFooter2.Height = 0
            Else
                .txtcveEmpleado.Visible = True
                .txtEmpleado.Visible = True
                .lblTotEmpleado.Visible = True
                .linEmpleado.Visible = True
                .txtTotEmpleado.Visible = True
                
                .txtcveEmpleadoDet.Visible = False
                .txtEmpleadoDet.Visible = False
                
                .GroupHeader2.Height = 350
                .GroupFooter2.Height = 350
            End If
            
            If optPrevio Then
                .lblTitulo = "Rep. Previo de destajos por pagar"
                .lblParam1 = "Semana sin cierre"
            Else
                If optSemaCerrada Then
                    .lblTitulo = "Destajos pagados"
                    .lblParam1 = "Año  :  " & Val(txtAño) & "    Semana  :   " & Val(txtSemana)
                Else
                    .lblTitulo = "Destajos pagados y por pagar"
                    .lblParam1 = "Año  :  " & Val(txtAño)    'Semana  :   " & Val(txtSemana)
                End If
                
            End If
            
            If optUnEmp Then .lblParam2 = "Empleado :  " & lblEmpleado Else .lblParam2 = "Empleados  :  TODOS"
            
            .lblFecImp = FechaYHoraNormalServidor
            .Show
        End With
    Else
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            
            With sprDet
                If optConcentrada Then
                    .MaxCols = 7
                    .MaxRows = 1
                    
                    .Row = 0
                    .Col = 1: .Text = "cve. Dpto.": .ColWidth(1) = 3
                    .Col = 2: .Text = "Departamento": .ColWidth(2) = 12
                    .Col = 3: .Text = "cve Emp.": .ColWidth(3) = 3
                    .Col = 4: .Text = "Empleado": .ColWidth(4) = 22
                    .Col = 5: .Text = "Importe": .ColWidth(5) = 7
                    .Col = 6: .Text = "Año": .ColWidth(3) = 5
                     .Col = 7: .Text = "Semana": .ColWidth(3) = 5
                    .MaxRows = 0
                    
                    Do While Not rs.EOF
                        .MaxRows = .MaxRows + 1
                        .Row = .MaxRows
                        
                        .Col = 1: .Text = rs!cvedepartamento: .CellType = CellTypeStaticText
                        .Col = 2: .Text = rs!Departamento: .CellType = CellTypeStaticText
                        .Col = 3: .Text = rs!cveempleado: .CellType = CellTypeStaticText
                        .Col = 4: .Text = rs!empleado: .CellType = CellTypeStaticText
                        .Col = 5: .Text = Format(rs!Importe, "#,##0.00"): .CellType = CellTypeStaticText: .TypeHAlign = TypeHAlignRight
                        .Col = 6: .Text = rs!año: .CellType = CellTypeStaticText
                        .Col = 7: .Text = rs!semana: .CellType = CellTypeStaticText
                        rs.MoveNext
                    Loop
                Else
                    .MaxCols = 9
                    .MaxRows = 1

                    .Row = 0
                    .Col = 1: .Text = "cve. Dpto.": .ColWidth(1) = 3
                    .Col = 2: .Text = "Departamento": .ColWidth(2) = 12
                    .Col = 3: .Text = "cve Emp.": .ColWidth(3) = 3
                    .Col = 4: .Text = "Empleado": .ColWidth(4) = 22
                    .Col = 5: .Text = "Lote": .ColWidth(5) = 10
                    .Col = 6: .Text = "Fracción": .ColWidth(6) = 10
                    .Col = 7: .Text = "Importe": .ColWidth(7) = 7
                    .Col = 8: .Text = "Año": .ColWidth(3) = 5
                     .Col = 9: .Text = "Semana": .ColWidth(3) = 5

                    
                    .MaxRows = 0
                    Do While Not rs.EOF
                        .MaxRows = .MaxRows + 1
                        .Row = .MaxRows
                        
                        .Col = 1: .Text = rs!cvedepartamento: .CellType = CellTypeStaticText:
                        .Col = 2: .Text = rs!Departamento: .CellType = CellTypeStaticText
                        .Col = 3: .Text = rs!cveempleado: .CellType = CellTypeStaticText
                        .Col = 4: .Text = rs!empleado: .CellType = CellTypeStaticText
                        .Col = 5: .Text = rs!LOTE: .CellType = CellTypeStaticText
                        .Col = 6: .Text = rs!fraccion: .CellType = CellTypeStaticText
                        .Col = 7: .Text = Format(rs!Importe, "#,##0.00"): .CellType = CellTypeStaticText: .TypeHAlign = TypeHAlignRight
                        .Col = 8: .Text = rs!año: .CellType = CellTypeStaticText
                        .Col = 9: .Text = rs!semana: .CellType = CellTypeStaticText

                        
                        rs.MoveNext
                    Loop
                End If
            End With
        Else
            MsgBox "No existen datos para mostrar.", vbExclamation, "Mensaje"
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
 txtAño = Year(Date)
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Height = Me.Height - 4000
    sprDet.Width = Me.Width - 900
End Sub

Private Sub optAmbos_Click()
    lblaño.Visible = True
    lblSemana.Visible = False
    txtAño.Visible = True
    txtAño = Year(Date)
    txtSemana.Visible = False
End Sub

Private Sub optPrevio_Click()
    lblaño.Visible = False
    lblSemana.Visible = False
    txtAño.Visible = False
    txtSemana.Visible = False
End Sub

Private Sub optSemaCerrada_Click()
    lblaño.Visible = True
    lblSemana.Visible = True
    txtAño.Visible = True
    txtSemana.Visible = True
    
    txtAño = ""
    txtSemana = ""
    txtAño.SetFocus
End Sub

Private Sub optTodosEmp_Click()
    txtEmpleado.Visible = False
    lblEmpleado.Visible = False
End Sub

Private Sub optTodosLote_Click()
txtLote = ""
txtLote.Visible = False

End Sub

Private Sub optUnEmp_Click()
    txtEmpleado.Visible = True
    lblEmpleado.Visible = True
    
    txtEmpleado = ""
    txtEmpleado.SetFocus
End Sub

Private Sub optUnLote_Click()
txtLote.Visible = True
txtLote = ""
txtLote.SetFocus
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtSemana.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtEmpleado_Change()
    lblEmpleado = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtEmpleado_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEmpleado) = "" Then
            varAyudaCatalogo = "Empleados"
            frmAyudaCatalogos.Show 1
            txtEmpleado = varcveAyuda
        End If
        
        txtempleado_Validate True
        If Trim(txtEmpleado) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtempleado_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEmpleado) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveempleado, empleado, d.departamento " & _
        "from empleados e " & _
        "inner join deptosNom d on e.departamento = d.cvedepartamento " & _
        "where cveempleado = " & Val(txtEmpleado), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtEmpleado = rs!cveempleado
        lblEmpleado = rs!empleado
    Else
        MsgBox "No existe empleado con la clave indicada", vbCritical, "Mensaje"
        txtEmpleado = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtlote_KeyPress(KeyAscii As Integer)
ValidaSoloEntero KeyAscii
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnImprimir.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

