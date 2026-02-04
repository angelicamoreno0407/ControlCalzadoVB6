VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepKardexMPGral 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de kardex general de MP"
   ClientHeight    =   8850
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16425
   LinkTopic       =   "Form2"
   ScaleHeight     =   8850
   ScaleWidth      =   16425
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Conceptos"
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
      Height          =   915
      Left            =   7500
      TabIndex        =   21
      Top             =   1200
      Width           =   6690
      Begin VB.OptionButton optSalidas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo salidas"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2550
         TabIndex        =   27
         Top             =   300
         Width           =   1365
      End
      Begin VB.OptionButton optEntradas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo entradas"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1125
         TabIndex        =   26
         Top             =   300
         Width           =   1365
      End
      Begin VB.TextBox txtConcepto 
         Alignment       =   2  'Center
         Height          =   360
         Left            =   5175
         TabIndex        =   24
         Top             =   225
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.OptionButton optTodosConceptos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   23
         Top             =   300
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.OptionButton optUnConcepto 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   3975
         TabIndex        =   22
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblConcepto 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1200
         TabIndex        =   25
         Top             =   600
         Width           =   3315
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5865
      Left            =   300
      TabIndex        =   20
      Top             =   2325
      Width           =   15615
      _Version        =   524288
      _ExtentX        =   27543
      _ExtentY        =   10345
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
      MaxCols         =   11
      MaxRows         =   1
      SpreadDesigner  =   "frmRepKardexMPGral.frx":0000
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Almacén"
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
      Height          =   915
      Left            =   300
      TabIndex        =   14
      Top             =   1200
      Width           =   3090
      Begin VB.OptionButton optTodosAlmacen 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   17
         Top             =   270
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.OptionButton optUnAlmacen 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1125
         TabIndex        =   16
         Top             =   270
         Width           =   990
      End
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2175
         TabIndex        =   15
         Top             =   225
         Visible         =   0   'False
         Width           =   765
      End
      Begin VB.Label lblAlmacen 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   18
         Top             =   525
         Width           =   2790
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Formato"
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
      Height          =   540
      Left            =   1950
      TabIndex        =   11
      Top             =   525
      Width           =   2340
      Begin VB.OptionButton optImpreso 
         BackColor       =   &H00BF6624&
         Caption         =   "Impreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   13
         Top             =   225
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   12
         Top             =   225
         Width           =   1065
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepKardexMPGral.frx":0681
      Style           =   1  'Graphical
      TabIndex        =   10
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
      Picture         =   "frmRepKardexMPGral.frx":0F4B
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Movimientos"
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
      Height          =   915
      Left            =   4425
      TabIndex        =   4
      Top             =   150
      Width           =   4140
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   5
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2475
         TabIndex        =   6
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   43539
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   8
         Top             =   375
         Width           =   315
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   7
         Top             =   375
         Width           =   240
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Materiales"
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
      Height          =   915
      Left            =   3525
      TabIndex        =   0
      Top             =   1200
      Width           =   3840
      Begin VB.OptionButton optUnMat 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1350
         TabIndex        =   3
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosMat 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         Height          =   360
         Left            =   2550
         TabIndex        =   1
         Top             =   225
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.Label lblMaterial 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   19
         Top             =   600
         Width           =   3315
      End
   End
End
Attribute VB_Name = "frmRepKardexMPGral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varFiltro As String
    Dim varCadena As String
    
    sprDet.MaxRows = 0
    
    If optUnAlmacen Then If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    If optUnMat Then If Trim(txtMaterial) = "" Then MsgBox "Indique el material", vbCritical, "Mensaje": txtMaterial.SetFocus: Exit Sub
    If optUnConcepto Then If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    
    varFiltro = " where (FechaMov between '" & FechaFormatoSQL(dtpDel.Value) & "' and '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    If optUnAlmacen Then varFiltro = varFiltro & " and cvealmacen = " & Val(txtAlmacen)
    If optUnMat Then varFiltro = varFiltro & " and cvematerial = " & Val(txtMaterial)
    If optUnConcepto Then varFiltro = varFiltro & " and d.concepto = " & Val(txtConcepto)
    If optEntradas Then varFiltro = varFiltro & " and c.efecto = 'E'"
    If optSalidas Then varFiltro = varFiltro & " and c.efecto = 'S'"
    varFiltro = varFiltro & " and entrada<>0"
    varCadena = "select d.foliokardexmp, d.tipo, c.cveconcepto, c.concepto, a.cvealmacen, a.almacen, p.cveproveedor, p.proveedor, d.referencia, d.fechamov, m.cvematerial, m.material, entrada, salida " & _
        "from ( " & _
            "select e.foliokardexmp, e.tipo, e.concepto, e.almacen, e.proveedor, e.Referencia, e.fechamov, d.material, sum(d.cantidad) as entrada, 0 as Salida " & _
            "from enckardexmp e " & _
            "inner join conceptosmovmp c on e.Concepto = c.cveConcepto " & _
            "inner join detkardexmp d on e.foliokardexmp = d.foliokardexmp " & _
            "where c.Efecto = 'E' " & _
            "group by e.foliokardexmp, e.tipo, e.concepto, e.almacen, e.proveedor, e.Referencia, e.fechamov, d.material " & _
            "Union " & _
            "select e.foliokardexmp, e.tipo, e.concepto, e.almacen, e.proveedor, e.Referencia, e.fechamov, d.material, 0 as entrada, sum(d.cantidad) as Salida " & _
            "from enckardexmp e " & _
            "inner join conceptosmovmp c on e.Concepto = c.cveConcepto " & _
            "inner join detkardexmp d on e.foliokardexmp = d.foliokardexmp " & _
            "where c.Efecto = 'S' " & _
            "group by e.foliokardexmp, e.tipo, e.concepto, e.almacen, e.proveedor, e.Referencia, e.fechamov, d.material " & _
            ") d " & _
        "inner join conceptosmovmp c on d.concepto = c.cveconcepto " & _
        "inner join Almacenes a on d.Almacen = a.cveAlmacen " & _
        "inner join Proveedores p on d.proveedor = p.cveproveedor " & _
        "inner join materiales m on d.material = m.cvematerial " & _
        varFiltro & _
        " order by d.foliokardexmp "
    
    If optConsulta Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            With sprDet
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!foliokardexmp
                    .Col = 2: .Text = rs!tipo
                    .Col = 3: .Text = rs!almacen
                    .Col = 4: .Text = rs!Concepto
                    .Col = 5: .Text = rs!Proveedor
                    .Col = 6: .Text = rs!referencia
                    .Col = 7: .Text = rs!Fechamov
                    .Col = 8: .Text = rs!cvematerial
                    .Col = 9: .Text = rs!Material
                    If rs!Entrada > 0 Then .Col = 10: .Text = Format(rs!Entrada, "#,##0.00")
                    If rs!Salida > 0 Then .Col = 11: .Text = Format(rs!Salida, "#,##0.00")
                    
                    rs.MoveNext
                Loop
            End With
        Else
            MsgBox "No existe información para mostrar", vbCritical, "Mensaje"
        End If
    Else
        With arRepKardexMPGeneral
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = varCadena
            
            .PageSettings.LeftMargin = 200
            .PageSettings.RightMargin = 50
            .PageSettings.TopMargin = 800
            .PageSettings.BottomMargin = 300
            
            .lblFecImp = FechaYHoraNormalServidor
            
            .lblParam1 = "Movimientos del   " & dtpDel.Value & "   al  " & dtpAl.Value
            If optUnAlmacen Then .lblParam2 = "Almacén   :   " & lblAlmacen Else .lblParam2 = "Almacén  :   TODOS"
            If optUnMat Then .lblParam3 = "Material   :   " & lblMaterial Else .lblParam3 = "Material  :   TODOS"
            
            If optTodosConceptos Then .lblParam4 = "Conceptos  :   TODOS"
            If optEntradas Then .lblParam4 = "Concpeto   :   SOLO ENTRADAS"
            If optSalidas Then .lblParam4 = "Concepto  :   SOLO SALIDAS"
            If optUnConcepto Then .lblParam4 = "Concepto  :  " & lblConcepto
            
            .Show
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    dtpDel.Value = Date - 30
    dtpAl.Value = Date
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Height = Me.Height - 3600
    sprDet.Width = Me.Width - 1100
End Sub

Private Sub optEntradas_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optSalidas_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosAlmacen_Click()
    txtAlmacen.Visible = False
    lblAlmacen.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosConceptos_Click()
    txtConcepto.Visible = False
    lblConcepto.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosMat_Click()
    txtMaterial.Visible = False
    lblMaterial.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optUnAlmacen_Click()
    txtAlmacen.Visible = True
    lblAlmacen.Visible = True
    txtAlmacen = ""
    sprDet.MaxRows = 0
    txtAlmacen.SetFocus
End Sub

Private Sub optUnConcepto_Click()
    txtConcepto.Visible = True
    lblConcepto.Visible = True
    txtConcepto = ""
    sprDet.MaxRows = 0
    txtConcepto.SetFocus
End Sub

Private Sub optUnMat_Click()
    txtMaterial.Visible = True
    lblMaterial.Visible = True
    txtMaterial = ""
    sprDet.MaxRows = 0
    txtMaterial.SetFocus
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            frmAyudaCatalogos.Show 1
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where tipo = 'MP' and cvealmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
    Else
        MsgBox "No existe almacén con la clave indicada o no pertenece a los almacenes de MP", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Change()
    lblConcepto = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtConcepto) = "" Then
            varAyudaCatalogo = "ConceptosMP"
            frmAyudaCatalogos.Show 1
            txtConcepto = varcveAyuda
        End If
        
        txtConcepto_Validate True
        If Trim(txtConcepto) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtConcepto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from conceptosmovmp where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
    Else
        MsgBox "No existe concepto con la clave indicada", vbCritical, "Mensaje"
        txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Change()
    lblMaterial = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            varAyudaCatalogo = "Materiales"
            frmAyudaCatalogos.Show 1
            txtMaterial = varcveAyuda
        End If
        
        txtMaterial_Validate True
        If Trim(txtMaterial) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    If Trim(txtMaterial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from materiales where cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMaterial = rs!cvematerial
        lblMaterial = rs!Material
    Else
        MsgBox "No existe material con la clave indicada", vbCritical, "Mensaje"
        txtMaterial = ""
    End If
End Sub
