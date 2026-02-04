VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmReportedeMateriales 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de materiales"
   ClientHeight    =   7950
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14010
   LinkTopic       =   "Form1"
   ScaleHeight     =   7950
   ScaleWidth      =   14010
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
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
      Height          =   690
      Left            =   8325
      TabIndex        =   24
      Top             =   900
      Width           =   2490
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1350
         TabIndex        =   26
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optImpresa 
         BackColor       =   &H00BF6624&
         Caption         =   "Impresa"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   120
         TabIndex        =   25
         Top             =   300
         Value           =   -1  'True
         Width           =   870
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4290
      Left            =   225
      TabIndex        =   23
      Top             =   3150
      Width           =   13365
      _Version        =   524288
      _ExtentX        =   23574
      _ExtentY        =   7567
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
      MaxCols         =   16
      MaxRows         =   1
      SpreadDesigner  =   "frmReportedeMateriales.frx":0000
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Clave de materiales"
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
      Left            =   225
      TabIndex        =   16
      Top             =   1950
      Width           =   3915
      Begin VB.TextBox txtClaveF 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2625
         TabIndex        =   20
         Top             =   525
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox txtClaveI 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2625
         TabIndex        =   19
         Top             =   225
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton optRangoClaves 
         BackColor       =   &H00BF6624&
         Caption         =   "Rango"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1080
         TabIndex        =   18
         Top             =   375
         Width           =   915
      End
      Begin VB.OptionButton optTodasClaves 
         BackColor       =   &H00BF6624&
         Caption         =   "Todas"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   120
         TabIndex        =   17
         Top             =   375
         Value           =   -1  'True
         Width           =   870
      End
      Begin VB.Label lblClaveF 
         BackStyle       =   0  'Transparent
         Caption         =   "a la"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   22
         Top             =   525
         Visible         =   0   'False
         Width           =   390
      End
      Begin VB.Label lblClaveI 
         BackStyle       =   0  'Transparent
         Caption         =   "de la"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   21
         Top             =   300
         Visible         =   0   'False
         Width           =   390
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Clase"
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
      Left            =   4275
      TabIndex        =   10
      Top             =   900
      Width           =   3915
      Begin VB.TextBox txtClase 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2400
         TabIndex        =   13
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optUnaClase 
         BackColor       =   &H00BF6624&
         Caption         =   "Una"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1620
         TabIndex        =   12
         Top             =   360
         Width           =   630
      End
      Begin VB.OptionButton optTodasClases 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   11
         Top             =   360
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.Label lblClase 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   3495
      End
   End
   Begin VB.Frame frmProveedor 
      BackColor       =   &H00BF6624&
      Caption         =   "Proveedor"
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
      Left            =   240
      TabIndex        =   5
      Top             =   900
      Width           =   3915
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2475
         TabIndex        =   8
         Top             =   300
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.OptionButton optUnProveedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1620
         TabIndex        =   7
         Top             =   360
         Width           =   750
      End
      Begin VB.OptionButton optTodosProveedores 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.Label lblProveedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   9
         Top             =   600
         Width           =   3690
      End
   End
   Begin VB.Frame framEstatus 
      BackColor       =   &H00BF6624&
      Caption         =   "Estatus"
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
      Left            =   4275
      TabIndex        =   2
      Top             =   1950
      Width           =   3915
      Begin VB.OptionButton optTodos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   120
         TabIndex        =   15
         Top             =   300
         Value           =   -1  'True
         Width           =   870
      End
      Begin VB.OptionButton optActivos 
         BackColor       =   &H00BF6624&
         Caption         =   "Activos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1080
         TabIndex        =   4
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optDescontinuados 
         BackColor       =   &H00BF6624&
         Caption         =   "Descontinuados"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2280
         TabIndex        =   3
         Top             =   300
         Width           =   1470
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmReportedeMateriales.frx":07CB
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
      Left            =   720
      Picture         =   "frmReportedeMateriales.frx":1095
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmReportedeMateriales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varFiltro As String
    
    If optUnProveedor Then If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    If optUnaClase Then If Trim(txtClase) = "" Then MsgBox "Indiquela clase", vbCritical, "Mensaje": txtClase.SetFocus: Exit Sub
    
    varFiltro = "Where m.cvematerial > 0"
    
    If optUnProveedor Then varFiltro = varFiltro & " and p.cveProveedor = " & Trim(txtProveedor)
    If optUnaClase Then varFiltro = varFiltro & " and m.ClaseMat = " & Trim(txtClase)
    If optActivos Then varFiltro = varFiltro & " and  m.descontinuado = '0'"
    If optDescontinuados Then varFiltro = varFiltro & " and  m.descontinuado = '1'"
    
    If optRangoClaves Then
        If Trim(txtClaveI) = "" Then MsgBox "Indique la clave inicial", vbCritical, "Mensaje": txtClaveI.SetFocus: Exit Sub
        If Trim(txtClaveF) = "" Then MsgBox "Indique la clave final", vbCritical, "Mensaje": txtClaveF.SetFocus: Exit Sub
        
        If Val(txtClaveI) > Val(txtClaveF) Then MsgBox "La clave inicial deber ser menor o igual a la clave final", vbCritical, "Mensaje": Exit Sub: txtClaveI.SetFocus
        
        varFiltro = varFiltro & " and (m.cvematerial between " & Val(txtClaveI) & " and " & Val(txtClaveF) & ")"
    End If
    
    If optImpresa Then
        With arMateriales
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select c.cveClase, c.clase, tm.TipoMat, m.cvematerial, m.material, p.Proveedor, uCpa.Unidad as UnidadCpa, ucos.unidad as unidadCos, m.descontinuado, m.CostoA, m.CostoB " & _
            "from materiales m " & _
            "inner join proveedores p on m.proveedor = p.cveproveedor " & _
            "inner join UnidadesMP uCpa on m.unidadcpa = ucpa.cveunidad " & _
            "inner join UnidadesMP uCos on m.unidadcosteo = ucos.cveunidad  " & _
            "inner join TipoMateriales tm on m.TipoMat = tm.cveTipoMat " & _
            "inner join clasesmp c  on m.clasemat = c.cveclase " & _
            varFiltro & _
            "order by p.cveProveedor, m.material"
            
            .PageSettings.PaperSize = 1
            .PageSettings.LeftMargin = 400
            .PageSettings.RightMargin = 50
            .PageSettings.TopMargin = 800
            .PageSettings.BottomMargin = 200
            
            
            .lblFecImp = FechaYHoraNormalServidor
            If optUnProveedor.Value = True Then .lblParam1 = "Proveedor: " & lblProveedor Else .lblParam1 = " Todos los proveedores "
            If optUnaClase = True Then .lblParam2 = "Clase: " & lblClase & "" Else .lblParam2 = " Todas las clases "
            
            If optTodos = True Then .lblParam3 = "Estatus: Todos"
            If optActivos = True Then .lblParam3 = "Estatus: Activos"
            If optDescontinuados = True Then .lblParam3 = "Estatus: Descontinuados"
            If optTodasClaves Then .lblParam4 = "Claves de material  :   TODAS" Else .lblParam4 = "Claves de material :  de la  " & Trim(txtClaveI) & "  a la  " & Val(txtClaveF)
            
            .Show
        End With
    Else
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        sprDet.MaxRows = 0
        
        rs.Open "select p.cveproveedor, p.Proveedor, m.cvematerial, m.material, c.cveClase, c.clase, tm.cvetipomat, tm.TipoMat, uCpa.Unidad as UnidadCpa, ucos.unidad as unidadCos, m.EquivalenciaUCpa, m.EquivalenciaUCosteo, m.descontinuado, m.CostoA, m.CostoB, m.suela, m.RutaFoto as foto " & _
            "from materiales m " & _
            "inner join proveedores p on m.proveedor = p.cveproveedor " & _
            "inner join UnidadesMP uCpa on m.unidadcpa = ucpa.cveunidad " & _
            "inner join UnidadesMP uCos on m.unidadcosteo = ucos.cveunidad " & _
            "inner join TipoMateriales tm on m.TipoMat = tm.cveTipoMat " & _
            "inner join clasesmp c  on m.clasemat = c.cveclase " & _
            varFiltro & _
            "order by p.cveProveedor, m.material ", de.cn, adOpenKeyset, adLockReadOnly
            
        If rs.RecordCount > 0 Then
            With sprDet
                rs.MoveFirst
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    .Col = 1: .Text = rs!cveProveedor
                    .Col = 2: .Text = rs!Proveedor
                    .Col = 3: .Text = rs!cvematerial
                    .Col = 4: .Text = rs!Material
                    .Col = 5: .Text = rs!cveclase
                    .Col = 6: .Text = rs!clase
                    .Col = 7: .Text = rs!cvetipomat
                    .Col = 8: .Text = rs!tipomat
                    .Col = 9: .Text = rs!unidadcpa
                    .Col = 10: .Text = rs!unidadcos
                    .Col = 11: .Text = Format(rs!EquivalenciaUCpa, "#,##0.00")
                    .Col = 12: .Text = Format(rs!equivalenciaucosteo, "#,##0.00")
                    .Col = 13: If rs!descontinuado = 1 Then .Text = "SI" Else .Text = "NO"
                    .Col = 14: .Text = Format(rs!costoA, "#,##0.00")
                    .Col = 15: .Text = Format(rs!costoB, "#,##0.00")
                    .Col = 16: If rs!suela = 1 Then .Text = "SI" Else .Text = "NO"
                    
                    rs.MoveNext
                Loop
            End With
        Else
            MsgBox "No existen datos para mostrar con los parámetros indicados", vbCritical, "Mensaje"
        End If
        
    End If
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Height = Me.Height - 4000
    sprDet.Width = Me.Width - 700
End Sub

Private Sub optRangoClaves_Click()
    txtClaveI.Visible = True
    txtClaveF.Visible = True
    
    lblClaveI.Visible = True
    lblClaveF.Visible = True
    txtClaveI.SetFocus
End Sub

Private Sub optTodasClases_Click()
    txtClase.Text = ""
    lblClase = ""
    txtClase.Visible = False
End Sub

Private Sub optTodasClaves_Click()
    txtClaveI.Visible = False
    txtClaveF.Visible = False
    
    lblClaveI.Visible = False
    lblClaveF.Visible = False
End Sub

Private Sub optTodosProveedores_Click()
    txtProveedor.Text = ""
    lblProveedor = ""
    txtProveedor.Visible = False
End Sub

Private Sub optUnaClase_Click()
    txtClase.Visible = True
    txtClase.SetFocus
End Sub

Private Sub optUnProveedor_Click()
    txtProveedor.Visible = True
    txtProveedor.SetFocus
End Sub

Private Sub txtClase_Change()
    lblClase = ""
End Sub

Private Sub txtClase_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClase) = "" Then
            varAyudaCatalogo = "ClasesMP"
            frmAyudaCatalogos.Show 1
            txtClase = varcveAyuda
        End If
        
        txtClase_Validate True
        optTodos.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtClase_LostFocus()
    txtProveedor_Validate True
End Sub

Private Sub txtClase_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtClase) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clasesMP where cveclase = " & Val(txtClase), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtClase = rs!cveclase
        lblClase = rs!clase
    Else
        MsgBox "No existe clase con la clave indicada", vbCritical, "Mensaje"
        txtClase = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtClaveF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnImprimir.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtClaveI_Change()
    txtClaveF = ""
End Sub

Private Sub txtClaveI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtClaveF.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtProveedor_Change()
    lblProveedor = ""
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtProveedor = varcveAyuda
        End If
        
        txtProveedor_Validate True
        optTodasClases.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_LostFocus()
    On Error GoTo error
    
    txtProveedor_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtProveedor_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtProveedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "Select * from proveedores where cveproveedor = " & Val(txtProveedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
    Else
        MsgBox "No existe proveedor con la clave indicada", vbCritical, "Mensaje"
        txtProveedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

