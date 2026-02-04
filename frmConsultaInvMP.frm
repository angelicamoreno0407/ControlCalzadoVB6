VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmConsultaInvMP 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de inventario de MP"
   ClientHeight    =   9255
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16155
   LinkTopic       =   "Form1"
   ScaleHeight     =   9255
   ScaleWidth      =   16155
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame7 
      BackColor       =   &H00BF6624&
      Caption         =   "Existencia"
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
      Height          =   765
      Left            =   11400
      TabIndex        =   28
      Top             =   1275
      Width           =   4365
      Begin VB.OptionButton optmayor0 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo con existencia"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   2400
         TabIndex        =   30
         Top             =   300
         Width           =   1740
      End
      Begin VB.OptionButton optCero 
         BackColor       =   &H00BF6624&
         Caption         =   "Incluir existencia en 0"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   225
         TabIndex        =   29
         Top             =   300
         Value           =   -1  'True
         Width           =   2040
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo de Materiales"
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
      Left            =   8250
      TabIndex        =   23
      Top             =   2175
      Width           =   3840
      Begin VB.OptionButton optUnTipo 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1350
         TabIndex        =   26
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosTipos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   25
         Top             =   300
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.TextBox txtTipoMat 
         Alignment       =   2  'Center
         Height          =   360
         Left            =   2550
         TabIndex        =   24
         Top             =   225
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.Label lblTipoMat 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   27
         Top             =   600
         Width           =   3315
      End
   End
   Begin VB.Frame Frame5 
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
      Left            =   4275
      TabIndex        =   18
      Top             =   2175
      Width           =   3840
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         Height          =   360
         Left            =   2550
         TabIndex        =   21
         Top             =   225
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.OptionButton optTodosMat 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   150
         TabIndex        =   20
         Top             =   300
         Value           =   -1  'True
         Width           =   765
      End
      Begin VB.OptionButton optUnMat 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1350
         TabIndex        =   19
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblMaterial 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   22
         Top             =   600
         Width           =   3315
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Orden"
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
      Height          =   765
      Left            =   7950
      TabIndex        =   15
      Top             =   1275
      Width           =   3315
      Begin VB.OptionButton optOrdenPorMaterial 
         BackColor       =   &H00BF6624&
         Caption         =   "Por material"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   225
         TabIndex        =   17
         Top             =   300
         Value           =   -1  'True
         Width           =   1290
      End
      Begin VB.OptionButton optOrdenPorAlmacen 
         BackColor       =   &H00BF6624&
         Caption         =   "Por almacén"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   1650
         TabIndex        =   16
         Top             =   300
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaInvMP.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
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
      Picture         =   "frmConsultaInvMP.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame3 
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
      Height          =   765
      Left            =   3375
      TabIndex        =   9
      Top             =   1275
      Width           =   4440
      Begin VB.OptionButton optTodosEstatus 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   225
         TabIndex        =   12
         Top             =   300
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.OptionButton optDescontinuados 
         BackColor       =   &H00BF6624&
         Caption         =   "Descontinuados"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   2475
         TabIndex        =   11
         Top             =   300
         Width           =   1665
      End
      Begin VB.OptionButton optActivos 
         BackColor       =   &H00BF6624&
         Caption         =   "Activos"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   1275
         TabIndex        =   10
         Top             =   300
         Width           =   915
      End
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
      Height          =   765
      Left            =   525
      TabIndex        =   6
      Top             =   1275
      Width           =   2715
      Begin VB.OptionButton optImpresa 
         BackColor       =   &H00BF6624&
         Caption         =   "Impresa"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   225
         TabIndex        =   8
         Top             =   300
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   1350
         TabIndex        =   7
         Top             =   300
         Width           =   1065
      End
   End
   Begin VB.Frame Frame1 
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
      Left            =   525
      TabIndex        =   1
      Top             =   2175
      Width           =   3615
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         TabIndex        =   4
         Top             =   225
         Visible         =   0   'False
         Width           =   765
      End
      Begin VB.OptionButton optUnAlmacen 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   1350
         TabIndex        =   3
         Top             =   300
         Width           =   1065
      End
      Begin VB.OptionButton optTodosAlmacenes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   225
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.Label lblAlmacen 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   5
         Top             =   525
         Width           =   3315
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5565
      Left            =   450
      TabIndex        =   0
      Top             =   3225
      Width           =   14715
      _Version        =   524288
      _ExtentX        =   25956
      _ExtentY        =   9816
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
      SpreadDesigner  =   "frmConsultaInvMP.frx":0DE5
   End
End
Attribute VB_Name = "frmConsultaInvMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim varCadena As String
    Dim varFiltro As String
    Dim varOrden As String
    If optCero Then
    varFiltro = "Where i.existencia >= 0"
    End If
    If optmayor0 Then
    varFiltro = "Where i.existencia > 0"
    End If
    If optUnAlmacen Then
        If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén.", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
        varFiltro = varFiltro & " and i.almacen = " & Val(txtAlmacen)
    End If
    
    If optActivos Then varFiltro = varFiltro & " and m.descontinuado = 0"
    If optDescontinuados Then varFiltro = varFiltro & " and m.descontinuado = 1"
    
    If optUnMat Then
        If Trim(txtMaterial) = "" Then MsgBox "Indique el material.", vbCritical, "Mensaje": txtMaterial.SetFocus: Exit Sub
        varFiltro = varFiltro & " and i.material = " & Val(txtMaterial)
    End If
    
    If optUnTipo Then
        If Trim(txtTipoMat) = "" Then MsgBox "Indique el tipo de material.", vbCritical, "Mensaje": txtTipoMat.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and m.tipomat = " & Val(txtTipoMat)
    End If
    
    If optOrdenPorAlmacen Then varOrden = " Order by a.almacen" Else varOrden = " order by m.material "
    
    varCadena = "select a.cveAlmacen, a.Almacen, m.cveMaterial, m.Material, u.Unidad as unidadCpa, i.existencia, m.Descontinuado, tm.TipoMat, m.CostoA, m.CostoB, i.Existencia * m.CostoA as ImporteA " & _
        "from InventarioMP i " & _
        "inner join Almacenes a on i.Almacen = a.cveAlmacen " & _
        "inner join Materiales m on i.Material = m.cveMaterial " & _
        "inner join UnidadesMP u on m.UnidadCpa = u.cveUnidad " & _
        "inner join TipoMateriales tm on m.TipoMat = tm.cveTipoMat " & _
        varFiltro & varOrden
    
    If optConsulta Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        
        sprDet.MaxRows = 0
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            
            With sprDet
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!cvealmacen
                    .Col = 2: .Text = rs!almacen
                    .Col = 3: .Text = rs!cvematerial
                    .Col = 4: .Text = rs!Material
                    .Col = 5: .Text = rs!unidadcpa
                    .Col = 6: .Text = Format(rs!Existencia, "#,##0.00")
                    .Col = 7: If rs!descontinuado = 1 Then .Text = "SI" Else .Text = "NO"
                    .Col = 8: .Text = rs!tipomat
                    .Col = 9: .Text = Format(rs!costoA, "#,##0.0000")
                    .Col = 10: .Text = Format(rs!costoB, "#,##0.0000")
                    .Col = 11: .Text = Format(rs!importea, "#,##0.00")
                    
                    rs.MoveNext
                Loop
            End With
        Else
            MsgBox "No existen datos para mostrar", vbExclamation, "Mensaje"
        End If
    Else
        'MsgBox "Por el momento no existe reporte impreso.", vbCritical, "Mensaje"
        frmImprimirExistenciasMP.Show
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
    sprDet.Height = Me.Height - 4400
    sprDet.Width = Me.Width - 1000
End Sub

Private Sub Frame4_DragDrop(Source As Control, x As Single, Y As Single)
    sprDet.MaxRows = 0
End Sub

Private Sub optActivos_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optDescontinuados_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optOrdenPorAlmacen_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosAlmacenes_Click()
    txtAlmacen.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosEstatus_Click()
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosMat_Click()
    txtMaterial.Visible = False
    lblMaterial.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosTipos_Click()
    txtTipoMat.Visible = False
    lblTipoMat.Visible = False
    sprDet.MaxRows = 0
End Sub
Private Sub optUnTipo_Click()
    txtTipoMat.Visible = True
    lblTipoMat.Visible = True
    txtTipoMat = ""
    sprDet.MaxRows = 0
    txtTipoMat.SetFocus
End Sub
Private Sub optUnAlmacen_Click()
    txtAlmacen.Visible = True
    sprDet.MaxRows = 0
    txtAlmacen.SetFocus
End Sub

Private Sub optUnMat_Click()
    txtMaterial.Visible = True
    lblMaterial.Visible = True
    txtMaterial = ""
    sprDet.MaxRows = 0
    txtMaterial.SetFocus
End Sub



Private Sub sprDet_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    'If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from Almacenes  where tipo = 'MP' and cveAlmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
    Else
        MsgBox "No existe concepto con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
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
    On Error GoTo error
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
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTipoMat_Change()
    lblTipoMat = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtTipoMat_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtTipoMat) = "" Then
            varAyudaCatalogo = "TipoMateriales"
            frmAyudaCatalogos.Show 1
            txtTipoMat = varcveAyuda
        End If
        
        txtTipoMat_Validate True
        If Trim(txtTipoMat) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTipoMat_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtTipoMat) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from tipomateriales where cvetipomat = " & Val(txtTipoMat), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtTipoMat = rs!cvetipomat
        lblTipoMat = rs!tipomat
    Else
        MsgBox "No existe tipo de material con la clave indicada.", vbCritical, "Mensaje"
        txtTipoMat = ""
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
