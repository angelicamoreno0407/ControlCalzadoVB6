VERSION 5.00
Begin VB.Form frmImprimeReportedeManodeObra 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de mano de obra"
   ClientHeight    =   5265
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4590
   LinkTopic       =   "Form1"
   ScaleHeight     =   5265
   ScaleWidth      =   4590
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmImprimeReportedeManodeObra.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmImprimeReportedeManodeObra.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame frmaCombinacion 
      BackColor       =   &H00BF6624&
      Caption         =   "Combinación"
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
      TabIndex        =   14
      Top             =   3960
      Width           =   3915
      Begin VB.TextBox txtCombinacion 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2475
         TabIndex        =   17
         Top             =   300
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.OptionButton optSCombinacion 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1425
         TabIndex        =   16
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTCombinacion 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   375
         TabIndex        =   15
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.Label lblCombinacion 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   18
         Top             =   600
         Visible         =   0   'False
         Width           =   3690
      End
   End
   Begin VB.Frame framCorrida 
      BackColor       =   &H00BF6624&
      Caption         =   "Corrida"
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
      TabIndex        =   9
      Top             =   2940
      Width           =   3915
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2475
         TabIndex        =   12
         Top             =   300
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.OptionButton optSCorrida 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1425
         TabIndex        =   11
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTCorridas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   375
         TabIndex        =   10
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   13
         Top             =   600
         Visible         =   0   'False
         Width           =   3690
      End
   End
   Begin VB.Frame framEstilos 
      BackColor       =   &H00BF6624&
      Caption         =   "Estilo"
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
      Top             =   1920
      Width           =   3915
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2475
         TabIndex        =   8
         Top             =   300
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.OptionButton optSEstilo 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1425
         TabIndex        =   7
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTEstilos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   375
         TabIndex        =   6
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   600
         Width           =   3495
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Producto"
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
      TabIndex        =   0
      Top             =   900
      Width           =   3915
      Begin VB.OptionButton optTProductos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   375
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optSProducto 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1425
         TabIndex        =   2
         Top             =   300
         Width           =   990
      End
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2475
         TabIndex        =   1
         Top             =   300
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.Label lblProducto 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   4
         Top             =   600
         Visible         =   0   'False
         Width           =   3690
      End
   End
End
Attribute VB_Name = "frmImprimeReportedeManodeObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub limpia()
    txtEstilo.Text = ""
    lblEstilo = ""
    txtCorrida.Text = ""
    lblCorrida = ""
    txtCombinacion.Text = ""
    lblCombinacion = ""

End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim varFiltro As String
    
    If optSProducto Then If Trim(txtProducto) = "" Then MsgBox "Indique el producto", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    If optSEstilo Then If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    If optSCorrida Then If Trim(txtCorrida) = "" Then MsgBox "Indique la corrida", vbCritical, "Mensaje": txtCorrida.SetFocus: Exit Sub
    If optSCombinacion Then If Trim(txtCombinacion) = "" Then MsgBox "Indique la combinación", vbCritical, "Mensaje": txtCombinacion.SetFocus: Exit Sub

    If optSProducto Then
        varFiltro = " where m.Producto = " & txtProducto
    Else
        If optSEstilo Then varFiltro = "  where e.cveEstilo = " & txtEstilo
        If optSCorrida Then
            If optSEstilo Then
                varFiltro = varFiltro & " and c.cveCorrida = " & Trim(txtCorrida)
            Else
                varFiltro = " where c.cveCorrida = " & txtCorrida
            End If
        End If
        If optSCombinacion Then
    
            If optSCorrida Then
                varFiltro = varFiltro & " and cb.cveCombinacion = " & txtCombinacion
            Else
                If optSEstilo Then
                    varFiltro = varFiltro & " and cb.cveCombinacion = " & txtCombinacion
                Else
                    varFiltro = "  where cb.cveCombinacion = " & txtCombinacion
                End If
            End If
        End If
    End If

    With arReporteDeManodeObra
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select p.cveProducto, e.cveEstilo, e.Estilo, c.cveCorrida, c.Corrida, cb.cveCombinacion, " & _
        "cb.Combinacion, f.CveFraccion , f.Fraccion , d.cveDepartamento, d.Departamento, m.Costo   from mobra  m " & _
        "inner join productos p on m.Producto = p.cveProducto " & _
        "inner join Estilos e on  p.Estilo = e.cveEstilo " & _
        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
        "inner join Combinaciones  cb on p.Combinacion = cb.cveCombinacion " & _
        "inner join fracciones f on m.fraccion = f.CveFraccion " & _
        "inner join DeptosProd d on m.Departamento = d.cveDepartamento " & _
        varFiltro & _
        "order by m.producto "
        
        .PageSettings.PaperSize = 1
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblFechaImp = FechaYHoraNormalServidor

        .Show
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub optSCombinación_Click()
    txtCombinacion.Visible = True
    lblCombinacion.Visible = True
End Sub

Private Sub optSCombinacion_Click()
    txtCombinacion.Visible = True
    lblCombinacion.Visible = True
    btnImprimir.SetFocus
    txtCombinacion.SetFocus
End Sub

Private Sub optSCorrida_Click()
    txtCorrida.Visible = True
    lblCorrida.Visible = True
    txtCorrida.SetFocus
End Sub

Private Sub optSEstilo_Click()
      txtEstilo.Visible = True
      lblEstilo.Visible = True
      txtEstilo.SetFocus
End Sub

Private Sub optSProducto_Click()
    txtProducto.Visible = True
    txtProducto.SetFocus
    framEstilos.Visible = False
    framCorrida.Visible = False
    frmaCombinacion.Visible = False
    'frmamEstilos.SetFocus
End Sub

Private Sub optTCombinacion_Click()
    txtCorrida.Visible = False
    lblCorrida.Visible = False
End Sub

Private Sub optTCorridas_Click()
    txtCorrida.Visible = False
    lblCorrida.Visible = False
End Sub

Private Sub optTEstilos_Click()
    txtEstilo.Visible = False
    lblEstilo.Visible = False
End Sub

Private Sub optTProductos_Click()
    txtProducto.Visible = False
    framEstilos.Visible = True
    framCorrida.Visible = True
    frmaCombinacion.Visible = True
    limpia
End Sub

Private Sub txtCombinacion_Change()
    lblCombinacion = ""
End Sub

Private Sub txtCombinacion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCombinacion) = "" Then
            varAyudaCatalogo = "Combinaciones"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCombinacion = varcveAyuda
        End If
        
        txtCombinacion_Validate True
        btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtCombinacion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveCombinacion as clave, Combinacion as descripcion  from combinaciones  where cveCombinacion = " & Val(txtCombinacion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCombinacion = rs!clave
        lblCombinacion = rs!descripcion
    Else
        MsgBox "No existe combinacion con esta clave", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Change()
    lblCorrida = ""
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If
        
        txtCorrida_Validate True
        optTCombinacion.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtCorrida) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvecorrida as clave, Corrida as descripcion from CORRIDAS where cvecorrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorrida = rs!clave
        lblCorrida = rs!descripcion
    Else
        MsgBox "No existe corrida con esta clave", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtEstilo_Change()
    lblEstilo = ""
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If
        
        txtEstilo_Validate True
        optTCorridas.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveestilo as clave, estilo  from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!clave
        lblEstilo = rs!estilo
    
    Else
        MsgBox "No existe estilo con esta clave", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            varAyudaCatalogo = "Productos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtProducto = varcveAyuda
        End If
    
        txtProducto_Validate True
        optTProductos.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProducto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsProducto As ADODB.Recordset
    Set rsProducto = New ADODB.Recordset
    
    If rsProducto.State = 1 Then rsProducto.Close
    rsProducto.Open "select cveproducto from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
    If rsProducto.RecordCount > 0 Then
        txtProducto.Text = rsProducto!cveproducto
    Else
        MsgBox "No existe el producto con esta clave", vbCritical, "Mensaje"
        txtProducto = ""
        txtProducto.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtSEstilo_Click()
    txtEstilo.Visible = True
    lblEstilo.Visible = True
    optTCorridas.SetFocus
End Sub

