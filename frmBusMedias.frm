VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmBusMedias 
   BackColor       =   &H00BF6624&
   Caption         =   "Inventario de Medias"
   ClientHeight    =   7170
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12690
   LinkTopic       =   "Form1"
   ScaleHeight     =   7170
   ScaleWidth      =   12690
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   11550
      Picture         =   "frmBusMedias.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   750
      Width           =   735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Combinación"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   7875
      TabIndex        =   12
      Top             =   375
      Width           =   3615
      Begin VB.OptionButton OptTodosCombina 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   15
         Top             =   300
         Value           =   -1  'True
         Width           =   1770
      End
      Begin VB.OptionButton OptUnCombina 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo Uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   14
         Top             =   750
         Width           =   1095
      End
      Begin VB.TextBox txtCombinacion 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2100
         TabIndex        =   13
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label lblCombinacion 
         Height          =   315
         Left            =   1575
         TabIndex        =   16
         Top             =   750
         Width           =   1815
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Corrida"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   4050
      TabIndex        =   7
      Top             =   375
      Width           =   3615
      Begin VB.OptionButton OptTodosCorridas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   10
         Top             =   300
         Value           =   -1  'True
         Width           =   1770
      End
      Begin VB.OptionButton OptUnCorridas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo Uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   9
         Top             =   750
         Width           =   1095
      End
      Begin VB.TextBox txtCorrida 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2100
         TabIndex        =   8
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label lblCorrida 
         Height          =   315
         Left            =   1575
         TabIndex        =   11
         Top             =   750
         Width           =   1815
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Estilo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   225
      TabIndex        =   2
      Top             =   375
      Width           =   3615
      Begin VB.TextBox txtEstilo 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2100
         TabIndex        =   5
         Top             =   300
         Width           =   1065
      End
      Begin VB.OptionButton optUnEstilo 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo Uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   4
         Top             =   750
         Width           =   1095
      End
      Begin VB.OptionButton OptTodosEstilos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   1770
      End
      Begin VB.Label lblEstilo 
         Height          =   315
         Left            =   1575
         TabIndex        =   6
         Top             =   750
         Width           =   1815
      End
   End
   Begin VB.CommandButton btnExportar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Exportar"
      Height          =   850
      Left            =   10575
      Picture         =   "frmBusMedias.frx":045D
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1800
      Width           =   810
   End
   Begin FPSpreadADO.fpSpread sprLotes 
      Height          =   5265
      Left            =   150
      TabIndex        =   0
      Top             =   1800
      Width           =   10215
      _Version        =   524288
      _ExtentX        =   18018
      _ExtentY        =   9287
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   7
      MaxRows         =   1
      ScrollBars      =   2
      SpreadDesigner  =   "frmBusMedias.frx":0B5C
   End
End
Attribute VB_Name = "frmBusMedias"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnBuscar_Click()
    Dim Filtro
    Filtro = ""
    If optUnEstilo Then
        If txtEstilo = "" Then MsgBox "Debe escribir un estilo ", vbCritical, "Error": Exit Sub
        Filtro = " and p.estilo= " & txtEstilo & ""
    End If
    If optuncorrida Then
        If txtCorrida = "" Then MsgBox "Debe escribir una corrida ", vbCritical, "Error": Exit Sub
        
            Filtro = " and p.corrida= " & txtCorrida & ""
        
    End If
    
    If OptUnCombina Then
        If txtCombinacion = "" Then MsgBox "Debe escribir una combinacion ", vbCritical, "Error": Exit Sub
        
        Filtro = " and p.combinacion= " & txtCombinacion & ""
        
        
        
    End If
    
    sprLotes.MaxRows = 0
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select iptl.media as lote, c.Corrida, e.Estilo, com.Combinacion,  iptl.Existencia  from InventarioPTporMedia iptl " & _
            "inner join productos p on iptl.Producto = p.cveProducto " & _
            "inner join Estilos e on p.Estilo = e.cveEstilo " & _
            "inner join corridas c on p.Corrida = c.cveCorrida " & _
            "inner join Combinaciones com on p.Combinacion = com.cveCombinacion " & _
            "Where existencia > 0 " & Filtro & " order by iptl.media", de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "No hay lotes disponibles para vender", vbExclamation
    rs.MoveFirst
    sprLotes.MaxRows = 0
    Do While Not rs.EOF
        sprLotes.MaxRows = sprLotes.MaxRows + 1
        sprLotes.Row = sprLotes.MaxRows
        sprLotes.Col = 1
        sprLotes.Text = rs!LOTE
        sprLotes.Col = 2
        sprLotes.Text = rs!Estilo
        sprLotes.Col = 3
        sprLotes.Text = rs!Corrida
        sprLotes.Col = 4
        sprLotes.Text = rs!Combinacion
        sprLotes.Col = 5
        'sprLotes.Text = rs!cliente
        sprLotes.Col = 6
        sprLotes.Text = rs!Existencia
        rs.MoveNext
    Loop
End Sub

Private Sub btnExportar_Click()
    If sprLotes.MaxRows = 0 Then MsgBox "No hay datos para seleccionar", vbExclamation: Exit Sub
    Dim i, contador As Integer
    Dim rsPU As ADODB.Recordset
    Set rsPU = New ADODB.Recordset
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    contador = 0
    For i = 1 To sprLotes.MaxRows
        sprLotes.Row = i
        sprLotes.Col = 7
        If sprLotes.Value = 1 Then
            contador = contador + 1
            sprLotes.Col = 1
            
            rs.Open "Select dp.producto from inventarioptpormedia dp  where dp.media = " & sprLotes.Text, de.cn, adOpenStatic, adLockReadOnly
            If rs.RecordCount = 0 Then MsgBox "Error al localizar el lote", vbCritical: Exit Sub
                        
            If frmFacturas.optLPreciosPorCte Then
                rsPU.Open "select * from ListaPreciosPTPorCte where cliente = " & Val(frmFacturas.txtCliente) & " and producto = " & rs!producto, de.cn, adOpenKeyset, adLockReadOnly
            Else
                rsPU.Open "select * from ListaPreciosPTPorCte where cliente = 0 and producto = " & rs!producto, de.cn, adOpenKeyset, adLockReadOnly
            End If
            If varTipoDoc = "A" Then
                If rsPU.RecordCount = 0 Or Val(rsPU!precioA) = 0 Then MsgBox "El lote " & sprLotes.Text & " no cuenta con precio capturado por lo que no se enviará"
                frmFacturas.txtLote = sprLotes.Text
                frmFacturas.txtLote_Validate True
                frmFacturas.btnAgregaRen_Click
            ElseIf varTipoDoc = "B" Then
                If rsPU.RecordCount = 0 Then MsgBox "la media  " & sprLotes.Text & " no cuenta con precio capturado por lo que no se enviará": Exit Sub
                If Val(rsPU!precioB) = 0 Then MsgBox "la media " & sprLotes.Text & " no cuenta con precio capturado por lo que no se enviará": Exit Sub
                frmFacturas.txtLote = sprLotes.Text
                frmFacturas.txtLote_Validate True
                frmFacturas.btnAgregaRen_Click
            End If
            rs.Close
            rsPU.Close
        End If
    Next i
    If contador = 0 Then MsgBox "No se selecionó ningun lote", vbExclamation: Exit Sub
End Sub

Private Sub Form_Load()
    sprLotes.MaxRows = 0
    
End Sub



Private Sub OptTodosCombina_Click()
txtCombinacion = ""
lblCombinacion = ""
txtCombinacion.Enabled = False

End Sub

Private Sub OptTodosCorridas_Click()
txtCorrida = ""
lblCorrida = ""
txtCorrida.Enabled = False

End Sub

Private Sub OptTodosEstilos_Click()
txtEstilo = ""
lblEstilo = ""
txtEstilo.Enabled = False
sprLotes.MaxRows = 0
End Sub

Private Sub OptUnCombina_Click()
txtCombinacion = ""
lblCombinacion = ""
txtCombinacion.Enabled = True
sprLotes.MaxRows = 0
End Sub

Private Sub OptUnCorridas_Click()
txtCorrida = ""
lblCorrida = ""
txtCorrida.Enabled = True
sprLotes.MaxRows = 0

End Sub

Private Sub optUnEstilo_Click()
txtEstilo = ""
lblEstilo = ""
txtEstilo.Enabled = True
sprLotes.MaxRows = 0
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
        txtCorrida.SetFocus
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
    
    rs.Open "select  cveestilo as clave, estilo as descripcion from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!Clave
        lblEstilo = rs!Descripcion
    
        'MuestraCombinaciones
        'LlenaGrid2
    Else
        MsgBox "No existe estilo con esta clave", vbCritical, "Mensaje"
        txtEstilo = ""
        lblEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
        txtMarca.SetFocus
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
        txtCorrida = rs!Clave
        lblCorrida = rs!Descripcion
        
        'MuestraCombinaciones
        'LlenaGrid2
    Else
        MsgBox "No existe corrida con esta clave", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
        
        Exit Sub
    End If
    
'    varFiltraGrid = True
'    varLlenaGrid = True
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
    
    rs.Open "select * from combinaciones where cvecombinacion = " & Val(txtCombinacion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCombinacion = rs!cvecombinacion
        lblCombinacion = rs!Combinacion
        
        
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCombinacion = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

