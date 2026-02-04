VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmEquivalenciaProductos 
   BackColor       =   &H00BF6624&
   Caption         =   "Equivalencia de productos"
   ClientHeight    =   7920
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   7920
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Cliente"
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
      Height          =   1260
      Left            =   300
      TabIndex        =   22
      Top             =   900
      Width           =   4815
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   375
         Left            =   300
         TabIndex        =   23
         Top             =   300
         Width           =   855
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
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
         Height          =   285
         Left            =   300
         TabIndex        =   24
         Top             =   750
         Width           =   4395
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Productos"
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
      Height          =   735
      Left            =   240
      TabIndex        =   17
      Top             =   6120
      Width           =   4815
      Begin VB.OptionButton optTEstatus 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   825
         TabIndex        =   19
         Top             =   375
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton optLiberados 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo los del cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2400
         TabIndex        =   18
         Top             =   360
         Width           =   2010
      End
   End
   Begin VB.Frame Frame3 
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
      Height          =   1095
      Left            =   240
      TabIndex        =   11
      Top             =   4800
      Width           =   4815
      Begin VB.TextBox txtCombinacion 
         Alignment       =   2  'Center
         Height          =   375
         Left            =   2280
         TabIndex        =   14
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton optTComb 
         BackColor       =   &H00BF6624&
         Caption         =   "Todas "
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   375
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.OptionButton optUnaComb 
         BackColor       =   &H00BF6624&
         Caption         =   "Una"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1440
         TabIndex        =   12
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblCombinacion 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   720
         Width           =   4215
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   1095
      Left            =   240
      TabIndex        =   7
      Top             =   3480
      Width           =   4815
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   375
         Left            =   2280
         TabIndex        =   10
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton optUnaCorrida 
         BackColor       =   &H00BF6624&
         Caption         =   "Una"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1440
         TabIndex        =   9
         Top             =   360
         Width           =   735
      End
      Begin VB.OptionButton optTCorridas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todas "
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   8
         Top             =   360
         Value           =   -1  'True
         Width           =   975
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   16
         Top             =   720
         Width           =   4215
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   960
      Left            =   225
      TabIndex        =   4
      Top             =   2475
      Width           =   4815
      Begin VB.OptionButton optTEstilos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   300
         TabIndex        =   20
         Top             =   300
         Width           =   960
      End
      Begin VB.OptionButton optUnEstilo 
         BackColor       =   &H00BF6624&
         Caption         =   "Uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1425
         TabIndex        =   6
         Top             =   285
         Width           =   735
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   375
         Left            =   2280
         TabIndex        =   5
         Top             =   165
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackColor       =   &H00BF6624&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   21
         Top             =   600
         Width           =   4215
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   770
      Left            =   0
      Picture         =   "frmEquivalenciaProductos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   20
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   770
      Left            =   720
      Picture         =   "frmEquivalenciaProductos.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   20
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2175
      Picture         =   "frmEquivalenciaProductos.frx":0B06
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6975
      Width           =   1185
   End
   Begin FPSpreadADO.fpSpread fpProductos 
      Height          =   7455
      Left            =   5445
      TabIndex        =   0
      Top             =   240
      Width           =   14715
      _Version        =   524288
      _ExtentX        =   25956
      _ExtentY        =   13150
      _StockProps     =   64
      ColsFrozen      =   4
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   6
      MaxRows         =   1
      SpreadDesigner  =   "frmEquivalenciaProductos.frx":0F63
   End
End
Attribute VB_Name = "frmEquivalenciaProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Private Sub btnBuscar_Click()
'    On Error GoTo error
'
'    Dim varFiltro As String
'    varFiltro = ""
'
'    If Me.txtCliente = "" Then
'        MsgBox "Debe elegir un cliente", vbExclamation, "Mensaje"
'        Exit Sub
'    End If
'
'    If Not Me.txtEstilo = "" Then varFiltro = varFiltro & " AND pr.estilo=" & Val(txtEstilo)
'    If Not Me.txtCorrida = "" Then varFiltro = varFiltro & " AND pr.corrida = " & Val(txtCorrida)
'    If Not Me.txtCombinacion = "" Then varFiltro = varFiltro & " AND pr.combinacion = " & Val(txtCombinacion)
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'    rs.Open "SELECT pr.cveProducto,est.estilo,cor.corrida,com.combinacion,equ.cveprodcliente AS equivalencia FROM productos pr " & _
'        "INNER JOIN estilos est ON pr.estilo=est.cveestilo " & _
'        "INNER JOIN corridas cor ON pr.corrida=cor.cvecorrida " & _
'        "INNER JOIN combinaciones com ON pr.combinacion=com.cvecombinacion " & _
'        "LEFT JOIN EquivalenciasProdCli equ ON pr.cveProducto=equ.cveProdcliente AND equ.cvecliente = " & Val(Me.txtCliente) & _
'        "WHERE 1=1 " & varFiltro, de.cn, adOpenKeyset, adLockReadOnly
'
'    With fpProductos
'        .MaxRows = rs.RecordCount
'        Dim i As Integer
'        If .MaxRows > 0 Then rs.MoveFirst
'        For i = 1 To .MaxRows
'            If Not rs.EOF Then
'            .Row = i
'            .Col = 1
'            .Value = rs!cveproducto
'            .Col = 2
'            .Value = rs!estilo
'            .Col = 3
'            .Value = rs!corrida
'            .Col = 4
'            .Value = rs!combinacion
'            .Col = 5
'            If Not IsNull(rs!equivalencia) Then .Value = rs!equivalencia Else .Value = ""
'            rs.MoveNext
'            End If
'        Next
'    End With
'
'    Exit Sub
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub




Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    If fpProductos.MaxRows = 0 Then MsgBox "No existen datos para procesar.", vbExclamation, "Mensaje": Exit Sub
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    With Me.fpProductos
        Dim i As Integer
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        For i = 1 To .MaxRows
            .Row = i
            .Col = 1
            Dim prod As Integer
            prod = Val(.Value)
            .Col = 5
            Dim newCve As String
            newCve = .Value
            .Col = 6
            Dim newDesc As String
            newDesc = .Value
            
            ' 2020/05/25.  Explicar a Luis, si la clave nueva está vacía no hay necesidad de abrir el rs, y esto ayuda a no hacer una consulta innecesario a la bd, mas eficiencia en el código.
            rs.Open "SELECT TOP 1 cveProdCliente " & _
                "FROM EquivalenciasProdCli " & _
                "WHERE producto=" & prod & " AND Cliente = " & Val(Me.txtCliente) & "", de.cn, adOpenKeyset, adLockReadOnly
                
            If Not Trim(newCve) = "" Or Not Trim(newDesc) = "" Then
                If rs.RecordCount > 0 Then
                    'rs.MoveFirst
                    If Not newCve = rs!cveProdCliente Then de.cn.Execute "UPDATE EquivalenciasProdCli SET cveProdCliente = '" & newCve & "',Descripcioncliente='" & newDesc & "' WHERE producto = " & prod & " AND Cliente = " & Val(Me.txtCliente)
                Else
                    de.cn.Execute "INSERT INTO EquivalenciasProdCli VALUES(" & prod & "," & Val(Me.txtCliente) & ",'" & newCve & "','" & newDesc & "')"
                End If
            Else
                If rs.RecordCount > 0 Then
                    
                    'rs.MoveFirst
                    If Trim(newCve) = "" And Trim(newDesc) = "" Then
                        de.cn.Execute "DELETE EquivalenciasProdCli WHERE producto = " & prod & " AND Cliente = " & Val(Me.txtCliente)
                    End If
                End If
            End If
            rs.Close
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Datos almacenados correctamente.", vbInformation, "Mensaje"
    btnMostrar_Click
    
    Exit Sub
error:
    If varTrans Then de.cn.RollbackTrans
    If Err.Number = -2147217873 Then MsgBox "No puede haber dos claves de cliente iguales para el mismo producto.", vbCritical, "Error" Else MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    Dim varFiltro As String
    varFiltro = ""
    
    If Me.txtCliente = "" Then
        MsgBox "Debe elegir un cliente", vbExclamation, "Mensaje"
        Exit Sub
    End If
    If optLiberados Then varFiltro = " pr.cliente = " & Val(txtCliente) & " "
    If Not Me.txtEstilo = "" Then
        If Trim(varFiltro) = "" Then
            varFiltro = " pr.estilo=" & Val(txtEstilo)
        Else
            varFiltro = varFiltro & " AND pr.estilo=" & Val(txtEstilo)
        End If
    End If
    If Not Me.txtCorrida = "" Then
        If Trim(varFiltro) = "" Then
            varFiltro = " pr.corrida = " & Val(txtCorrida)
        Else
            varFiltro = varFiltro & " AND pr.corrida = " & Val(txtCorrida)
        End If
    End If
    
    If optUnaComb Then
        If Trim(varFiltro) = "" Then
            varFiltro = " pr.combinacion = " & Val(txtCombinacion)
        Else
            varFiltro = varFiltro & " AND pr.combinacion = " & Val(txtCombinacion)
        End If
    End If
    
    
    
    If Trim(varFiltro) <> "" Then varFiltro = "where  " + varFiltro
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "SELECT pr.cveProducto,est.estilo,cor.corrida,com.combinacion,equ.cveprodcliente AS equivalencia,equ.Descripcioncliente " & _
        "FROM productos pr " & _
        "INNER JOIN estilos est ON pr.estilo=est.cveestilo " & _
        "INNER JOIN corridas cor ON pr.corrida=cor.cvecorrida " & _
        "INNER JOIN combinaciones com ON pr.combinacion=com.cvecombinacion " & _
        "LEFT JOIN  (select * from EquivalenciasProdCli where cliente= " & txtCliente & ")  equ ON pr.cveProducto=equ.producto AND equ.cliente = " & txtCliente & " " & _
        "  " & varFiltro & " order by estilo,corrida,combinacion ", de.cn, adOpenKeyset, adLockReadOnly
    
    With fpProductos
        .MaxRows = rs.RecordCount
        Dim i As Integer
        If .MaxRows > 0 Then rs.MoveFirst
        For i = 1 To .MaxRows
            If Not rs.EOF Then
            .Row = i
            .Col = 1
            .Value = rs!Cveproducto
            .Col = 2
            .Value = rs!Estilo
            .Col = 3
            .Value = rs!Corrida
            .Col = 4
            .Value = rs!Combinacion
            .Col = 5
            If Not IsNull(rs!equivalencia) Then .Value = rs!equivalencia Else .Value = ""
            .Col = 6
            If Not IsNull(rs!Descripcioncliente) Then .Value = rs!Descripcioncliente Else .Value = ""
            rs.MoveNext
            End If
        Next
    End With
    
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    fpProductos.Width = Me.Width - 6000
    fpProductos.Height = Me.Height - 1200
End Sub

Private Sub optTComb_Click()
    txtCombinacion = ""
    txtCombinacion.Visible = False
    lblCombinacion = ""
End Sub

Private Sub optTCorridas_Click(Index As Integer)
    txtCorrida = ""
    txtCorrida.Visible = False
    lblCorrida = ""
    
End Sub

Private Sub optTEstilos_Click()
    txtEstilo = ""
    txtEstilo.Visible = False
End Sub

Private Sub optUnaComb_Click()
    txtCombinacion.Visible = True
    txtCombinacion.SetFocus
End Sub

Private Sub optUnaCorrida_Click()
    txtCorrida.Visible = True
    txtCorrida.SetFocus
End Sub

Private Sub optUnEstilo_Click()
    txtEstilo.Visible = True
    txtEstilo.SetFocus
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    fpProductos.MaxRows = 0
End Sub

Private Sub txtCombinacion_Change()
    lblCombinacion = ""
    fpProductos.MaxRows = 0
End Sub

Private Sub txtCorrida_Change()
    lblCorrida = ""
    fpProductos.MaxRows = 0
End Sub
Private Sub txtCorrida_LostFocus()
    If txtCorrida = "" Then lblCorrida = "Todas"
End Sub

Private Sub txtCombinacion_LostFocus()
    If txtCombinacion = "" Then lblCombinacion = "Todas"
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        If Trim(txtCliente) <> "" Then optTEstilos.SetFocus Else txtCliente.SetFocus
        Exit Sub
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If Not KeyAscii = 13 Then
        ValidaSoloEntero KeyAscii
        Exit Sub
    End If
    
    If Trim(Me.txtCombinacion) = "" Then
        varAyudaCatalogo = "Combinaciones"
        varcveAyuda = ""
        frmAyudaCatalogos.Show 1
        txtCombinacion = varcveAyuda
    End If
        
    txtCombinacion_Validate True
    If Trim(txtCombinacion) <> "" Then btnMostrar.SetFocus
       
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
        lblCombinacion = "Todas"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If Not KeyAscii = 13 Then
        ValidaSoloEntero KeyAscii
        Exit Sub
    End If
    
    If Trim(Me.txtCorrida) = "" Then
        varAyudaCatalogo = "Corridas"
        varcveAyuda = ""
        frmAyudaCatalogos.Show 1
        txtCorrida = varcveAyuda
    End If
        
    txtCorrida_Validate True
    If Trim(txtCorrida) <> "" Then btnMostrar.SetFocus
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCorrida) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from corridas where cvecorrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCorrida = ""
        lblCorrida = "Todas"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
    lblCorrida = ""
    fpProductos.MaxRows = 0
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If Not KeyAscii = 13 Then
        ValidaSoloEntero KeyAscii
        Exit Sub
    End If
    
    If Trim(Me.txtEstilo) = "" Then
        varAyudaCatalogo = "Estilos"
        varcveAyuda = ""
        frmAyudaCatalogos.Show 1
        txtEstilo = varcveAyuda
    End If
    
    
    txtEstilo_Validate True
    If Trim(txtEstilo) <> "" Then btnMostrar.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
        lblEstilo = "Todos"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
