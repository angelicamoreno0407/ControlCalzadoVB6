VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCapComplementosProductos 
   BackColor       =   &H00BF6624&
   Caption         =   "Captura de complementos por producto"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11400
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   11400
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      ForeColor       =   &H00FFFFFF&
      Height          =   1965
      Left            =   300
      TabIndex        =   19
      Top             =   825
      Width           =   4890
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   375
         Left            =   1125
         TabIndex        =   20
         Top             =   225
         Width           =   1275
      End
      Begin VB.Label lblCveMarca 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   33
         Top             =   1620
         Width           =   795
      End
      Begin VB.Label lblCveCombinacion 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   32
         Top             =   1320
         Width           =   795
      End
      Begin VB.Label lblCveCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   31
         Top             =   1020
         Width           =   795
      End
      Begin VB.Label lblCveEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   30
         Top             =   720
         Width           =   795
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   29
         Top             =   1620
         Width           =   2955
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   28
         Top             =   720
         Width           =   2955
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   27
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto :"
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
         Height          =   195
         Left            =   165
         TabIndex        =   26
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lblCorrida 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   25
         Top             =   1020
         Width           =   2955
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   24
         Top             =   1020
         Width           =   735
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Comb. :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   23
         Top             =   1320
         Width           =   735
      End
      Begin VB.Label lblCombinacion 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   22
         Top             =   1320
         Width           =   2955
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   21
         Top             =   1620
         Width           =   735
      End
   End
   Begin VB.TextBox txtPieza 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   375
      TabIndex        =   16
      Top             =   4125
      Width           =   840
   End
   Begin VB.TextBox txtCantidad 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   4125
      TabIndex        =   10
      Top             =   4575
      Width           =   1200
   End
   Begin VB.TextBox txtComplemento 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   300
      TabIndex        =   7
      Top             =   3300
      Width           =   840
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3990
      Left            =   375
      TabIndex        =   6
      Top             =   5025
      Width           =   10590
      _Version        =   524288
      _ExtentX        =   18680
      _ExtentY        =   7038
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
      MaxCols         =   9
      MaxRows         =   1
      SpreadDesigner  =   "frmCapComplementosProductos.frx":0000
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Agregar Renglón"
      Height          =   900
      Left            =   5475
      Picture         =   "frmCapComplementosProductos.frx":06A0
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4050
      Width           =   1380
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2210
      MaskColor       =   &H8000000D&
      Picture         =   "frmCapComplementosProductos.frx":0EB0
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   735
      Picture         =   "frmCapComplementosProductos.frx":177A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3300
      Picture         =   "frmCapComplementosProductos.frx":1BD7
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   1470
      Picture         =   "frmCapComplementosProductos.frx":20F2
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmCapComplementosProductos.frx":257B
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Pieza:"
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
      Left            =   375
      TabIndex        =   18
      Top             =   3900
      Width           =   615
   End
   Begin VB.Label lblPieza 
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
      ForeColor       =   &H8000000E&
      Height          =   285
      Left            =   1275
      TabIndex        =   17
      Top             =   4125
      Width           =   4185
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Unidad:"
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
      Left            =   1200
      TabIndex        =   15
      Top             =   3600
      Width           =   825
   End
   Begin VB.Label lblUnidad 
      Alignment       =   2  'Center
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
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   1950
      TabIndex        =   14
      Top             =   3600
      Width           =   1950
   End
   Begin VB.Image imgComplemento 
      BorderStyle     =   1  'Fixed Single
      Height          =   2070
      Left            =   6975
      Stretch         =   -1  'True
      Top             =   2850
      Width           =   3930
   End
   Begin VB.Label lblPrecio 
      Alignment       =   2  'Center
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
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   4725
      TabIndex        =   13
      Top             =   3600
      Width           =   1200
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Precio:"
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
      Left            =   3975
      TabIndex        =   12
      Top             =   3600
      Width           =   825
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad:"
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
      Left            =   3075
      TabIndex        =   11
      Top             =   4650
      Width           =   1050
   End
   Begin VB.Label lblComplemento 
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
      ForeColor       =   &H8000000E&
      Height          =   285
      Left            =   1200
      TabIndex        =   9
      Top             =   3300
      Width           =   4785
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Complemento:"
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
      Left            =   300
      TabIndex        =   8
      Top             =   3075
      Width           =   1215
   End
   Begin VB.Image imgFoto 
      BorderStyle     =   1  'Fixed Single
      Height          =   2070
      Left            =   6975
      Stretch         =   -1  'True
      Top             =   525
      Width           =   3855
   End
End
Attribute VB_Name = "frmCapComplementosProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Sub LlenaComplementos()
    On Error GoTo errores
    If Trim(txtProducto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select p.cveProducto as clave, p.Estilo as cveEstilo, e.Estilo, p.Corrida as cveCorrida,  " & _
    "c.Corrida, p.combinacion as cveCombinacion, cb.Combinacion ,  p.Marca as cveMarca, m.Marca, p.rutafoto " & _
    "from Productos  p " & _
    "inner join estilos  e on p.Estilo = e.cveEstilo " & _
    "inner join Corridas c on p.Corrida = c.cveCorrida  " & _
    "inner join Combinaciones cb on p.Combinacion = cb.cveCombinacion  " & _
    "inner join Marcas m on p.marca = m.cvemarca " & _
    "Where cveProducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        txtProducto = rs!Clave
        lblCveEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        lblCveCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        lblCveCombinacion = rs!cvecombinacion
        lblCombinacion = rs!Combinacion
        lblCveMarca = rs!cvemarca
        lblMarca = rs!marca
        
        imgFoto.Picture = LoadPicture(Trim(rs!rutafoto))
        
        MuestraDatos
    Else
        MsgBox "No existen consumos para este producto : " & Val(txtProducto) & " indicado ", vbCritical, "Mensaje"
        txtProducto = ""
    End If
errores:
    
End Sub

Private Sub MuestraDatos()
    If Trim(txtProducto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Integer
    
    sprDet.MaxRows = 0
    
    rs.Open "select c.cveComplemento, c.complemento, pc.cvepieza, pc.pieza, cp.cantidad, u.unidad, cp.costo, cp.cantidad * cp.costo as Total " & _
        "from consumocomplementosprod cp " & _
        "inner join complementosproductos c on cp.complemento = c.cveComplemento " & _
        "inner join unidadesmp u on c.unidad = u.cveunidad " & _
        "inner join piezasconsumos pc on cp.pieza = pc.cvepieza " & _
        "where cp.producto = " & Val(txtProducto) & " order by c.complemento ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        With sprDet
            rs.MoveFirst
            r = 1
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvecomplemento
                .Col = 2: .Text = rs!complemento
                .Col = 3: .Text = rs!cvepieza
                .Col = 4: .Text = rs!pieza
                .Col = 5: .Text = rs!unidad
                .Col = 6: .Text = Format(rs!Costo, "#,##0.00")
                .Col = 7: .Text = rs!Cantidad
                .Col = 8: .Text = Format(rs!Total, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error
    If Trim(txtProducto) = "" Then MsgBox "Indique el producto", vbCritical, "Mensaje": Exit Sub
    If Trim(txtComplemento) = "" Then MsgBox "Indique el complemento", vbCritical, "Mensaje": txtComplemento.SetFocus: Exit Sub
    If Trim(txtCantidad) = "" Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCantidad.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados = 1 Then
            MsgBox "Consumos ya revisados, no se permite su modificacón. Si es necesaria la modificación, solicite la liberación del producto.", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "Error al validar el producto, Proceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    rs.Open "select * from consumocomplementosprod where producto = " & Val(txtProducto) & " and complemento = " & Val(txtComplemento) & " and pieza = " & Val(txtPieza), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If MsgBox("Ya existe el complemento en consumos del producto, ¿ desea actualizarlo? ", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
        de.cn.Execute "update consumocomplementosprod set cantidad = " & Val(Format(txtCantidad, "#0.00")) & ", costo = " & Val(Format(lblPrecio, "#0.00")) & " where producto = " & Val(txtProducto) & " and complemento = " & Val(txtComplemento) & " and pieza = " & Val(txtPieza)
    Else
        de.cn.Execute "insert consumocomplementosprod values(" & Val(txtProducto) & ", " & Val(txtComplemento) & ", " & Val(txtPieza) & ", " & Val(txtCantidad) & ", " & Val(Format(lblPrecio)) & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101')"
    End If
    
    txtComplemento = ""
    txtPieza = ""
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error
    If Trim(txtProducto) = "" Then MsgBox "Indique un producto", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados = 1 Then
            MsgBox "Consumos ya revisados, no se permite su eliminación. Si es necesaria la eliminación, solicite la liberación del producto.", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "Error al validar el producto, Proceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    If MsgBox("Desea eliminar todos los complementos del producto", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbNo Then Exit Sub
    
    de.cn.Execute "Delete consumocomplementosprod where producto = " & Val(txtProducto)
    MsgBox "Complementos eliminados correctsmente", vbCritical, "Mensaje"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscaProd_Click()
    On Error GoTo error
    varProductoAyuda = 0
    frmAyudaProductos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varProductoAyuda > 0 Then txtProducto = varProductoAyuda
    txtProducto_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    varProductoAyuda = 0
    frmAyudaProductos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varProductoAyuda > 0 Then txtProducto = varProductoAyuda
    txtProducto_Validate True
End Sub

Private Sub btnComplemento_Click()
    On Error GoTo error
    
    varAyudaCatalogo = "ComplementosProducto"
    frmAyudaCatalogos.Show 1
    txtComplemento = varcveAyuda
    txtComplemento_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    frmImprimeHojaDeCostos.Show
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtProducto = ""
    txtProducto.SetFocus
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    If Col = sprDet.MaxCols Then
        With sprDet
            .Row = Row
            .Col = 2
            
            If MsgBox("¿Desea eliminar el coplemento   :   " & .Text & "  del producto   " & txtProducto & "  ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡   C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
            .Col = 1
            de.cn.Execute "delete consumocomplementosprod where producto = " & Val(txtProducto) & " and complemento = " & Val(.Text)
            MsgBox "Complemento eliminado con éxito", vbInformation, "Mensaje"
            MuestraDatos
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtCantidad, KeyAscii
End Sub

Private Sub txtComplemento_Change()
    lblComplemento = ""
    lblPrecio = ""
    txtCantidad = ""
    lblUnidad = ""
    imgComplemento.Picture = LoadPicture("")
End Sub

Private Sub txtComplemento_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtComplemento) = "" Then
            varAyudaCatalogo = "ComplementosProducto"
            frmAyudaCatalogos.Show 1
            txtComplemento = varcveAyuda
        End If
        
        txtComplemento_Validate True
        txtPieza.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    txtComplemento = ""
End Sub

Private Sub txtComplemento_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtComplemento) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select c.*, u.unidad as descunidad " & _
        "from complementosproductos c " & _
        "inner join unidadesmp u on c.unidad = u.cveunidad " & _
        "where c.cvecomplemento = " & Val(txtComplemento), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtComplemento = rs!cvecomplemento
        lblComplemento = rs!complemento
        lblPrecio = Format(rs!Costo, "#,##0.00")
        lblUnidad = rs!descunidad
        imgComplemento.Picture = LoadPicture(Trim(rs!rutafoto))
    Else
        MsgBox "No existe complemento con la clave indicada", vbCritical, "Mensaje"
        txtComplemento = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPieza_Change()
    lblPieza = ""
End Sub

Private Sub txtPieza_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtPieza) = "" Then
            varAyudaCatalogo = "PiezasConsumos"
            frmAyudaCatalogos.Show 1
            txtPieza = varcveAyuda
        End If
        
        txtPieza_Validate True
        If Trim(txtPieza) <> "" Then txtCantidad.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPieza_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtPieza) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from piezasconsumos where cvepieza = " & Val(txtPieza), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPieza = rs!cvepieza
        lblPieza = rs!pieza
    Else
        MsgBox "No existe pieza con la clave indicada", vbCritical, "Mensaje"
        txtPieza = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Change()
    lblCveEstilo = ""
    lblEstilo = ""
    lblCveCorrida = ""
    lblCorrida = ""
    lblCveCombinacion = ""
    lblCombinacion = ""
    
    lblCveMarca = ""
    lblMarca = ""
    sprDet.MaxRows = 0
    txtComplemento = ""
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
     On Error GoTo error

    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
'            varAyudaCatalogo = "Productos"
'            varcveAyuda = ""
'            frmAyudaCatalogos.Show 1
'            txtProducto = varcveAyuda
            varProductoAyuda = 0
            frmAyudaProductos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
            If varProductoAyuda > 0 Then txtProducto = varProductoAyuda
        End If
        
        txtProducto_Validate True
        txtComplemento.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    On Error GoTo error
    
    LlenaComplementos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

