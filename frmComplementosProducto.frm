VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmComplementosProducto 
   BackColor       =   &H00BF6624&
   Caption         =   "Complementos  producto"
   ClientHeight    =   7515
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16110
   LinkTopic       =   "Form1"
   ScaleHeight     =   7515
   ScaleWidth      =   16110
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtProveedor 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1500
      TabIndex        =   29
      Top             =   2925
      Width           =   990
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3045
      MaskColor       =   &H80000013&
      Picture         =   "frmComplementosProducto.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   6075
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmComplementosProducto.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   6075
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1515
      Picture         =   "frmComplementosProducto.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   6075
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2280
      MaskColor       =   &H80000013&
      Picture         =   "frmComplementosProducto.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   6075
      Width           =   760
   End
   Begin MSComDlg.CommonDialog CommonDialog 
      Left            =   5925
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Foto"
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
      Height          =   2940
      Left            =   4800
      TabIndex        =   18
      Top             =   3975
      Width           =   11115
      Begin VB.TextBox txtRutaFoto 
         Height          =   320
         Left            =   975
         MaxLength       =   1000
         TabIndex        =   20
         Top             =   300
         Width           =   7215
      End
      Begin VB.CommandButton btnFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   465
         Left            =   8325
         Picture         =   "frmComplementosProducto.frx":2328
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   225
         Width           =   555
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1425
         TabIndex        =   24
         Top             =   1800
         Width           =   2460
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1500
         TabIndex        =   23
         Top             =   1200
         Width           =   4785
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Ruta foto:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   22
         Top             =   375
         Width           =   810
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1425
         TabIndex        =   21
         Top             =   600
         Width           =   5160
      End
      Begin VB.Image imgFoto 
         BorderStyle     =   1  'Fixed Single
         Height          =   1995
         Left            =   5100
         Stretch         =   -1  'True
         Top             =   750
         Width           =   3855
      End
   End
   Begin VB.TextBox txtComplemento 
      Height          =   320
      Left            =   1485
      TabIndex        =   10
      Top             =   1650
      Width           =   3000
   End
   Begin VB.TextBox txtClave 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   945
      TabIndex        =   9
      Top             =   1230
      Width           =   840
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmComplementosProducto.frx":2BF2
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmComplementosProducto.frx":307B
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmComplementosProducto.frx":3596
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmComplementosProducto.frx":3B81
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmComplementosProducto.frx":3FDE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmComplementosProducto.frx":48A8
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmComplementosProducto.frx":5172
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2925
      MaskColor       =   &H8000000D&
      Picture         =   "frmComplementosProducto.frx":5A3C
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtCosto 
      Height          =   320
      Left            =   1500
      TabIndex        =   1
      Top             =   2490
      Width           =   1140
   End
   Begin VB.TextBox txtUnidad 
      Height          =   320
      Left            =   1485
      TabIndex        =   0
      Top             =   2070
      Width           =   540
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2835
      Left            =   4725
      TabIndex        =   11
      Top             =   900
      Width           =   11190
      _Version        =   524288
      _ExtentX        =   19738
      _ExtentY        =   5001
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
      MaxCols         =   6
      MaxRows         =   1
      SpreadDesigner  =   "frmComplementosProducto.frx":6306
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor:"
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
      TabIndex        =   31
      Top             =   2970
      Width           =   1035
   End
   Begin VB.Label lblProveedor 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   225
      TabIndex        =   30
      Top             =   3375
      Width           =   4110
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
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
      Height          =   195
      Left            =   285
      TabIndex        =   17
      Top             =   1770
      Width           =   1215
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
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
      Left            =   285
      TabIndex        =   16
      Top             =   1350
      Width           =   735
   End
   Begin VB.Label Label2 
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
      Height          =   195
      Left            =   285
      TabIndex        =   15
      Top             =   2190
      Width           =   735
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "NUEVO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   2280
      TabIndex        =   14
      Top             =   1230
      Width           =   1935
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Costo:"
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
      Left            =   285
      TabIndex        =   13
      Top             =   2610
      Width           =   615
   End
   Begin VB.Label lblUnidad 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2085
      TabIndex        =   12
      Top             =   2130
      Width           =   2415
   End
End
Attribute VB_Name = "frmComplementosProducto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean
Public Sub actualizaComCons()
     Dim varResp As Integer
     varResp = MsgBox("¿Desea actualizar los consumos de los complementos?", vbYesNo, "¡ Advertencia !!")
     If varResp = 7 Then Exit Sub
     de.cn.Execute "update ConsumoComplementosProd set costo = " & txtCosto & " where complemento = " & txtClave
     MsgBox "Consumos actualizados con éxito", vbInformation: Exit Sub
End Sub


Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select  cveComplemento as clave, Complemento, u.cveUnidad, u.Unidad, Costo, cp.rutafoto,cp.proveedor " & _
        "from ComplementosProductos  cp " & _
        "inner join unidadesmp u on cp.Unidad = u.cveUnidad " & _
        "where cveComplemento = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        txtClave.Text = rs!Clave
        txtUnidad.Text = rs!cveunidad
        lblUnidad = rs!unidad
        txtComplemento.Text = rs!complemento
        txtCosto.Text = rs!Costo
        txtRutaFoto = rs!rutafoto
        txtProveedor = rs!Proveedor
        txtProveedor_Validate True
        
        rsNavega.Requery
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
End Sub

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    If varFiltraGrid Then If Trim(txtComplemento) <> "" Then varFiltro = "where concepto like'%" & Trim(txtComplemento) & "%'"
     rs.Open "select  cveComplemento as clave, Complemento, u.cveUnidad, u.Unidad, Costo,proveedor " & _
        "from ComplementosProductos  cp " & _
        "inner join unidadesmp u on cp.Unidad = u.cveUnidad ", de.cn, adOpenKeyset, adLockReadOnly

    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Clave
                .Col = 2: .Text = rs!complemento
                .Col = 3: .Text = rs!cveunidad
                .Col = 4: .Text = rs!unidad
                .Col = 5: .Text = Format(rs!Costo, "#0.00")
                .Col = 6: .Text = rs!Proveedor
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub limpiaObjetos()
    txtUnidad.Text = ""
    lblUnidad = ""
    txtCosto = ""
    txtComplemento = ""
    txtProveedor = ""
    lblProveedor = ""
    txtRutaFoto = ""
    lblIndica.Caption = "NUEVO"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error

    If rsNavega.RecordCount > 0 Then
        rsNavega.MovePrevious
        If rsNavega.BOF Then rsNavega.MoveFirst
        
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error
 
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtClave) = 0 Then MsgBox "La clave cero es reservada para el sistema, no se permite eliminarla. Proceso cancelado": Exit Sub
    
    Dim varResp As Integer
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    rsBuscar.Open "Select * from ComplementosProductos where cvecomplemento = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    
    de.cn.Execute "delete ComplementosProductos where cvecomplemento = " & Val(Trim(txtClave))
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    
    rsNavega.Requery
    LlenaGrid
    btnNuevo_Click
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error

    varAyudaCatalogo = "ComplementosProducto"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = "" Then Exit Sub
    txtClave = varcveAyuda
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnFoto_Click()
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaFoto = CommonDialog.FileName
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    Dim varEnUso As Boolean
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varTrans = False

    If Trim(txtUnidad.Text) = "" Then MsgBox "Indique la unidad", vbExclamation, "Mensaje": txtUnidad.SetFocus: Exit Sub
    If Trim(txtComplemento) = "" Then MsgBox "Indique el complemneto", vbCritical, "Mensaje": txtComplemento.SetFocus: Exit Sub
    'If Trim(txtCosto) = "" Then MsgBox "Indique el importe", vbCritical, "Mensaje": txtImporte.SetFocus: Exit Sub
    
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cvecomplemento as clave, complemento as descripcion from ComplementosProductos  where upper(complemento) = '" & UCase(Trim(txtComplemento)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cvecomplemento), 0) + 1 as claveNueva from  ComplementosProductos", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert ComplementosProductos values (" & rsBuscar!clavenueva & ", '" & Trim(txtComplemento) & "', '" & Val(txtUnidad) & "', " & Val(txtCosto) & ", '" & Trim(txtRutaFoto) & "', " & varUsuario & ", '" & FechaYHoraServidor & "', '', '20010101'," & txtProveedor & ")"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "No se permite modificar la clave 0. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
       
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select cvecomplemento as clave, complemento  as descripcion from ComplementosProductos  where upper(complemento) = '" & UCase(Trim(txtComplemento)) & "' and cvecomplemento <> " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción, solo se actualizará la unidad y el costo", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select * from consumocomplementosprod where complemento = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Complemento en uso por los consumos de los productos, solo se actualizará el costo y la unidad", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        If varEnUso = False Then
            de.cn.Execute "update ComplementosProductos  set complemento = '" & Trim(txtComplemento) & "', unidad = " & Val(txtUnidad) & ", costo = " & Val(txtCosto) & ", rutafoto = '" & Trim(txtRutaFoto) & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "',proveedor=" & txtProveedor & " where cvecomplemento = " & Trim(txtClave)
        Else
            de.cn.Execute "update ComplementosProductos  set unidad = " & Val(txtUnidad) & ", costo = " & Val(txtCosto) & ", rutafoto = '" & Trim(txtRutaFoto) & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "',proveedor=" & txtProveedor & " where cvecomplemento = " & Trim(txtClave)
            actualizaComCons
        End If
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro MODIFICADO con éxito", vbInformation, "Mensaje"
    End If
    
    rsNavega.Requery
    rsNavega.MoveLast
    
    btnNuevo_Click
    LlenaGrid
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnMostrar_Click()
    LlenaGrid
End Sub

Private Sub btnNuevo_Click()
     On Error GoTo error
    
    txtClave = ""
    limpiaObjetos
    txtComplemento.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveComplemento as clave from  ComplementosProductos order by cveComplemento", de.cn, adOpenKeyset, adLockReadOnly
    
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    With sprDet
        If .MaxRows > 0 Then
            .Row = Row
            .Col = 1
            txtClave = Val(.Text)
            rsNavega.Requery
            rsNavega.MoveFirst
            rsNavega.Find " clave = " & Val(.Text)
            txtClave_Validate True
            
            varLlenaGrid = False
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Change()
    limpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "ComplementosProducto"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtClave = varcveAyuda
        End If
    txtClave_Validate True
    Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtClave) = "" Then Exit Sub
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComplemento_Change()
    On Error GoTo error
    If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComplemento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtUnidad.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCosto_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    
    If KeyAscii = 13 Then
        txtProveedor.SetFocus
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
        btnGuardar.SetFocus
       
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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




Private Sub txtRutaFoto_Change()
    On Error GoTo error
    
    imgFoto.Picture = LoadPicture(Trim(txtRutaFoto))
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtUnidad_Change()
    lblUnidad = ""
End Sub

Private Sub txtUnidad_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtUnidad) = "" Then
            varAyudaCatalogo = "UnidadesMP"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtUnidad = varcveAyuda
        End If
        
        txtUnidad_Validate True
        txtCosto.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtUnidad_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtUnidad) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from unidadesmp where cveunidad = " & Val(txtUnidad), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtUnidad = rs!cveunidad
        lblUnidad = rs!unidad
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtUnidad = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    With arComplementosProducto
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select  cveComplemento as clave, Complemento, u.cveUnidad, u.Unidad, Costo from ComplementosProductos  cp " & _
            "inner join unidadesmp u on cp.Unidad = u.cveUnidad  " & _
            "order by complemento"
   

            .PageSettings.PaperSize = 1
            .PageSettings.LeftMargin = 2000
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

Private Sub btnPrimero_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveFirst
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnSiguiente_Click()
    On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveNext
        If rsNavega.EOF Then rsNavega.MoveLast
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
     On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveLast
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


