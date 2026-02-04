VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAsignaciondeProcesos 
   BackColor       =   &H00BF6624&
   Caption         =   "Asignación de Procesos de Producción x Producto"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnAgregar 
      Caption         =   "Agregar"
      Height          =   315
      Left            =   11925
      TabIndex        =   3
      Top             =   4200
      Width           =   1215
   End
   Begin VB.TextBox txtProceso 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   900
      MaxLength       =   8
      TabIndex        =   1
      Top             =   4200
      Width           =   615
   End
   Begin VB.TextBox txtProcesoAnterior 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   6825
      MaxLength       =   4
      TabIndex        =   2
      Top             =   4200
      Width           =   690
   End
   Begin FPSpreadADO.fpSpread sprAsignacion 
      Height          =   4785
      Left            =   120
      TabIndex        =   6
      Top             =   4590
      Width           =   20175
      _Version        =   524288
      _ExtentX        =   35586
      _ExtentY        =   8440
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
      MaxCols         =   5
      MaxRows         =   0
      SpreadDesigner  =   "frmAsignaciondeProcesos.frx":0000
   End
   Begin VB.TextBox txtClave 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      Height          =   320
      Left            =   825
      TabIndex        =   0
      Text            =   "0"
      Top             =   975
      Width           =   900
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2910
      Picture         =   "frmAsignaciondeProcesos.frx":0581
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5100
      Picture         =   "frmAsignaciondeProcesos.frx":0A0A
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2190
      Picture         =   "frmAsignaciondeProcesos.frx":0F25
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1470
      Picture         =   "frmAsignaciondeProcesos.frx":1510
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      CausesValidation=   0   'False
      Enabled         =   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmAsignaciondeProcesos.frx":196D
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmAsignaciondeProcesos.frx":2237
      Height          =   735
      Left            =   4380
      MaskColor       =   &H8000000D&
      Picture         =   "frmAsignaciondeProcesos.frx":2B01
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3650
      MaskColor       =   &H8000000D&
      Picture         =   "frmAsignaciondeProcesos.frx":33CB
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Componentes principales"
      Enabled         =   0   'False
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
      Height          =   2640
      Left            =   150
      TabIndex        =   8
      Top             =   1425
      Width           =   7065
      Begin VB.TextBox txtHorma 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   4
         TabIndex        =   13
         Top             =   1800
         Width           =   765
      End
      Begin VB.TextBox txtMarca 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   4
         TabIndex        =   12
         Top             =   1425
         Width           =   690
      End
      Begin VB.TextBox txtCombinacion 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1275
         TabIndex        =   11
         Top             =   1050
         Width           =   990
      End
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   900
         MaxLength       =   4
         TabIndex        =   10
         Top             =   675
         Width           =   690
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   8
         TabIndex        =   9
         Top             =   300
         Width           =   990
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Suela:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   25
         Top             =   2220
         Width           =   660
      End
      Begin VB.Label lblSuela 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   825
         TabIndex        =   24
         Top             =   2250
         Width           =   3960
      End
      Begin VB.Label lblHorma 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1650
         TabIndex        =   23
         Top             =   1875
         Width           =   2985
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1650
         TabIndex        =   22
         Top             =   1500
         Width           =   2910
      End
      Begin VB.Label lblCombinacion 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   2325
         TabIndex        =   21
         Top             =   1125
         Width           =   4485
      End
      Begin VB.Label lblCorrida 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1800
         TabIndex        =   20
         Top             =   720
         Width           =   1260
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1950
         TabIndex        =   19
         Top             =   375
         Width           =   2085
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Horma:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   18
         Top             =   1845
         Width           =   660
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   17
         Top             =   1470
         Width           =   660
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Combinación:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   16
         Top             =   1095
         Width           =   1185
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   15
         Top             =   720
         Width           =   810
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   14
         Top             =   345
         Width           =   585
      End
   End
   Begin VB.CommandButton btnCopiar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Copiar"
      Height          =   735
      Left            =   740
      Picture         =   "frmAsignaciondeProcesos.frx":3C95
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtSuela 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      Height          =   320
      Left            =   975
      MaxLength       =   4
      TabIndex        =   5
      Top             =   3600
      Width           =   765
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3090
      Left            =   7440
      TabIndex        =   26
      Top             =   960
      Width           =   12855
      _Version        =   524288
      _ExtentX        =   22675
      _ExtentY        =   5450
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
      MaxCols         =   13
      MaxRows         =   1
      SpreadDesigner  =   "frmAsignaciondeProcesos.frx":455F
   End
   Begin VB.CommandButton btnBuscaProducto 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   330
      Left            =   1800
      Picture         =   "frmAsignaciondeProcesos.frx":4C88
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   960
      Width           =   495
   End
   Begin VB.Label lblProceso 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   1575
      TabIndex        =   39
      Top             =   4275
      Width           =   3585
   End
   Begin VB.Label lblProcesoAnterior 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   7575
      TabIndex        =   38
      Top             =   4245
      Width           =   3960
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso:"
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   150
      TabIndex        =   37
      Top             =   4245
      Width           =   660
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso anterior:"
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   5625
      TabIndex        =   36
      Top             =   4245
      Width           =   1260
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
      Height          =   225
      Left            =   165
      TabIndex        =   34
      Top             =   1020
      Width           =   510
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
      Left            =   9840
      TabIndex        =   33
      Top             =   120
      Width           =   1935
   End
End
Attribute VB_Name = "frmAsignaciondeProcesos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    rs.Open "select * from vwAsignacionProcesosProd  order by estilo,corrida,combinacion", de.cn, adOpenKeyset, adLockPessimistic
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cveproducto
                .Col = 2: .Text = rs!cveestilo
                .Col = 3: .Text = rs!estilo
                .Col = 4: .Text = rs!cvecorrida
                .Col = 5: .Text = rs!corrida
                .Col = 6: .Text = rs!cvecombinacion
                .Col = 7: .Text = rs!combinacion
                .Col = 8: .Text = rs!cvemarca
                .Col = 9: .Text = rs!marca
                .Col = 10: .Text = rs!cvehorma
                .Col = 11: .Text = rs!horma
                .Col = 12: .Text = rs!cvecliente
                .Col = 13: .Text = rs!cliente
                '.Col = 14: .Text = rs!cveMaquilador
                '.Col = 15: .Text = rs!Maquilador
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    
End Sub

Private Sub LlenaGrid2()
    On Error GoTo error
    Dim r As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprAsignacion.MaxRows = 0
    
    If Trim(txtClave) = "" Then
        LlenaGrid
        Exit Sub
    End If

    rs.Open "select * from vwAsignacionProcesosProd where cveproducto like'%" & Trim(txtClave) & "%' order by estilo,corrida,combinacion", de.cn, adOpenKeyset, adLockPessimistic
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cveproducto
                .Col = 2: .Text = rs!cveestilo
                .Col = 3: .Text = rs!estilo
                .Col = 4: .Text = rs!cvecorrida
                .Col = 5: .Text = rs!corrida
                .Col = 6: .Text = rs!cvecombinacion
                .Col = 7: .Text = rs!combinacion
                .Col = 8: .Text = rs!cvemarca
                .Col = 9: .Text = rs!marca
                .Col = 10: .Text = rs!cvehorma
                .Col = 11: .Text = rs!horma
                .Col = 12: .Text = rs!cvecliente
                .Col = 13: .Text = rs!cliente
'                .Col = 14: .Text = rs!cveMaquilador
'                .Col = 15: .Text = rs!Maquilador
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub btnAgregar_Click()
    If Trim(txtProceso) = "" Then MsgBox "Indique el proceso.", vbCritical, "Mensaje": txtProceso.SetFocus: Exit Sub
    If Trim(txtProcesoAnterior) = "" Then If MsgBox("No se indicó un proceso anterior, ¿ desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡   C O N F I R M A C I Ó N   !!") = vbNo Then txtProcesoAnterior.SetFocus: Exit Sub
    
    With sprAsignacion
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 1: .Text = Val(txtProceso)
        .Col = 2: .Text = Trim(lblProceso)
        .Col = 3: .Text = Val(txtProcesoAnterior)
        .Col = 4: .Text = Trim(lblProcesoAnterior)
    End With
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error
    Dim resp
    Dim fechita
    
    resp = MsgBox("Esta seguro de Eliminar?? ", vbYesNo, "Control Calzado")
    If resp = vbYes Then
        If lblIndica <> "NUEVO" Then
            de.cn.Execute "DELETE FROM AsignacionProcesosProd where  cveproducto= " & txtClave & ""
            fechita = FechaServidor
            MsgBox "Eliminado correctamente", vbInformation, "Control Calzado"
            LimpiaObjetos
        Else
            MsgBox "Seleccione Primero un producto ", vbInformation, "Control Calzado"
            
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub btnBuscaMaquilador_Click()
'' On Error GoTo error
'
'    varAyudaCatalogo = "Maquiladoras"
'    varcveAyuda = ""
'    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
'    If varcveAyuda = "" Then Exit Sub
'    txtMaquilador = varcveAyuda
'    MuestraDatosMaq
'    txtMaquilador_Validate False
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub btnBuscaProducto_Click()
    On Error GoTo error

    varAyudaCatalogo = "Productos"

    frmAyudaProductos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varProductoAyuda = 0 Then Exit Sub
    txtClave = varProductoAyuda
    MuestraDatosProd
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub MuestraDatosProd()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select p.cveProducto, e.cveEstilo, e.estilo, c.cvecorrida, c.corrida, cm.cvecombinacion, cm.combinacion, m.cvemarca, m.marca, h.cvehorma, h.horma, cte.cvecliente, isnull(suela.cvematerial, 0) as cveSuela, isnull(suela.material, '') as Suela, cte.cliente, p.observaciones, p.descontinuado, p.consumosliberados, pSATG.cveproductosat as cveProdSATGeneral, pSATG.productosat as ProdSATGeneral, isnull(pSATE.cveproductoSAT, '') as cveProdSATEsp, isnull(pSATE.productoSAT, '') as ProdSATEsp, usat.cveunidadsat, usat.unidadsat, p.rutafoto, p.rutafichatecnica, p.ConsumosRevisados, p.fecconsrevisado, p.fecconsliberado " & _
        "from productos p " & _
        "inner join estilos e on p.estilo = e.cveEstilo " & _
        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
        "inner join Combinaciones cm on p.Combinacion = cm.cveCombinacion " & _
        "inner join marcas m on p.marca = m.cvemarca " & _
        "inner join hormas h on p.horma = h.cvehorma " & _
        "inner join clientes cte on p.cliente = cte.cvecliente " & _
        "left join consumosxpieza co on p.cveproducto = co.producto " & _
        "left join (select * from materiales where suela = 1) suela on co.material = suela.cvematerial " & _
        "inner join productossat pSATG on p.prodsatgeneral = psatG.cveProductoSAT " & _
        "left join productossat pSATE on p.prodsatespecifica = psatE.cveProductoSAT " & _
        "inner join unidadesSAT uSAT on p.unidadSAT = uSAT.cveunidadSAT " & _
        "where p.cveproducto = " & Val(txtClave) & _
        " order by e.Estilo, c.Corrida, cm.Combinacion, m.Marca, h.Horma, suela ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!cveproducto
        txtEstilo.Text = rs!cveestilo
        lblEstilo = rs!estilo
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!corrida
        txtCombinacion = rs!cvecombinacion
        lblCombinacion = rs!combinacion
        txtMarca = rs!cvemarca
        lblMarca = rs!marca
        txtHorma = rs!cvehorma
        lblHorma = rs!horma
        txtSuela = rs!cvesuela
        lblSuela = rs!suela
'        txtCliente = rs!cvecliente
'        lblCliente = rs!cliente
        'txtMaquilador.SetFocus
        muestraAsignacion
    Else
        MsgBox "Producto No encontrado", vbInformation, "Error"
        
        LimpiaObjetos
    End If
End Sub
'Private Sub MuestraDatosMaq()
'    Dim rs As adodb.Recordset
'    Set rs = New adodb.Recordset
'
'    rs.Open "select cveMaquilador as clave, Maquilador as descripcion from  Maquiladoras  where cveMaquilador = " & Val(txtMaquilador.Text), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'
'        txtMaquilador.Text = rs!clave
'        lblMaquilador.Caption = rs!descripcion
'
'    Else
'        MsgBox "Maquiladora no valida", vbInformation, "Error"
'        sprAsignacion.MaxRows = 0
'        txtMaquilador.Text = ""
'        txtMaquilador.SetFocus
'    End If
'End Sub

Private Sub btnGuardar_Click()
    On Error GoTo errores
    Dim X As Double
    
    If txtClave = "" Then
        MsgBox "Tiene que seleccionar un producto valido", vbInformation, "Error"
        Exit Sub
    End If
    
    
    If sprAsignacion.MaxRows = 0 Then
        MsgBox "Tiene que asignaral menos un proceso", vbInformation, "Error"
        Exit Sub
    End If
    de.cn.BeginTrans

    Dim cveproceso, cveprocesoanterior, fechita
    
    If lblIndica <> "NUEVO" Then
        de.cn.Execute "DELETE FROM AsignacionProcesosProd where  cveproducto= " & txtClave & ""
        fechita = FechaServidor
    Else
        fechita = "20010101"
    End If
    
    For X = 1 To sprAsignacion.MaxRows
        sprAsignacion.Col = 1
        sprAsignacion.Row = X
        cveproceso = sprAsignacion.Text
        If cveproceso = "" Then
            MsgBox "Proceso Principal no valido", vbInformation, "Error"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        sprAsignacion.Col = 3
        cveprocesoanterior = sprAsignacion.Text
        If cveprocesoanterior = "" Then cveprocesoanterior = 0
        
        de.cn.Execute "insert into asignacionprocesosprod values (" & txtClave & "," & cveproceso & "," & cveprocesoanterior & ", '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '" & fechita & "')"
    Next X

    de.cn.CommitTrans
    MsgBox "Guardado Correctamente", vbInformation, "Control Calzado"
    LimpiaObjetos
    LlenaGrid
    txtClave_Validate False
    Exit Sub
    
errores:
    MsgBox Err.Description, vbCritical, "Control Calzado"
    de.cn.RollbackTrans
End Sub

Private Sub btnNuevo_Click()
    'LimpiaObjetos
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    txtClave_Validate False
End Sub

Private Sub Form_Load()
    On Error GoTo error
    
    LlenaGrid

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Function buscarenGrid(ByVal Valor As String, ByVal Row As Long)
    Dim X, encontrado
    encontrado = 0
    sprAsignacion.Col = 1
    For X = 1 To sprAsignacion.MaxRows
        If Row <> X Then
            sprAsignacion.Row = X
            If Valor = sprAsignacion.Text Then
                encontrado = 1
                Exit For
            End If
        End If
        
    Next X
    buscarenGrid = encontrado
    
End Function

Private Sub sprAsignacion_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
    On Error GoTo error
'    If Col = 5 Then
'    '    sprAsignacion.InsertRows Row + 1, 1
'        sprAsignacion.MaxRows = sprAsignacion.MaxRows + 1
'        sprAsignacion.SetActiveCell 1, Row + 1
'
'    End If
    
    
    If Col = 5 Then
        sprAsignacion.DeleteRows Row, 1
        sprAsignacion.MaxRows = sprAsignacion.MaxRows - 1
    
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprAsignacion_Change(ByVal Col As Long, ByVal Row As Long)
'    On Error GoTo error
'    Dim rsBus As ADODB.Recordset
'    Set rsBus = New ADODB.Recordset
'    Dim ret
'    If Col = 1 Then
'        sprAsignacion.Col = 1
'        sprAsignacion.Row = Row
'        If sprAsignacion.Text = "" Then Exit Sub
'        ret = buscarenGrid(sprAsignacion.Text, Row)
'        If ret = 1 Then
'
'            MsgBox "Este proceso ya fue asignado", vbInformation, "Error"
'            sprAsignacion.Col = 1
'            sprAsignacion.Row = Row
'            sprAsignacion.Text = ""
'            Exit Sub
'        End If
'        sprAsignacion.Col = 1
'        sprAsignacion.Row = Row
'        rsBus.Open "Select * from procesosProd where cveproceso= " & sprAsignacion.Text & "", de.cn, adOpenKeyset, adLockReadOnly
'        sprAsignacion.Col = 2
'        sprAsignacion.Text = rsBus!proceso
'
'    End If
'
'    If Col = 3 Then
'        sprAsignacion.Col = 3
'        sprAsignacion.Row = Row
'        If sprAsignacion.Text = "" Or sprAsignacion.Text = "0" Then Exit Sub
'        rsBus.Open "Select * from procesosProd where cveproceso= " & sprAsignacion.Text & "", de.cn, adOpenKeyset, adLockReadOnly
'        sprAsignacion.Col = 4
'        sprAsignacion.Text = rsBus!proceso
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprAsignacion_KeyDown(KeyCode As Integer, Shift As Integer)
''''    On Error GoTo error
''''    Dim ret
''''    If KeyCode = 13 Then
''''        If sprAsignacion.ActiveCol = 1 Or sprAsignacion.ActiveCol = 3 Then
''''            sprAsignacion.Col = sprAsignacion.ActiveCol
''''            sprAsignacion.Row = sprAsignacion.ActiveRow
''''            If sprAsignacion.Text = "" Then
''''                Dim rsBus As ADODB.Recordset
''''                Set rsBus = New ADODB.Recordset
''''                varAyudaCatalogo = "ProcesosProd"
''''                varcveAyuda = ""
''''                frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
''''                If varcveAyuda = "" Then Exit Sub
''''
''''
''''                sprAsignacion.Text = varcveAyuda
''''                rsBus.Open "Select * from procesosProd where cveproceso= " & sprAsignacion.Text & "", de.cn, adOpenKeyset, adLockReadOnly
''''                sprAsignacion.Col = sprAsignacion.Col + 1
''''                sprAsignacion.Text = rsBus!proceso
''''
''''                Exit Sub
''''            End If
''''        End If
''''    End If
''''    Exit Sub
''''
''''error:
''''    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    sprDet.Col = 1
    sprDet.Row = Row
    txtClave = sprDet.Text
    txtClave_Validate True
End Sub

Private Sub txtClave_Change()
    LlenaGrid2
    txtEstilo.Text = ""
    txtCorrida = ""
    txtCombinacion = ""
    txtMarca = ""
    txtHorma = ""
    txtSuela = ""
'    txtCliente = ""
    'txtObservaciones = ""
    sprAsignacion.MaxRows = 0

End Sub

Private Sub LimpiaObjetos()
    txtClave.Text = "0"
    txtEstilo.Text = ""
    txtCorrida = ""
    txtCombinacion = ""
    txtMarca = ""
    txtHorma = ""
    txtSuela = ""
    'txtCliente = ""
    'txtObservaciones = ""
    sprAsignacion.MaxRows = 0
    
    txtProceso = ""
    txtProcesoAnterior = ""
    LlenaGrid
    lblIndica.Caption = "NUEVO"
    'txtClave.SetFocus
    sprAsignacion.SetFocus
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
'            varAyudaCatalogo = "Productos"
'            varcveAyuda = ""
'            frmAyudaCatalogos.Show 1
'            txtClave = varcveAyuda
            varProductoAyuda = 0
            frmAyudaProductos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
            If varProductoAyuda > 0 Then txtClave = varProductoAyuda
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
    txtClave = "0" 'POR AHORITA LO MANEJO CON EL PRODUCTO 0 E DECIR EN GENERAL PARA TODOS
    If Trim(txtClave) = "" Then Exit Sub

    MuestraDatosProd
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub txtMaquilador_Change()
'
'
'    sprAsignacion.MaxRows = 0
'    LlenaGrid2
'
'
'End Sub

'Private Sub txtMaquilador_KeyPress(KeyAscii As Integer)
'On Error GoTo error
'    If KeyAscii = 13 Then
'        If Trim(txtMaquilador) = "" Then
'            varAyudaCatalogo = "Maquiladoras"
'            varcveAyuda = ""
'            frmAyudaCatalogos.Show 1
'            txtMaquilador = varcveAyuda
'        End If
'
'        txtMaquilador_Validate True
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub muestraAsignacion()
    On Error GoTo error
    Dim X As Double
    
    'aqui tengo que checar si es nuevo registro si no para mostrar el dato
    Dim rsAsignacion As ADODB.Recordset
    Set rsAsignacion = New ADODB.Recordset
    'rsAsignacion.Open "select * from asignacionProcesosProd where  cveProducto= " & txtClave & " ORDER BY CVEPROCESO,CVEPROCESOANTERIOR", de.cn, adOpenKeyset, adLockPessimistic
    
    rsAsignacion.Open "select a.cveproducto, p.cveProceso, p.Proceso, isnull(pa.cveProceso, 0) as cveProcesoAnt, isnull(pa.Proceso , '') as ProcesoAnt " & _
        "from asignacionprocesosprod a " & _
        "inner join procesosprod p on a.cveproceso = p.cveProceso " & _
        "left join ProcesosProd pa on a.cveProcesoAnterior = pa.cveproceso " & _
        "order by  CVEPROCESO,CVEPROCESOANTERIOR", de.cn, adOpenKeyset, adLockReadOnly

    If rsAsignacion.RecordCount > 0 Then
        With sprAsignacion
            lblIndica = "EDITAR"
            .MaxRows = 0
            .MaxRows = rsAsignacion.RecordCount
            For X = 1 To rsAsignacion.RecordCount
                .Row = X
                .Col = 1: .Text = rsAsignacion!cveproceso
                '.SetActiveCell 1, x
                'sprAsignacion_Change 1, x
                .Col = 2: .Text = rsAsignacion!proceso
                .Col = 3: .Text = rsAsignacion!cveprocesoant
                '.SetActiveCell 3, x
                'sprAsignacion_Change 3, x
                .Col = 4: .Text = rsAsignacion!procesoant
                
                rsAsignacion.MoveNext
            Next X
            
            .SetFocus
        End With
    Else
        lblIndica = "NUEVO"
        sprAsignacion.MaxRows = 0
        sprAsignacion.MaxRows = 1
        sprAsignacion.SetFocus
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProceso_Change()
    lblProceso = ""
End Sub

Private Sub txtProceso_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProceso) = "" Then
            varAyudaCatalogo = "ProcesosProd"
            frmAyudaCatalogos.Show 1
            txtProceso = varcveAyuda
        End If
        
        txtProceso_Validate True
        If Trim(txtProceso) <> "" Then txtProcesoAnterior.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProceso_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProceso) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "Select * from procesosprod where cveproceso = " & Val(txtProceso), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProceso = rs!cveproceso
        lblProceso = rs!proceso
    Else
        MsgBox "No existe proceso con la clave indicada.", vbCritical, "Mensaje"
        txtProceso = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProcesoAnterior_Change()
    lblProcesoAnterior = ""
End Sub

Private Sub txtProcesoAnterior_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProcesoAnterior) = "" Then
            varAyudaCatalogo = "ProcesosProd"
            frmAyudaCatalogos.Show 1
            txtProcesoAnterior = varcveAyuda
        End If
        
        txtProcesoAnterior_Validate True
        If Trim(txtProcesoAnterior) <> "" Then btnAgregar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProcesoAnterior_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProcesoAnterior) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "Select * from procesosprod where cveproceso = " & Val(txtProcesoAnterior), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProcesoAnterior = rs!cveproceso
        lblProcesoAnterior = rs!proceso
    Else
        MsgBox "No existe proceso con la clave indicada.", vbCritical, "Mensaje"
        txtProcesoAnterior = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
