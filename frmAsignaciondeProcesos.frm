VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAsignaciondeProcesos 
   BackColor       =   &H00BF6624&
   Caption         =   "Plantillas de Procesos de Producción x Producto"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkGeneral 
      BackColor       =   &H8000000D&
      Caption         =   "Plantilla General"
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
      Height          =   240
      Left            =   300
      TabIndex        =   21
      Top             =   1950
      Width           =   3390
   End
   Begin VB.TextBox txtDescripcion 
      Height          =   315
      Left            =   1275
      TabIndex        =   1
      Top             =   1350
      Width           =   5415
   End
   Begin VB.CommandButton btnAgregar 
      Caption         =   "Agregar"
      Height          =   315
      Left            =   12675
      TabIndex        =   4
      Top             =   2400
      Width           =   1215
   End
   Begin VB.TextBox txtProceso 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   900
      MaxLength       =   8
      TabIndex        =   2
      Top             =   2475
      Width           =   615
   End
   Begin VB.TextBox txtProcesoAnterior 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   6825
      MaxLength       =   4
      TabIndex        =   3
      Top             =   2475
      Width           =   690
   End
   Begin FPSpreadADO.fpSpread sprAsignacion 
      Height          =   6510
      Left            =   120
      TabIndex        =   6
      Top             =   2865
      Width           =   20175
      _Version        =   524288
      _ExtentX        =   35586
      _ExtentY        =   11483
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
      Height          =   320
      Left            =   825
      TabIndex        =   0
      Top             =   975
      Width           =   900
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmAsignaciondeProcesos.frx":0557
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4350
      Picture         =   "frmAsignaciondeProcesos.frx":09E0
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1425
      Picture         =   "frmAsignaciondeProcesos.frx":0EFB
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmAsignaciondeProcesos.frx":14E6
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmAsignaciondeProcesos.frx":1943
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2895
      MaskColor       =   &H8000000D&
      Picture         =   "frmAsignaciondeProcesos.frx":220D
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscaProducto 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   330
      Left            =   1800
      Picture         =   "frmAsignaciondeProcesos.frx":2AD7
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   960
      Width           =   495
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2070
      Left            =   12675
      TabIndex        =   20
      Top             =   150
      Width           =   7305
      _Version        =   524288
      _ExtentX        =   12885
      _ExtentY        =   3651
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
      MaxCols         =   2
      MaxRows         =   1
      SpreadDesigner  =   "frmAsignaciondeProcesos.frx":2DA7
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripcion:"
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
      Left            =   150
      TabIndex        =   19
      Top             =   1425
      Width           =   1110
   End
   Begin VB.Label lblProceso 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   1575
      TabIndex        =   18
      Top             =   2550
      Width           =   3585
   End
   Begin VB.Label lblProcesoAnterior 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   7575
      TabIndex        =   17
      Top             =   2550
      Width           =   3960
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso:"
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   150
      TabIndex        =   16
      Top             =   2520
      Width           =   660
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso anterior:"
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   5625
      TabIndex        =   15
      Top             =   2520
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
      TabIndex        =   13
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
      TabIndex        =   12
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
    
    rs.Open "select * from EncPlantilladeAsignacionProcesosProd  order by CvePlantilla", de.cn, adOpenKeyset, adLockPessimistic
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cveplantilla
                .Col = 2: .Text = rs!Descripcion
                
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

    rs.Open "select * from EncPlantilladeAsignacionProcesosProd where DESCRIPCION like'%" & Trim(txtDescripcion) & "%' order by CVEPLANTILLA", de.cn, adOpenKeyset, adLockPessimistic
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cveplantilla
                .Col = 2: .Text = rs!Descripcion
                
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

'DEBO BUSCAR QUE EL PROCESO NO SE REPITA
Dim x
For x = 1 To sprAsignacion.MaxRows
    sprAsignacion.Col = 1
    sprAsignacion.Row = x
    If sprAsignacion.Text = txtProceso Then
        MsgBox "Proceso ya asignado. R E V I S E !!", vbInformation
        txtProceso.SetFocus
        Exit Sub
        
    End If

Next x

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
    txtProceso = ""
    txtProcesoAnterior = ""
    lblProceso = ""
    lblProcesoAnterior = ""
    txtProceso.SetFocus
End Sub

Private Sub btnBorrar_Click()
'    On Error GoTo error
'    Dim resp
'    Dim fechita
'
'    resp = MsgBox("Esta seguro de Eliminar?? ", vbYesNo, "Control Calzado")
'    If resp = vbYes Then
'        If lblIndica <> "NUEVO" Then
'            De.cn.Execute "DELETE FROM AsignacionProcesosProd where  cveproducto= " & txtClave & ""
'            fechita = FechaServidor
'            MsgBox "Eliminado correctamente", vbInformation, "Control Calzado"
'            LimpiaObjetos
'        Else
'            MsgBox "Seleccione Primero un producto ", vbInformation, "Control Calzado"
'
'        End If
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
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

    varAyudaCatalogo = "Plantillas"

    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = 0 Then Exit Sub
    txtClave = varcveAyuda
    MuestraDatosProd
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub MuestraDatosProd()
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select p.cveProducto, e.cveEstilo, e.estilo, c.cvecorrida, c.corrida, cm.cvecombinacion, cm.combinacion, m.cvemarca, m.marca, h.cvehorma, h.horma, cte.cvecliente, isnull(suela.cvematerial, 0) as cveSuela, isnull(suela.material, '') as Suela, cte.cliente, p.observaciones, p.descontinuado, p.consumosliberados, pSATG.cveproductosat as cveProdSATGeneral, pSATG.productosat as ProdSATGeneral, isnull(pSATE.cveproductoSAT, '') as cveProdSATEsp, isnull(pSATE.productoSAT, '') as ProdSATEsp, usat.cveunidadsat, usat.unidadsat, p.rutafoto, p.rutafichatecnica, p.ConsumosRevisados, p.fecconsrevisado, p.fecconsliberado " & _
'        "from productos p " & _
'        "inner join estilos e on p.estilo = e.cveEstilo " & _
'        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
'        "inner join Combinaciones cm on p.Combinacion = cm.cveCombinacion " & _
'        "inner join marcas m on p.marca = m.cvemarca " & _
'        "inner join hormas h on p.horma = h.cvehorma " & _
'        "inner join clientes cte on p.cliente = cte.cvecliente " & _
'        "left join consumosxpieza co on p.cveproducto = co.producto " & _
'        "left join (select * from materiales where suela = 1) suela on co.material = suela.cvematerial " & _
'        "inner join productossat pSATG on p.prodsatgeneral = psatG.cveProductoSAT " & _
'        "left join productossat pSATE on p.prodsatespecifica = psatE.cveProductoSAT " & _
'        "inner join unidadesSAT uSAT on p.unidadSAT = uSAT.cveunidadSAT " & _
'        "where p.cveproducto = " & Val(txtClave) & _
'        " order by e.Estilo, c.Corrida, cm.Combinacion, m.Marca, h.Horma, suela ", De.cn, adOpenKeyset, adLockReadOnly
        
'    If rs.RecordCount > 0 Then
'
'        txtClave.Text = rs!cveproducto
'        txtEstilo.Text = rs!cveestilo
'        lblEstilo = rs!estilo
'        txtCorrida = rs!cvecorrida
'        lblCorrida = rs!corrida
'        txtCombinacion = rs!cvecombinacion
'        lblCombinacion = rs!combinacion
'        txtMarca = rs!cvemarca
'        lblMarca = rs!marca
'        txtHorma = rs!cvehorma
'        lblHorma = rs!horma
'        txtSuela = rs!cvesuela
'        lblSuela = rs!suela
''        txtCliente = rs!cvecliente
''        lblCliente = rs!cliente
'        'txtMaquilador.SetFocus
        muestraAsignacion
'    Else
'        MsgBox "Producto No encontrado", vbInformation, "Error"
        
       ' LimpiaObjetos
   ' End If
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

Private Sub btnCopiar_Click()

End Sub

Private Sub btnGuardar_Click()
    On Error GoTo errores
    Dim x As Double
    
    If txtClave = "" Then
        MsgBox "NO HAY NUMERO DE PLANTILLA", vbInformation, "Error"
        Exit Sub
    End If
    
    
    If sprAsignacion.MaxRows = 0 Then
        MsgBox "Tiene que asignaral menos un proceso", vbInformation, "Error"
        Exit Sub
    End If
  

    Dim cveproceso, cveprocesoanterior, fechita
    'DEBO VALIDAR QUE LA PLANTILLA NO ESTE EN USO O HAYA PRODUCTOS QUE LA ESTEN USANDO A MEDIAS
            
        
    'ANTES DE GUARDAR DEBO CHECAR QUE LA PLANTILLA TENGA EL PROCESO FINALIZADOR GENERAL
    
    Dim RsFinGen As ADODB.Recordset
    Dim fingen
    Set RsFinGen = New ADODB.Recordset
    RsFinGen.Open "Select * from procesosprod where finalizadorgeneral=1", de.cn, adOpenKeyset, adLockReadOnly
    If RsFinGen.RecordCount > 0 Then
        fingen = RsFinGen!cveproceso
    Else
        MsgBox "NO existe un proceso marcado como FINALIZADOR GENERAL DE PRODUCCION. No puede grabar!!", vbCritical, "Error"
        RsFinGen.Close
        Exit Sub
    End If
        RsFinGen.Close
    
    'ahora voy a revisar si el proceso finalizador esta en la lista
    Dim varSiPF As Boolean
    varSiPF = False
For x = 1 To sprAsignacion.MaxRows
    sprAsignacion.Col = 1
    sprAsignacion.Row = x
    If CInt(sprAsignacion.Text) = fingen Then
        varSiPF = True
        Exit For
        
    End If

Next x
    If varSiPF = False Then
        MsgBox "NO agrego el proceso FINALIZADOR GENERAL DE PRODUCCION. No puede grabar!!", vbCritical, "Error"
        Exit Sub
    End If
    
    'si esta marcada como plantilla general debe revisar que no exista otra plantilla como general
    If chkGeneral = 1 Then
        Dim rsbusplan As ADODB.Recordset
        Set rsbusplan = New ADODB.Recordset
        rsbusplan.Open "Select * from encplantilladeasignacionprocesosprod where general=1", de.cn, adOpenKeyset, adLockReadOnly
        If rsbusplan.RecordCount > 0 Then
            If rsbusplan!cveplantilla <> CInt(Trim(txtClave)) Then
                MsgBox "La plantilla numero " & rsbusplan!cveplantilla & " ya esta marcada como general. no puede continuar!!"
                rsbusplan.Close
                Exit Sub
            End If
            
        End If
        rsbusplan.Close
    End If
    
      de.cn.BeginTrans
    If lblIndica <> "NUEVO" Then
        'AQUI LA VALIDACION DE QUE NO ESTEN PRODUCTOS CON ESTA PLANTILLA A MEDIAS
        Dim RsValidaPlantilla As ADODB.Recordset
        Set RsValidaPlantilla = New ADODB.Recordset
        RsValidaPlantilla.Open "select * from vwLotesNoFinalizados where cveplantilla= " & txtClave & "", de.cn, adOpenKeyset, adLockReadOnly
        If RsValidaPlantilla.RecordCount > 0 Then
            MsgBox "Existen " & RsValidaPlantilla.RecordCount & " Lotes sin finalizar en produccion. No puede modificar la Plantilla de Procesos", vbCritical, "Error"
            RsValidaPlantilla.Close
            de.cn.RollbackTrans
            Exit Sub
        
        End If
        RsValidaPlantilla.Close
        
        de.cn.Execute "DELETE FROM detPlantillaDEAsignacionProcesosProd where  cvepLANTILLA= " & txtClave & ""
        fechita = FechaServidor
        de.cn.Execute "update encplantilladeasignacionprocesosprod set descripcion= '" & txtDescripcion & "',general=" & chkGeneral.Value & ",usuariomod=" & varUsuario & ", fechamod='" & FechaYHoraServidor & "' WHERE cvepLANTILLA= " & txtClave & ""
        
    Else
        fechita = "20010101"
        de.cn.Execute "insert into encplantilladeasignacioNprocesosprod values ( " & txtClave & ",'" & txtDescripcion & "'," & chkGeneral.Value & "," & varUsuario & ", '" & FechaYHoraServidor & "','','" & fechita & "')"
        
    End If
    
    For x = 1 To sprAsignacion.MaxRows
        sprAsignacion.Col = 1
        sprAsignacion.Row = x
        cveproceso = sprAsignacion.Text
        If cveproceso = "" Then
            MsgBox "Proceso Principal no valido", vbInformation, "Error"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        sprAsignacion.Col = 3
        cveprocesoanterior = sprAsignacion.Text
        If cveprocesoanterior = "" Then cveprocesoanterior = 0
        
        de.cn.Execute "insert into deTplantilladeasignacionprocesosprod values (" & txtClave & "," & cveproceso & "," & cveprocesoanterior & ")"
    Next x

    de.cn.CommitTrans
    MsgBox "Guardado Correctamente", vbInformation, "Control Calzado"
    limpiaObjetos
    LlenaGrid
    txtClave_Validate False
    Exit Sub
    
errores:
    MsgBox Err.Description, vbCritical, "Control Calzado"
    de.cn.RollbackTrans
End Sub

Private Sub btnMostrar_Click()

End Sub

Private Sub btnNuevo_Click()
    limpiaObjetos
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    'txtClave_Validate False
End Sub

Private Sub Form_Load()
    On Error GoTo error
    
    LlenaGrid

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Function buscarenGrid(ByVal Valor As String, ByVal Row As Long)
    Dim x, encontrado
    encontrado = 0
    sprAsignacion.Col = 1
    For x = 1 To sprAsignacion.MaxRows
        If Row <> x Then
            sprAsignacion.Row = x
            If Valor = sprAsignacion.Text Then
                encontrado = 1
                Exit For
            End If
        End If
        
    Next x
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
    'llenaGrid2
    
'    txtCliente = ""
    'txtObservaciones = ""
'    sprAsignacion.MaxRows = 0
'    lblIndica = "NUEVO"
'    txtDescripcion = ""
'    txtProceso = ""
'    lblProceso = ""
'    txtProcesoAnterior = ""
'    lblProcesoAnterior = ""
'LimpiaObjetos
    

End Sub

Private Sub limpiaObjetos()
    txtClave.Text = ""
    
    'txtCliente = ""
    'txtObservaciones = ""
    sprAsignacion.MaxRows = 0
    txtDescripcion = ""
    txtProceso = ""
    txtProcesoAnterior = ""
    chkGeneral = 0
    LlenaGrid
    lblIndica.Caption = "NUEVO"
    'txtClave.SetFocus
    sprAsignacion.SetFocus
    
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then

    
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
    'txtClave = "0" 'POR AHORITA LO MANEJO CON EL PRODUCTO 0 E DECIR EN GENERAL PARA TODOS
    If Trim(txtClave) = "" Then
        lblIndica = "NUEVO"
        txtDescripcion = ""
        chkGeneral = 0
        txtProceso = ""
        lblProceso = ""
        txtProcesoAnterior = ""
        lblProcesoAnterior = ""
        sprAsignacion.MaxRows = 0
        
        Exit Sub
    Else
        MuestraDatosProd
    End If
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
    Dim x As Double
    
    'aqui tengo que checar si es nuevo registro si no para mostrar el dato
    Dim rsasignacion As ADODB.Recordset
    Set rsasignacion = New ADODB.Recordset
    'rsAsignacion.Open "select * from asignacionProcesosProd where  cveProducto= " & txtClave & " ORDER BY CVEPROCESO,CVEPROCESOANTERIOR", de.cn, adOpenKeyset, adLockPessimistic
    
    rsasignacion.Open "select a.cveplantilla,enc.general,enc.descripcion, p.cveProceso, p.Proceso, isnull(pa.cveProceso, 0) as cveProcesoAnt, isnull(pa.Proceso , '') as ProcesoAnt " & _
        "from detplantilladeasignacionprocesosprod a " & _
        "inner join encplantilladeasignacionprocesosprod enc on a.cveplantilla=enc.cvePlantilla " & _
        "inner join procesosprod p on a.cveproceso = p.cveProceso " & _
        "left join ProcesosProd pa on a.cveProcesoAnterior = pa.cveproceso " & _
        "where a.cveplantilla= " & txtClave & " order by  CVEPROCESO,CVEPROCESOANTERIOR", de.cn, adOpenKeyset, adLockReadOnly

    If rsasignacion.RecordCount > 0 Then
        txtClave = rsasignacion!cveplantilla
        txtDescripcion = rsasignacion!Descripcion
        chkGeneral = rsasignacion!General
        With sprAsignacion
            lblIndica = "EDITAR"
            .MaxRows = 0
            .MaxRows = rsasignacion.RecordCount
            For x = 1 To rsasignacion.RecordCount
                .Row = x
                .Col = 1: .Text = rsasignacion!cveproceso
                '.SetActiveCell 1, x
                'sprAsignacion_Change 1, x
                .Col = 2: .Text = rsasignacion!proceso
                .Col = 3: .Text = rsasignacion!cveprocesoant
                '.SetActiveCell 3, x
                'sprAsignacion_Change 3, x
                .Col = 4: .Text = rsasignacion!procesoant
                
                rsasignacion.MoveNext
            Next x
            
            .SetFocus
        End With
    Else
        lblIndica = "NUEVO"
        sprAsignacion.MaxRows = 0
        'sprAsignacion.MaxRows =
        sprAsignacion.SetFocus
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescripcion_Change()
LlenaGrid2
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtProceso.SetFocus
End If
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
