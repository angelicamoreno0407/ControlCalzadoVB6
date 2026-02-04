VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmBandasProd 
   BackColor       =   &H00BF6624&
   Caption         =   "Bandas de producción"
   ClientHeight    =   5745
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14100
   LinkTopic       =   "Form1"
   ScaleHeight     =   5745
   ScaleWidth      =   14100
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox ChkPagMaq 
      BackColor       =   &H00BF6624&
      Caption         =   "Se Paga Maquila"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   225
      TabIndex        =   27
      ToolTipText     =   "Si esta suspendida no sera visible en la captura de avances"
      Top             =   4050
      Width           =   3165
   End
   Begin VB.CheckBox chkSuspendida 
      BackColor       =   &H00BF6624&
      Caption         =   "Banda Suspendida"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   225
      TabIndex        =   26
      ToolTipText     =   "Si esta suspendida no sera visible en la captura de avances"
      Top             =   3375
      Width           =   3165
   End
   Begin VB.CommandButton btnBuscaMaquilado 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   1920
      Picture         =   "frmBandasprod.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   2640
      Width           =   495
   End
   Begin VB.TextBox txtMaquilador 
      Height          =   320
      Left            =   1200
      TabIndex        =   22
      Top             =   2640
      Width           =   615
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3120
      MaskColor       =   &H80000013&
      Picture         =   "frmBandasprod.frx":02D0
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   4740
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   825
      Picture         =   "frmBandasprod.frx":0B9A
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   4740
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1590
      Picture         =   "frmBandasprod.frx":1464
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   4740
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2355
      MaskColor       =   &H80000013&
      Picture         =   "frmBandasprod.frx":1D2E
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   4740
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2880
      MaskColor       =   &H8000000D&
      Picture         =   "frmBandasprod.frx":25F8
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmBandasprod.frx":2EC2
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmBandasprod.frx":378C
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtDepartamento 
      Height          =   320
      Left            =   1440
      TabIndex        =   1
      Top             =   2160
      Width           =   615
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmBandasprod.frx":4056
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmBandasprod.frx":4920
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmBandasprod.frx":4D7D
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmBandasprod.frx":5368
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmBandasprod.frx":5883
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtDescripcion 
      Height          =   320
      Left            =   1380
      TabIndex        =   0
      Top             =   1725
      Width           =   4920
   End
   Begin VB.TextBox txtClave 
      Height          =   320
      Left            =   930
      TabIndex        =   10
      Top             =   1275
      Width           =   840
   End
   Begin VB.CommandButton btnBuscaDepto 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2160
      Picture         =   "frmBandasprod.frx":5D0C
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2160
      Width           =   495
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2970
      Left            =   6600
      TabIndex        =   11
      Top             =   1080
      Width           =   7305
      _Version        =   524288
      _ExtentX        =   12885
      _ExtentY        =   5239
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
      SpreadDesigner  =   "frmBandasprod.frx":5FDC
   End
   Begin VB.Label lblMaquilador 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2640
      TabIndex        =   25
      Top             =   2700
      Width           =   3495
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Maquilador:"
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
      Height          =   255
      Left            =   120
      TabIndex        =   24
      Top             =   2730
      Width           =   1065
   End
   Begin VB.Label Label3 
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
      Height          =   255
      Left            =   240
      TabIndex        =   21
      Top             =   2640
      Width           =   645
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Departamento:"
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
      Height          =   255
      Left            =   165
      TabIndex        =   16
      Top             =   2250
      Width           =   1365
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
      Left            =   2100
      TabIndex        =   15
      Top             =   1275
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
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
      Left            =   165
      TabIndex        =   14
      Top             =   1770
      Width           =   1095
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
      Height          =   255
      Left            =   165
      TabIndex        =   13
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label lblDepartamento 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2760
      TabIndex        =   12
      Top             =   2220
      Width           =   3495
   End
End
Attribute VB_Name = "frmBandasProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    If varFiltraGrid Then If Trim(txtDescripcion) <> "" Then varFiltro = "where Banda like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select cveBandaProd as clave, Banda as descripcion from BandasProd " & varFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Clave
                .Col = 2: .Text = rs!Descripcion
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub limpiaObjetos()
    txtDescripcion.Text = ""
    txtDepartamento = ""
    lblDepartamento = ""
    txtMaquilador = ""
    lblMaquilador = ""
    chkSuspendida = 0
    ChkPagMaq = 0
    
    lblIndica.Caption = "NUEVO"
End Sub


Private Sub btnAnterior_Click()
    On Error GoTo error
    'lblIndica.Caption = ""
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
    
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. Banda cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtClave) = 0 Then MsgBox "La clave cero es reservada para el sistema, no se permite eliminarla. Banda cancelado": Exit Sub
    
    Dim varResp As Integer
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    rsBuscar.Open "Select * from BandasProd where cveBandaProd = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    
    If rsBuscar!cveBandaProd = 0 Then   ' la banda cero nunca se debe eliminar
       MsgBox "No se puede elimar el registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    ''checo que no se este utilisando en AvancesProd
    rsBuscar.Open "select * from AvancesProd where cveBandaProd = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en los avances por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    
    de.cn.Execute "delete BandasProd where cveBandaProd = " & Val(Trim(txtClave))
    
    rsNavega.Requery
    
    limpiaObjetos
    MuestraDatos
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscaDepto_Click()
    On Error GoTo error

    varAyudaCatalogo = "DeptosProd"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtDepartamento = varcveAyuda
    txtDepartamento_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBuscaMaquilado_Click()
    On Error GoTo error

    varAyudaCatalogo = "MaquilasProd"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtMaquilador = varcveAyuda
    txtMaquilador_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBuscar_Click()
     On Error GoTo error

    varAyudaCatalogo = "BandasProd"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = "" Then Exit Sub
    txtClave = varcveAyuda
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    Dim varTrans As Boolean
    'Dim varClaveCap As Double
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varTrans = False

    
    If Trim(txtDescripcion.Text) = "" Then MsgBox "Debe capturar la descripción", vbExclamation, "Mensaje": txtDescripcion.SetFocus: Exit Sub
    If Trim(txtDepartamento) = "" Then MsgBox "Indique el Departamento", vbCritical, "Mensaje": txtDepartamento.SetFocus: Exit Sub
    If Trim(txtMaquilador) = "" Then MsgBox "Indique el Maquilador", vbCritical, "Mensaje": txtMaquilador.SetFocus: Exit Sub
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cveBandaProd as clave, Banda as descripcion from BandasProd where upper(Banda) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtDescripcion.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cveBandaProd), 0) + 1 as claveNueva from BandasProd", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert BandasProd values (" & rsBuscar!clavenueva & ", '" & Trim(txtDescripcion) & "', " & Trim(txtDepartamento) & "," & Trim(txtMaquilador) & ", " & varUsuario & ", '" & FechaYHoraServidor & "', '', '20010101'," & chkSuspendida.Value & "," & ChkPagMaq.Value & " )"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "No se permite modificar la clave 0. Banda cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
'         VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE clientes
        
        '   valido si se estla usando en avances
        Dim bndUsado As Boolean
        bndUsado = False
        rsBuscar.Open "Select * from AvancesProd where cveBandaProd = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en Avances de Produccion, por lo que solo modificara la suspension", vbExclamation, "Mensaje"
            'de.cn.RollbackTrans
            'Exit Sub
            bndUsado = True
        End If
        rsBuscar.Close
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select Banda from BandasProd where cveBandaProd <> " & Val(txtClave) & " and Banda = '" & Trim(txtDescripcion) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        If bndUsado Then
            de.cn.Execute "update BandasProd set pagaMaquila=" & ChkPagMaq.Value & ", suspendido =" & chkSuspendida.Value & " where  cveBandaProd = " & Trim(txtClave)
        Else
        
            de.cn.Execute "update BandasProd set pagaMaquila=" & ChkPagMaq.Value & ",Banda = '" & txtDescripcion & "',  CVEDepartamento = " & Trim(txtDepartamento) & ",CVEMaquilador = " & Trim(txtMaquilador) & ", usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "' where cveBandaProd = " & Trim(txtClave)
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
    MsgBox "Banda cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error

    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cveBandaProd as clave, Banda as descripcion, e.Departamento " & _
            "from BandasProd c " & _
            "inner join DepTOSPROD e on c.CVEDepartamento = e.cveDepartamento"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de Bandas de Produccion"
        .lblFecImp = Date + Time
        '.lblCampo3 = "Banda"
        
        .Show
    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    varFiltraGrid = False
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
     On Error GoTo error
    
    txtClave = ""
    limpiaObjetos
    txtDescripcion.SetFocus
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

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveBandaProd as clave from BandasProd order by cveBandaProd", de.cn, adOpenKeyset, adLockReadOnly
    
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select suspendido,cveBandaProd as clave, Banda as descripcion, c.cveDepartamento as cveDepartamento, e.Departamento as DescripcionDepartamento,c.cveMaquilador,M.Maquilador,PagaMaquila  " & _
    "from BandasProd  c " & _
    "inner join Deptosprod e on c.cveDepartamento = e.cveDepartamento " & _
    "inner join Maquiladoras M on c.cveMaquilador = M.cveMaquilador Where cveBandaProd = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!Clave
        txtDescripcion.Text = rs!Descripcion
        txtDepartamento = rs!cvedepartamento
        lblDepartamento = rs!DescripcionDepartamento
        txtMaquilador = rs!cveMaquilador
        lblMaquilador = rs!maquilador
        If IsNull(rs!suspendido) Then chkSuspendida = 0 Else chkSuspendida = rs!suspendido
        If IsNull(rs!pagamaquila) Then ChkPagMaq = 0 Else ChkPagMaq = rs!pagamaquila
        
        
        rsNavega.Requery
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
End Sub

Private Sub Form_Resize()
    
    On Error Resume Next
    
    sprDet.Height = Me.Height - 2000
    sprDet.Width = Me.Width - 5000
    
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
            varAyudaCatalogo = "BandasProd"
            varcveAyuda = ""
            varAyudaFiltro = 0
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
    If Trim(txtClave) = "" Then Exit Sub
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescripcion_Change()
   If varLlenaGrid Then LlenaGrid
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then txtDepartamento.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
End Sub

Private Sub txtDepartamento_Change()
    lblDepartamento = ""
End Sub

Private Sub txtDepartamento_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtDepartamento) = "" Then
            varAyudaCatalogo = "DeptosProd"
            varcveAyuda = ""
            varAyudaFiltro = ""
            frmAyudaCatalogos.Show 1
            txtDepartamento = varcveAyuda
        End If
        
        txtDepartamento_Validate True
       txtMaquilador.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDepartamento_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtDepartamento) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveDepartamento as clave, Departamento as descripcion from DeptosProd where cveDepartamento = " & Val(txtDepartamento), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtDepartamento = rs!Clave
        lblDepartamento = rs!Descripcion
    Else
        MsgBox "No existe Departamento con esta clave", vbCritical, "Mensaje"
        txtDepartamento = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtMaquilador_Change()
lblMaquilador = ""
End Sub

Private Sub txtMaquilador_KeyPress(KeyAscii As Integer)
 On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMaquilador) = "" Then
            varAyudaCatalogo = "MaquilasProd"
            varcveAyuda = ""
            varAyudaFiltro = ""
            frmAyudaCatalogos.Show 1
            txtMaquilador = varcveAyuda
        End If
        
        txtMaquilador_Validate True
        btnGuardar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaquilador_Validate(Cancel As Boolean)
On Error GoTo error
    
    If Trim(txtMaquilador) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveMaquilador as clave, Maquilador as descripcion from Maquiladoras where cveMaquilador = " & Val(txtMaquilador), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMaquilador = rs!Clave
        lblMaquilador = rs!Descripcion
    Else
        MsgBox "No existe Maquiladora con esta clave", vbCritical, "Mensaje"
        txtMaquilador = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
