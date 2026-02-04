VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCiudades 
   BackColor       =   &H00BF6624&
   Caption         =   "Ciudades"
   ClientHeight    =   4170
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9780
   LinkTopic       =   "Form1"
   ScaleHeight     =   4170
   ScaleWidth      =   9780
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnBuscaPais 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   1545
      Picture         =   "frmCiudades.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2100
      Width           =   495
   End
   Begin VB.TextBox txtPais 
      Height          =   320
      Left            =   885
      TabIndex        =   1
      Top             =   2100
      Width           =   615
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3045
      MaskColor       =   &H80000013&
      Picture         =   "frmCiudades.frx":02D0
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   3225
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmCiudades.frx":0B9A
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3225
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1515
      Picture         =   "frmCiudades.frx":1464
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   3225
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2280
      MaskColor       =   &H80000013&
      Picture         =   "frmCiudades.frx":1D2E
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   3225
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2925
      MaskColor       =   &H8000000D&
      Picture         =   "frmCiudades.frx":25F8
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmCiudades.frx":2EC2
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmCiudades.frx":378C
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtEstado 
      Height          =   320
      Left            =   900
      TabIndex        =   3
      Top             =   2535
      Width           =   615
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmCiudades.frx":4056
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmCiudades.frx":4920
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmCiudades.frx":4D7D
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmCiudades.frx":5368
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmCiudades.frx":5883
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtDescripcion 
      Height          =   320
      Left            =   1380
      TabIndex        =   0
      Top             =   1725
      Width           =   3000
   End
   Begin VB.TextBox txtClave 
      Height          =   320
      Left            =   930
      TabIndex        =   16
      Top             =   1275
      Width           =   840
   End
   Begin VB.CommandButton btnBuscaEstado 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   1560
      Picture         =   "frmCiudades.frx":5D0C
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2535
      Width           =   495
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2715
      Left            =   5175
      TabIndex        =   17
      Top             =   1125
      Width           =   4065
      _Version        =   524288
      _ExtentX        =   7170
      _ExtentY        =   4789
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
      SpreadDesigner  =   "frmCiudades.frx":5FDC
   End
   Begin VB.Label lblPais 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2085
      TabIndex        =   24
      Top             =   2160
      Width           =   2895
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Pais:"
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
      Left            =   150
      TabIndex        =   23
      Top             =   2190
      Width           =   1125
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Estado:"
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
      TabIndex        =   22
      Top             =   2625
      Width           =   1125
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
      TabIndex        =   21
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
      TabIndex        =   20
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
      TabIndex        =   19
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label lblEstado 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2100
      TabIndex        =   18
      Top             =   2595
      Width           =   2895
   End
End
Attribute VB_Name = "frmCiudades"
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
    
    If varFiltraGrid Then If Trim(txtDescripcion) <> "" Then varFiltro = "where ciudad like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select cveCiudad as clave, Ciudad as descripcion from Ciudades " & varFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!clave
                .Col = 2: .Text = rs!descripcion
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub LimpiaObjetos()
    txtDescripcion.Text = ""
    txtEstado = ""
    lblEstado = ""
    lblIndica.Caption = "NUEVO"
End Sub


Private Sub btnAnterior_Click()
    On Error GoTo error
    'lblIndica.Caption = ""
    If rsNavega.RecordCount > 0 Then
        rsNavega.MovePrevious
        If rsNavega.BOF Then rsNavega.MoveFirst
        
        txtClave = rsNavega!clave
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
    
    rsBuscar.Open "Select * from Ciudades where cveCiudad = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    If rsBuscar!cveciudad = 0 Then
       MsgBox "No se puede elimar el registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    ''checo que no se este utilisando en ciudades
    rsBuscar.Open "select * from Clientes where ciudad = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    
    de.cn.Execute "delete ciudades where cveCiudad = " & Val(Trim(txtClave))
    
    rsNavega.Requery
    
    LimpiaObjetos
    MuestraDatos
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscaEstado_Click()
    On Error GoTo error

    varAyudaCatalogo = "Estados"
    If Trim(txtPais) = "" Then MsgBox "Indique el pais.", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    varAyudaFiltro = Val(txtPais)
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtEstado = varcveAyuda
    txtEstado_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub



Private Sub btnBuscaPais_Click()
    On Error GoTo error

    varAyudaCatalogo = "Paises"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtPais = varcveAyuda
    txtPais_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBuscar_Click()
     On Error GoTo error

    varAyudaCatalogo = "Estados"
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
    If Trim(txtEstado) = "" Then MsgBox "Indique el estado", vbCritical, "Mensaje": txtEstado.SetFocus: Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cveCiudad as clave, Ciudad as descripcion from Ciudades where upper(ciudad) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtDescripcion.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cveCiudad), 0) + 1 as claveNueva from ciudades", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert Ciudades values (" & rsBuscar!clavenueva & ", '" & Trim(txtDescripcion) & "', '" & Trim(txtEstado) & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101')"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "No se permite modificar la clave 0. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
'         VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE clientes
        rsBuscar.Open "Select * from clientes where ciudad = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en clientes, por lo que no es posible modificarlo", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        '   valido si se estla usando en proveedores
        rsBuscar.Open "Select * from proveedores where ciudad = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en proveedores, por lo que no es posible modificarlo", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select ciudad from ciudades where cveciudad <> " & Val(txtClave) & " and ciudad = '" & Trim(txtDescripcion) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        de.cn.Execute "update ciudades set ciudad = '" & txtDescripcion & "',  estado = '" & Trim(txtEstado) & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where cveCiudad = " & Trim(txtClave)
        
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



Private Sub btnImprimir_Click()
    On Error GoTo error

    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cveciudad as clave, ciudad as descripcion, e.estado " & _
            "from ciudades c " & _
            "inner join estados e on c.estado = e.cveestado"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        
        .lblTitulo = "Catálogo de Ciudades"
        .lblFecImp = FechaYHoraNormalServidor
        .lblCampo3 = "Ciudad"
        
        .Show
    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub btnMostrar_Click()
    varFiltraGrid = False
    LlenaGrid
End Sub

Private Sub btnNuevo_Click()
     On Error GoTo error
    
    txtClave = ""
    txtPais = 1
    
    LimpiaObjetos
    txtDescripcion.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveFirst
        txtClave = rsNavega!clave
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
        txtClave = rsNavega!clave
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
        txtClave = rsNavega!clave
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
    
    rsNavega.Open "select cveCiudad as clave from ciudades order by cveciudad", de.cn, adOpenKeyset, adLockReadOnly
    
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
    
    rs.Open "select cveciudad as clave, ciudad as descripcion, c.estado as cveestado, e.estado as DescripcionEstado " & _
    "from ciudades  c " & _
    "inner join estados e on c.estado = e.cveEstado " & _
    "Where cveciudad = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!clave
        txtDescripcion.Text = rs!descripcion
        txtEstado = rs!cveestado
        lblEstado = rs!DescripcionEstado
        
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
    LimpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Ciudades"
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
     If KeyAscii = 13 Then txtPais.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
End Sub

Private Sub txtEstado_Change()
    lblEstado = ""
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEstado) = "" Then
            If Trim(txtPais) = "" Then MsgBox "Indique el pais.", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
            varAyudaFiltro = Val(txtPais)
            varAyudaCatalogo = "Estados"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEstado = varcveAyuda
        End If
        
        txtEstado_Validate True
        btnGuardar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstado_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtEstado) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveestado as clave, estado as descripcion from estados where cveestado = " & Val(txtEstado), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstado = rs!clave
        lblEstado = rs!descripcion
    Else
        MsgBox "No existe estado con esta clave", vbCritical, "Mensaje"
        txtEstado = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPais_Change()
    lblPais = ""
    txtEstado = ""
End Sub

Private Sub txtPais_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtPais) = "" Then
            varAyudaCatalogo = "Paises"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtPais = varcveAyuda
        End If
        
        txtPais_Validate True
        If Trim(txtPais) <> "" Then txtEstado.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPais_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtPais) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvePais as clave, pais as descripcion from paises where cvepais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPais = rs!clave
        lblPais = rs!descripcion
        btnGuardar.SetFocus
    Else
        MsgBox "No existe pais con esta clave", vbCritical, "Mensaje"
        txtPais = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

