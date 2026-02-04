VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCatTipoGastosCosteo 
   BackColor       =   &H00BF6624&
   Caption         =   "Catálogo de tipos de gastos para costeo"
   ClientHeight    =   4200
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10050
   LinkTopic       =   "Form1"
   ScaleHeight     =   4200
   ScaleWidth      =   10050
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3270
      MaskColor       =   &H80000013&
      Picture         =   "frmCatTipoGastosCosteo.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   2850
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   975
      Picture         =   "frmCatTipoGastosCosteo.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   2850
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1740
      Picture         =   "frmCatTipoGastosCosteo.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   2850
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2505
      MaskColor       =   &H80000013&
      Picture         =   "frmCatTipoGastosCosteo.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   2850
      Width           =   760
   End
   Begin VB.TextBox txtClave 
      Height          =   320
      Left            =   930
      TabIndex        =   8
      Top             =   1275
      Width           =   840
   End
   Begin VB.TextBox txtDescripcion 
      Height          =   320
      Left            =   1380
      TabIndex        =   7
      Top             =   1725
      Width           =   3000
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmCatTipoGastosCosteo.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmCatTipoGastosCosteo.frx":27B1
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmCatTipoGastosCosteo.frx":2CCC
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmCatTipoGastosCosteo.frx":32B7
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmCatTipoGastosCosteo.frx":3714
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmCatTipoGastosCosteo.frx":3FDE
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmCatTipoGastosCosteo.frx":48A8
      Style           =   1  'Graphical
      TabIndex        =   1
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
      Picture         =   "frmCatTipoGastosCosteo.frx":5172
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2490
      Left            =   5160
      TabIndex        =   9
      Top             =   1125
      Width           =   4065
      _Version        =   524288
      _ExtentX        =   7170
      _ExtentY        =   4392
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
      SpreadDesigner  =   "frmCatTipoGastosCosteo.frx":5A3C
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
      TabIndex        =   12
      Top             =   1320
      Width           =   735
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
      TabIndex        =   11
      Top             =   1770
      Width           =   1095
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
      TabIndex        =   10
      Top             =   1275
      Width           =   1935
   End
End
Attribute VB_Name = "frmCatTipoGastosCosteo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As adodb.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean

Private Sub LlenaGrid()
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    If varFiltraGrid Then If Trim(txtDescripcion) <> "" Then varFiltro = " where TipoGasto like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select cveTipoGasto as clave, TipoGasto as descripcion from TiposdeGastos " & varFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
    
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
    LlenaGrid
    lblIndica.Caption = "NUEVO"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cveTipoGasto as clave, TipoGasto as descripcion from TiposdeGastos"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de tipo de gastos para costeo"
        .lblFecImp = Date + Time
        .Show
    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtClave) = 0 Then MsgBox "La clave cero es reservada para el sistema, no se permite eliminarla. Proceso cancelado": Exit Sub
    
    Dim varResp As Integer
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "Select * from TiposdeGastos where cveTipoGasto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from gastoscosteopt where tipodegasto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    
    de.cn.Execute "delete TiposdeGastos where cveTipoGasto = " & Val(Trim(txtClave))
    
    rsNavega.Requery
    
    LlenaGrid
    btnNuevo_Click
    
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error

    varAyudaCatalogo = "TipodeGastos"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = "" Then Exit Sub
    txtClave = varcveAyuda
    MuestraDatos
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
    limpiaObjetos
    txtDescripcion.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    'On Error GoTo error
    Dim varTrans As Boolean
    'Dim varClaveCap As Double
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    varTrans = False

    
    If Trim(txtDescripcion.Text) = "" Then
        MsgBox "Debe capturar la descripción", vbExclamation, "Mensaje"
        txtDescripcion.SetFocus
        Exit Sub
    End If
    If Trim(txtClave) = "900" Or Trim(txtClave) = "901" Or Trim(txtClave) = "902" Then
        MsgBox "Este concepto no puede ser modificado", vbExclamation, "Mensaje"
        txtDescripcion.SetFocus
        Exit Sub
    End If
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cveTipoGasto as clave, TipoGasto as descripcion from TiposdeGastos where upper(TipoGasto) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtDescripcion.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cveTipoGasto), 0) + 1 as claveNueva from TiposdeGastos WHERE CVETIPOGASTO<900", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert TiposdeGastos values (" & rsBuscar!clavenueva & ", '" & Trim(txtDescripcion) & "'," & varUsuario & ",'" & FechaYHoraServidor & "',0,'" & FechaYHoraServidor & "',0,1)"
        'AQUI CHECA QUE SI NO EXISTEN LOS GASTOS FIJOS LOS INSERTA
        rsBuscar.Close
        rsBuscar.Open "select * from TiposdeGastos WHERE CVETIPOGASTO>=900", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount = 0 Then
            MsgBox "Se agregaran los gastos fijos al Catalogo", vbInformation, "CCalzado"
            de.cn.Execute "insert TiposdeGastos values (900, 'Materiales Directos',0,'" & FechaYHoraServidor & "',0,'" & FechaYHoraServidor & "',0,1)"
            de.cn.Execute "insert TiposdeGastos values (901, 'Complementos',0,'" & FechaYHoraServidor & "',0,'" & FechaYHoraServidor & "',0,1)"
            de.cn.Execute "insert TiposdeGastos values (902, 'Mano de Obra Directa',0,'" & FechaYHoraServidor & "',0,'" & FechaYHoraServidor & "',0,1)"
        End If
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE ESTADOS
        
        rsBuscar.Open "Select * from mobra where fraccion = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente por lo que no es posible modificarlo", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select TipoGasto from TiposdeGastos where cveTipoGasto <> " & Val(txtClave) & " and TipoGasto = '" & Trim(txtDescripcion) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        de.cn.Execute "update TiposdeGastos set TipoGasto = '" & txtDescripcion & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where cveCombinacion = " & Trim(txtClave)
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro MODIFICADO con éxito", vbInformation, "Mensaje"
    End If
    
    rsNavega.Requery
    rsNavega.MoveLast
    LlenaGrid
    btnNuevo_Click
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"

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
    Set rsNavega = New adodb.Recordset
    
    rsNavega.Open "select cveTipoGasto as clave from TiposdeGastos order by cveTipoGasto", de.cn, adOpenKeyset, adLockReadOnly
    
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
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select cveTipoGasto as clave, TipoGasto as descripcion from TiposdeGastos where cveTipoGasto = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!Clave
        txtDescripcion.Text = rs!Descripcion
        
        rsNavega.Requery
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Height = Me.Height - 2200
    sprDet.Width = Me.Width - 5700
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
            rsNavega.Find "clave = " & Val(.Text)
            txtClave_Validate True
            
            varLlenaGrid = False
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_GotFocus()
    limpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "TiposdeGastos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtClave = varcveAyuda
        End If
    
        txtClave_Validate True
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
    If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
End Sub


