VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmDeptosProd 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00BF6624&
   Caption         =   "Departamentos de producción"
   ClientHeight    =   4215
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9795
   LinkTopic       =   "Form1"
   ScaleHeight     =   4215
   ScaleWidth      =   9795
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3045
      MaskColor       =   &H80000013&
      Picture         =   "frmDeptosProd.frx":0000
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
      Left            =   750
      Picture         =   "frmDeptosProd.frx":08CA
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
      Left            =   1515
      Picture         =   "frmDeptosProd.frx":1194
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
      Left            =   2280
      MaskColor       =   &H80000013&
      Picture         =   "frmDeptosProd.frx":1A5E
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
      Picture         =   "frmDeptosProd.frx":2328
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
      Picture         =   "frmDeptosProd.frx":27B1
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
      Picture         =   "frmDeptosProd.frx":2CCC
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
      Picture         =   "frmDeptosProd.frx":32B7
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
      Picture         =   "frmDeptosProd.frx":3714
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmDeptosProd.frx":3FDE
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmDeptosProd.frx":48A8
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
      Picture         =   "frmDeptosProd.frx":5172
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
      SpreadDesigner  =   "frmDeptosProd.frx":5A3C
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
Attribute VB_Name = "frmDeptosProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvedepartamento as clave, Departamento as descripcion from  DeptosProd  where cveDepartamento = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!clave
        txtDescripcion.Text = rs!Descripcion
        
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
    
    If varFiltraGrid Then If Trim(txtDescripcion) <> "" Then varFiltro = "where departamento like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select cvedepartamento as clave, Departamento as descripcion from  DeptosProd  " & varFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!clave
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
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo + vbDefaultButton2, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    rsBuscar.Open "Select * from DeptosProd where cveDepartamento = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    If rsBuscar!cvedepartamento = 0 Then
       MsgBox "No se puede elimar el registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    

    
'    ''checo que no se este utilisando en ciudades
'    rsBuscar.Open "select * from ciudades where estado = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
'    If rsBuscar.RecordCount > 0 Then
'        MsgBox "El registro está siendo utilizado actualmente por lo que no se permite eliminar", vbExclamation, "Mensaje"
'        Exit Sub
'    End If
  
    de.cn.Execute "delete DeptosProd where cveDepartamento = " & Val(Trim(txtClave))
    
    rsNavega.Requery
    
    limpiaObjetos
    MuestraDatos
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error

    varAyudaCatalogo = "DeptosProd"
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
   
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cvedepartamento as clave, Departamento as descripcion from  DeptosProd  where upper(departamento) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtDescripcion.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cvedepartamento), 0) + 1 as claveNueva from deptosprod", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert deptosprod values (" & rsBuscar!clavenueva & ",  '" & Trim(txtDescripcion) & "',0, '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101')"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "No se permite modificar la clave 0. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
       
        
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EN ALGUNA PARTE EL DEPARTAMENTO
'        rsBuscar.Open "Select * from PRODUCTOS where  = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
'        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO NO DEJAR MODIFICAR
'            MsgBox "Este registro esta siendo usado actualmente por lo que no es posible modificarlo", vbExclamation, "Mensaje"
'            de.cn.RollbackTrans
'            Exit Sub
'        End If
'        rsBuscar.Close
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select cvedepartamento as clave, Departamento as descripcion from  DeptosProd  where upper(departamento) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
      '   SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        de.cn.Execute "update Deptosprod set Departamento = '" & txtDescripcion & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where cvedepartamento = " & Trim(txtClave)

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
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    
    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cveDepartamento as clave, departamento as descripcion from DeptosProd "
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de Departamentos"
        .lblFecImp = Date + Time
'        .lblCampo3 = "Departamento"
        
        .Show
    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
     On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open " select cvedepartamento as clave, Departamento as descripcion from  DeptosProd ", de.cn, adOpenKeyset, adLockReadOnly
    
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
    With sprDet
        If .MaxRows > 0 Then
            .Row = Row
            .Col = 1
            txtClave = Val(.Text)
            txtClave_Validate True
        End If
    End With
End Sub

Private Sub txtClave_Change()
     limpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "DeptosProd"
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
     If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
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

