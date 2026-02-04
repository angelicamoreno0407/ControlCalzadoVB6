VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAlmacenes 
   BackColor       =   &H00BF6624&
   Caption         =   "Catálogo de almacenes"
   ClientHeight    =   6795
   ClientLeft      =   60
   ClientTop       =   420
   ClientWidth     =   10230
   LinkTopic       =   "Form1"
   ScaleHeight     =   6795
   ScaleWidth      =   10230
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkPredeterminado 
      BackColor       =   &H00BF6624&
      Caption         =   "Predeterminado"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   225
      TabIndex        =   24
      Top             =   2700
      Width           =   3315
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Clase Almacen"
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
      Height          =   2040
      Left            =   150
      TabIndex        =   19
      Top             =   3450
      Width           =   4590
      Begin VB.OptionButton opClaseMedias 
         BackColor       =   &H8000000D&
         Caption         =   "Medias"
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
         Left            =   150
         TabIndex        =   23
         Top             =   1125
         Width           =   1215
      End
      Begin VB.OptionButton OpClaseAmbos 
         BackColor       =   &H8000000D&
         Caption         =   "Multi-Clase"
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
         Left            =   150
         TabIndex        =   22
         Top             =   1575
         Width           =   1740
      End
      Begin VB.OptionButton OpClaseStock 
         BackColor       =   &H8000000D&
         Caption         =   "Stock"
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
         Left            =   150
         TabIndex        =   21
         Top             =   675
         Width           =   1215
      End
      Begin VB.OptionButton OpClaseLotes 
         BackColor       =   &H8000000D&
         Caption         =   "Lotes"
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
         Height          =   240
         Left            =   150
         TabIndex        =   20
         Top             =   300
         Width           =   990
      End
   End
   Begin VB.ComboBox cboTipo 
      Height          =   315
      ItemData        =   "frmAlmacenes.frx":0000
      Left            =   825
      List            =   "frmAlmacenes.frx":000A
      TabIndex        =   18
      Top             =   2175
      Width           =   1065
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2670
      MaskColor       =   &H80000013&
      Picture         =   "frmAlmacenes.frx":0016
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   5775
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   375
      Picture         =   "frmAlmacenes.frx":08E0
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   5775
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1140
      Picture         =   "frmAlmacenes.frx":11AA
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   5775
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1905
      MaskColor       =   &H80000013&
      Picture         =   "frmAlmacenes.frx":1A74
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   5775
      Width           =   760
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2415
      Left            =   5100
      TabIndex        =   13
      Top             =   1125
      Width           =   5040
      _Version        =   524288
      _ExtentX        =   8890
      _ExtentY        =   4260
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
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmAlmacenes.frx":233E
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2925
      MaskColor       =   &H8000000D&
      Picture         =   "frmAlmacenes.frx":27E8
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmAlmacenes.frx":30B2
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmAlmacenes.frx":397C
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmAlmacenes.frx":4246
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmAlmacenes.frx":4B10
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmAlmacenes.frx":4F6D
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
      Left            =   4725
      Picture         =   "frmAlmacenes.frx":5558
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmAlmacenes.frx":5A73
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtDescripcion 
      Height          =   320
      Left            =   1500
      TabIndex        =   0
      Top             =   1725
      Width           =   3000
   End
   Begin VB.TextBox txtClave 
      Height          =   320
      Left            =   930
      TabIndex        =   8
      Top             =   1275
      Width           =   840
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo:"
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
      TabIndex        =   12
      Top             =   2250
      Width           =   525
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
      TabIndex        =   11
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
      TabIndex        =   10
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
      TabIndex        =   9
      Top             =   1320
      Width           =   735
   End
End
Attribute VB_Name = "frmAlmacenes"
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
    
    If varFiltraGrid Then If Trim(txtDescripcion) <> "" Then varFiltro = "where almacen like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select cvealmacen as clave, almacen as descripcion, tipo from almacenes " & varFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
    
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
                .Col = 3: .Text = rs!tipo
                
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
    cboTipo = ""
    LlenaGrid
    OpClaseLotes.Value = False
    OpClaseStock.Value = False
    OpClaseAmbos.Value = False
    chkPredeterminado = 0
    
    lblIndica.Caption = "NUEVO"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cvealmacen as clave, almacen as descripcion, tipo from almacenes"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de Almacenes"
        .lblFecImp = Date + Time
        
        .lblCampo3 = "Tipo"
        .txtCampo3.DataField = "Tipo"
        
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
    
    If Val(txtClave) = 1 Then MsgBox "No se permite modificar la clave 1. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    'Dim varResp As Integer
    
    If MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!") = vbNo Then Exit Sub
    
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    rsBuscar.Open "Select * from almacenes where cvealmacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from enckardexPT where almacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en el kardex de PT por pares, por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from enckardexPTPorLotes where almacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en el kardex de PT por lotes, por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from enckardexMP where almacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en el kardex de MP, por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    de.cn.Execute "delete Almacenes where cvealmacen = " & Val(Trim(txtClave))
    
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

    varAyudaCatalogo = "Almacenes"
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
    OpClaseLotes.Value = False
    OpClaseStock.Value = False
    OpClaseAmbos.Value = False
    limpiaObjetos
    txtDescripcion.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    Dim varTrans As Boolean
    'Dim varClaveCap As Double
    Dim rsBuscar As adodb.Recordset
    Set rsBuscar = New adodb.Recordset
    
    varTrans = False

    If Trim(txtDescripcion.Text) = "" Then MsgBox "Debe capturar la descripción", vbExclamation, "Mensaje": txtDescripcion.SetFocus: Exit Sub
    If Trim(cboTipo) = "" Then MsgBox "Indique el tipo", vbCritical, "Mensaje": cboTipo.SetFocus: Exit Sub
    If (OpClaseLotes = False And OpClaseStock = False And OpClaseAmbos = False And opClaseMedias = False) And (cboTipo.Text = "PT") Then
        MsgBox "Debe seleccionar la clase del almacen", vbCritical, "Mensaje": cboTipo.SetFocus: Exit Sub
    End If
    
    
    de.cn.BeginTrans
    varTrans = True
    Dim clase
    If cboTipo.Text = "PT" Then
        If OpClaseLotes Then
            clase = "L"
        Else
            If OpClaseStock Then
                clase = "S"
            Else
                If OpClaseAmbos Then
                    clase = "A"
                    Else
                        If opClaseMedias Then
                            clase = "M"
                        End If
                End If
            End If
        End If
    Else
        clase = "0"
    End If
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cvealmacen as clave, almacen as descripcion from almacenes where upper(almacen) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtDescripcion.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cvealmacen), 0) + 1 as claveNueva from almacenes", de.cn, adOpenKeyset, adLockReadOnly
        'aqui tiene que buscar si esta marcado como predeterminado, no exista otro predeterminado del mismo tipo
        If chkPredeterminado Then
            Dim rsbp As adodb.Recordset
            Set rsbp = New adodb.Recordset
            rsbp.Open "Select * from almacenes where predeterminado=1 and tipo= '" & cboTipo.Text & "'", de.cn, adOpenKeyset, adLockReadOnly
            If rsbp.RecordCount > 0 Then
                MsgBox "Ya existe un registro Marcado como predeterminado", vbExclamation, "Mensaje"
                txtDescripcion.SetFocus
                de.cn.RollbackTrans
                varTrans = False
                rsbp.Close
                Exit Sub
            End If
            rsbp.Close
        End If
        
        'End If
        de.cn.Execute "insert Almacenes values (" & rsBuscar!clavenueva & ", '" & Trim(txtDescripcion) & "', '" & Trim(cboTipo.Text) & "','" & Trim(clase) & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '0', '20010101'," & chkPredeterminado.Value & ")"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "No se permite modificar la clave 0. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
        rsBuscar.Open "Select * from almacenes where cvealmacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount = 0 Then
            MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        'aqui valido otro predeterminado
        If chkPredeterminado Then
            Dim rsbpu As adodb.Recordset
            Set rsbpu = New adodb.Recordset
            rsbpu.Open "Select * from almacenes where predeterminado=1 and tipo= '" & cboTipo.Text & "' and cvealmacen<>" & txtClave & "", de.cn, adOpenKeyset, adLockReadOnly
            If rsbpu.RecordCount > 0 Then
                MsgBox "Ya existe un registro Marcado como predeterminado", vbExclamation, "Mensaje"
                txtDescripcion.SetFocus
                de.cn.RollbackTrans
                'varTrans = False
                rsbpu.Close
                Exit Sub
            End If
            rsbpu.Close
        End If
        
        'fin de validar
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select almacen from almacenes where cvealmacen <> " & Val(txtClave) & " and upper(almacen) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select * from enckardexPT where almacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "El registro está siendo utilizado actualmente en el kardex de PT por pares, por lo que no se puede modificar", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select * from enckardexPTPorLotes where almacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "El registro está siendo utilizado actualmente en el kardex de PT por lotes, por lo que no se puede modificar", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select * from enckardexMP where almacen = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "El registro está siendo utilizado actualmente en el kardex de MP, por lo que no se puede modificar", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
    
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        de.cn.Execute "update almacenes set almacen = '" & Trim(txtDescripcion) & "', tipo = '" & Trim(cboTipo.Text) & "',clase = '" & clase & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "', predeterminado=" & chkPredeterminado.Value & "  where cvealmacen = " & Trim(txtClave)
        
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
    
    rsNavega.Open "select cvealmacen as clave from almacenes order by cvealmacen", de.cn, adOpenKeyset, adLockReadOnly
    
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
    
    rs.Open "select cvealmacen as clave, almacen as descripcion, tipo,clase,predeterminado from almacenes where cvealmacen = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!Clave
        txtDescripcion.Text = rs!Descripcion
        cboTipo.Text = rs!tipo
        'If rs!tipo = "MP" Then
            OpClaseLotes.Value = False
            OpClaseStock.Value = False
            OpClaseAmbos.Value = False
            opClaseMedias.Value = False
        'End If
        If rs!tipo = "PT" Then
            If rs!clase = "L" Then OpClaseLotes.Value = True
            If rs!clase = "S" Then OpClaseStock.Value = True
            If rs!clase = "M" Then opClaseMedias.Value = True
            If rs!clase = "A" Then OpClaseAmbos.Value = True
            
            
        End If
        
        If IsNull(rs!predeterminado) Then chkPredeterminado = 0 Else chkPredeterminado = rs!predeterminado
        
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
            varAyudaCatalogo = "Almacenes"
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
    If KeyAscii = 13 Then cboTipo.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
End Sub

