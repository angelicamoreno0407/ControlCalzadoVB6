VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmActualizaMaterialConsumos 
   BackColor       =   &H00BF6624&
   Caption         =   "Actualización masiva de materiales"
   ClientHeight    =   9300
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   19125
   LinkTopic       =   "Form1"
   ScaleHeight     =   9300
   ScaleWidth      =   19125
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   750
      Picture         =   "frmActualizaMaterialConsumos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNinguno 
      Caption         =   "Ninguno"
      Height          =   240
      Left            =   9450
      TabIndex        =   11
      Top             =   1575
      Width           =   990
   End
   Begin VB.CommandButton btnTodos 
      Caption         =   "Todos"
      Height          =   240
      Left            =   9450
      TabIndex        =   10
      Top             =   1275
      Width           =   990
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1500
      Picture         =   "frmActualizaMaterialConsumos.frx":0489
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmActualizaMaterialConsumos.frx":0971
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      Height          =   960
      Left            =   8475
      Picture         =   "frmActualizaMaterialConsumos.frx":0F5C
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   900
      Width           =   885
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6840
      Left            =   150
      TabIndex        =   6
      Top             =   1950
      Width           =   18165
      _Version        =   524288
      _ExtentX        =   32041
      _ExtentY        =   12065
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
      SpreadDesigner  =   "frmActualizaMaterialConsumos.frx":13B9
   End
   Begin VB.TextBox txtMaterialNuevo 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1575
      TabIndex        =   3
      Top             =   1500
      Width           =   915
   End
   Begin VB.TextBox txtMaterialOrigen 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1575
      TabIndex        =   0
      Top             =   1125
      Width           =   915
   End
   Begin VB.Label lblMaterialNuevo 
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
      Height          =   195
      Left            =   2550
      TabIndex        =   5
      Top             =   1560
      Width           =   3885
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Material nuevo:"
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
      Height          =   195
      Left            =   150
      TabIndex        =   4
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label lblMaterialOrigen 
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
      Height          =   195
      Left            =   2550
      TabIndex        =   2
      Top             =   1180
      Width           =   4035
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Material actual:"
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
      Height          =   195
      Left            =   150
      TabIndex        =   1
      Top             =   1180
      Width           =   1410
   End
End
Attribute VB_Name = "frmActualizaMaterialConsumos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnCancelar_Click()
    On Error GoTo error
    Dim VARLIBERADO
    Dim VARREVISADO
    Dim permLiberacion
    Dim permRevision
     Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    permLiberacion = 0
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
'        If rs!consumosRevisados <> 1 Then
'            MsgBox "Usuario sin permisos para autorizar la revisión de los consumos. Proceso cancelado", vbCritical, "Mensaje"
'            Exit Sub
'        End If
        permLiberacion = rs!consumosliberados
        permRevision = rs!consumosrevisados
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rs.Close
    MsgBox "Advertencia si alguno de los productos estan Revisados o Liberados no se Eliminara el consumo a menos que tenga los permisos correspondientes", vbInformation, "CCalzado"
    If MsgBox("Confirme que desea eliminar el consumo.", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    If sprDet.MaxRows <= 0 Then MsgBox "No hay productos para actualizar", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    Dim varBandera As Boolean
    
    varBandera = False
    
    Dim r As Double
    Dim varProducto As String
    If MsgBox("Al borrar el consumo NO PODRA RECUPERAR INFORMACION.  Esta seguro de continuar??.", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
    de.cn.BeginTrans
    varTrans = True
    
    With sprDet
        For r = 1 To .MaxRows
            .Row = r
            .Col = 7
            If .Value = 1 Then
                .Col = 8
                VARREVISADO = .Text
                .Col = 9
                VARLIBERADO = .Text
                .Col = 1: varProducto = Trim(.Text)
                If VARLIBERADO = "NO" And VARREVISADO = "NO" Then
                    de.cn.Execute "delete ConsumosXPieza  where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)
                Else
                    If VARLIBERADO = "SI" Then
                        If permLiberacion = 1 And permRevision = 1 Then
                            de.cn.Execute "delete ConsumosXPieza  where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)

                            de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                            de.cn.Execute "update productos set usuarioconslibera= " & varUsuario & ", fecconsliberado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""

                        
                        End If
                    Else
                        If VARLIBERADO = "NO" And VARREVISADO = "SI" Then
                            If permRevision = 1 Then
                                de.cn.Execute "delete ConsumosXPieza  where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)

                                de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                                
 
                            End If
                        
                        End If
                    End If
                
                
                End If
                
                
                varBandera = True
            End If
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    If varBandera Then MsgBox "Datos actualizados correctamente", vbInformation, "Mensaje" Else MsgBox "No se indicaron productos para actualizar", vbExclamation, "Mensaje"
    sprDet.MaxRows = 0
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    Dim VARLIBERADO
    Dim VARREVISADO
    Dim permLiberacion
    Dim permRevision
     Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    permLiberacion = 0
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
'        If rs!consumosRevisados <> 1 Then
'            MsgBox "Usuario sin permisos para autorizar la revisión de los consumos. Proceso cancelado", vbCritical, "Mensaje"
'            Exit Sub
'        End If
        permLiberacion = rs!consumosliberados
        permRevision = rs!consumosrevisados
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rs.Close
    MsgBox "Advertencia si alguno de los productos estan Revisados o Liberados no se Actualizaran a menos que tenga los permisos correspondientes", vbInformation, "CCalzado"
    If MsgBox("Confirme que desea actualizar los consumo.", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    If sprDet.MaxRows <= 0 Then MsgBox "No hay productos para actualizar", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    Dim varBandera As Boolean
    
    varBandera = False
    
    Dim r As Double
    Dim varProducto As String
    
    de.cn.BeginTrans
    varTrans = True
    
    With sprDet
        For r = 1 To .MaxRows
            .Row = r
            .Col = 7
            If .Value = 1 Then
                .Col = 8
                VARREVISADO = .Text
                .Col = 9
                VARLIBERADO = .Text
                .Col = 1: varProducto = Trim(.Text)
'                If VARLIBERADO = "NO" Then
'                    de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & " where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)
'                    If VARREVISADO = "SI" Then
'                        de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
'
'                    End If
'                Else
'                    If permLiberacion = 1 Then
'                        de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & " where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)
'
'                        de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
'                        de.cn.Execute "update productos set usuarioconslibera= " & varUsuario & ", fecconsliberado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
'
'
'
'                    End If
'
'
'                End If
                If VARLIBERADO = "NO" And VARREVISADO = "NO" Then
                    de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & " where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)
                Else
                    If VARLIBERADO = "SI" Then
                        If permLiberacion = 1 And permRevision = 1 Then
                            de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & " where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)

                            de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                            de.cn.Execute "update productos set usuarioconslibera= " & varUsuario & ", fecconsliberado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""

                        
                        End If
                    Else
                        If VARLIBERADO = "NO" And VARREVISADO = "SI" Then
                            If permRevision = 1 Then
                                de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & " where producto = " & varProducto & " and material = " & Trim(txtMaterialOrigen)

                                de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                                
 
                            End If
                        
                        End If
                    End If
                
                
                End If
                
                
                varBandera = True
            End If
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    If varBandera Then MsgBox "Datos actualizados correctamente", vbInformation, "Mensaje" Else MsgBox "No se indicaron productos para actualizar", vbExclamation, "Mensaje"
    sprDet.MaxRows = 0
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    Dim StatusLiberado
    StatusLiberado = 0
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente,vwp.consumosrevisados,vwp.consumosliberados " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            .MaxRows = rs.RecordCount
            r = 1
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!producto
                .Col = 2: .Text = rs!Estilo
                .Col = 3: .Text = rs!Corrida
                .Col = 4: .Text = rs!Combinacion
                .Col = 5: .Text = rs!marca
                .Col = 6: .Text = rs!cliente
                .Col = 7: .Value = 0
                  '*****************************************
                Dim c
                If rs!consumosrevisados = 1 Then
                    .Col = 8: .Text = "SI"
                    For c = 1 To .MaxCols   ' COLUMNAS
                        .Col = c
                        
                        .BackColor = RGB(245, 208, 51)       ' naranja claro otro
                        .BackColorStyle = BackColorStyleOverVertGridOnly
                        .BackColorStyle = BackColorStyleUnderGrid
                    Next
                Else
                    .Col = 8: .Text = "NO"
                End If
                
                
                If rs!consumosliberados = 1 Then
                    StatusLiberado = 1
                    .Col = 9: .Text = "SI"
                    For c = 1 To .MaxCols   ' COLUMNAS
                        .Col = c
                        
                        .BackColor = RGB(87, 166, 57)   ' azil claro
                        .BackColorStyle = BackColorStyleOverVertGridOnly
                        .BackColorStyle = BackColorStyleUnderGrid
                    Next
                Else
                    .Col = 9: .Text = "NO"
                End If
                
                
                
                '****************************************
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    If StatusLiberado = 1 Then
        MsgBox "EXISTEN PRODUCTOS QUE ESTAN LIBERADOS POR LO QUE NO PODRAN SER ACTUALIZADOS A MENOS QUE SI TENGA EL  PERMISO DE LIBERACION DE PRODUCTOS. !!! ", vbInformation, "A L E R T A"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNinguno_Click()
    Dim r As Double
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 7
            .Value = 0
        Next
    End With
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTodos_Click()
    Dim r As Double
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 7
            .Value = 1
        Next
    End With
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Width = Me.Width - 800
    sprDet.Height = Me.Height - 2900
End Sub

Private Sub txtMaterialNuevo_Change()
    lblMaterialNuevo = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtMaterialNuevo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMaterialNuevo) = "" Then
            varAyudaCatalogo = "Materiales"
            frmAyudaCatalogos.Show 1
            
            txtMaterialNuevo = varcveAyuda
        End If
        
        txtMaterialNuevo_Validate True
        btnMostrar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterialNuevo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterialNuevo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from materiales where cvematerial = " & Val(txtMaterialNuevo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!descontinuado = 1 Then
            MsgBox " No puede elegir materiales descontinuados ", vbInformation, "Error"
            txtMaterialNuevo = ""
            lblMaterialNuevo = ""
            Exit Sub
        End If
        If rs!clasemat <> 1 Then
            MsgBox "El Material no es directo. NO PUEDE SER UTILIZADO PARA CONSUMOS.", vbInformation, "CCalzado"
            txtMaterialNuevo = ""
            lblMaterialNuevo = ""
            Exit Sub
        End If
        txtMaterialNuevo = rs!cvematerial
        lblMaterialNuevo = rs!Material
    Else
        MsgBox "No existe material con la clave indicada", vbCritical, "Mensaje"
        txtMaterialNuevo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterialOrigen_Change()
    lblMaterialOrigen = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtMaterialOrigen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMaterialOrigen) = "" Then
            varAyudaCatalogo = "Materiales"
            frmAyudaCatalogos.Show 1
            
            txtMaterialOrigen = varcveAyuda
        End If
        
        txtMaterialOrigen_Validate True
        txtMaterialNuevo.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub txtMaterialOrigen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterialOrigen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from materiales where cvematerial = " & Val(txtMaterialOrigen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!clasemat <> 1 Then
            MsgBox "El Material no es directo. NO PUEDE SER UTILIZADO PARA CONSUMOS.", vbInformation, "CCalzado"
            txtMaterialOrigen = ""
            lblMaterialOrigen = ""
            Exit Sub
        End If
        txtMaterialOrigen = rs!cvematerial
        lblMaterialOrigen = rs!Material
    Else
        MsgBox "No existe material con la clave indicada", vbCritical, "Mensaje"
        txtMaterialOrigen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
