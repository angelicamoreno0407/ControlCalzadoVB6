VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmProveedores 
   BackColor       =   &H00BF6624&
   Caption         =   "Proveedores"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   14250
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   14250
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4320
      MaskColor       =   &H80000013&
      Picture         =   "frmProveedores.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   8400
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2025
      Picture         =   "frmProveedores.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   8400
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2790
      Picture         =   "frmProveedores.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   8400
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3555
      MaskColor       =   &H80000013&
      Picture         =   "frmProveedores.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   8400
      Width           =   760
   End
   Begin VB.TextBox txtPais 
      Height          =   320
      Left            =   1815
      TabIndex        =   5
      Top             =   3720
      Width           =   615
   End
   Begin VB.CommandButton btnBuscaPais 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2520
      Picture         =   "frmProveedores.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3720
      Width           =   495
   End
   Begin VB.TextBox txtEstado 
      Height          =   320
      Left            =   1815
      TabIndex        =   7
      Top             =   4140
      Width           =   615
   End
   Begin VB.CommandButton btnBuscaEstado 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2520
      Picture         =   "frmProveedores.frx":25F8
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4140
      Width           =   495
   End
   Begin VB.CheckBox chkBaja 
      BackColor       =   &H00BF6624&
      Caption         =   "Baja"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   1800
      TabIndex        =   18
      Top             =   7905
      Width           =   1155
   End
   Begin VB.TextBox txtCuentaContable 
      Height          =   320
      Left            =   1800
      TabIndex        =   17
      Top             =   7500
      Width           =   3195
   End
   Begin VB.TextBox txtContacto 
      Height          =   320
      Left            =   1800
      TabIndex        =   14
      Top             =   6240
      Width           =   5745
   End
   Begin VB.TextBox txtCP 
      Height          =   320
      Left            =   1800
      TabIndex        =   11
      Top             =   4980
      Width           =   975
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2910
      MaskColor       =   &H8000000D&
      Picture         =   "frmProveedores.frx":28C8
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmProveedores.frx":3192
      Height          =   735
      Left            =   3660
      MaskColor       =   &H8000000D&
      Picture         =   "frmProveedores.frx":3A5C
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   -15
      Picture         =   "frmProveedores.frx":4326
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   705
      Picture         =   "frmProveedores.frx":4BF0
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1425
      Picture         =   "frmProveedores.frx":504D
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4650
      Picture         =   "frmProveedores.frx":5638
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2145
      Picture         =   "frmProveedores.frx":5B53
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtNombre 
      Height          =   320
      Left            =   1800
      TabIndex        =   0
      Top             =   1725
      Width           =   5595
   End
   Begin VB.TextBox txtClave 
      Height          =   320
      Left            =   930
      TabIndex        =   30
      Top             =   1275
      Width           =   840
   End
   Begin VB.TextBox txtCalle 
      Height          =   320
      Left            =   1800
      TabIndex        =   1
      Top             =   2100
      Width           =   5595
   End
   Begin VB.TextBox txtNumExt 
      Height          =   320
      Left            =   1800
      TabIndex        =   2
      Top             =   2520
      Width           =   2535
   End
   Begin VB.TextBox txtNumInt 
      Height          =   320
      Left            =   1800
      TabIndex        =   3
      Top             =   2940
      Width           =   2535
   End
   Begin VB.TextBox txtColonia 
      Height          =   320
      Left            =   1800
      TabIndex        =   4
      Top             =   3360
      Width           =   4845
   End
   Begin VB.TextBox txtCiudad 
      Height          =   320
      Left            =   1800
      TabIndex        =   9
      Top             =   4575
      Width           =   615
   End
   Begin VB.TextBox txtPlazo 
      Height          =   320
      Left            =   1800
      TabIndex        =   12
      Top             =   5400
      Width           =   795
   End
   Begin VB.TextBox txtLimiteCredito 
      Height          =   320
      Left            =   1800
      TabIndex        =   13
      Top             =   5820
      Width           =   1395
   End
   Begin VB.TextBox txtTelefono 
      Height          =   320
      Left            =   1800
      TabIndex        =   15
      Top             =   6660
      Width           =   5745
   End
   Begin VB.TextBox txtCorreo 
      Height          =   320
      Left            =   1800
      TabIndex        =   16
      Top             =   7080
      Width           =   5745
   End
   Begin VB.CommandButton btnBuscarCiudad 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2520
      Picture         =   "frmProveedores.frx":5FDC
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4575
      Width           =   495
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   7080
      Left            =   7725
      TabIndex        =   31
      Top             =   1290
      Width           =   5910
      _Version        =   524288
      _ExtentX        =   10425
      _ExtentY        =   12488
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
      SpreadDesigner  =   "frmProveedores.frx":62AC
   End
   Begin VB.Label Label17 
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
      Left            =   180
      TabIndex        =   52
      Top             =   3780
      Width           =   1125
   End
   Begin VB.Label lblPais 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   3120
      TabIndex        =   51
      Top             =   3780
      Width           =   4395
   End
   Begin VB.Label Label11 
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
      Left            =   180
      TabIndex        =   50
      Top             =   4230
      Width           =   705
   End
   Begin VB.Label lblEstado 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   3060
      TabIndex        =   49
      Top             =   4200
      Width           =   4245
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus :"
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
      Left            =   180
      TabIndex        =   48
      Top             =   7965
      Width           =   1125
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Cuenta contable :"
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
      Left            =   180
      TabIndex        =   47
      Top             =   7590
      Width           =   1485
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Contacto :"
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
      Left            =   180
      TabIndex        =   46
      Top             =   6330
      Width           =   1065
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Ciudad:"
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
      Left            =   180
      TabIndex        =   45
      Top             =   4650
      Width           =   1065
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
      TabIndex        =   44
      Top             =   1275
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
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
      TabIndex        =   43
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
      TabIndex        =   42
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Calle:"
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
      Left            =   180
      TabIndex        =   41
      Top             =   2190
      Width           =   1065
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Num Ext:"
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
      Left            =   180
      TabIndex        =   40
      Top             =   2610
      Width           =   1065
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Num Int:"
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
      Left            =   180
      TabIndex        =   39
      Top             =   3030
      Width           =   1065
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Colonia:"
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
      Left            =   180
      TabIndex        =   38
      Top             =   3450
      Width           =   1065
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Cp:"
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
      Left            =   180
      TabIndex        =   37
      Top             =   5070
      Width           =   1065
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Plazo :"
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
      Left            =   180
      TabIndex        =   36
      Top             =   5460
      Width           =   1305
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Límite crédito:"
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
      Left            =   180
      TabIndex        =   35
      Top             =   5910
      Width           =   1665
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Teléfono:"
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
      Left            =   180
      TabIndex        =   34
      Top             =   6750
      Width           =   1065
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Correo :"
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
      Left            =   180
      TabIndex        =   33
      Top             =   7170
      Width           =   1065
   End
   Begin VB.Label lblCiudad 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   3060
      TabIndex        =   32
      Top             =   4560
      Width           =   4470
   End
End
Attribute VB_Name = "frmProveedores"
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
    
    If varFiltraGrid Then If Trim(txtNombre) <> "" Then varFiltro = "where proveedor like'%" & Trim(txtNombre) & "%'"
    rs.Open "select cveproveedor as clave, proveedor as descripcion from proveedores " & varFiltro & " order by proveedor", de.cn, adOpenKeyset, adLockReadOnly
    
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

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    
    rs.Open "select Proveedor, Calle, NumInt, NumExt, Colonia, p.Ciudad as cveCiudad, c.Ciudad as ciudad, cp, plazo, LimiteCred, Contacto, Telefono, CorreoE, CtaContable, Estatus, Estatus, c.Estado as cveEstado, e.estado, e.Pais as cvePais, pa.Pais " & _
    "from Proveedores p  " & _
    "inner join Ciudades c on p.Ciudad = c.cveCiudad  " & _
    "left join Estados e on c.Estado = e.cveEstado " & _
    "left join Paises pa on e.pais = pa.cvePais " & _
    "Where cveproveedor = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        txtNombre.Text = rs!Proveedor
        txtCalle.Text = rs!calle
        txtNumExt.Text = rs!numext
        txtNumInt.Text = rs!numint
        txtColonia.Text = rs!colonia
        txtPais.Text = rs!cvepais
        lblPais = rs!pais
        txtEstado.Text = rs!cveestado
        lblEstado = rs!estado
        txtCiudad.Text = rs!cveciudad
        lblCiudad = rs!ciudad
        txtCP.Text = rs!CP
        txtPlazo.Text = rs!plazo
        txtLimiteCredito.Text = rs!limitecred
        txtContacto.Text = rs!contacto
        txtTelefono.Text = rs!telefono
        txtCorreo.Text = rs!correoe
        txtCuentaContable.Text = rs!ctacontable
        If rs!Estatus = 1 Then chkBaja.Value = 1 Else chkBaja.Value = 0
        
        rsNavega.Requery
        If rsNavega.RecordCount >= 1 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
    
End Sub

Private Sub limpiaObjetos()
    txtNombre.Text = ""
    txtCalle.Text = ""
    txtNumExt.Text = ""
    txtNumInt.Text = ""
    txtColonia.Text = ""
    txtPais = ""
    lblPais = ""
    txtEstado = ""
    lblEstado = ""
    txtCiudad.Text = ""
    txtCP.Text = ""
    txtPlazo.Text = ""
    txtLimiteCredito.Text = ""
    txtContacto.Text = ""
    txtTelefono.Text = ""
    txtCorreo.Text = ""
    txtCuentaContable.Text = ""
    chkBaja.Value = 0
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
    
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de edición. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtClave) = 0 Then MsgBox "La clave cero es reservada para el sistema, no se permite eliminarla. Proceso cancelado": Exit Sub
    
    Dim varResp As Integer
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo + vbQuestion + vbDefaultButton2, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rsBuscar.Open "Select * from Proveedores where cveProveedor = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from CargosProv where proveedor = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en pagos por lo que no se permite eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from RazonesSocialesProv where proveedor = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El proveedor tiene razones sociales por lo que no se permite eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from materiales where proveedor = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en materiales por lo que no se permite eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    
    de.cn.Execute "delete proveedores where cveproveedor = " & Val(Trim(txtClave))
    
    rsNavega.Requery
    
    LlenaGrid
    btnNuevo_Click
    
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscarCiudad_Click()
    On Error GoTo error

    If Trim(txtEstado) = "" Then MsgBox "Indique el estado.", vbCritical, "Mensaje": txtEstado.SetFocus: Exit Sub
    
    varAyudaFiltro = Val(txtEstado)
    varAyudaCatalogo = "Ciudades"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO

    txtCiudad = varcveAyuda
    lblCiudad = varDescAyuda
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    'Dim varClaveCap As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varEstatus As String
    
    varTrans = False

    
    If Trim(txtNombre.Text) = "" Then
        MsgBox "Debe capturar la descripción", vbExclamation, "Mensaje"
        txtNombre.SetFocus
        Exit Sub
    End If
    
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rs.Open "select cveproveedor as clave, proveedor as descripcion from proveedores where upper(proveedor) = '" & UCase(Trim(txtNombre)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtNombre.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rs.Close
        
        rs.Open "select isnull(max(cveproveedor), 0) + 1 as claveNueva from proveedores", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert proveedores values (" & rs!clavenueva & ", '" & Trim(txtNombre) & "', '" & Trim(txtCalle) & "','" & Trim(txtNumInt) & "', '" & Trim(txtNumExt) & "', '" & Trim(txtColonia) & "',   " & Val(txtCiudad) & ", '" & Trim(txtCP) & "', " & Val(txtPlazo) & ", " & Val(Format(txtLimiteCredito, "#0.00")) & ", '" & Trim(txtContacto) & "', '" & Trim(txtTelefono) & "', '" & Trim(txtCorreo) & "', '" & Trim(txtCuentaContable) & "', 0, " & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        Dim varEnUso As Boolean
        varEnUso = False
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rs.Open "select proveedor from proveedores where cveproveedor <> " & Val(txtClave) & " and proveedor = '" & Trim(txtNombre) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            MsgBox "Ya existe un registro con estra descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rs.Close
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        rs.Open "select * from cargosprov where proveedor= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            'MsgBox "El registro está siendo utilizado actualmente en pagos por lo que no se modificará el nombre", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rs.Close
        
        rs.Open "select * from materiales where proveedor= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            'MsgBox "El registro está siendo utilizado actualmente en materiales por lo que no se modificará el nombre", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rs.Close
        
        ' validar si se está usando en tablas de movimientos de materiales como el kardex
        
        If varEnUso Then
            'aqui primero checa que el nombre haya cambiado
            Dim busnombre As ADODB.Recordset
            Set busnombre = New ADODB.Recordset
            busnombre.Open "select proveedor from proveedores Where cveproveedor = " & Val(txtClave), de.cn, adOpenKeyset, adLockPessimistic
            If busnombre!Proveedor <> txtNombre Then
                Dim rsP
                rsP = MsgBox("El nombre del proveedor ha cambiado. desea modificarlo?", vbYesNo, "cuidado")
                If rsP = vbYes Then
                    'aqui voy a meter que si es usuario autorizado no pregunte contraseña
                    Dim rsbusc As ADODB.Recordset
                    Set rsbusc = New ADODB.Recordset
                    rsbusc.Open "select * from usuarios where cveusuario = '" & varUsuario & "' ", de.cn, adOpenKeyset, adLockReadOnly
                    
                    If rsbusc!modificaprov = 1 Then
                        varAutorizado = "AUTORIZADO"
                    Else
                        varProceso = "MODIFICA PROVEEDOR"
                        varAutorizado = ""
                        frmContraseña.Show 1
                    End If
                    If varAutorizado <> "AUTORIZADO" Then
                        MsgBox "Usuario no autorizado para este proceco. MODIFICACION CANCELADA", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                    de.cn.Execute "update proveedores set proveedor = '" & Trim(txtNombre) & "', calle = '" & Trim(txtCalle) & "', numint = '" & Trim(txtNumInt) & "', numext =  '" & txtNumExt & "', colonia = '" & Trim(txtColonia) & "', ciudad =  " & Val(txtCiudad) & ", cp = '" & Trim(txtCP) & "',  plazo = " & Val(txtPlazo) & ", limitecred = " & Val(txtLimiteCredito) & ", contacto = '" & Trim(txtContacto) & "',  telefono = '" & Trim(txtTelefono) & "', correoE  = '" & Trim(txtCorreo) & "', ctacontable = '" & Trim(txtCuentaContable) & "', estatus = " & chkBaja.Value & ", usuariomod = " & varUsuario & ",  fechamod = '" & FechaYHoraServidor & "' Where cveproveedor = " & Val(txtClave)
                    MsgBox "El nombre del proveedor SE MODIFICO", vbInformation
                Else
                    de.cn.Execute "update proveedores set calle = '" & Trim(txtCalle) & "', numint = '" & Trim(txtNumInt) & "', numext =  '" & txtNumExt & "', colonia = '" & Trim(txtColonia) & "', ciudad =  " & Val(txtCiudad) & ", cp = '" & Trim(txtCP) & "',  plazo = " & Val(txtPlazo) & ", limitecred = " & Val(txtLimiteCredito) & ", contacto = '" & Trim(txtContacto) & "',  telefono = '" & Trim(txtTelefono) & "', correoE  = '" & Trim(txtCorreo) & "', ctacontable = '" & Trim(txtCuentaContable) & "', estatus = " & chkBaja.Value & ", usuariomod = " & varUsuario & ",  fechamod = '" & FechaYHoraServidor & "' Where cveproveedor = " & Val(txtClave)
                    MsgBox "El nombre del proveedor no fue modificado", vbInformation
                End If
            Else
                de.cn.Execute "update proveedores set calle = '" & Trim(txtCalle) & "', numint = '" & Trim(txtNumInt) & "', numext =  '" & txtNumExt & "', colonia = '" & Trim(txtColonia) & "', ciudad =  " & Val(txtCiudad) & ", cp = '" & Trim(txtCP) & "',  plazo = " & Val(txtPlazo) & ", limitecred = " & Val(txtLimiteCredito) & ", contacto = '" & Trim(txtContacto) & "',  telefono = '" & Trim(txtTelefono) & "', correoE  = '" & Trim(txtCorreo) & "', ctacontable = '" & Trim(txtCuentaContable) & "', estatus = " & chkBaja.Value & ", usuariomod = " & varUsuario & ",  fechamod = '" & FechaYHoraServidor & "' Where cveproveedor = " & Val(txtClave)
                MsgBox "El nombre del proveedor no fue modificado", vbInformation
                
                
            End If
            
            
        Else
            de.cn.Execute "update proveedores set proveedor = '" & Trim(txtNombre) & "', calle = '" & Trim(txtCalle) & "', numint = '" & Trim(txtNumInt) & "', numext =  '" & txtNumExt & "', colonia = '" & Trim(txtColonia) & "', ciudad =  " & Val(txtCiudad) & ", cp = '" & Trim(txtCP) & "',  plazo = " & Val(txtPlazo) & ", limitecred = " & Val(txtLimiteCredito) & ", contacto = '" & Trim(txtContacto) & "',  telefono = '" & Trim(txtTelefono) & "', correoE  = '" & Trim(txtCorreo) & "', ctacontable = '" & Trim(txtCuentaContable) & "', estatus = " & chkBaja.Value & ", usuariomod = " & varUsuario & ",  fechamod = '" & FechaYHoraServidor & "' Where cveproveedor = " & Val(txtClave)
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
    If varTrans Then de.cn.RollbackTrans
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub


Private Sub btnImprimir_Click()
    On Error GoTo error
    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cveproveedor as clave, proveedor as descripcion from proveedores"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de proveedores"
        .lblFecImp = Date + Time
        .Show
    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error
    
    txtClave = ""
    limpiaObjetos
    txtNombre.SetFocus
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
    
    rsNavega.Open "select cveproveedor as clave from proveedores order by proveedor", de.cn, adOpenKeyset, adLockReadOnly
    
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Height = Me.Height - 2500
    sprDet.Width = Me.Width - 8500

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

Private Sub txtCalle_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumExt.SetFocus: Exit Sub
End Sub

Private Sub txtCiudad_Change()
    lblCiudad = ""
End Sub

Private Sub txtCiudad_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCiudad) = "" Then
            If Trim(txtEstado) = "" Then MsgBox "Indique el estado", vbCritical, "Mensaje": txtEstado.SetFocus: txtCiudad = "": Exit Sub
            varAyudaFiltro = Val(txtEstado)
            varAyudaCatalogo = "Ciudades"
            varcveAyuda = ""
            varAyudaFiltro = Val(txtEstado)
            frmAyudaCatalogos.Show 1
            txtCiudad = varcveAyuda
        End If
        
        txtCiudad_Validate True
        If Trim(txtCiudad) <> "" Then txtCP.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCiudad_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtCiudad) = "" Then Exit Sub
    If Trim(txtEstado) = "" Then MsgBox "Indique el estado", vbCritical, "Mensaje": txtCiudad = "": txtEstado.SetFocus: Exit Sub
    
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveciudad as clave, ciudad as descripcion from ciudades where cveciudad = " & Val(txtCiudad) & " and estado = " & Val(txtEstado), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        txtCiudad = rs!Clave
        lblCiudad = rs!Descripcion
        txtPlazo.SetFocus
    Else
        MsgBox "No existe Ciudad con esta clave", vbCritical, "Mensaje"
        txtCiudad = ""
    End If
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
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtClave = varcveAyuda
        End If
    
        txtClave_Validate True
    End If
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

Private Sub txtColonia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPais.SetFocus: Exit Sub
End Sub

Private Sub txtContacto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTelefono.SetFocus: Exit Sub
End Sub

Private Sub txtCorreo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCuentaContable.SetFocus: Exit Sub
End Sub

Private Sub txtCP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPlazo.SetFocus: Exit Sub
End Sub

Private Sub txtCuentaContable_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
End Sub

Private Sub txtLimiteCredito_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        txtContacto.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtLimiteCredito, KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtNombre_Change()
    On Error GoTo error
     If varLlenaGrid Then LlenaGrid
     Exit Sub
     
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCalle.SetFocus: Exit Sub
    varFiltraGrid = True
    varLlenaGrid = True
End Sub

Private Sub txtNumExt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumInt.SetFocus: Exit Sub
End Sub

Private Sub txtNumInt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtColonia.SetFocus: Exit Sub
End Sub

Private Sub txtPlazo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        txtLimiteCredito.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTelefono_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCorreo.SetFocus: Exit Sub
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
        txtPais = rs!Clave
        lblPais = rs!Descripcion
    Else
        MsgBox "No existe pais con esta clave", vbCritical, "Mensaje"
        txtPais = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
Private Sub txtEstado_Change()
    lblEstado = ""
    txtCiudad = ""
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEstado) = "" Then
            If Trim(txtPais) = "" Then MsgBox "Indique el país", vbCritical, "Mensaje": txtPais.SetFocus: txtEstado = "": Exit Sub
            varAyudaFiltro = Val(txtPais)
            
            varAyudaCatalogo = "Estados"
            varcveAyuda = ""
            varAyudaFiltro = Val(txtPais)
            frmAyudaCatalogos.Show 1
            txtEstado = varcveAyuda
        End If
        
        txtEstado_Validate True
        If Trim(txtEstado) <> "" Then txtCiudad.SetFocus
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
    If Trim(txtPais) = "" Then txtEstado = "": MsgBox "Indique el pais", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estados where cveestado = " & Val(txtEstado) & " and pais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstado = rs!cveestado
        lblEstado = rs!estado
    Else
        txtEstado = ""
        MsgBox "No existe estado con esta clave o no pertenece al pais seleccionado", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub btnBuscaEstado_Click()
    On Error GoTo error
    
    If Trim(txtPais) = "" Then MsgBox "Indique el país", vbCritical, "Mensaje": txtPais.SetFocus: txtEstado = "": Exit Sub
    varAyudaFiltro = Val(txtPais)
    
    varAyudaCatalogo = "Estados"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtEstado = varcveAyuda
    txtEstado_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

