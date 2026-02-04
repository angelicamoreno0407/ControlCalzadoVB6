VERSION 5.00
Begin VB.Form frmUsuarios 
   BackColor       =   &H8000000D&
   Caption         =   "Usuarios"
   ClientHeight    =   9900
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   21405
   LinkTopic       =   "Form1"
   ScaleHeight     =   9900
   ScaleWidth      =   21405
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtNombre 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   2850
      TabIndex        =   26
      Top             =   975
      Width           =   6840
   End
   Begin VB.TextBox txtCveUsuario 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   540
      Left            =   8925
      Locked          =   -1  'True
      TabIndex        =   25
      Top             =   300
      Width           =   2265
   End
   Begin VB.TextBox txtConfirmar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      IMEMode         =   3  'DISABLE
      Left            =   2775
      PasswordChar    =   "*"
      TabIndex        =   9
      Top             =   1950
      Width           =   2265
   End
   Begin VB.TextBox txtContraseña 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      IMEMode         =   3  'DISABLE
      Left            =   375
      PasswordChar    =   "*"
      TabIndex        =   7
      Top             =   1950
      Width           =   2265
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   8625
      Picture         =   "frmUsuarios.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1950
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Nuevo"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   7875
      Picture         =   "frmUsuarios.frx":05EB
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1950
      Width           =   735
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Anterior"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   9525
      Picture         =   "frmUsuarios.frx":0AF4
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1950
      Width           =   735
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Siguiente"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   10245
      Picture         =   "frmUsuarios.frx":0EB8
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1950
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Permisos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   6465
      Left            =   225
      TabIndex        =   1
      Top             =   2925
      Width           =   17865
      Begin VB.CheckBox ChkContraCompras 
         BackColor       =   &H8000000D&
         Caption         =   "Mostrar Contrarecibos en compras"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   525
         TabIndex        =   50
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   4725
         Width           =   3615
      End
      Begin VB.CheckBox chkAuxCompras 
         BackColor       =   &H8000000D&
         Caption         =   "MostrarAuxiliar de Movimientos de Proveedores"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   13875
         TabIndex        =   49
         Top             =   4350
         Width           =   3840
      End
      Begin VB.CheckBox chkAntigCompras 
         BackColor       =   &H8000000D&
         Caption         =   "Mostrar Antigüedad de saldos de Proveedores"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   10275
         TabIndex        =   48
         Top             =   4350
         Width           =   3840
      End
      Begin VB.CheckBox ChkAuxVentas 
         BackColor       =   &H8000000D&
         Caption         =   "MostrarAuxiliar de Movimientos de Clientes"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3900
         TabIndex        =   47
         Top             =   3225
         Width           =   3465
      End
      Begin VB.CheckBox chkAntigVentas 
         BackColor       =   &H8000000D&
         Caption         =   "Mostrar Antigüedad de saldos de Clientes"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   450
         TabIndex        =   46
         Top             =   3225
         Width           =   3390
      End
      Begin VB.CheckBox chkGenCR 
         BackColor       =   &H8000000D&
         Caption         =   "Genera Contrarecibos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   450
         TabIndex        =   45
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   5475
         Width           =   1965
      End
      Begin VB.CheckBox ChkAplicaCR 
         BackColor       =   &H8000000D&
         Caption         =   "Aplica Contrarecibos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   44
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   5475
         Width           =   1965
      End
      Begin VB.CheckBox chkAvances 
         BackColor       =   &H8000000D&
         Caption         =   "Registro de Avances"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   8775
         TabIndex        =   43
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1500
         Width           =   2265
      End
      Begin VB.CheckBox chkSesiones 
         BackColor       =   &H8000000D&
         Caption         =   "Cerrar Sesiones de Sistema"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1725
         TabIndex        =   42
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   6150
         Width           =   2490
      End
      Begin VB.CheckBox chkOrdenHojaCostos 
         BackColor       =   &H8000000D&
         Caption         =   "Modificar Orden de Hoja de Costos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   8025
         TabIndex        =   41
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   750
         Width           =   2790
      End
      Begin VB.CheckBox chkParesSueltos 
         BackColor       =   &H8000000D&
         Caption         =   "Entrada x Pares"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   450
         TabIndex        =   40
         Top             =   2325
         Width           =   2190
      End
      Begin VB.CheckBox chkReimVD 
         BackColor       =   &H8000000D&
         Caption         =   "Reimprime Vales Destajo"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   6525
         TabIndex        =   39
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1500
         Width           =   2265
      End
      Begin VB.CheckBox chkModificaPrecio 
         BackColor       =   &H8000000D&
         Caption         =   "Listas de Precios"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   6750
         TabIndex        =   38
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   3000
         Width           =   2940
      End
      Begin VB.CheckBox ChkRecibepaquetesoc 
         BackColor       =   &H8000000D&
         Caption         =   "Recibe Paquete OC"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   8475
         TabIndex        =   37
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   4425
         Width           =   2640
      End
      Begin VB.CheckBox chkPaquetesOC 
         BackColor       =   &H8000000D&
         Caption         =   "Gen. Paquetes OC"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   6675
         TabIndex        =   36
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   4425
         Width           =   1815
      End
      Begin VB.CheckBox chkLotesSinAvances 
         BackColor       =   &H8000000D&
         Caption         =   "Lotes sin Avances"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4500
         TabIndex        =   35
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1500
         Width           =   1890
      End
      Begin VB.CheckBox chkModificaEmpresa 
         BackColor       =   &H8000000D&
         Caption         =   "Modifica Datos y Configuraciones de Empresa"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2250
         TabIndex        =   34
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   3000
         Width           =   4065
      End
      Begin VB.CheckBox chkAlmacenPt 
         BackColor       =   &H8000000D&
         Caption         =   "ALMACEN PRODUCTO TERMINADO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   465
         Left            =   150
         TabIndex        =   33
         Top             =   1800
         Width           =   4365
      End
      Begin VB.CheckBox chkModificaDatosProveedor 
         BackColor       =   &H8000000D&
         Caption         =   "Modifica Datos proveedor"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   32
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   4425
         Width           =   2640
      End
      Begin VB.CheckBox chkModificaCostos 
         BackColor       =   &H8000000D&
         Caption         =   "Modifica Costos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2400
         TabIndex        =   31
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   4425
         Width           =   1965
      End
      Begin VB.CheckBox chkCancelaCompra 
         BackColor       =   &H8000000D&
         Caption         =   "Cancela Compra"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   525
         TabIndex        =   30
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   4425
         Width           =   1965
      End
      Begin VB.CheckBox chkCompras 
         BackColor       =   &H8000000D&
         Caption         =   "COMPRAS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   465
         Left            =   150
         TabIndex        =   29
         Top             =   3975
         Width           =   1890
      End
      Begin VB.CheckBox chkUsuarios 
         BackColor       =   &H8000000D&
         Caption         =   "Usuarios"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   525
         TabIndex        =   24
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   6150
         Width           =   1065
      End
      Begin VB.CheckBox chkCierreValesDestajo 
         BackColor       =   &H8000000D&
         Caption         =   "Cierres Vales Destajo"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2325
         TabIndex        =   23
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1500
         Width           =   2490
      End
      Begin VB.CheckBox chkCancelarLotes 
         BackColor       =   &H8000000D&
         Caption         =   "Cancelar Lotes"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   450
         TabIndex        =   22
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1500
         Width           =   1965
      End
      Begin VB.CheckBox chkActualizaCostosconsumos 
         BackColor       =   &H8000000D&
         Caption         =   "Actualiza Costos de Consumos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   5250
         TabIndex        =   21
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   750
         Width           =   2790
      End
      Begin VB.CheckBox chkLiberaConsumos 
         BackColor       =   &H8000000D&
         Caption         =   "Libera Consumos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2775
         TabIndex        =   20
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   750
         Width           =   2340
      End
      Begin VB.CheckBox chkProduccion 
         BackColor       =   &H8000000D&
         Caption         =   "PRODUCCION"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   465
         Left            =   150
         TabIndex        =   19
         Top             =   1125
         Width           =   1890
      End
      Begin VB.CheckBox chkRevisaConsumos 
         BackColor       =   &H8000000D&
         Caption         =   "Revisa Consumos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   450
         TabIndex        =   18
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   750
         Width           =   2340
      End
      Begin VB.CheckBox chkNomina 
         BackColor       =   &H8000000D&
         Caption         =   "NOMINA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   315
         Left            =   225
         TabIndex        =   17
         Top             =   5700
         Width           =   1890
      End
      Begin VB.CheckBox chkCancelaVenta 
         BackColor       =   &H8000000D&
         Caption         =   "Cancelar Venta"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   450
         TabIndex        =   15
         Top             =   3000
         Width           =   2190
      End
      Begin VB.CheckBox chkCobranza 
         BackColor       =   &H8000000D&
         Caption         =   "COBRANZA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   465
         Left            =   150
         TabIndex        =   14
         Top             =   3450
         Width           =   1890
      End
      Begin VB.CheckBox chkVentas 
         BackColor       =   &H8000000D&
         Caption         =   "VENTAS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   465
         Left            =   150
         TabIndex        =   13
         Top             =   2625
         Width           =   1890
      End
      Begin VB.CheckBox chkPagos 
         BackColor       =   &H8000000D&
         Caption         =   "PAGOS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   465
         Left            =   150
         TabIndex        =   12
         Top             =   5025
         Width           =   1890
      End
      Begin VB.CheckBox chkCostos 
         BackColor       =   &H8000000D&
         Caption         =   "COSTOS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFF80&
         Height          =   465
         Left            =   150
         TabIndex        =   11
         Top             =   300
         Width           =   1890
      End
   End
   Begin VB.TextBox txtUsuario 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   375
      TabIndex        =   0
      Top             =   975
      Width           =   2265
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Cve Usuario:"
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
      Height          =   240
      Left            =   8925
      TabIndex        =   28
      Top             =   0
      Width           =   1365
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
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
      Height          =   240
      Left            =   2925
      TabIndex        =   27
      Top             =   675
      Width           =   2190
   End
   Begin VB.Label lblModifica 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   450
      TabIndex        =   16
      Top             =   75
      Width           =   2265
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Confirma contraseña:"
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
      Height          =   240
      Left            =   2775
      TabIndex        =   10
      Top             =   1650
      Width           =   2265
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Contraseña:"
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
      Height          =   240
      Left            =   375
      TabIndex        =   8
      Top             =   1650
      Width           =   2190
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario:"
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
      Height          =   240
      Left            =   375
      TabIndex        =   6
      Top             =   675
      Width           =   2190
   End
End
Attribute VB_Name = "frmUsuarios"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rsUsuarios As ADODB.Recordset

Private Sub btnAnterior_Click()
    On Error GoTo error
    If Me.lblModifica = "MODIFICA" Then rsUsuarios.MovePrevious Else rsUsuarios.MoveLast
    Me.txtUsuario = rsUsuarios!Usuario
    txtUsuario_Validate True
    Exit Sub
error:
    If rsUsuarios.BOF Or rsUsuarios.EOF Then MsgBox "No hay mas usuarios", vbInformation: rsUsuarios.MoveNext Else MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    Dim rs As New ADODB.Recordset
    If Me.txtUsuario = "" Then MsgBox "El usuario no puede ir vacio": Exit Sub
    If Me.txtContraseña = "" Then MsgBox "La contraseña no puede ir vacia": Exit Sub
    If Me.txtContraseña <> Me.txtConfirmar Then MsgBox "Debe asegurarse de que las contraseñas coincidan", vbExclamation, "Denegado": Exit Sub
    If UCase(Me.txtCveUsuario) = "0" Then MsgBox "Usuario no permitido para su modificacion", vbCritical, "Denegado": Exit Sub
    If UCase(Me.txtCveUsuario) = "1" Then MsgBox "Usuario no permitido para su modificacion", vbCritical, "Denegado": Exit Sub
    If UCase(txtUsuario) = "ADMIN" Or UCase(txtUsuario) = "ADMIN2" Or UCase(txtUsuario) = "INICIAL" Then
        MsgBox "USUARIO NO ADMINISTRABLE"
        btnNuevo_Click
        Exit Sub
    End If
    If Me.lblModifica = "MODIFICA" Then
        rs.Open "SELECT * FROM usuarios WHERE usuario = '" & Me.txtUsuario & "'", de.cn, adOpenDynamic, adLockOptimistic
        If rs.RecordCount = 0 Then
            MsgBox "usuario no encontrado"
            Exit Sub
        End If
        rs!contraseÑa = Me.txtContraseña
        
        rs!Nombre = txtNombre
        rs!costos = chkCostos.Value
        rs!Produccion = chkProduccion
        rs!ventas = chkVentas
        rs!cobranza = chkCobranza
        rs!compras = chkCompras
        rs!Almacenpt = chkAlmacenPt
        rs!nominas = chkNomina
        rs!pagosprov = chkPagos
        rs!cancelavta = chkCancelaVenta
        rs!ModificaDatosEmpresa = chkModificaEmpres
        rs!consumosrevisados = chkRevisaConsumos
        rs!consumosliberados = chkLiberaConsumos
        rs!ActualizaCostosconsumos = chkActualizaCostosconsumos
        rs!cancelarentradamp = chkCancelaCompra
        rs!modificacostosMP = chkModificaCostos
        rs!cierrevalesdestajos = chkCierreValesDestajo
        rs!cancelalote = chkCancelarLotes
        rs!modificaprov = chkModificaDatosProveedor
        rs!ModificUSUARIO = chkUsuarios
        rs!sinavances = chkLotesSinAvances
        rs!paquetesoc = chkPaquetesOC
        rs!recibepaquete = ChkRecibepaquetesoc
        rs!modificaprecio = chkModificaPrecio
        rs!ReimprimeDestajos = chkReimVD
        rs!paressueltos = chkParesSueltos
         rs!ordenHojaCostos = chkOrdenHojaCostos
         rs!SESIONES = chkSesiones
         rs!regavan = chkAvances
         rs!gencontrarecibo = chkGenCR
         rs!aplicacontrarecibo = ChkAplicaCR
         rs!Auxcompras = chkAuxCompras
         rs!Auxventas = ChkAuxVentas
         rs!Antigcompras = chkAntigCompras
         rs!Antigventas = chkAntigVentas
         rs!ContraCompras = ChkContraCompras
         
         
        
        
        
        
        
        rs.Update
        MsgBox "Los cambios han sido guardados", vbInformation, "Hecho!"
    Else
        rs.Open "SELECT * FROM usuarios", de.cn, adOpenKeyset, adLockOptimistic
        rs.AddNew
        
        rs!Usuario = Me.txtUsuario
        rs!contraseÑa = Me.txtContraseña
        rs!Nombre = txtNombre
        rs!costos = chkCostos.Value
        rs!Produccion = chkProduccion
        rs!ventas = chkVentas
        rs!cobranza = chkCobranza
        rs!compras = chkCompras
        rs!Almacenpt = chkAlmacenPt
        rs!nominas = chkNomina
        rs!pagosprov = chkPagos
        rs!cancelavta = chkCancelaVenta
        rs!ModificaDatosEmpresa = chkModificaEmpres
        rs!consumosrevisados = chkRevisaConsumos
        rs!consumosliberados = chkLiberaConsumos
        rs!ActualizaCostosconsumos = chkActualizaCostosconsumos
        rs!cancelarentradamp = chkCancelaCompra
        rs!modificacostosMP = chkModificaCostos
        rs!cierrevalesdestajos = chkCierreValesDestajo
        rs!cancelalote = chkCancelarLotes
        rs!modificaprov = chkModificaDatosProveedor
        rs!ModificUSUARIO = chkUsuarios
        rs!sinavances = chkLotesSinAvances
        rs!paquetesoc = chkPaquetesOC
        rs!recibepaquete = ChkRecibepaquetesoc
        rs!modificaprecio = chkModificaPrecio
        rs!ReimprimeDestajos = chkReimVD
        rs!paressueltos = chkParesSueltos
        rs!ordenHojaCostos = chkOrdenHojaCostos
        rs!SESIONES = chkSesiones
         rs!regavan = chkAvances
        rs!gencontrarecibo = chkGenCR
         rs!aplicacontrarecibo = ChkAplicaCR
         rs!Auxcompras = chkAuxCompras
         rs!Auxventas = ChkAuxVentas
         rs!Antigcompras = chkAntigCompras
         rs!Antigventas = chkAntigVentas
         rs!ContraCompras = ChkContraCompras
         
         
        rs.Update
        MsgBox "Se ha guardado el nuevo usuario", vbInformation, "Hecho!"
    End If
    rsUsuarios.Requery
End Sub

Private Sub btnNuevo_Click()
    Me.txtUsuario = ""
    Me.txtCveUsuario = ""
    txtUsuario_Validate True
    Me.txtUsuario.SetFocus
End Sub

Private Sub btnSiguiente_Click()
    On Error GoTo error
    If Me.lblModifica = "MODIFICA" Then rsUsuarios.MoveNext Else rsUsuarios.MoveFirst
    Me.txtUsuario = rsUsuarios!Usuario
    txtUsuario_Validate True
    Exit Sub
error:
    If rsUsuarios.BOF Or rsUsuarios.EOF Then MsgBox "No hay mas usuarios", vbInformation: rsUsuarios.MovePrevious Else MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub Form_Load()
    Set rsUsuarios = New ADODB.Recordset
    rsUsuarios.Open "SELECT * FROM usuarios WHERE cveusuario > 1 ", de.cn, adOpenKeyset, adLockReadOnly
End Sub





Private Sub txtContraseña_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then Me.txtConfirmar.SetFocus
End Sub

'Private Sub txtCveUsuario_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then txtcveUsuario_Validate True: Me.txtUsuario.SetFocus
'End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then Me.txtContraseña.SetFocus
End Sub

Private Sub txtUsuario_Change()
    'Me.lblModifica = "NUEVO"
    'btnNuevo_Click
End Sub

Private Sub txtUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtUsuario_Validate True: Me.txtNombre.SetFocus
End Sub

Private Sub txtUsuario_Validate(Cancel As Boolean)
    Dim rs As New ADODB.Recordset
    If UCase(txtUsuario) = "ADMIN" Or UCase(txtUsuario) = "ADMIN2" Or UCase(txtUsuario) = "INICIAL" Then
        MsgBox "USUARIO NO ADMINISTRABLE"
        btnNuevo_Click
        Exit Sub
    End If
        
    
        rs.Open "SELECT * FROM usuarios WHERE usuario = '" & Me.txtUsuario & "' AND cveusuario >= 1", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.BOF Or rs.EOF Then Me.lblModifica = "NUEVO" Else Me.lblModifica = "MODIFICA"
    If Me.lblModifica = "MODIFICA" Then
        txtCveUsuario = rs!cveusuario
        txtUsuario = rs!Usuario
        Me.txtContraseña = rs!contraseÑa
        Me.txtConfirmar = rs!contraseÑa
        
         txtNombre = rs!Nombre
         chkCostos.Value = rs!costos
         chkProduccion = rs!Produccion
         chkVentas = rs!ventas
         chkCobranza = rs!cobranza
         chkCompras = rs!compras
         chkAlmacenPt = rs!Almacenpt
         chkNomina = rs!nominas
         chkPagos = rs!pagosprov
         chkCancelaVenta = rs!cancelavta
        chkModificaEmpres = rs!ModificaDatosEmpresa
         chkRevisaConsumos = rs!consumosrevisados
         chkLiberaConsumos = rs!consumosliberados
          chkActualizaCostosconsumos = rs!ActualizaCostosconsumos
         chkCancelaCompra = rs!cancelarentradamp
         chkModificaCostos = rs!modificacostosMP
         chkCierreValesDestajo = rs!cierrevalesdestajos
         chkCancelarLotes = rs!cancelalote
         chkModificaDatosProveedor = rs!modificaprov
         chkUsuarios = rs!ModificUSUARIO
          chkLotesSinAvances = rs!sinavances
           chkPaquetesOC = rs!paquetesoc
        ChkRecibepaquetesoc = rs!recibepaquete
        chkModificaPrecio = rs!modificaprecio
         chkReimVD = rs!ReimprimeDestajos
        chkParesSueltos = rs!paressueltos
        If IsNull(rs!ordenHojaCostos) Then chkOrdenHojaCostos = 0 Else chkOrdenHojaCostos.Value = rs!ordenHojaCostos
        If IsNull(rs!SESIONES) Then chkSesiones = 0 Else chkSesiones.Value = rs!SESIONES
        If IsNull(rs!regavan) Then chkAvances = 0 Else chkAvances.Value = rs!regavan
        If IsNull(rs!gencontrarecibo) Then chkGenCR = 0 Else chkGenCR.Value = rs!gencontrarecibo
        If IsNull(rs!aplicacontrarecibo) Then ChkAplicaCR = 0 Else ChkAplicaCR.Value = rs!aplicacontrarecibo
        If IsNull(rs!Auxcompras) Then chkAuxCompras = 0 Else chkAuxCompras.Value = rs!Auxcompras
        If IsNull(rs!Auxventas) Then ChkAuxVentas = 0 Else ChkAuxVentas.Value = rs!Auxventas
        If IsNull(rs!Antigventas) Then chkAntigVentas = 0 Else chkAntigVentas.Value = rs!Antigventas
        If IsNull(rs!Antigcompras) Then chkAntigCompras = 0 Else chkAntigCompras.Value = rs!Antigcompras
        If IsNull(rs!ContraCompras) Then ChkContraCompras = 0 Else ChkContraCompras.Value = rs!ContraCompras
        
        
    Else
        Me.txtContraseña = ""
        Me.txtConfirmar = ""
        
         txtNombre = ""
         chkCostos.Value = 0
         chkProduccion = 0
         chkVentas = 0
         chkCobranza = 0
         chkCompras = 0
         chkAlmacenPt = 0
         chkNomina = 0
         chkPagos = 0
         chkCancelaVenta = 0
        chkModificaEmpres = 0
         chkRevisaConsumos = 0
         chkLiberaConsumos = 0
          chkActualizaCostosconsumos = 0
         chkCancelaCompra = 0
         chkModificaCostos = 0
         chkCierreValesDestajo = 0
         chkCancelarLotes = 0
         chkModificaDatosProveedor = 0
         chkUsuarios = 0
         chkLotesSinAvances = 0
          chkPaquetesOC = 0
        ChkRecibepaquetesoc = 0
        chkModificaPrecio = 0
        chkReimVD = 0
        chkParesSueltos = 0
        chkOrdenHojaCostos = 0
        chkSesiones = 0
        chkAvances = 0
        chkGenCR = 0
        ChkAplicaCR = 0
    End If
End Sub


