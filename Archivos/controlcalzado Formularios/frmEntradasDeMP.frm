VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmEntradasDeMP 
   BackColor       =   &H00BF6624&
   Caption         =   "Entradas de material"
   ClientHeight    =   10095
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   16290
   LinkTopic       =   "Form1"
   ScaleHeight     =   10095
   ScaleWidth      =   16290
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Height          =   945
      Left            =   300
      TabIndex        =   74
      Top             =   3225
      Width           =   15435
      Begin VB.TextBox txtPrograma 
         Height          =   285
         Left            =   885
         TabIndex        =   10
         Top             =   150
         Width           =   1425
      End
      Begin VB.TextBox txtMaquila 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   780
         TabIndex        =   11
         Top             =   525
         Width           =   795
      End
      Begin VB.TextBox txtCortador 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10635
         TabIndex        =   13
         Top             =   525
         Width           =   795
      End
      Begin VB.TextBox txtBanda 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6285
         TabIndex        =   12
         Top             =   525
         Width           =   795
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Programa:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   81
         Top             =   180
         Width           =   795
      End
      Begin VB.Label lblMaquila 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1620
         TabIndex        =   80
         Top             =   585
         Width           =   4050
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Maquila:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   120
         TabIndex        =   79
         Top             =   585
         Width           =   645
      End
      Begin VB.Label lblCortador 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   11475
         TabIndex        =   78
         Top             =   585
         Width           =   3825
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Cortador:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   9975
         TabIndex        =   77
         Top             =   585
         Width           =   720
      End
      Begin VB.Label lblBanda 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   7125
         TabIndex        =   76
         Top             =   585
         Width           =   2775
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Banda:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   5700
         TabIndex        =   75
         Top             =   600
         Width           =   525
      End
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1905
      MaskColor       =   &H80000013&
      Picture         =   "frmEntradasDeMP.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1140
      Picture         =   "frmEntradasDeMP.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   375
      Picture         =   "frmEntradasDeMP.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2670
      MaskColor       =   &H80000013&
      Picture         =   "frmEntradasDeMP.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   9225
      Width           =   760
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Height          =   2460
      Left            =   300
      TabIndex        =   62
      Top             =   720
      Width           =   11640
      Begin VB.TextBox txtOrdenCompra 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   8280
         TabIndex        =   83
         Top             =   170
         Visible         =   0   'False
         Width           =   1275
      End
      Begin VB.TextBox txtRazonSocial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1200
         TabIndex        =   4
         Top             =   1250
         Width           =   795
      End
      Begin VB.ComboBox cboMonedas 
         Height          =   315
         Left            =   4740
         TabIndex        =   1
         Top             =   170
         Width           =   1875
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   315
         Left            =   1440
         TabIndex        =   6
         Top             =   1980
         Width           =   7695
      End
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1080
         TabIndex        =   3
         Top             =   880
         Width           =   795
      End
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   975
         TabIndex        =   5
         Top             =   1595
         Width           =   795
      End
      Begin VB.TextBox txtConcepto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1080
         TabIndex        =   2
         Top             =   520
         Width           =   795
      End
      Begin VB.TextBox txtReferencia 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1155
         TabIndex        =   0
         Top             =   180
         Width           =   2670
      End
      Begin VB.Label lblOrdenCompra 
         BackStyle       =   0  'Transparent
         Caption         =   "Orden de compra:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   6960
         TabIndex        =   82
         Top             =   220
         Visible         =   0   'False
         Width           =   1395
      End
      Begin VB.Label lblRazonSocial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2040
         TabIndex        =   73
         Top             =   1275
         Width           =   4830
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Razón social:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   225
         TabIndex        =   72
         Top             =   1275
         Width           =   1020
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Moneda:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4050
         TabIndex        =   71
         Top             =   240
         Width           =   600
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   70
         Top             =   2025
         Width           =   1095
      End
      Begin VB.Label Proveedor 
         BackStyle       =   0  'Transparent
         Caption         =   "Proveedor:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   69
         Top             =   930
         Width           =   795
      End
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1980
         TabIndex        =   68
         Top             =   930
         Width           =   4455
      End
      Begin VB.Label lblAlmacen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1875
         TabIndex        =   67
         Top             =   1650
         Width           =   4455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Almacen:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   66
         Top             =   1650
         Width           =   735
      End
      Begin VB.Label lblConcepto 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1950
         TabIndex        =   65
         Top             =   615
         Width           =   2745
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Concepto:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   64
         Top             =   620
         Width           =   795
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Referencia:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   63
         Top             =   240
         Width           =   945
      End
   End
   Begin VB.TextBox txtCancelacion 
      Height          =   315
      Left            =   1905
      TabIndex        =   18
      Top             =   8430
      Width           =   7695
   End
   Begin VB.TextBox txtSubtotal 
      Alignment       =   1  'Right Justify
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   280
      Left            =   14235
      TabIndex        =   51
      Top             =   8370
      Width           =   1500
   End
   Begin VB.TextBox txtDescuento 
      Alignment       =   1  'Right Justify
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   280
      Left            =   14235
      TabIndex        =   50
      Top             =   8670
      Width           =   1500
   End
   Begin VB.TextBox txtIVA 
      Alignment       =   1  'Right Justify
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   280
      Left            =   14235
      TabIndex        =   49
      Top             =   9270
      Width           =   1500
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   1  'Right Justify
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   280
      Left            =   14235
      TabIndex        =   48
      Top             =   9570
      Width           =   1500
   End
   Begin VB.TextBox txtPorcentajeDesc 
      Alignment       =   2  'Center
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   280
      Left            =   13620
      TabIndex        =   19
      Top             =   8670
      Width           =   600
   End
   Begin VB.TextBox txtNuevoSubtotal 
      Alignment       =   1  'Right Justify
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   280
      Left            =   14235
      TabIndex        =   47
      Top             =   8970
      Width           =   1500
   End
   Begin VB.TextBox txtTasaIVA 
      Alignment       =   2  'Center
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   280
      Left            =   13620
      TabIndex        =   20
      Top             =   9270
      Width           =   600
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5040
      Picture         =   "frmEntradasDeMP.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   9225
      Width           =   760
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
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
      Height          =   555
      Left            =   345
      TabIndex        =   44
      Top             =   135
      Width           =   1755
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   " B"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   900
         TabIndex        =   46
         Top             =   240
         Width           =   585
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   240
         TabIndex        =   45
         Top             =   240
         Value           =   -1  'True
         Width           =   600
      End
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4275
      Picture         =   "frmEntradasDeMP.frx":2913
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   735
      Left            =   6585
      Picture         =   "frmEntradasDeMP.frx":2D70
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmEntradasDeMP.frx":31F9
      DownPicture     =   "frmEntradasDeMP.frx":3AC3
      DragIcon        =   "frmEntradasDeMP.frx":438D
      Height          =   735
      Left            =   5805
      MouseIcon       =   "frmEntradasDeMP.frx":4C57
      Picture         =   "frmEntradasDeMP.frx":5521
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Imprimir"
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7605
      Picture         =   "frmEntradasDeMP.frx":5DEB
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   3510
      Picture         =   "frmEntradasDeMP.frx":6306
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   9225
      Width           =   760
   End
   Begin VB.TextBox txtFolio 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   3045
      MaxLength       =   8
      TabIndex        =   39
      Top             =   315
      Width           =   1275
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   1185
      Left            =   300
      TabIndex        =   35
      Top             =   4170
      Width           =   15450
      Begin VB.CommandButton btnAgregar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   960
         Left            =   12525
         Picture         =   "frmEntradasDeMP.frx":6BD0
         Style           =   1  'Graphical
         TabIndex        =   17
         Top             =   150
         Width           =   900
      End
      Begin VB.TextBox txtPrecio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   11055
         TabIndex        =   16
         Top             =   690
         Width           =   1400
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   11055
         TabIndex        =   15
         Top             =   315
         Width           =   1400
      End
      Begin VB.TextBox txtMaterial 
         Height          =   285
         Left            =   900
         TabIndex        =   14
         Top             =   330
         Width           =   900
      End
      Begin VB.Label s 
         BackStyle       =   0  'Transparent
         Caption         =   "Precio:"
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
         Height          =   225
         Left            =   9900
         TabIndex        =   43
         Top             =   765
         Width           =   825
      End
      Begin VB.Label lblMaterial 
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
         Height          =   270
         Left            =   1875
         TabIndex        =   38
         Top             =   360
         Width           =   6900
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Cantidad:"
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
         Height          =   225
         Left            =   9900
         TabIndex        =   37
         Top             =   390
         Width           =   825
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Material:"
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
         Height          =   225
         Left            =   120
         TabIndex        =   36
         Top             =   375
         Width           =   795
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Referencias "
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
      Height          =   1455
      Left            =   12075
      TabIndex        =   31
      Top             =   750
      Width           =   3675
      Begin VB.TextBox txtRecibio 
         Height          =   285
         Left            =   945
         TabIndex        =   8
         Top             =   630
         Width           =   2625
      End
      Begin VB.TextBox txtRealizo 
         Height          =   285
         Left            =   945
         TabIndex        =   7
         Top             =   300
         Width           =   2625
      End
      Begin VB.TextBox txtAutorizo 
         Height          =   285
         Left            =   945
         TabIndex        =   9
         Top             =   990
         Width           =   2625
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Recibió:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   135
         TabIndex        =   34
         Top             =   690
         Width           =   795
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Realizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   135
         TabIndex        =   33
         Top             =   315
         Width           =   795
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Autorizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   135
         TabIndex        =   32
         Top             =   1005
         Width           =   795
      End
   End
   Begin FPSpreadADO.fpSpread sprEntradas 
      Height          =   2895
      Left            =   285
      TabIndex        =   42
      Top             =   5460
      Width           =   15480
      _Version        =   524288
      _ExtentX        =   27305
      _ExtentY        =   5106
      _StockProps     =   64
      ArrowsExitEditMode=   -1  'True
      EditModeReplace =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   8
      MaxRows         =   1
      SpreadDesigner  =   "frmEntradasDeMP.frx":73E0
   End
   Begin VB.Label lblEstatus 
      Alignment       =   2  'Center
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
      Left            =   5385
      TabIndex        =   61
      Top             =   375
      Width           =   2655
   End
   Begin VB.Label lblFecha 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d.MMMM yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   3
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   5325
      TabIndex        =   60
      Top             =   135
      Width           =   2730
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4665
      TabIndex        =   59
      Top             =   435
      Width           =   555
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4665
      TabIndex        =   58
      Top             =   135
      Width           =   555
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Motivo Cancelación"
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   405
      TabIndex        =   57
      Top             =   8490
      Width           =   1575
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Subtotal:"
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
      Left            =   12360
      TabIndex        =   56
      Top             =   8430
      Width           =   855
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Descuento:  %"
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
      Left            =   12360
      TabIndex        =   55
      Top             =   8730
      Width           =   1275
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "IVA:"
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
      Left            =   12360
      TabIndex        =   54
      Top             =   9330
      Width           =   555
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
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
      Left            =   12360
      TabIndex        =   53
      Top             =   9630
      Width           =   555
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "Nuevo subtotal:"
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
      Left            =   12360
      TabIndex        =   52
      Top             =   9030
      Width           =   1575
   End
   Begin VB.Label lblIndica 
      BackStyle       =   0  'Transparent
      Caption         =   "NUEVO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   270
      Left            =   11085
      TabIndex        =   41
      Top             =   195
      Width           =   1950
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   2265
      TabIndex        =   40
      Top             =   315
      Width           =   720
   End
End
Attribute VB_Name = "frmEntradasDeMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim rsiva As ADODB.Recordset
Dim varSubTotal As Double
Dim varSubTotalDescuento As Double
Dim varIVA As Double
Dim varDescuento As Double
Dim varTotal As Double
Dim varValidarExistencia As Boolean

Private Sub validoExistencia()
    On Error GoTo error
    Dim r As Double
    Dim rs As ADODB.Recordset
    Dim varMaterial As Integer
    Dim varCantidad As Double
    
    Set rs = New ADODB.Recordset
    
    
   
    With sprEntradas
        If .MaxRows < 1 Then Exit Sub
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2: varMaterial = Val(Format(.Text, "#0.00"))
                .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
               
                    If rs.State = 1 Then rs.Close
                    rs.Open "select * from inventariomp where material = " & varMaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
                    
                    If varCantidad > rs!Existencia Then
                        MsgBox "Se excede la cantidad en inventario para el material: " & varMaterial & " ", vbCritical: varValidarExistencia = True: Exit Sub
                
                    End If
                
                varValidarExistencia = False
            Next
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub LlenaIVA()
    Set rsiva = New ADODB.Recordset
    
    If rsiva.State = 1 Then rsiva.Close
    rsiva.Open "select iva from empresa ", de.cn, adOpenKeyset
    
    txtTasaIVA = rsiva!Iva
End Sub

Private Sub LlenaNavega()

    If rsNavega.State = 1 Then rsNavega.Close
    rsNavega.Open "select foliokardexmp from enckardexmp k inner join ConceptosMovMP c on k.concepto = c.cveconcepto   where efecto = 'E' ", de.cn, adOpenKeyset, adLockReadOnly
    
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim i As Double
    Dim r As Double
    
    rs.Open "select  ek.fechamov,ek.OC, ek.estatus, referencia, ek.FolioKardexMP, ek.Tipo, ek.Concepto as cveConcepto, ump.Unidad, c.Concepto, ek.Almacen as cvealmacen, al.almacen, moneda, ek.Proveedor as cveproveedor, p.Proveedor, rs.cverazonsocial, rs.razonsocial, Programa, cortador, Realizo, recibio, " & _
        "renglon, dk.material as cveMaterial, m.material, pu, cantidad, Importe, autorizo, Subtotal, Descuento,  TasaDescuento, TasaIva, IVA, total, observaciones " & _
        "from enckardexmp  ek " & _
        "inner join DetKardexMP dk on ek.foliokardexmp = dk.FolioKardexMP " & _
        "inner join materiales m on  dk.Material = m.cveMaterial " & _
        "inner join Proveedores p on ek.Proveedor = p.cveProveedor " & _
        "inner join razonessocialesprov rs on ek.proveedor = rs.proveedor and ek.razonsocial = rs.cverazonsocial " & _
        "inner join ConceptosMovMP c on  ek.Concepto = c.cveConcepto " & _
        "inner join almacenes al on  ek.Almacen = al.cvealmacen " & _
        "inner join UnidadesMP ump on m.UnidadCpa = ump.cveunidad " & _
        "where ek.foliokardexmp = " & Val(txtFolio) & "  and c.efecto = 'E' ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
    
    lblIndica = "CONSULTA"

    If rs!tipo = "A" Then optA.Value = True
    If rs!tipo = "B" Then optB.Value = True
    
    

    'lblFecha = rsEnc!Fecalta

    If rs!estatus = "C" Then lblEstatus = "CANCELADA" Else lblEstatus = "ACTIVA"
    txtReferencia = rs!referencia
    txtProveedor = rs!cveproveedor
    lblProveedor = rs!Proveedor
    txtConcepto = rs!cveconcepto
    lblConcepto = rs!concepto
    txtAlmacen = rs!cvealmacen
    lblAlmacen = rs!almacen
    txtRealizo = rs!realizo
    txtAutorizo = rs!autorizo
    txtRecibio = rs!recibio
    txtSubtotal = rs!subtotal
    txtIVA = rs!Iva
    txtTasaIVA = rs!TASAIVA
    txtPorcentajeDesc = rs!TasaDescuento
    txtDescuento = rs!descuento
    txtTotal = rs!Total
    lblFecha = rs!fechamov
        
    txtObservaciones = rs!Observaciones
    
    With cboMonedas
        For i = 0 To .ListCount - 1
            If .ItemData(i) = rs!Moneda Then
               .ListIndex = i
               Exit For
            End If
        Next i
    End With
    
    If rs!cveconcepto = 6 Then
        Me.txtOrdenCompra.Visible = True
        Me.lblOrdenCompra.Visible = True
        If rs!oc = 0 Or IsNull(rs!oc) Then Me.txtOrdenCompra = "" Else Me.txtOrdenCompra = rs!oc
    Else
        Me.txtOrdenCompra.Visible = False
        Me.lblOrdenCompra.Visible = False
        Me.txtOrdenCompra = ""
    End If
        
    With sprEntradas
           .MaxRows = rs.RecordCount
           rs.MoveFirst
           r = 1
           Do While Not rs.EOF
               .Row = r
               .Col = 1: .Text = rs!renglon
               .Col = 2: .Text = rs!cvematerial
               .Col = 3: .Text = rs!material
               .Col = 4: .Text = rs!unidad
               .Col = 5: .Text = Format(rs!cantidad, "#,##0.00")
               .Col = 6: .Text = Format(rs!pu, "#,##0.00")
               .Col = 7: .Text = Format(rs!importe, "#,##0.00")

               rs.MoveNext
               r = r + 1
           Loop
       End With
       SumaCantidad
    End If
End Sub

Private Sub LimpiaCampos()
    txtReferencia = ""
    txtProveedor = ""
    txtConcepto = ""
    lblConcepto = ""
    txtAlmacen = ""
    LlenaMonedas
    txtObservaciones = ""
    txtRealizo = ""
    txtRecibio = ""
    txtAutorizo = ""
    txtMaterial = ""
    txtCantidad = ""
    txtPrecio = ""
    txtSubtotal = ""
    txtIVA = ""
    txtTasaIVA = ""
    txtPorcentajeDesc = ""
    txtDescuento = ""
    txtTotal = ""
    txtNuevoSubtotal = ""
    If optA = True Then LlenaIVA
    lblFecha = Date
    lblEstatus = ""
    
    varSubTotal = 0
    varSubTotalDescuento = 0
    varIVA = 0
    varDescuento = 0
    varTotal = 0

    sprEntradas.MaxRows = 0
    lblIndica = "NUEVO"
End Sub

Private Sub LlenaMonedas()
    Dim rsMoneda As ADODB.Recordset
    Set rsMoneda = New ADODB.Recordset

    Dim i

    rsMoneda.Open "select * from monedas", de.cn, adOpenKeyset, adLockReadOnly
    cboMonedas.Clear

    With cboMonedas
        If rsMoneda.RecordCount > 0 Then
            rsMoneda.MoveFirst
            Do While Not rsMoneda.EOF
                .AddItem rsMoneda!Moneda
                .ItemData(.NewIndex) = rsMoneda!cvemoneda
                rsMoneda.MoveNext
            Loop
            cboMonedas.ListIndex = 0
        End If
     End With
    
End Sub

Private Sub SumaCantidad()
    Dim varTotalCantidad As Double
    Dim rsiva As ADODB.Recordset
    Dim r As Integer

    Set rsiva = New ADODB.Recordset
    
    If rsiva.State = 1 Then rsiva.Close
    rsiva.Open "select iva from empresa ", de.cn, adOpenKeyset
    
    With sprEntradas
        If .MaxRows < 1 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 7
            varTotalCantidad = varTotalCantidad + Val(Format(.Text, "#0.00"))
        Next

        '' calculo el porcentaje si hay descuento
        If txtPorcentajeDesc <> "" Or txtDescuento <> "" Then
            txtSubtotal = varTotalCantidad
            If txtPorcentajeDesc = "" Or txtPorcentajeDesc = "0" Then
                varDescuento = txtDescuento
                txtDescuento = varDescuento
            Else
                varDescuento = Val(Format(txtPorcentajeDesc, "#0.00")) / 100 * varTotalCantidad
            End If
        End If
     
        '''subtotal
         
        If varDescuento > 1 Then
            varSubTotalDescuento = varTotalCantidad - varDescuento
            varSubTotal = varTotalCantidad
        Else
            varSubTotal = varTotalCantidad
            varSubTotalDescuento = 0
        End If

        ''calcular iva
        If optA = True Then
            If txtTasaIVA <> rsiva!Iva Then
                If varSubTotalDescuento > 0 Then
                    varIVA = txtTasaIVA / 100 * varSubTotalDescuento
                Else
                    varIVA = rsiva!Iva / 100 * varSubTotal
                End If
            Else
                If varSubTotalDescuento > 0 Then
                    varIVA = txtTasaIVA / 100 * varSubTotalDescuento
                Else
                    varIVA = txtTasaIVA / 100 * varSubTotal
                End If
            End If
        End If
        
        ''calculo el valor total
        If varSubTotalDescuento > 0 Then
           varTotal = Format((varIVA + varSubTotalDescuento), "#,##0.00")
        Else
           varTotal = Format((varIVA + varSubTotal), "#,##0.00")
        End If
    End With
    
    txtSubtotal = Format(varTotalCantidad, "#,##0.00")
    txtNuevoSubtotal = Format(varSubTotalDescuento, "#,##0.00")
    txtDescuento = Format(varDescuento, "#,##0.00")
    txtIVA = Format(varIVA, "#,##0.00")
    txtTotal = Format(varTotal, "#,##0.00")
End Sub

Private Sub btnAgregar_Click()
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
   
    Set rs = New ADODB.Recordset
    
    If optA = True Then
        LlenaIVA
    End If
    
    If txtConcepto = "" Then MsgBox "Favor de indicar el concepto", vbCritical: txtConcepto.SetFocus: Exit Sub
    If txtAlmacen = "" Then MsgBox "Favor de indicar el almacen", vbCritical: txtPrecio.SetFocus: Exit Sub
    If txtMaterial = "" Then MsgBox "Favor de indicar el material", vbCritical: txtPrecio.SetFocus: Exit Sub
    If txtCantidad = "" Then MsgBox "Favor de indicar la cantidad", vbCritical: txtCantidad.SetFocus: Exit Sub
    If txtPrecio = "" Then MsgBox "Favor de indicar el precio", vbCritical: txtPrecio.SetFocus: Exit Sub
    
    
    rs.Open "select cveMaterial, Material,unidadcpa as unidad, u.Unidad  from materiales m inner join UnidadesMP u on m.unidadcpa = u.cveUnidad where cvematerial = " & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    
    With sprEntradas
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
       
        .Col = 2: .Text = rs!cvematerial
        .Col = 3: .Text = rs!material
        .Col = 4: .Text = rs!unidad
        .Col = 5: .Text = txtCantidad
        .Col = 6: .Text = txtPrecio
        .Col = 7: .Text = txtPrecio * txtCantidad
    End With

    txtCantidad = ""
    txtMaterial = ""
    txtCantidad = ""
    txtPrecio = ""
    SumaCantidad
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MovePrevious

            If .BOF Then .MoveFirst
              txtFolio = !foliokardexmp
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnCancelar_Click()
    On Error GoTo error
    
    If lblIndica <> "CONSULTA" Then MsgBox "No está en modo de consulta, no se permite la cancelación.", vbCritical, "Mensaje": Exit Sub
    If Trim(txtCancelacion) = "" Then MsgBox "Indique el motivo de cancelación.", vbExclamation, "Mensaje": txtCancelacion.SetFocus: Exit Sub
    
    Dim varTrans As Boolean
    
    Dim rs As ADODB.Recordset
    Dim rsAbono As ADODB.Recordset
    Dim rsCargo As ADODB.Recordset
    Dim rsInventario As ADODB.Recordset
    Dim rsDetKardexMP As ADODB.Recordset
    Dim rsAbonos As ADODB.Recordset
    Dim rsFolio As ADODB.Recordset
    Dim varCantidad As Double
    Dim varMaterial As Integer
    Dim varExistencia As Double
    Dim r As Double
    Dim varMotivo As String
    Dim varTipo As String
    Dim varCampos As String
    Dim varRenglon As Integer
    Dim varPU As Double
    Dim varImporte As Double
    
    Set rs = New ADODB.Recordset
    Set rsAbono = New ADODB.Recordset
    Set rsCargo = New ADODB.Recordset
    Set rsDetKardexMP = New ADODB.Recordset
    Set rsInventario = New ADODB.Recordset
    Set rsAbonos = New ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    
    varTrans = False
    
    SumaCantidad
    varProceso = "Cancela Entrada MP"
    'varUsuarioCancela = ""
    'varAutorizado = ""
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then
        MsgBox "Usuario no autorizado para este procecso", vbCritical, "Mensaje"
        Exit Sub
    End If

    de.cn.BeginTrans
    varTrans = True
    
    If optA = True Then
        varTipo = "A"
    Else
        varTipo = "B"
    End If
    
    If rs.State = 1 Then rs.Close
    rs.Open "select * from enckardexmp where FolioKardexMP = " & Val(txtFolio) & " ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs!concepto = 8 Then MsgBox "Proceso no permitido", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    '' verificar si tengo existencia
    validoExistencia
    
    If varValidarExistencia = True Then
      de.cn.CommitTrans: varTrans = False: Exit Sub
    End If
        
    ''' verificar que no se  registro ningun pago
    If rs.RecordCount > 0 Then
        rsCargo.Open "select * from CargosProv where foliocargo = " & rs!foliocargo, de.cn, adOpenKeyset, adLockReadOnly
        ''isra If rsCargo!monto <> rsCargo!saldo Then: MsgBox "Movimiento ya cuenta con abonos, no se permite cancelar", vbCritical, "Mensaje":  de.cn.CommitTrans: varTrans = False: Exit Sub
        If rsCargo!MONTO <> rsCargo!saldo Then: MsgBox "Movimiento ya cuenta con abonos, no se permite cancelar", vbCritical, "Mensaje":  de.cn.CommitTrans: varTrans = False: Exit Sub
               
        varMotivo = InputBox("Motivo de Cancelación:", "Mensaje")
        If Trim(varMotivo) = "" Then
            MsgBox "No indicó el motivo de cancelación. No se canceló la factura", vbInformation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If

        '' cambio el estatus a cancelado de la entrada
        de.cn.Execute "update enckardexmp set estatus = 'C', motivocancelacion = '" & varMotivo & "' where FolioKardexMP = " & Val(txtFolio) & ""
       
        ''genero un registro en enckardex de salida por la cancelacion
        If rsFolio.State = 1 Then rsFolio.Close
        rsFolio.Open "select isnull(max(FolioKardexMP),0) + 1 as folio from EncKardexMP ", de.cn, adOpenKeyset, adLockReadOnly
       
        varCampos = " " & rsFolio!folio & ", '" & varTipo & "', 7,  " & _
        "  " & Val(txtAlmacen) & " , " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", 0, 0, 0, '" & Trim(txtReferencia) & " ', '" & FechaServidor & "', " & _
        "  " & Val(varSubTotal) & " , " & Val(txtPorcentajeDesc) & "," & Val(varDescuento) & ", " & Val(txtTasaIVA) & "," & Val(varIVA) & ", " & Val(varTotal) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', '" & Trim(txtObservaciones) & "', 'Encabezado por cancelacion de compra' , " & txtFolio & " ,'A'," & varUsuario & ", '" & FechaYHoraServidor & "', 0  "
   
        de.cn.Execute "insert into enckardexmp values  (" & varCampos & ") "

       
        ''dejo el saldo en 0  en la tabla cargos prov
        de.cn.Execute "update cargosprov set saldo = 0 where foliocargo = " & rs!foliocargo
       
        '' recupero el folio de AbonosProv
        If rsAbono.State = 1 Then rsAbono.Close
        rsAbono.Open "select isnull(max(FolioAbono),0) + 1 as FolioAbono from AbonosProv ", de.cn, adOpenKeyset, adLockReadOnly
       
        '' Inserto el Abono al proveedor por concepto de cancelación
        de.cn.Execute " insert into abonosProv values ( " & rsAbono!folioabono & ", 2, '" & Trim(txtReferencia) & "', " & rs!Total & ", 'Cancelación en linea' , '" & FechaServidor & "'," & varUsuario & ", '" & FechaServidor & "')"
        de.cn.Execute " Insert into AbonosProvDet values( " & rsAbono!folioabono & ", " & rs!foliocargo & ", " & rs!Total & ", " & rs!Total & ", 0 )"
       
        '' en el inventario voy a restarle de lo que voy a cancelar
        If rsDetKardexMP.State = 1 Then rsDetKardexMP.Close
        rsDetKardexMP.Open "select * from detKardexmp where foliokardexmp = " & Val(txtFolio) & " ", de.cn, adOpenKeyset, adLockReadOnly
            
        If rsDetKardexMP.RecordCount > 0 Then
            With sprEntradas
                For r = 1 To .MaxRows
                    .Row = r
                    
                     varRenglon = varRenglon + 1
                    .Col = 2: varMaterial = Val(.Text)
                    .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
                    .Col = 6: varPU = Val(Format(.Text, "#0.00"))
                    .Col = 7: varImporte = Val(Format(.Text, "#0.00"))
                   
                    de.cn.Execute "insert into detkardexmp values(" & rsFolio!folio & ", " & varRenglon & ", '" & varMaterial & "', " & varPU & ", " & varCantidad & ", " & varImporte & ")"
                    
                    
                    ' afecto inventario
                    If rsInventario.State = 1 Then rsInventario.Close
                    rsInventario.Open "select * from inventarioMP where material = " & varMaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
                    If rsInventario.RecordCount > 0 Then
                        varExistencia = rsInventario!Existencia - varCantidad
                        de.cn.Execute "update inventariomp set  existencia = " & varExistencia & "  where material = " & varMaterial
                    Else
                        MsgBox "No se localiza material en inventario de MP para afectar. Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                Next
            End With
        End If
    End If
    
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Documento Cancelado con éxito", vbInformation, "Mensaje"
    MuestraDatos
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Dim rsFolio As ADODB.Recordset
    Dim rsFolioCargo As ADODB.Recordset
    Dim varCampos As String
    Dim varTipo As String
    Dim varFolioCargo As Integer
    Dim varRenglon As Integer
    Dim varMaterial As Integer
    Dim varPU As Double
    Dim varCantidad As Double
    Dim varImporte As Double
    Dim rsInventario As ADODB.Recordset
    Dim varExistencia As Double
    Dim varFolio As Double
    Dim varTrans As Boolean
    Dim varProveedor As Integer
    Dim r As Double
    Dim i As Double
   
    
    Set rs = New ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    Set rsFolioCargo = New ADODB.Recordset
    Set rsInventario = New ADODB.Recordset
    
    If lblIndica = "CONSULTA" Then MsgBox "No se puede modificar este movimiento", vbExclamation, "MENSAJE": Exit Sub
   
    
    
    If Trim(txtConcepto) = "" Then MsgBox "Indique un concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    If Trim(txtReferencia) = "" Then MsgBox "Indique la referencia", vbCritical, "Mensaje": txtReferencia.SetFocus: Exit Sub
    'If txtConcepto = 6 Then If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "MENSAJE": txtProveedor.SetFocus: Exit Sub
    If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacen", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    If txtConcepto = 8 Then MsgBox "El concepto " & Val(txtConcepto) & ", cancelación de NC, no  esta permitido.", vbCritical, "Mensaje":  Exit Sub
    If sprEntradas.MaxRows <= 0 Then MsgBox "No ha capturado el detalle.", vbCritical, "Mensaje": Exit Sub
    
    If Me.txtOrdenCompra = "" And Val(Me.txtConcepto) = 6 Then
        If MsgBox("No ha introducido el orden de compra ¿Desa continuar?", vbYesNo, "Advertencia") = vbNo Then
            Exit Sub
        End If
    End If
   
    varTrans = False
    
    SumaCantidad
    
    de.cn.BeginTrans
    varTrans = True
    
    If optA = True Then
        varTipo = "A"
    Else
        varTipo = "B"
    End If
    
    ''recupero folio del encabezado del kardex
    If rsFolio.State = 1 Then rsFolio.Close
    rsFolio.Open "select isnull(max(FolioKardexMP),0) + 1 as folio from EncKardexMP ", de.cn, adOpenKeyset, adLockReadOnly
    
    varFolio = rsFolio!folio
    
    ''recupero folio de cargos
    If txtConcepto = 6 Then
         ''recupero folio de cargos
         If rsFolioCargo.State = 1 Then rsFolioCargo.Close
         rsFolioCargo.Open "select isnull(max(FolioCargo),0) + 1 as foliocargo from CargosProv ", de.cn, adOpenKeyset, adLockReadOnly
         varFolioCargo = rsFolioCargo!foliocargo
         varProveedor = txtProveedor
    Else
         varFolioCargo = 0
         varProveedor = 0
    End If

    varCampos = " " & rsFolio!folio & ", '" & varTipo & "', " & Val(txtConcepto) & ",  " & _
    "  " & Val(Me.txtOrdenCompra) & "," & Val(txtAlmacen) & " , " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", " & Val(txtPrograma) & " , 0, 0, 0, '" & Trim(txtReferencia) & " ', '" & FechaServidor & "', " & _
    "  " & Val(varSubTotal) & " , " & Val(txtPorcentajeDesc) & "," & Val(varDescuento) & ", " & Val(txtTasaIVA) & "," & Val(varIVA) & ", " & Val(varTotal) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', '" & Trim(txtObservaciones) & "', '' , 0,'A'," & varUsuario & ", '" & FechaYHoraServidor & "', " & varFolioCargo & "  "

    de.cn.Execute "insert into enckardexmp values  (" & varCampos & ") "
    
    ''inserto en cargos si es entrada por compras
    If txtConcepto = 6 Then
        de.cn.Execute " insert into cargosprov values ( " & varFolioCargo & ", " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", '" & FechaServidor & "', 1, '" & Trim(txtReferencia) & "', " & Val(varTotal) & ", " & Val(varTotal) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & " , '" & varTipo & "' , '" & Trim(txtObservaciones) & "', " & varUsuario & ", '" & FechaServidor & "')"
    End If
     
     ''inserto el detalle del kardex
    With sprEntradas
        For r = 1 To .MaxRows
            .Row = r
             varRenglon = varRenglon + 1
            .Col = 2: varMaterial = Val(.Text)
            .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
            .Col = 6: varPU = Val(Format(.Text, "#0.00"))
            .Col = 7: varImporte = Val(Format(.Text, "#0.00"))
            
            de.cn.Execute "insert into detkardexmp values(" & varFolio & ", " & varRenglon & ", '" & varMaterial & "', " & varPU & ", " & varCantidad & ", " & varImporte & ")"
            
            ' afecto inventario
            If rsInventario.State = 1 Then rsInventario.Close
            rsInventario.Open "select * from inventarioMP where material = " & varMaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
            If rsInventario.RecordCount > 0 Then
                varExistencia = rsInventario!Existencia + varCantidad
                de.cn.Execute "update inventariomp set  existencia = " & varExistencia & "  where material = " & varMaterial
            Else
                varExistencia = varCantidad
                de.cn.Execute "insert into inventariomp values(" & Val(txtAlmacen) & ", " & varMaterial & ", " & varExistencia & " )"
            End If
        Next
    End With

    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Documento almacenado con éxito", vbInformation, "Mensaje"
    rsNavega.Requery
    txtFolio = varFolio
    MuestraDatos

    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
     
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": txtFolio.SetFocus: Exit Sub
    
    With arReporteEntradasDeMP
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select EK.ESTATUS,ek.OC, ek.fechaMov, ek.tipo, ek.foliokardexmp, c.concepto, a.almacen, ek.programa, p.cveproveedor, p.proveedor, rs.cverazonsocial, rs.razonsocial, ek.referencia, " & _
            "dk.renglon, m.material, u.unidad, dk.cantidad, dk.pu, dk.importe, ek.subtotal,ek.tasadescuento, ek.descuento, ek.tasaiva, ek.iva, ek.total, ek.autorizo, ek.realizo, ek.recibio " & _
            "from enckardexmp ek " & _
            "inner join detkardexmp dk on ek.foliokardexmp = dk.foliokardexmp " & _
            "inner join almacenes a on ek.almacen = a.cvealmacen " & _
            "inner join proveedores p on ek.proveedor = p.cveproveedor " & _
            "inner join razonessocialesprov rs on ek.proveedor = rs.proveedor and ek.razonsocial = rs.cverazonsocial " & _
            "inner join ConceptosMovMp c on ek.concepto = c.cveconcepto " & _
            "inner join materiales m on dk.material = m.cvematerial " & _
            "inner join unidadesmp u on m.unidadcpa = u.cveunidad " & _
            " where ek.foliokardexmp = " & Val(txtFolio) & " "
        
        If rs.State = 1 Then rs.Close
        rs.Open "select * from encKardexMp where foliokardexmp = " & txtFolio & " ", de.cn, adOpenKeyset, adLockReadOnly
    
        If rs!TasaDescuento <> 0 Then
            .TasaDescuento.Visible = True
            .lblPOr1.Visible = True
        End If
        
        If rs!concepto = 6 Then .lblOrdenCompra.Visible = True: .flOrdenCompra.Visible = True Else .flOrdenCompra.Visible = False: .lblOrdenCompra.Visible = False
        If rs!oc = Null Or rs!oc = 0 Then .flOrdenCompra.Visible = False
        
        
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblFecImpresa = FechaYHoraNormalServidor
        .lblImpConLetra = UCase(EnLetras(Format(.adoDatos.Recordset!Total, "#0.00"), "PESOS"))

        If .adoDatos.Recordset!estatus = "C" Then
            .lblEstatus = "CANCELADA"
        End If
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtFolio = ""
    LimpiaCampos
End Sub

Private Sub cboMonedas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtObservaciones.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub Form_Load()
    On Error GoTo error
     LlenaMonedas
     
    lblFecha = Date
    
    sprEntradas.MaxRows = 0
    txtPorcentajeDesc = ""

    Set rsNavega = New ADODB.Recordset
    LlenaNavega
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optA_Click()
    On Error GoTo error
    LlenaIVA
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optB_Click()
    txtTasaIVA = ""
End Sub

Private Sub sprEntradas_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
     If Col = 8 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite la modificación de la entrada", vbCritical, "Mensaje": Exit Sub
        
        With sprEntradas
            .DeleteRows Row, 1
            .MaxRows = .MaxRows - 1
        End With
        SumaCantidad
        
        txtMaterial.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then txtObservaciones.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from Almacenes  where tipo = 'MP' and cveAlmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        cboMonedas.SetFocus
        
    Else
        MsgBox "No existe concepto con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAutorizo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPrograma.SetFocus: Exit Sub
End Sub

Private Sub txtBanda_Change()
    lblBanda = ""
End Sub

Private Sub txtBanda_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtBanda) = "" Then
            If Trim(txtMaquila) = "" Then MsgBox "Indique la maquila", vbCritical, "Mensaje": txtMaquila.SetFocus: Exit Sub
            If Val(txtMaquila) = 0 Then MsgBox "Indique una maquila válida", vbCritical, "Mensaje": txtMaquila.SetFocus: Exit Sub
            
            varAyudaFiltro = Val(txtMaquila)
            varAyudaCatalogo = "BandasProd"
            
            frmAyudaCatalogos.Show 1
            txtBanda = varcveAyuda
        End If
        
        txtBanda_Validate True
        If Trim(txtBanda) <> "" Then txtMaterial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtBanda_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtBanda) = "" Then Exit Sub
    If Trim(txtMaquila) = "" Then Exit Sub
    If Val(txtMaquila) = 0 Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from bandasProd where cvebandaprod = " & Val(txtBanda) & " and cvemaquilador = " & Val(txtMaquila), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtBanda = rs!cvebandaprod
        lblBanda = rs!banda
    Else
        MsgBox "No existe banda con la clave indicada o no pertenece a la maquila seleccionada.", vbCritical, "Mensaje"
        txtBanda = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCancelacion_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then btnAgregar.SetFocus: Exit Sub
End Sub

Private Sub txtConcepto_Change()
    lblConcepto = ""
    Me.lblOrdenCompra.Visible = False: Me.txtOrdenCompra.Visible = False
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtConcepto) = "" Then
            varAyudaCatalogo = "ConceptosMovMPEntrada"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtConcepto = varcveAyuda
        End If
        
        txtConcepto_Validate True
        If Trim(txtConcepto) <> "" Then txtProveedor.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtConcepto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from ConceptosMovMP  where efecto = 'E' and cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!cveconcepto = 6 Then Me.lblOrdenCompra.Visible = True: Me.txtOrdenCompra.Visible = True Else Me.lblOrdenCompra.Visible = False: Me.txtOrdenCompra.Visible = False: Me.txtOrdenCompra = ""
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!concepto
        txtAlmacen.SetFocus
    Else
        MsgBox "No existe concepto con esta clave o no pertenece a los conceptos de entrada", vbCritical, "Mensaje"
        txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExistencia_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtCortador_Change()
    lblCortador = ""
End Sub

Private Sub txtCortador_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCortador) = "" Then
            varAyudaCatalogo = "Empleados"
            frmAyudaCatalogos.Show 1
            txtCortador = varcveAyuda
        End If
        
        txtCortador_Validate True
        If Trim(txtCortador) <> "" Then txtMaterial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCortador_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCortador) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from empleados where cveempleado = " & Val(txtCortador), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCortador = rs!cveempleado
        lblCortador = rs!empleado
    Else
        MsgBox "No existe cortador con la clave indicada.", vbCritical, "Mensaje"
        txtCortador = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescuento_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then Exit Sub
End Sub

Private Sub txtFolio_Change()
    LimpiaCampos
End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtFolio) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find " FolioKardexMP = " & Val(txtFolio)
            End If

            txtFolio_Validate True
            txtReferencia.SetFocus: Exit Sub
        End If
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub


Private Sub txtFolio_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtFolio) = "" Then Exit Sub

    MuestraDatos
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtIVA_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtMaquila_Change()
    lblMaquila = ""
End Sub

Private Sub txtMaquila_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMaquila) = "" Then
            varAyudaCatalogo = "MaquilasProd"
            frmAyudaCatalogos.Show 1
            txtMaquila = varcveAyuda
        End If
        
        txtMaquila_Validate True
        If Trim(txtMaquila) <> "" Then txtBanda.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaquila_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaquila) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from maquiladoras where cvemaquilador = " & Val(txtMaquila), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMaquila = rs!cvemaquilador
        lblMaquila = rs!maquilador
    Else
        MsgBox "No existe maquila con la clave indicada", vbCritical, "Mensaje"
        txtMaquila = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Change()
    txtPrecio = ""
    txtCantidad = ""
    lblMaterial = ""
End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            varAyudaCatalogo = "Materiales"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtMaterial = varcveAyuda
        End If
        
        txtMaterial_Validate True
        txtCantidad.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsExi As ADODB.Recordset
    Set rsExi = New ADODB.Recordset
    
    
    rs.Open "select * from materiales Where cveMaterial = " & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        txtMaterial = rs!cvematerial
        lblMaterial = rs!material
        'txtExistencia = rs!cantidad
        txtCantidad.SetFocus
        If optA = True Then
            txtPrecio = rs!costoa
        Else
            txtPrecio = rs!costob
        End If
    Else
        MsgBox "No existe material con esta clave", vbCritical, "Mensaje"
        txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtNuevoSubtotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtRealizo.SetFocus: Exit Sub
End Sub



Private Sub txtOrdenCompra_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then Me.txtProveedor.SetFocus Else ValidaSoloEntero KeyAscii
End Sub

Private Sub txtPrograma_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtMaquila.SetFocus: Exit Sub
    ValidaSoloNumero KeyAscii
End Sub


Private Sub txtPorcentajeDesc_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    SumaCantidad
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_Change()
     lblProveedor = ""
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtProveedor = varcveAyuda
        End If
        
        txtProveedor_Validate True
        If Trim(txtProveedor) <> "" Then txtRazonSocial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProveedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from proveedores  where cveProveedor = " & Val(txtProveedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProveedor = rs!cveproveedor
        lblProveedor = rs!Proveedor
        txtConcepto.SetFocus
    Else
        MsgBox "No existe proveedor con esta clave", vbCritical, "Mensaje"
        txtProveedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Change()
    lblRazonSocial = ""
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
            varAyudaCatalogo = "RazonesSocialesProv"
            varAyudaFiltro = Val(txtProveedor)
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If
        
        txtRazonSocial_Validate True
        If Trim(txtRazonSocial) <> "" Then txtAlmacen.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtRazonSocial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from razonessocialesprov where proveedor = " & Val(txtProveedor) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtRazonSocial = rs!cverazonsocial
        lblRazonSocial = rs!razonsocial
    Else
        MsgBox "No existe la razpon social con la clave indicada o no pertenece al proveedor seleccionado", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtRealizo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnGuardar.Visible = True: txtRecibio.SetFocus: Exit Sub
End Sub

Private Sub txtRecibio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtAutorizo.SetFocus: Exit Sub
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtConcepto.SetFocus: Exit Sub
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MoveFirst
            txtFolio = !foliokardexmp
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnSiguiente_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MoveNext

            If .EOF Then .MoveLast
            txtFolio = !foliokardexmp
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
    On Error GoTo error
    With rsNavega
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

        If rsNavega.RecordCount > 0 Then
            .MoveLast
            txtFolio = !foliokardexmp
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtSubtotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
