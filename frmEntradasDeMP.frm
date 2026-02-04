VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEntradasDeMP 
   BackColor       =   &H00BF6624&
   Caption         =   "Entradas de material"
   ClientHeight    =   10200
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   17835
   LinkTopic       =   "Form1"
   ScaleHeight     =   10200
   ScaleWidth      =   17835
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CheckBox chkConcluir 
      BackColor       =   &H00BF6624&
      Caption         =   "Concluir O.C."
      ForeColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   9900
      TabIndex        =   92
      Top             =   8550
      Width           =   2040
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo Materiales en Entrada"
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
      Height          =   1005
      Left            =   2475
      TabIndex        =   88
      Top             =   0
      Width           =   4230
      Begin VB.OptionButton optdiryind 
         BackColor       =   &H00BF6624&
         Caption         =   "Materiales que están y no están en consumos"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   91
         Top             =   675
         Width           =   4035
      End
      Begin VB.OptionButton optDir 
         BackColor       =   &H00BF6624&
         Caption         =   "Materiales en Consumos (Directos)"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   150
         TabIndex        =   90
         Top             =   225
         Width           =   3375
      End
      Begin VB.OptionButton optInd 
         BackColor       =   &H00BF6624&
         Caption         =   "Materiales que no están en Consumos (Indirectos)"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   89
         Top             =   450
         Width           =   4035
      End
   End
   Begin MSComCtl2.DTPicker dtpFechaMov 
      Height          =   315
      Left            =   13425
      TabIndex        =   85
      Top             =   825
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   556
      _Version        =   393216
      Format          =   17170433
      CurrentDate     =   44111
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Height          =   570
      Left            =   225
      TabIndex        =   72
      Top             =   3075
      Visible         =   0   'False
      Width           =   17310
      Begin VB.TextBox txtMaquila 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   750
         TabIndex        =   10
         Top             =   150
         Width           =   795
      End
      Begin VB.TextBox txtCortador 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10605
         TabIndex        =   12
         Top             =   150
         Width           =   795
      End
      Begin VB.TextBox txtBanda 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6255
         TabIndex        =   11
         Top             =   150
         Width           =   795
      End
      Begin VB.Label lblMaquila 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1590
         TabIndex        =   78
         Top             =   210
         Width           =   4050
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Maquila:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   90
         TabIndex        =   77
         Top             =   210
         Width           =   645
      End
      Begin VB.Label lblCortador 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   11445
         TabIndex        =   76
         Top             =   210
         Width           =   3825
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Cortador:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   9945
         TabIndex        =   75
         Top             =   210
         Width           =   720
      End
      Begin VB.Label lblBanda 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   7095
         TabIndex        =   74
         Top             =   210
         Width           =   2775
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Banda:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   5670
         TabIndex        =   73
         Top             =   225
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
      TabIndex        =   22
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
      TabIndex        =   21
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
      TabIndex        =   20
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
      TabIndex        =   23
      Top             =   9225
      Width           =   760
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Height          =   2085
      Left            =   225
      TabIndex        =   60
      Top             =   975
      Width           =   12465
      Begin VB.TextBox txtProceso 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6525
         TabIndex        =   87
         Top             =   525
         Visible         =   0   'False
         Width           =   1020
      End
      Begin VB.CommandButton btnProceso 
         Caption         =   "Ligar Salida"
         Height          =   315
         Left            =   5475
         TabIndex        =   86
         Top             =   525
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.TextBox txtExplosion 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   11250
         TabIndex        =   81
         Top             =   525
         Width           =   1125
      End
      Begin VB.TextBox txtOrdenCompra 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9150
         TabIndex        =   80
         Top             =   525
         Visible         =   0   'False
         Width           =   1125
      End
      Begin VB.TextBox txtRazonSocial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7350
         TabIndex        =   4
         Top             =   880
         Width           =   795
      End
      Begin VB.ComboBox cboMonedas 
         Height          =   315
         Left            =   5475
         TabIndex        =   1
         Top             =   150
         Width           =   2025
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   315
         Left            =   1440
         TabIndex        =   6
         Top             =   1605
         Width           =   7695
      End
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Top             =   900
         Width           =   795
      End
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   825
         TabIndex        =   5
         Top             =   1275
         Width           =   570
      End
      Begin VB.TextBox txtConcepto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1050
         TabIndex        =   2
         Top             =   520
         Width           =   720
      End
      Begin VB.TextBox txtReferencia 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         TabIndex        =   0
         Top             =   150
         Width           =   2670
      End
      Begin VB.Label lblEstatusOC 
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
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   9075
         TabIndex        =   94
         Top             =   225
         Width           =   1245
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Estatus OC.:"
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
         Left            =   7800
         TabIndex        =   93
         Top             =   225
         Width           =   1245
      End
      Begin VB.Label lblExplosion 
         BackStyle       =   0  'Transparent
         Caption         =   "Explosión:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   10425
         TabIndex        =   82
         Top             =   525
         Width           =   795
      End
      Begin VB.Label lblOrdenCompra 
         BackStyle       =   0  'Transparent
         Caption         =   "Orden de compra:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   7800
         TabIndex        =   79
         Top             =   525
         Visible         =   0   'False
         Width           =   1320
      End
      Begin VB.Label lblRazonSocial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   8175
         TabIndex        =   71
         Top             =   930
         Width           =   4155
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "*Razón social:"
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
         Left            =   6150
         TabIndex        =   70
         Top             =   930
         Width           =   1245
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Moneda:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4650
         TabIndex        =   69
         Top             =   240
         Width           =   600
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   100
         TabIndex        =   68
         Top             =   1650
         Width           =   1095
      End
      Begin VB.Label Proveedor 
         BackStyle       =   0  'Transparent
         Caption         =   "*Proveedor:"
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
         Left            =   105
         TabIndex        =   67
         Top             =   930
         Width           =   945
      End
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2100
         TabIndex        =   66
         Top             =   930
         Width           =   4005
      End
      Begin VB.Label lblAlmacen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1425
         TabIndex        =   65
         Top             =   1275
         Width           =   4455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Almacen:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   100
         TabIndex        =   64
         Top             =   1275
         Width           =   735
      End
      Begin VB.Label lblConcepto 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1875
         TabIndex        =   63
         Top             =   555
         Width           =   3495
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Concepto:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   100
         TabIndex        =   62
         Top             =   615
         Width           =   795
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "*Referencia:"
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
         Left            =   105
         TabIndex        =   61
         Top             =   240
         Width           =   1170
      End
   End
   Begin VB.TextBox txtCancelacion 
      Height          =   540
      Left            =   1905
      MultiLine       =   -1  'True
      TabIndex        =   17
      Top             =   8550
      Visible         =   0   'False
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
      Left            =   14310
      TabIndex        =   50
      Top             =   8520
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
      Left            =   14310
      TabIndex        =   49
      Top             =   8820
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
      Left            =   14310
      TabIndex        =   48
      Top             =   9420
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
      Left            =   14310
      TabIndex        =   47
      Top             =   9720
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
      Left            =   13695
      MaxLength       =   5
      TabIndex        =   18
      Top             =   8820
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
      Left            =   14310
      TabIndex        =   46
      Top             =   9120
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
      Left            =   13695
      MaxLength       =   5
      TabIndex        =   19
      Top             =   9420
      Width           =   600
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5265
      Picture         =   "frmEntradasDeMP.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   9225
      Width           =   760
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo Documento"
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
      Left            =   225
      TabIndex        =   43
      Top             =   0
      Width           =   1980
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   " B"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1125
         TabIndex        =   45
         Top             =   225
         Width           =   585
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   225
         TabIndex        =   44
         Top             =   225
         Value           =   -1  'True
         Width           =   600
      End
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4500
      Picture         =   "frmEntradasDeMP.frx":2913
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   735
      Left            =   6810
      Picture         =   "frmEntradasDeMP.frx":2D70
      Style           =   1  'Graphical
      TabIndex        =   28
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
      Left            =   6030
      MouseIcon       =   "frmEntradasDeMP.frx":4C57
      Picture         =   "frmEntradasDeMP.frx":5521
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Imprimir"
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7830
      Picture         =   "frmEntradasDeMP.frx":5DEB
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   3735
      Picture         =   "frmEntradasDeMP.frx":6306
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   9225
      Width           =   760
   End
   Begin VB.TextBox txtFolio 
      Alignment       =   2  'Center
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
      Left            =   975
      MaxLength       =   8
      TabIndex        =   38
      Top             =   600
      Width           =   1275
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   1110
      Left            =   225
      TabIndex        =   34
      Top             =   3675
      Width           =   17325
      Begin VB.CommandButton btnAgregar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   885
         Left            =   14475
         Picture         =   "frmEntradasDeMP.frx":6BD0
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   150
         Width           =   900
      End
      Begin VB.TextBox txtPrecio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   10350
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   330
         Width           =   1400
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   12705
         TabIndex        =   14
         Top             =   330
         Width           =   1400
      End
      Begin VB.TextBox txtMaterial 
         Height          =   285
         Left            =   900
         TabIndex        =   13
         Top             =   300
         Width           =   975
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Unidad:"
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
         Left            =   7050
         TabIndex        =   84
         Top             =   390
         Width           =   720
      End
      Begin VB.Label lblUnidad 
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
         Left            =   7800
         TabIndex        =   83
         Top             =   375
         Width           =   2100
      End
      Begin VB.Label lblPU 
         BackStyle       =   0  'Transparent
         Caption         =   "PU:"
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
         Left            =   9975
         TabIndex        =   42
         Top             =   375
         Width           =   375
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
         Left            =   1950
         TabIndex        =   37
         Top             =   360
         Width           =   5010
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
         Left            =   11850
         TabIndex        =   36
         Top             =   375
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
         TabIndex        =   35
         Top             =   375
         Width           =   720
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
      Left            =   12750
      TabIndex        =   30
      Top             =   1350
      Width           =   3450
      Begin VB.TextBox txtRecibio 
         Height          =   285
         Left            =   720
         TabIndex        =   8
         Top             =   630
         Width           =   2625
      End
      Begin VB.TextBox txtRealizo 
         Height          =   285
         Left            =   720
         TabIndex        =   7
         Top             =   300
         Width           =   2625
      End
      Begin VB.TextBox txtAutorizo 
         Height          =   285
         Left            =   720
         TabIndex        =   9
         Top             =   990
         Width           =   2625
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Recibió:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   33
         Top             =   690
         Width           =   645
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Realizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   32
         Top             =   315
         Width           =   645
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Autorizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   31
         Top             =   1005
         Width           =   645
      End
   End
   Begin FPSpreadADO.fpSpread sprEntradas 
      Height          =   3645
      Left            =   225
      TabIndex        =   41
      Top             =   4800
      Width           =   17355
      _Version        =   524288
      _ExtentX        =   30612
      _ExtentY        =   6429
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
      MaxCols         =   10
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
      Left            =   7425
      TabIndex        =   59
      Top             =   150
      Width           =   2655
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   6825
      TabIndex        =   58
      Top             =   150
      Width           =   555
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12750
      TabIndex        =   57
      Top             =   900
      Width           =   555
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Motivo Cancelación"
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   225
      TabIndex        =   56
      Top             =   8625
      Visible         =   0   'False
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
      Left            =   12435
      TabIndex        =   55
      Top             =   8580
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
      Left            =   12435
      TabIndex        =   54
      Top             =   8880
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
      Left            =   12435
      TabIndex        =   53
      Top             =   9480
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
      Left            =   12435
      TabIndex        =   52
      Top             =   9780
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
      Left            =   12435
      TabIndex        =   51
      Top             =   9180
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
      Left            =   10725
      TabIndex        =   40
      Top             =   150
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
      Left            =   225
      TabIndex        =   39
      Top             =   600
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
Dim rsIva As ADODB.Recordset
Dim varSubTotal As Double
Dim varSubTotalDescuento As Double
Dim varIVA As Double
Dim varDescuento As Double
Dim varTotal As Double
Dim varValidarExistencia As Boolean
Dim PermisoModificaC
Dim PermisoCambiaProv
Dim PermisoConcluirOC
Dim PermisoEntradasMP0
Dim preguntacon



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
    Set rsIva = New ADODB.Recordset
    
    If rsIva.State = 1 Then rsIva.Close
    rsIva.Open "select iva from empresa ", de.cn, adOpenKeyset
    
    txtTasaIVA = rsIva!iva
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
    chkConcluir = 0
    lblEstatusOC = ""
    rs.Open "select  ek.fechamov, ek.OC, ek.explosion, ek.estatus, referencia, ek.FolioKardexMP, ek.Tipo, c.cveConcepto, ump.Unidad, c.Concepto, al.cveAlmacen, al.almacen, ek.moneda, p.cveProveedor, p.Proveedor, rs.cverazonsocial, rs.razonsocial, ek.explosion, cortador, ek.Realizo, ek.recibio, " & _
        "renglon, dk.material as cveMaterial, m.material, pu, cantidad, Importe, autorizo, Subtotal, Descuento,  TasaDescuento, TasaIva, IVA, total, observaciones, isnull(mq.cvemaquilador, 0) as cvemaquilador, isnull(mq.maquilador, '') as maquilador, isnull(bp.cvebandaprod, 0) as cvebanda, isnull(bp.banda, '') as banda, isnull(e.cveempleado, 0) as cveempleado, isnull(e.empleado, '') as empleado " & _
        "from enckardexmp  ek " & _
        "inner join DetKardexMP dk on ek.foliokardexmp = dk.FolioKardexMP " & _
        "inner join materiales m on  dk.Material = m.cveMaterial " & _
        "inner join Proveedores p on ek.Proveedor = p.cveProveedor " & _
        "inner join razonessocialesprov rs on ek.proveedor = rs.proveedor and ek.razonsocial = rs.cverazonsocial " & _
        "inner join ConceptosMovMP c on  ek.Concepto = c.cveConcepto " & _
        "inner join almacenes al on  ek.Almacen = al.cvealmacen " & _
        "inner join UnidadesMP ump on m.UnidadCpa = ump.cveunidad " & _
        "left join maquiladoras mq on ek.maquila = mq.cvemaquilador " & _
        "left join bandasprod bp on ek.banda = bp.cvebandaprod " & _
        "left join empleados e on ek.cortador = e.cveempleado " & _
        "where cantidad>0 and ek.foliokardexmp = " & Val(txtFolio) & "  and c.efecto = 'E' order by dk.renglon ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        lblIndica = "CONSULTA"
    
        If rs!tipo = "A" Then optA.Value = True
        If rs!tipo = "B" Then optB.Value = True

        dtpFechaMov.Value = rs!Fechamov
    
        If rs!Estatus = "C" Then lblEstatus = "CANCELADA": lblEstatus.ForeColor = vbYellow Else lblEstatus = "ACTIVA": lblEstatus.ForeColor = vbWhite
        txtReferencia = rs!referencia
        
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        
        If rs!cveconcepto = 6 Then
            Me.txtOrdenCompra.Visible = True
            Me.lblOrdenCompra.Visible = True
            If rs!oc = 0 Or IsNull(rs!oc) Then
                Me.txtOrdenCompra = ""
                lblEstatusOC = ""
            Else
                Me.txtOrdenCompra = rs!oc
                'busco estatus de oc
                Dim rsEstatusOC As ADODB.Recordset
                Set rsEstatusOC = New ADODB.Recordset
                rsEstatusOC.Open "Select estatus from EncODCProv where folioodc= " & rs!oc & "", de.cn, adOpenKeyset, adLockReadOnly
                If rsEstatusOC!Estatus = "A" Then
                    lblEstatusOC = "ACTIVA"
                Else
                        If rsEstatusOC!Estatus = "X" Then
                            lblEstatusOC = "CANCELADA"
                        Else
                            lblEstatusOC = "CONCLUIDA"
                        End If
                End If
            End If
        Else
            Me.txtOrdenCompra.Visible = False
            Me.lblOrdenCompra.Visible = False
            Me.txtOrdenCompra = rs!oc
        End If
        
        txtExplosion = rs!Explosion
    
    
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
        
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        
        txtRealizo = rs!realizo
        txtAutorizo = rs!autorizo
        txtRecibio = rs!recibio
        
        If rs!cveMaquilador > 0 Then txtMaquila = rs!cveMaquilador Else txtMaquila = ""
        lblMaquila = rs!maquilador
        If rs!cvebanda > 0 Then txtBanda = rs!cvebanda Else txtBanda = ""
        lblBanda = rs!BANDA
        If rs!cveempleado > 0 Then txtCortador = rs!cveempleado Else txtCortador = ""
        lblCortador = rs!empleado
        
        txtSubtotal = Format(rs!subTotal, "#,##0.00")
        txtPorcentajeDesc = Format(rs!TasaDescuento, "#,##0.00")
        txtTasaIVA = Format(rs!tasaiva, "#,##0.00")
        txtNuevoSubtotal = Format(rs!subTotal - rs!descuento, "#,##0.00")
        txtIVA = Format(rs!iva, "#,##0.00")
        txtDescuento = Format(rs!descuento, "#,##0.00")
        txtTotal = Format(rs!Total, "#,##0.00")
        dtpFechaMov = rs!Fechamov
            
        txtObservaciones = rs!OBServaciones
    
        With cboMonedas
            For i = 0 To .ListCount - 1
                If .ItemData(i) = rs!Moneda Then
                   .ListIndex = i
                   Exit For
                End If
            Next i
        End With
        
        
        With sprEntradas
            .MaxRows = rs.RecordCount
            rs.MoveFirst
            r = 1
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!renglon
                .Col = 2: .Text = rs!cvematerial
                .Col = 3: .Text = rs!Material
                .Col = 4: .Text = rs!unidad
                .Col = 5: .Text = Format(rs!Cantidad, "#,##0.0000")
                .Col = 6: .Text = Format(rs!PU, "#,##0.0000")
                .Col = 7: .Text = Format(rs!Importe, "#,##0.0000")

                rs.MoveNext
                r = r + 1
            Loop
        End With
       
        ' NO USAR PARA QUE RESPETE LOS TOTALES COMO SE GUARDARON
        'SumaCantidad
       
        optA.Enabled = False
        optB.Enabled = False
    End If
End Sub

Private Sub LimpiaCampos()
    If optA Then LlenaIVA
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from usuarios where cveusuario = " & varUsuario, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then txtRealizo = rs!Nombre
    
    txtOrdenCompra = ""
    txtExplosion = ""
    txtReferencia = ""
    txtProveedor = ""
    txtProveedor.Locked = False
    txtConcepto = ""
    lblConcepto = ""
    txtAlmacen = ""
    LlenaMonedas
    txtObservaciones = ""
    txtRecibio = ""
    txtAutorizo = ""
    txtMaterial = ""
    txtCantidad = ""
    txtPrecio = ""
    txtSubtotal = ""
    txtIVA = ""
    txtPorcentajeDesc = ""
    txtDescuento = ""
    txtTotal = ""
    txtNuevoSubtotal = ""
    If optA = True Then LlenaIVA
    'lblFecha = Date
    dtpFechaMov.Value = Date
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
    Dim varSubTotal As Double
    Dim varNuevoSubtotal As Double
    Dim varTasaIVA As Double
    Dim varIVA As Double
    
    Dim varCant As Double
    Dim varPU As Double
    Dim VarPend As Double
    Dim VarRest As Double
    VarRest = 0
    
    Dim r As Integer
    Dim diferencia
    If Val(Format(txtPorcentajeDesc, "#0.00")) > 100 Then txtPorcentajeDesc = 0
    
    With sprEntradas
        If .MaxRows < 1 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            
            .Col = 5: varCant = Val(Format(.Text, "#0.0000"))
            .Col = 6: varPU = Val(Format(.Text, "#0.0000"))
            .Col = 7: .Text = Format(varPU * varCant, "#,##0.0000")
            varSubTotal = varSubTotal + Val(Format(.Text, "#0.0000"))
            .Col = 10: VarPend = Val(Format(.Text, "#0.0000"))
            If VarPend <> 0 Then
                .Col = 9:
                .Text = Format(VarPend - varCant, "#,##0.0000")
                'aqui agregue para que si sobregira la cantidad a surtir la haga 0
                    If (VarPend - varCant) < 0 Then diferencia = 0 Else diferencia = VarPend - varCant
                    
                ' fin de sobregiro
                VarRest = VarRest + diferencia  'aqui le cambie para el sobregiro (VarPend - varCant)
            Else
                .Col = 0: .Text = 0
            End If
            
        Next
        preguntacon = 0
        If VarRest <= 0 And Trim(txtOrdenCompra.Text) <> "" Then
            chkConcluir = 1
            preguntacon = 0
        Else
            chkConcluir = 0
            preguntacon = 1
            
        End If
    End With
    
        
    '' calculo si hay descuento
    If Val(Format(txtPorcentajeDesc, "#,##0.00")) = 0 Then
        varDescuento = Val(Format(txtDescuento, "#0.00"))
    Else
        'varDescuento = varSubTotal - (varSubTotal / (1 + (Val(Format(txtPorcentajeDesc, "#0.00")) / 100)))
        varDescuento = varSubTotal * (Val(Format(txtPorcentajeDesc, "#0.00")) / 100)
    End If
        
    ' nuevo subtotal
    varNuevoSubtotal = varSubTotal - varDescuento
        
    ''calcular iva
    If optA = True Then
        varTasaIVA = Val(Format(txtTasaIVA, "#0.00")) / 100
        varIVA = varNuevoSubtotal * varTasaIVA
    Else
        varTasaIVA = 0
        varIVA = 0
    End If

    txtSubtotal = Format(varSubTotal, "#,##0.00")
    txtDescuento = Format(varDescuento, "#,##0.00")
    txtNuevoSubtotal = Format(varNuevoSubtotal, "#,##0.00")
    txtIVA = Format(varIVA, "#,##0.00")
    txtTotal = Format(varNuevoSubtotal + varIVA, "#,##0.00")
End Sub

Private Sub btnAgregar_Click()
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim varRenYaAgregado As Double
    Dim varAcumulado As Double
    
    Set rs = New ADODB.Recordset
    Dim r As Integer
    
    If optA = True Then
        LlenaIVA
    End If
    
    If txtConcepto = "" Then MsgBox "Favor de indicar el concepto", vbCritical: txtConcepto.SetFocus: Exit Sub
    If txtAlmacen = "" Then MsgBox "Favor de indicar el almacen", vbCritical: txtAlmacen.SetFocus: Exit Sub
    If txtMaterial = "" Then MsgBox "Favor de indicar el material", vbCritical: txtMaterial.SetFocus: Exit Sub
    If txtCantidad = "" Then MsgBox "Favor de indicar la cantidad", vbCritical: txtCantidad.SetFocus: Exit Sub
    If txtPrecio = "" Then MsgBox "Favor de indicar el precio", vbCritical: txtPrecio.SetFocus: Exit Sub
    
    With sprEntradas
        .Col = 2
        For r = 1 To .MaxRows
            .Row = r
            If .Value = Me.txtMaterial Then varRenYaAgregado = r: Exit For  ' MsgBox "El material indicado ya esta agregado", vbInformation, "No se ha agregado el material": Exit Sub
        Next
    End With
    
    rs.Open "select cveMaterial, Material,unidadcpa as unidad, u.Unidad  from materiales m inner join UnidadesMP u on m.unidadcpa = u.cveUnidad where cvematerial = " & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    
    With sprEntradas
        If varRenYaAgregado > 0 Then    ' si ya se agregó el material previamente
            .Row = varRenYaAgregado
        Else
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
        End If
        
        .Col = 2: .Text = rs!cvematerial
        .Col = 3: .Text = rs!Material
        .Col = 4: .Text = rs!unidad
        
        .Col = 5
        
        If varRenYaAgregado > 0 Then    ' si ya se agregó el material previamente
            varAcumulado = Val(Format(.Text, "#0.0000")) + Val(Format(txtCantidad, "#0.00"))
        Else
            varAcumulado = Val(Format(txtCantidad, "#0.0000"))
        End If
        
        .Col = 5: .Text = Format(varAcumulado, "#,##0.0000")
        .Col = 6: .Text = Format(txtPrecio, "#,##0.0000")
        .Col = 7: .Text = Format(Val(Format(txtPrecio, "#0.0000")) * varAcumulado, "#,##0.00")
        .Col = 9: .Text = 0
        
        .Col = 10:
        If .Text = "" Or .Text = "0" Then
            .Text = 0
        End If
    End With

    txtCantidad = ""
    txtMaterial = ""
    txtCantidad = ""
    txtPrecio = ""
    lblUnidad = ""
    
    If PermisoModificaC = 0 Then
        txtPrecio.Locked = True
    Else
         txtPrecio.Locked = False
    End If
    
    SumaCantidad
    
    optA.Enabled = False
    optB.Enabled = False
    
    txtMaterial.SetFocus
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
    
    If MsgBox("Confirme que desea cancelar el movimiento", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
    
    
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
    Dim varExplosion As String
    Dim rsbusCR As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Set rsAbono = New ADODB.Recordset
    Set rsCargo = New ADODB.Recordset
    Set rsDetKardexMP = New ADODB.Recordset
    Set rsInventario = New ADODB.Recordset
    Set rsAbonos = New ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    Set rsbusCR = New ADODB.Recordset
    
    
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
    'aqui voy a validar que la entrada no este en un contrarecibo con estatus<>2 osea cancelado
    If rs!foliocargo > 0 Then
        rsbusCR.Open "Select * from vwcontrarecibos where folio_pag =" & rs!foliocargo & " and  estatus<>2", de.cn, adOpenKeyset, adLockReadOnly
        If rsbusCR.RecordCount > 0 Then
            MsgBox "No se permite cancelar la entrada porque se encuentra en un contrarecibo.", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            rsbusCR.Close
            Exit Sub
        Else
            rsbusCR.Close
        
        End If
    End If
    
        
    
    ' si es entrsdas por traspaso no se permite su cancelaicón
    If rs!Concepto = 9 Then MsgBox "No se permite cancelar la entradas por traspaso. Si lo desea haga los movimientos respectibos para revertir los cambios en las existencias.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    
    '' verificar si tengo existencia
    validoExistencia
    
    If varValidarExistencia = True Then
      de.cn.RollbackTrans: varTrans = False: Exit Sub
    End If
        
    ''' verificar que no se  registro ningun pago
    If rs.RecordCount > 0 Then
        If Val(txtConcepto) = 6 Then
            rsCargo.Open "select * from CargosProv where foliocargo = " & rs!foliocargo, de.cn, adOpenKeyset, adLockReadOnly
            ''isra If rsCargo!monto <> rsCargo!saldo Then: MsgBox "Movimiento ya cuenta con abonos, no se permite cancelar", vbCritical, "Mensaje":  de.cn.CommitTrans: varTrans = False: Exit Sub
            If rsCargo!monto <> rsCargo!saldo Then: MsgBox "Movimiento ya cuenta con abonos, no se permite cancelar", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
        End If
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
       
        If rs.State = 1 Then rs.Close
        If Trim(txtOrdenCompra) <> "" Then
            rs.Open "SELECT * from encodcprov where folioodc = " & Val(Me.txtOrdenCompra), de.cn, adOpenKeyset, adLockReadOnly
        
            If rs.RecordCount > 0 Then varExplosion = rs!Explosion
        End If
        
        'aqui lo de quitar autoconcluir
        If Trim(txtOrdenCompra) <> "" Then
            Dim motivoC
            motivoC = ""
            de.cn.Execute "update encodcprov set estatus = 'A', motivoCancela = '" & motivoC & "' where folioODC = " & Val(txtOrdenCompra)
        End If
        
        'fin autoconcluir
        
        
        varCampos = " " & rsFolio!folio & ", '" & varTipo & "', 7, " & _
            Val(txtAlmacen) & " , " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", " & Val(txtExplosion) & ", " & Val(txtOrdenCompra) & ", " & Val(txtMaquila) & ", " & Val(txtBanda) & ", " & Val(txtCortador) & ", '" & Trim(txtReferencia) & " ', '" & FechaServidor & "', " & _
            Val(varSubTotal) & " , " & Val(Format(txtPorcentajeDesc, "#0.00")) & ", " & Val(Format(varDescuento, "#0.00")) & ", " & Val(Format(txtTasaIVA, "#0.00")) & ", " & Val(Format(varIVA, "#0.00")) & ", " & Val(Format(varTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', 'Cancelación en línea', '" & varMotivo & "' , " & Val(txtFolio) & " ,'A', 0, " & varUsuario & ", '" & FechaYHoraServidor & "', '',0, 0, '20010101', 'A',0"
   
        de.cn.Execute "insert into enckardexmp values  (" & varCampos & ") "

'        2020/10/13
'       -- seguir revisando este código
       
        ''dejo el saldo en 0  en la tabla cargos prov
        If Val(txtConcepto) = 6 Then
            de.cn.Execute "update cargosprov set saldo = 0 where foliocargo = " & rsCargo!foliocargo
       
             '' recupero el folio de AbonosProv
             If rsAbono.State = 1 Then rsAbono.Close
             rsAbono.Open "select isnull(max(FolioAbono),0) + 1 as FolioAbono from AbonosProv ", de.cn, adOpenKeyset, adLockReadOnly
            
             '' Inserto el Abono al proveedor por concepto de cancelación
             de.cn.Execute " insert into abonosProv values ( " & rsAbono!folioabono & ", 3, '" & Trim(txtReferencia) & "', " & rsCargo!monto & ", 'Cancelación en linea' , '" & FechaServidor & "'," & varUsuario & ", '" & FechaServidor & "')"
             de.cn.Execute " Insert into AbonosProvDet values( " & rsAbono!folioabono & ", " & rsCargo!foliocargo & ", " & rsCargo!saldo & ", " & rsCargo!saldo & ", 0 )"
        End If
        
        '' en el inventario voy a restarle de lo que voy a cancelar
        If rsDetKardexMP.State = 1 Then rsDetKardexMP.Close
        rsDetKardexMP.Open "select * from detKardexmp where foliokardexmp = " & Val(txtFolio) & " ", de.cn, adOpenKeyset, adLockReadOnly
            
        If rsDetKardexMP.RecordCount > 0 Then
            With sprEntradas
                For r = 1 To .MaxRows
                    .Row = r
                    
                     varRenglon = varRenglon + 1
                    .Col = 2: varMaterial = Val(.Text)
                    .Col = 5: varCantidad = Val(Format(.Text, "#0.0000"))
                    .Col = 6: varPU = Val(Format(.Text, "#0.0000"))
                    .Col = 7: varImporte = Val(Format(.Text, "#0.0000"))
                   
                    de.cn.Execute "insert into detkardexmp values(" & rsFolio!folio & ", " & varRenglon & ", '" & varMaterial & "', " & varPU & ", " & varCantidad & ", " & varImporte & ")"
                    
                    
                    ' afecto inventario
                    If rsInventario.State = 1 Then rsInventario.Close
                    rsInventario.Open "select * from inventarioMP where material = " & varMaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
                    If rsInventario.RecordCount > 0 Then
                        varExistencia = rsInventario!Existencia - varCantidad
                        
                        If varExistencia < 0 Then MsgBox "Existencia insuficiente del material con clave  :  " & varMaterial & "  para cancelar el documento, verifíque las existencias. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        
                        de.cn.Execute "update inventariomp set  existencia = " & varExistencia & "  where material = " & varMaterial & " and almacen = " & Val(txtAlmacen)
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
    Dim varExplosion As Integer
    Dim rsCon As ADODB.Recordset
    Dim MatDir As Integer
    varTrans = False
    
    Set rs = New ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    Set rsFolioCargo = New ADODB.Recordset
    Set rsInventario = New ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    If lblIndica = "CONSULTA" Then MsgBox "No se puede modificar este movimiento", vbExclamation, "Mensaje": Exit Sub
   
Dim rspro As New ADODB.Recordset
Set rspro = New ADODB.Recordset

If txtExplosion.Text <> "" Then
    


    rspro.Open "select * from ExplosionDeMP where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
        If rspro.RecordCount > 0 Then
        '  SI SE DESEA ACTUALIZAR LA EXPLOSIÓN QUE SE ESTÁ CONSULTANDO
        'primero va checar si no esta cerrada
            If rspro!estatusexp = "D" Then
                MsgBox "La explosion se encuetra cerrada NO ES POSIBLE CAPTURAR ENTRADAS ", vbInformation, "CCalzado"
                Exit Sub
            End If
        End If
End If
    If txtConcepto = "" Then MsgBox "Indique concepto", vbCritical, "Error": Exit Sub
    rsCon.Open "Select * from conceptosmovmp where cveCOncepto = " & txtConcepto & "", de.cn, adOpenKeyset, adLockReadOnly
    If rsCon!pproceso = 1 And rsCon!Efecto = "E" And Trim(txtProceso.Text) = "" Then
        MsgBox "En este tipo de entrada es necesario seleccionar una salida", vbCritical, "Mensaje": txtProceso.SetFocus: Exit Sub
    End If
    If Trim(txtConcepto) = "" Then MsgBox "Indique un concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    If Trim(txtReferencia) = "" Then MsgBox "Indique la referencia", vbCritical, "Mensaje": txtReferencia.SetFocus: Exit Sub
    'If Val(txtConcepto) = 6 Then If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    
    If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social.", vbCritical, "Mensaje": txtRazonSocial.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacen", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    If txtConcepto = 8 Then MsgBox "El concepto " & Val(txtConcepto) & ", cancelación de NC, no  esta permitido en este módulo.", vbCritical, "Mensaje":  Exit Sub
    If sprEntradas.MaxRows <= 0 Then MsgBox "No ha capturado el detalle.", vbCritical, "Mensaje": Exit Sub
    If Val(txtProveedor) = 0 Then MsgBox "Indique un proveedor válido.", vbCritical, "Mensaje": txtProveedor.SetFocus
    If Val(txtRazonSocial) = 0 Then MsgBox "Indique una razón social válida.", vbCritical, "Mensaje": txtRazonSocial.SetFocus
    If optDir Then MatDir = 1 Else MatDir = 0
    If Me.txtOrdenCompra = "" And Val(Me.txtConcepto) = 6 Then
        If MsgBox("No ha introducido el orden de compra ¿Desa continuar?", vbYesNo, "Advertencia") = vbNo Then
            Exit Sub
        End If
    End If
   
    Dim valorchkconcluir
    valorchkconcluir = chkConcluir
    SumaCantidad
    
   'aqui hago la modificacion para que verifique el permiso de capturar entradas con costo 0
   If PermisoEntradasMP0 = 0 Then
        ' checo el costo de cu de los renglones
        Dim rns, Valida0
        For rns = 1 To sprEntradas.MaxRows
            sprEntradas.Row = rns
            sprEntradas.Col = 5
            If CDbl(sprEntradas.Text) > 0 Then
                sprEntradas.Col = 6
                If CDbl(sprEntradas.Text) = 0 Then
                    MsgBox "El costo del material capturado esta en 0. No puede continuar!!", vbCritical, "CCalzado"
                    Exit Sub
                End If
            End If
        Next rns
        'esto ya no es necesario
        'If Val(txtConcepto) = 6 Then If Val(Format(txtTotal, "#0.00")) <= 0 Then MsgBox "Compra con importe no v{alido. Verifique el total. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
   End If
    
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
    
    If Trim(Me.txtOrdenCompra) <> "" Then rs.Open "SELECT * from encodcprov where folioodc = " & Val(Me.txtOrdenCompra), de.cn, adOpenKeyset, adLockReadOnly
        
    'If rs.RecordCount > 0 Then varExplosion = rs!Explosion
    Dim Salida As Integer
    Salida = 0

    de.cn.Execute "insert enckardexmp values  (" & rsFolio!folio & ", '" & varTipo & "', " & Val(txtConcepto) & ", " & _
        Val(txtAlmacen) & ", " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", " & Val(txtExplosion) & ", " & Val(txtOrdenCompra) & ", " & Val(txtMaquila) & ", " & Val(txtBanda) & ", " & Val(txtCortador) & ", '" & Trim(txtReferencia) & "', '" & FechaFormatoSQL(dtpFechaMov.Value) & "', " & _
        Val(Format(txtSubtotal, "#0.00")) & ", " & Val(txtPorcentajeDesc) & ", " & Val(Format(txtDescuento, "#0.00")) & ", " & Val(Format(txtTasaIVA, "#0.00")) & ", " & Val(Format(txtIVA, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', '" & Trim(txtObservaciones) & "', '', 0, 'A', " & varFolioCargo & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0, 0, 0, '20010101', 'A'," & MatDir & ")"

    If rsCon!pproceso = 1 And rsCon!Efecto = "E" Then
       de.cn.Execute "update enckardexmp set Salida = " & rsFolio!folio & " where FolioKardexMP = " & txtProceso & ""
    End If
    ''inserto en cargos si es entrada por compras
    If Val(txtConcepto) = 6 Then
        de.cn.Execute "insert into cargosprov values ( " & varFolioCargo & ", " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", '" & FechaFormatoSQL(dtpFechaMov.Value) & "', 1, '" & Trim(txtReferencia) & "', " & Val(Format(txtTotal, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & " , '" & varTipo & "' , 'Cargo automático por compra', " & varUsuario & ", '" & FechaYHoraServidor & "')"
    End If
     
     ''inserto el detalle del kardex
    With sprEntradas
        For r = 1 To .MaxRows
            .Row = r
             varRenglon = varRenglon + 1
            .Col = 2: varMaterial = Val(.Text)
            .Col = 5: varCantidad = Val(Format(.Text, "#0.0000"))
            .Col = 6: varPU = Val(Format(.Text, "#0.0000"))
            .Col = 7: varImporte = Val(Format(.Text, "#0.0000"))
            
            de.cn.Execute "insert into detkardexmp values(" & varFolio & ", " & varRenglon & ", '" & varMaterial & "', " & varPU & ", " & varCantidad & ", " & varImporte & ")"
            
            ' afecto inventario
            If rsInventario.State = 1 Then rsInventario.Close
            rsInventario.Open "select * from inventarioMP where material = " & varMaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
            If rsInventario.RecordCount > 0 Then
                de.cn.Execute "update inventariomp set  existencia = existencia + " & varCantidad & "  where material = " & varMaterial & " and almacen = " & Val(txtAlmacen)
            Else
                de.cn.Execute "insert into inventariomp values(" & Val(txtAlmacen) & ", " & varMaterial & ", " & varCantidad & " )"
            End If
        Next
    End With
    'aqui para autoconcluir
    If Trim(txtOrdenCompra) <> "" And valorchkconcluir = 1 Then
        Dim motivoC
        If preguntacon <> 0 Then
            motivoC = InputBox("Ingrese el motivo:", "Conclusión de ODC", 0, vbOKOnly)
        Else
            motivoC = "Concluido Automaticamente"
        End If
        If Trim(motivoC) = "" Then
            MsgBox "Necestia obligatoriamente motivo de conclusion de Orden de compra. No se guardo la compra", vbInformation, "Error"
            de.cn.RollbackTrans
            Exit Sub
        
        End If
            
        de.cn.Execute "update encodcprov set estatus = 'C', motivoCancela = '" & motivoC & "' where folioODC = " & Val(txtOrdenCompra)
    End If
            

    
    'fin autoconcluir
    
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
        .adoDatos.Source = "select EK.ESTATUS,ek.OC, ek.fechaMov, ek.tipo, ek.foliokardexmp, c.concepto, a.almacen, ek.Explosion, p.cveproveedor, p.proveedor, rs.cverazonsocial, rs.razonsocial, ek.referencia, " & _
            "dk.renglon, m.cvematerial, m.material, u.unidad, dk.cantidad, dk.pu, dk.importe, ek.subtotal,ek.tasadescuento, ek.descuento, ek.tasaiva, ek.iva, ek.total, ek.autorizo, ek.realizo, ek.recibio " & _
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
        
        If rs!Concepto = 6 Then .lblOrdenCompra.Visible = True: .flOrdenCompra.Visible = True Else .flOrdenCompra.Visible = False: .lblOrdenCompra.Visible = False
        If rs!oc = Null Or rs!oc = 0 Then .flOrdenCompra.Visible = False
        
        
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblFecImpresa = FechaYHoraNormalServidor
        .lblImpConLetra = UCase(EnLetras(Format(.adoDatos.Recordset!Total, "#0.00"), "PESOS"))

        If .adoDatos.Recordset!Estatus = "C" Then
            .lblEstatus = "CANCELADA"
        End If
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error
    txtFolio = ""
    lblEstatusOC = ""
    LimpiaCampos
    optA.Enabled = True
    optB.Enabled = True
    'para ordenes de compra sin precio
    Dim rsCon As ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    rsCon.Open "Select tipodoccompras from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    
    If IsNull(rsCon!tipodoccompras) Or rsCon!tipodoccompras = "N" Then
        optA = False
        optB = False
    Else
        If rsCon!tipodoccompras = "A" Then
            optA = True
            optB = False
        Else
            optA = False
            optB = True
        End If
    End If
    rsCon.Close
    
    chkConcluir = 0
    If Frame6.Visible Then
        optInd.Enabled = True
        optInd.Value = 0
        'optdiryind.Enabled = True
        'optdiryind.Value = 0
        optDir.Enabled = True
        optDir.Value = 0
        optdiryind.Value = 0
    End If
    txtReferencia.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnProceso_Click()
    On Error GoTo errores
        If Trim(txtConcepto.Text) = "" Then MsgBox "Ingrese un concepto", vbExclamation: Exit Sub
        If Trim(txtProveedor.Text) = "" Then MsgBox "Ingrese un proveedor", vbExclamation: Exit Sub
        frmMaterialEnProc.Command2.Visible = True
        frmMaterialEnProc.txtProv = txtProveedor
        frmMaterialEnProc.lblProv = lblProveedor
        frmMaterialEnProc.Show 1
        Exit Sub
errores:
    MsgBox "El formulario ya se encuentra abierto", vbInformation
End Sub

Private Sub cboMonedas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtObservaciones.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub Form_Load()

    Dim rsbusperm As ADODB.Recordset
    Set rsbusperm = New ADODB.Recordset
    rsbusperm.Open "Select modificacostosmp,cambiaprovcompra,concluiroc from usuarios where cveusuario=" & varUsuario & " ", de.cn
    If rsbusperm.RecordCount > 0 Then
        PermisoModificaC = rsbusperm!modificacostosMP
        PermisoCambiaProv = rsbusperm!Cambiaprovcompra
        PermisoConcluirOC = rsbusperm!concluiroc
    Else
    
        MsgBox "Usuario sin permisos para Costos en Materiales", vbCritical, "Error"
        Exit Sub
    End If
    If PermisoModificaC = 1 Then
        txtPrecio.Locked = False
    Else
        txtPrecio.Locked = True
    End If
    If PermisoConcluirOC = 1 Then
        chkConcluir.Enabled = True
    Else
        chkConcluir.Enabled = False
    End If
    
    Dim rsTipoMat As ADODB.Recordset
    Set rsTipoMat = New ADODB.Recordset
    rsTipoMat.Open "Select isnull(capturamdymi,0)as capturamdymi from configuraciones", de.cn, adOpenKeyset, adLockPessimistic
    If rsTipoMat.RecordCount > 0 Then
        If rsTipoMat!capturamdymi = 0 Then
            optdiryind.Visible = 0
        Else
            'optdiryind.Visible = 1
            optdiryind.Value = True
            Frame6.Visible = False
            
        End If
    Else
    
        MsgBox "Revise configuraciones de empresa para la captura de tipos de material", vbCritical
    
    End If
    
    'para ordenes de compra sin precio
    Dim rsCon As ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    rsCon.Open "Select tipodoccompras,EntradasMP0 from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If rsCon!entradasmp0 = 1 Then PermisoEntradasMP0 = 1 Else PermisoEntradasMP0 = 0
    
    If IsNull(rsCon!tipodoccompras) Or rsCon!tipodoccompras = "N" Then
        optA = False
        optB = False
    Else
        If rsCon!tipodoccompras = "A" Then
            optA = True
            optB = False
        Else
            optA = False
            optB = True
        End If
    End If
    rsCon.Close
    
    
    
    
    
    On Error GoTo error
    LlenaMonedas
    LlenaIVA

    
    sprEntradas.MaxRows = 0
    txtPorcentajeDesc = ""
    
    dtpFechaMov.Value = Date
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

Private Sub optDir_Click()
optInd.Enabled = False
optdiryind.Enabled = False
End Sub

Private Sub optdiryind_Click()
optInd.Enabled = False
optDir.Enabled = False
End Sub

Private Sub optInd_Click()
optDir.Enabled = False
optdiryind.Enabled = False
End Sub

Private Sub sprEntradas_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
     If Col = 8 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite la modificación de la entrada", vbCritical, "Mensaje": Exit Sub
        
        sprEntradas.Col = 10
        sprEntradas.Row = Row
        If sprEntradas.Text = "0" Then
            With sprEntradas
                .DeleteRows Row, 1
                .MaxRows = .MaxRows - 1
            End With
        Else
            sprEntradas.Col = 5
            sprEntradas.Text = "0"
        End If
        
        SumaCantidad
        
        txtMaterial.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprEntradas_EditChange(ByVal Col As Long, ByVal Row As Long)
SumaCantidad
End Sub

Private Sub sprEntradas_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    SumaCantidad
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprEntradas_LostFocus()
    On Error GoTo error
    If lblIndica <> "NUEVO" Then Exit Sub
    SumaCantidad
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub

Private Sub txtAlmacen_GotFocus()
Dim RSbusCPre As ADODB.Recordset
Set RSbusCPre = New ADODB.Recordset
'busca el concepto de entrada predeterminado
If txtAlmacen <> "" Then Exit Sub
RSbusCPre.Open "Select * from almacenes where predeterminado=1 and tipo='MP'", de.cn, adOpenKeyset, adLockReadOnly
If RSbusCPre.RecordCount > 0 Then
    txtAlmacen = RSbusCPre!cvealmacen
    lblAlmacen = RSbusCPre!almacen
End If
RSbusCPre.Close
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
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtMaterial.SetFocus: Exit Sub
End Sub

Private Sub txtBanda_Change()
    lblBanda = ""
End Sub

Private Sub txtBanda_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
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
        txtBanda = rs!CVEBANDAPROD
        lblBanda = rs!BANDA
    Else
        MsgBox "No existe banda con la clave indicada o no pertenece a la maquila seleccionada.", vbCritical, "Mensaje"
        txtBanda = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCancelacion_KeyPress(KeyAscii As Integer)
    KeyAscii = 0: Exit Sub
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then btnAgregar.SetFocus: Exit Sub
End Sub

Private Sub txtConcepto_Change()
    lblConcepto = ""
    btnProceso.Visible = False
    txtProceso.Visible = False
    'lblOrdenCompra.Visible = False: txtOrdenCompra.Visible = False
    'lblExplosion.Visible = False: txtExplosion.Visible = False
End Sub

Private Sub txtConcepto_GotFocus()
Dim RSbusCPre As ADODB.Recordset
Set RSbusCPre = New ADODB.Recordset
'busca el concepto de entrada predeterminado

RSbusCPre.Open "Select * from conceptosMovMP where predeterminado=1 and efecto='E'", de.cn, adOpenKeyset, adLockReadOnly
If RSbusCPre.RecordCount > 0 Then
    txtConcepto = RSbusCPre!cveconcepto
    lblConcepto = RSbusCPre!Concepto
End If
RSbusCPre.Close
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
        If Trim(txtConcepto) <> "" Then
            If Val(txtConcepto) = 6 Then
                txtOrdenCompra.Visible = True
                txtExplosion.Visible = True
                
                txtOrdenCompra.Visible = True
                txtExplosion.Visible = True
                
                txtOrdenCompra.SetFocus
            Else
                txtProveedor.SetFocus
            End If
        End If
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
        If rs!cveconcepto = 6 Then lblOrdenCompra.Visible = True: txtOrdenCompra.Visible = True: lblExplosion.Visible = True: txtExplosion.Visible = True Else Me.lblOrdenCompra.Visible = False: Me.txtOrdenCompra.Visible = False: Me.txtOrdenCompra = "": lblExplosion.Visible = False: txtExplosion.Visible = False
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        If rs!pproceso = 1 Then txtProceso.Visible = True: btnProceso.Visible = True
    Else
        MsgBox "No existe concepto con esta clave o no pertenece a los conceptos de entradas", vbCritical, "Mensaje"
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
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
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

Private Sub txtDescuento_Change()
    On Error GoTo error
    SumaCantidad
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtDescuento_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
     If KeyAscii = 13 Then SumaCantidad: Exit Sub
     
     ValidaSoloNumero KeyAscii
     ValidaDoblePunto txtDescuento, KeyAscii
     Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtExplosion_Validate(Cancel As Boolean)
Dim rspro As New ADODB.Recordset
Set rspro = New ADODB.Recordset


If txtExplosion.Text <> "" Then
 
    rspro.Open "select * from ExplosionDeMP where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rspro.RecordCount > 0 Then
    '  SI SE DESEA ACTUALIZAR LA EXPLOSIÓN QUE SE ESTÁ CONSULTANDO
    'primero va checar si no esta cerrada
        If rspro!estatusexp = "D" Then
            MsgBox "La explosion se encuetra cerrada NO ES POSIBLE MODIFICAR ", vbInformation, "CCalzado"
            txtExplosion = ""
            Exit Sub
        End If
    End If
End If
If Trim(txtProveedor) <> "" Then txtProveedor.SetFocus: Exit Sub Else txtProveedor.SetFocus: Exit Sub

End Sub

Private Sub txtFolio_Change()
    On Error Resume Next
    LimpiaCampos
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Mensaje"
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

Private Sub txtIva_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtMaquila_Change()
    lblMaquila = ""
End Sub

Private Sub txtMaquila_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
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
        txtMaquila = rs!cveMaquilador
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
'        If Trim(txtMaterial) = "" And optDir Then
'            varAyudaCatalogo = "MaterialesDir"
'            varcveAyuda = ""
'            varDescAyuda = ""
'            frmAyudaCatalogos.Show 1
'
'            txtMaterial = varcveAyuda
'        Else
'            If Trim(txtMaterial) = "" And optInd Then
'                varAyudaCatalogo = "MaterialesInd"
'                varcveAyuda = ""
'                varDescAyuda = ""
'                frmAyudaCatalogos.Show 1
'                txtMaterial = varcveAyuda
'            Else
              If Trim(txtMaterial) = "" Then
                varAyudaCatalogo = "Materiales"
                varcveAyuda = ""
                varDescAyuda = ""
                frmAyudaCatalogos.Show 1
                txtMaterial = varcveAyuda
             End If
'            End If
'        End If
        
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
    If optDir = False And optInd = False And optdiryind = False Then
        MsgBox "Seleccione primero el tipo de materiales de la entrada", vbCritical, "Informacion"
        txtMaterial = ""
        txtMaterial.SetFocus
        Exit Sub
        
    End If
        
    'aqui debo checar si el material es directo inderecto o ambos segun configuracion
    If optDir Then
        rs.Open "select m.cvematerial, m.material, ump.unidad, m.costoa, m.costob, m.proveedor,costosinproteccion,descontinuado  " & _
            "from materiales m " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            "Where m.cveMaterial = " & Val(txtMaterial) & " and m.cveMaterial  in (Select distinct Material from consumosXpieza)", de.cn, adOpenKeyset, adLockReadOnly
    Else
        If optInd Then
            rs.Open "select m.cvematerial, m.material, ump.unidad, m.costoa, m.costob, m.proveedor,costosinproteccion,descontinuado " & _
            "from materiales m " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            "Where m.cveMaterial = " & Val(txtMaterial) & " and m.cveMaterial not in (Select distinct Material from consumosXpieza)", de.cn, adOpenKeyset, adLockReadOnly

        
        Else
            If optdiryind Then
                rs.Open "select m.cvematerial, m.material, ump.unidad, m.costoa, m.costob, m.proveedor,costosinproteccion,descontinuado  " & _
            "from materiales m " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            "Where m.cveMaterial = " & Val(txtMaterial) & "", de.cn, adOpenKeyset, adLockReadOnly

            
            End If
            
        
        End If
    
    End If
    If rs.RecordCount > 0 Then
        If rs!descontinuado = 1 Then
            MsgBox " No puede elegir materiales descontinuados ", vbInformation, "Error"
            txtMaterial = ""
            lblMaterial = ""
            Exit Sub
        End If
        
        
        ' CUANDO ES UNA ENTRADA POR COMPRA, VERIFICO SI EL MATERIAL SELECCIONADO CORRESPONDE AL PROVEEDOR SELECCIONADO
        If Val(txtConcepto) = 6 Then If rs!Proveedor <> Val(txtProveedor) Then If MsgBox("El material no pertenece al proveedor seleccionado, ¿ desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I Ó N  !!") = vbNo Then txtMaterial = "": Exit Sub
        
        txtMaterial = rs!cvematerial
        lblMaterial = rs!Material
        lblUnidad = rs!unidad
        
        'txtExistencia = rs!cantidad
        If optA = True Then
            txtPrecio = rs!costoA
        Else
            txtPrecio = rs!costoB
        End If
        If PermisoModificaC = 0 Then
            If IsNull(rs!costosinproteccion) Or rs!costosinproteccion = 0 Then
                txtPrecio.Locked = True
            Else
                txtPrecio.Locked = False
            End If
        
        End If
        
    Else
        MsgBox "No existe material con esta clave o bien no es del tipo correcto (Directo, Indirecto)", vbCritical, "Mensaje"
        txtMaterial = ""
        lblMaterial = ""
        'txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtNuevoSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtRecibio.SetFocus: Exit Sub
End Sub

Private Sub txtOrdenCompra_Change()
    txtExplosion = ""
    txtProveedor = ""
    sprEntradas.MaxRows = 0
End Sub

Private Sub txtOrdenCompra_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
    On Error GoTo error
    If KeyAscii = 13 Then
       If Trim(txtOrdenCompra) <> "" Then
            txtOrdenCompra_Validate True
            If Trim(txtOrdenCompra) <> "" Then
                txtRazonSocial.SetFocus
                optA.Enabled = False
                optB.Enabled = False
            Else
                txtExplosion.SetFocus
            End If
            
            Exit Sub
       Else
           txtExplosion.SetFocus: Exit Sub
       End If
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtOrdenCompra_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtOrdenCompra) <> "" Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        chkConcluir = 0
        ' recupero el número de explosion a la que pertenece la odc
        rs.Open "select * from EncODCProv where folioodc = " & Val(txtOrdenCompra), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If PermisoCambiaProv = 1 Then
                txtProveedor.Locked = False
            Else
                txtProveedor.Locked = True
            End If
            txtExplosion = rs!Explosion
            txtProveedor = rs!Proveedor
            txtProveedor_Validate True
'            If txtExplosion <> "0" Then
'                If Frame6.Visible Then
'                    optDir.Value = True
'                End If
'            Else
'                If Frame6.Visible Then
'                    If optDir = False And optInd = False Then
'                        MsgBox "La Orden de compra no viene de una explosion. Seleccione primero el tipo de materiales de la entrada", vbCritical, "Informacion"
'
'                        Exit Sub
'                    End If
'
'
'                End If
'            End If
            If Frame6.Visible = False Then
                optdiryind.Value = True
            Else
                If rs!tipomat = "A" Then
                    optdiryind.Value = True
                Else
                    If rs!tipomat = "D" Then
                        optDir.Value = True
                    Else
                        If rs!tipomat = "I" Then
                            optInd.Value = True
                        End If
                    End If
                End If
            End If
        Else
            MsgBox "No existe orden de compra con el folio indicado.", vbCritical, "Mensaje"
            txtOrdenCompra = ""
            txtExplosion = ""
        End If
        If rs!Estatus <> "A" Then
            MsgBox "La Orden de Compra ya no admite mas entradas. puede ser que este Cancelada o Concluida", vbInformation, "Control Calzado"
            btnNuevo_Click
            Exit Sub
        
        End If
        
        rs.Close
        
        ' recupero los materiales que faltan de entras de la odc
        rs.Open "SELECT doc.*,m.material as desmat,ump.unidad, m.costoa, m.costob, (doc.cantidad - ISNULL((SELECT SUM(dk.cantidad) FROM DetKardexMP dk INNER JOIN EncKardexMP ek on dk.FolioKardexMP = ek.FolioKardexMP WHERE dk.Material = doc.material and ek.Estatus <>'C' and ek.Concepto=6  and ek.OC = " & Val(txtOrdenCompra) & " ),0)) as faltante " & _
            "FROM detodcprov doc " & _
            "INNER JOIN materiales m ON doc.material = m.cvematerial " & _
            "INNER JOIN unidadesmp ump ON m.unidadcpa = ump.cveunidad " & _
            "WHERE folioodc = " & Val(txtOrdenCompra) & "  AND (doc.cantidad - ISNULL((SELECT SUM(dk.cantidad) FROM DetKardexMP dk INNER JOIN EncKardexMP ek on dk.FolioKardexMP = ek.FolioKardexMP WHERE dk.Material = doc.material  and ek.Estatus <>'C' and ek.Concepto=6 and ek.OC = " & Val(txtOrdenCompra) & " ),0)) > 0 order by doc.renglon", de.cn, adOpenKeyset, adLockReadOnly
            
        If rs.RecordCount > 0 Then
            With Me.sprEntradas
                If .MaxRows > 1 Then
                    If MsgBox("Los materiales ya introducidos se borraran ¿Desea continuar?", vbYesNo, "Advertencia") = vbNo Then Me.txtOrdenCompra = "": Me.txtProveedor.SetFocus: Exit Sub
                End If
                
                .MaxRows = 0
                .Row = 0
                Do While Not (rs.EOF Or rs.BOF)
                    .MaxRows = .MaxRows + 1
                    .Row = .Row + 1
                    .Col = 2: .Value = rs!Material
                    .Col = 3: .Value = rs!desmat
                    .Col = 4: .Value = rs!unidad
                    .Col = 5: .Value = Format(rs!faltante, "#0.0000")
                    .Col = 6:
                        If optA Then .Value = Format(rs!costoA, "#0.0000")
                        If optB Then .Value = Format(rs!costoB, "#0.0000")
                        
                    .Col = 7:
                        If optA Then .Value = Format(rs!faltante * rs!costoA, "#0.0000")
                        If optB Then .Value = Format(rs!faltante * rs!costoB, "#0.0000")
                    .Col = 10: .Value = Format(rs!faltante, "#0.0000")
                    
                    .Col = 9: .Value = 0
                    
                    rs.MoveNext
                Loop
            End With
            
            SumaCantidad
        Else
            MsgBox "La orden de compra introducida no existe o no tiene datos para mostrar", vbExclamation, "Advertencia"
            txtOrdenCompra = ""
            txtExplosion = ""
            Exit Sub
        End If
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then txtExplosion_Validate False
    
    If Trim(txtOrdenCompra) <> "" Then KeyAscii = 0: Exit Sub
    
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtPorcentajeDesc_Change()
    On Error GoTo error
    txtDescuento = ""
    SumaCantidad
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPorcentajeDesc_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then: SumaCantidad: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPorcentajeDesc, KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPorcentajeDesc_Validate(Cancel As Boolean)
    If Val(Format(txtPorcentajeDesc, "#0.00")) > 100 Then MsgBox "El porcentaje de descuento debe ser menor o igual  100 %.", vbCritical, "Mensaje": txtPorcentajeDesc = ""
End Sub

Private Sub txtPrecio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCantidad.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPrecio, KeyAscii
End Sub

Private Sub txtProceso_Validate(Cancel As Boolean)
    Dim rsProc As ADODB.Recordset
    Set rsProc = New ADODB.Recordset
    rsProc.Open "Select * from enckardexmp where foliokardexmp = " & txtProceso & "", de.cn, adOpenStatic, adLockReadOnly
    If Not rsProc.RecordCount > 0 Then MsgBox "El numero de folio no es valido", vbCritical: txtProceso = "": txtProceso.SetFocus
End Sub

Private Sub txtProveedor_Change()
     lblProveedor = ""
     txtRazonSocial = ""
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
    Else
        'If Trim(txtOrdenCompra) <> "" Then KeyAscii = 0: Exit Sub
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
        txtProveedor = rs!cveProveedor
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

Private Sub txtRazonSocial_GotFocus()
Dim RSbusCPro As ADODB.Recordset
Set RSbusCPro = New ADODB.Recordset
'busca el concepto de entrada predeterminado
If Trim(txtProveedor) = "" Then Exit Sub
RSbusCPro.Open "Select * from razonessocialesprov where proveedor=" & txtProveedor & "", de.cn, adOpenKeyset, adLockReadOnly
If RSbusCPro.RecordCount = 1 Then
    txtRazonSocial = RSbusCPro!CveRazonSocial
    'txtRazonSocial_Validate False
    lblRazonSocial = RSbusCPro!RazonSocial
    

End If
RSbusCPro.Close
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
    Else
        If Trim(txtOrdenCompra) <> "" Then KeyAscii = 0: Exit Sub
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
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
    Else
        MsgBox "No existe la razpon social con la clave indicada o no pertenece al proveedor seleccionado", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRealizo_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then btnGuardar.Visible = True: txtRecibio.SetFocus: Exit Sub
    
    KeyAscii = 0
End Sub

Private Sub txtRecibio_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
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

Private Sub txtSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtTasaIVA_Change()
    On Error GoTo error
    txtIVA = ""
    SumaCantidad
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTasaIVA_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then SumaCantidad: Exit Sub
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtTasaIVA, KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txttotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
