VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEntradasGenericas 
   BackColor       =   &H00BF6624&
   Caption         =   "Entradas Especiales"
   ClientHeight    =   10245
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   16710
   LinkTopic       =   "Form1"
   ScaleHeight     =   10245
   ScaleWidth      =   16710
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin MSComCtl2.DTPicker dtpFechaMov 
      Height          =   315
      Left            =   13425
      TabIndex        =   70
      Top             =   825
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67895297
      CurrentDate     =   44111
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1905
      MaskColor       =   &H80000013&
      Picture         =   "frmEntradasGenericas.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1140
      Picture         =   "frmEntradasGenericas.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   375
      Picture         =   "frmEntradasGenericas.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   16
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
      Picture         =   "frmEntradasGenericas.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   9225
      Width           =   760
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Height          =   2610
      Left            =   225
      TabIndex        =   55
      Top             =   975
      Width           =   12465
      Begin VB.ComboBox CBOTIPO 
         Height          =   315
         ItemData        =   "frmEntradasGenericas.frx":2328
         Left            =   1500
         List            =   "frmEntradasGenericas.frx":2335
         TabIndex        =   81
         Text            =   "Combo1"
         Top             =   2175
         Width           =   5040
      End
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   945
         TabIndex        =   76
         Top             =   1275
         Width           =   570
      End
      Begin VB.TextBox txtProceso 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6525
         TabIndex        =   72
         Top             =   525
         Visible         =   0   'False
         Width           =   1020
      End
      Begin VB.CommandButton btnProceso 
         Caption         =   "Ligar Salida"
         Height          =   315
         Left            =   5475
         TabIndex        =   71
         Top             =   525
         Visible         =   0   'False
         Width           =   990
      End
      Begin VB.TextBox txtExplosion 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   315
         Left            =   11250
         TabIndex        =   67
         Top             =   525
         Width           =   1125
      End
      Begin VB.TextBox txtOrdenCompra 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   315
         Left            =   9150
         TabIndex        =   66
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
         TabIndex        =   5
         Top             =   1680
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
      Begin VB.TextBox txtConcepto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1050
         Locked          =   -1  'True
         TabIndex        =   2
         Text            =   "6"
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
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Entrada:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   75
         TabIndex        =   80
         Top             =   2175
         Width           =   1395
      End
      Begin VB.Label lblGenCxC 
         Height          =   315
         Left            =   7950
         TabIndex        =   79
         Top             =   2175
         Width           =   4365
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Almacen:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   225
         TabIndex        =   78
         Top             =   1275
         Width           =   735
      End
      Begin VB.Label lblAlmacen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1545
         TabIndex        =   77
         Top             =   1275
         Width           =   4455
      End
      Begin VB.Label lblExplosion 
         BackStyle       =   0  'Transparent
         Caption         =   "Explosión:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   10425
         TabIndex        =   68
         Top             =   525
         Width           =   795
      End
      Begin VB.Label lblOrdenCompra 
         BackStyle       =   0  'Transparent
         Caption         =   "Orden de compra:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   7800
         TabIndex        =   65
         Top             =   525
         Visible         =   0   'False
         Width           =   1320
      End
      Begin VB.Label lblRazonSocial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   8175
         TabIndex        =   64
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
         TabIndex        =   63
         Top             =   930
         Width           =   1245
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Moneda:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4650
         TabIndex        =   62
         Top             =   240
         Width           =   600
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   105
         TabIndex        =   61
         Top             =   1725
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
         TabIndex        =   60
         Top             =   930
         Width           =   945
      End
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2100
         TabIndex        =   59
         Top             =   930
         Width           =   4005
      End
      Begin VB.Label lblConcepto 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1875
         TabIndex        =   58
         Top             =   555
         Width           =   3495
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Concepto:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   100
         TabIndex        =   57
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
         TabIndex        =   56
         Top             =   240
         Width           =   1170
      End
   End
   Begin VB.TextBox txtCancelacion 
      Height          =   540
      Left            =   1905
      MultiLine       =   -1  'True
      TabIndex        =   13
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
      TabIndex        =   45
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
      TabIndex        =   44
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
      TabIndex        =   43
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
      TabIndex        =   42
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
      TabIndex        =   14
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
      TabIndex        =   41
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
      TabIndex        =   15
      Top             =   9420
      Width           =   600
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5265
      Picture         =   "frmEntradasGenericas.frx":2360
      Style           =   1  'Graphical
      TabIndex        =   22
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
      TabIndex        =   38
      Top             =   0
      Width           =   1980
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   " B"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1125
         TabIndex        =   40
         Top             =   225
         Width           =   585
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   225
         TabIndex        =   39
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
      Picture         =   "frmEntradasGenericas.frx":294B
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   735
      Left            =   6810
      Picture         =   "frmEntradasGenericas.frx":2DA8
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmEntradasGenericas.frx":3231
      DownPicture     =   "frmEntradasGenericas.frx":3AFB
      DragIcon        =   "frmEntradasGenericas.frx":43C5
      Height          =   735
      Left            =   6030
      MouseIcon       =   "frmEntradasGenericas.frx":4C8F
      Picture         =   "frmEntradasGenericas.frx":5559
      Style           =   1  'Graphical
      TabIndex        =   23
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
      Picture         =   "frmEntradasGenericas.frx":5E23
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   3735
      Picture         =   "frmEntradasGenericas.frx":633E
      Style           =   1  'Graphical
      TabIndex        =   20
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
      TabIndex        =   33
      Top             =   600
      Width           =   1275
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   1110
      Left            =   225
      TabIndex        =   30
      Top             =   3675
      Width           =   15975
      Begin VB.TextBox Text2 
         Height          =   315
         Left            =   8025
         TabIndex        =   75
         Top             =   375
         Width           =   1740
      End
      Begin VB.TextBox lblmaterial 
         Height          =   285
         Left            =   2550
         MaxLength       =   50
         TabIndex        =   73
         Top             =   375
         Width           =   4590
      End
      Begin VB.CommandButton btnAgregar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   885
         Left            =   14475
         Picture         =   "frmEntradasGenericas.frx":6C08
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   150
         Width           =   900
      End
      Begin VB.TextBox txtPrecio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   10350
         TabIndex        =   11
         Top             =   330
         Width           =   1400
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   12705
         TabIndex        =   10
         Top             =   330
         Width           =   1400
      End
      Begin VB.TextBox txtMaterial 
         Height          =   285
         Left            =   900
         Locked          =   -1  'True
         TabIndex        =   9
         Text            =   "0"
         Top             =   330
         Width           =   300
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
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   1425
         TabIndex        =   74
         Top             =   375
         Width           =   1095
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
         Left            =   7275
         TabIndex        =   69
         Top             =   390
         Width           =   720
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
         TabIndex        =   37
         Top             =   375
         Width           =   375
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
         TabIndex        =   32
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
         TabIndex        =   31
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
      TabIndex        =   26
      Top             =   1350
      Width           =   3450
      Begin VB.TextBox txtRecibio 
         Height          =   285
         Left            =   720
         TabIndex        =   7
         Top             =   630
         Width           =   2625
      End
      Begin VB.TextBox txtRealizo 
         Height          =   285
         Left            =   720
         TabIndex        =   6
         Top             =   300
         Width           =   2625
      End
      Begin VB.TextBox txtAutorizo 
         Height          =   285
         Left            =   720
         TabIndex        =   8
         Top             =   990
         Width           =   2625
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Recibió:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   29
         Top             =   690
         Width           =   645
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Realizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   28
         Top             =   315
         Width           =   645
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Autorizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   27
         Top             =   1005
         Width           =   645
      End
   End
   Begin FPSpreadADO.fpSpread sprEntradas 
      Height          =   3645
      Left            =   225
      TabIndex        =   36
      Top             =   4800
      Width           =   16005
      _Version        =   524288
      _ExtentX        =   28231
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
      MaxCols         =   8
      MaxRows         =   1
      SpreadDesigner  =   "frmEntradasGenericas.frx":7418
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
      TabIndex        =   54
      Top             =   150
      Width           =   2655
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   6825
      TabIndex        =   53
      Top             =   150
      Width           =   555
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12750
      TabIndex        =   52
      Top             =   900
      Width           =   555
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Motivo Cancelación"
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   225
      TabIndex        =   51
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
      TabIndex        =   50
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
      TabIndex        =   49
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
      TabIndex        =   48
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
      TabIndex        =   47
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
      TabIndex        =   46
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
      TabIndex        =   35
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
      TabIndex        =   34
      Top             =   600
      Width           =   720
   End
End
Attribute VB_Name = "frmEntradasGenericas"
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


Private Sub validoExistencia()
    On Error GoTo error
    Dim r As Double
    Dim rs As ADODB.Recordset
    Dim varmaterial As Integer
    Dim varCantidad As Double
    
    Set rs = New ADODB.Recordset
    
    
   
    With sprEntradas
        If .MaxRows < 1 Then Exit Sub
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2: varmaterial = Val(Format(.Text, "#0.00"))
                .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
               
                    If rs.State = 1 Then rs.Close
                    rs.Open "select * from inventariomp where material = " & varmaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
                    
                    If varCantidad > rs!Existencia Then
                        MsgBox "Se excede la cantidad en inventario para el material: " & varmaterial & " ", vbCritical: varValidarExistencia = True: Exit Sub
                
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
    
    rs.Open "select  ek.fechamov, ek.OC, ek.explosion, ek.estatus, referencia, ek.FolioKardexMP, ek.Tipo, c.cveConcepto, dk.unidad as Unidad, c.Concepto,  ek.moneda,al.cveAlmacen, al.almacen, p.cveProveedor, p.Proveedor, rs.cverazonsocial, rs.razonsocial, ek.explosion,  ek.Realizo, ek.recibio, " & _
        "renglon,0 as cveMaterial, dk.descripcion as material, pu, cantidad, Importe, autorizo, Subtotal, Descuento,  TasaDescuento, TasaIva, IVA, total, observaciones " & _
        "from enckardexmp  ek " & _
        "inner join DetKardexMPgenerico dk on ek.foliokardexmp = dk.FolioKardexMP " & _
        "inner join Proveedores p on ek.Proveedor = p.cveProveedor " & _
        "inner join almacenes al on  ek.Almacen = al.cvealmacen " & _
        "inner join razonessocialesprov rs on ek.proveedor = rs.proveedor and ek.razonsocial = rs.cverazonsocial " & _
        "inner join ConceptosMovMP c on  ek.Concepto = c.cveConcepto " & _
        "where ek.foliokardexmp = " & Val(txtFolio) & "  and c.efecto = 'E' ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        lblIndica = "CONSULTA"
    
        If rs!tipo = "A" Then optA.Value = True
        If rs!tipo = "B" Then optB.Value = True

        dtpFechaMov.Value = rs!Fechamov
    
        If rs!Estatus = "C" Then lblEstatus = "CANCELADA": lblEstatus.ForeColor = vbYellow Else lblEstatus = "ACTIVA": lblEstatus.ForeColor = vbWhite
        txtReferencia = rs!referencia
        
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        
        
    
    
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
        
        
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        
        
        txtRealizo = rs!realizo
        txtAutorizo = rs!autorizo
        txtRecibio = rs!recibio
        
        
        
        txtSubtotal = Format(rs!subTotal, "#,##0.00")
        txtPorcentajeDesc = Format(rs!TasaDescuento, "#,##0.00")
        txtTasaIVA = Format(rs!tasaiva, "#,##0.00")
        txtNuevoSubTotal = Format(rs!subTotal - rs!descuento, "#,##0.00")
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
                .Col = 5: .Text = Format(rs!Cantidad, "#,##0.00")
                .Col = 6: .Text = Format(rs!PU, "#,##0.00")
                .Col = 7: .Text = Format(rs!Importe, "#,##0.00")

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
    'CBOTIPO.ListIndex = 0
    txtOrdenCompra = ""
    txtExplosion = ""
    txtReferencia = ""
    txtProveedor = ""
    lblGenCxC = ""
    txtProveedor.Locked = False
    txtConcepto = "6"
    lblConcepto = ""
    'txtAlmacen = ""
    LlenaMonedas
    txtObservaciones = ""
    txtRecibio = ""
    txtAutorizo = ""
    txtMaterial = "0"
    lblMaterial = ""
    Text2 = ""
    txtCantidad = ""
    txtPrecio = ""
    txtSubtotal = ""
    txtIVA = ""
    txtPorcentajeDesc = ""
    txtDescuento = ""
    txtTotal = ""
    txtNuevoSubTotal = ""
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
    
    
    Dim r As Integer
    
    If Val(Format(txtPorcentajeDesc, "#0.00")) > 100 Then txtPorcentajeDesc = 0
    
    With sprEntradas
        If .MaxRows < 1 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            
            .Col = 5: varCant = Val(Format(.Text, "#0.0000"))
            .Col = 6: varPU = Val(Format(.Text, "#0.0000"))
            .Col = 7: .Text = Format(varPU * varCant, "#,##0.00")
            varSubTotal = varSubTotal + Val(Format(.Text, "#0.00"))
        Next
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
    txtNuevoSubTotal = Format(varNuevoSubtotal, "#,##0.00")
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
    If Trim(lblMaterial) = "" Then MsgBox "Favor de indicar Descripcion", vbCritical: lblMaterial.SetFocus: Exit Sub
    If txtMaterial = "" Then MsgBox "Favor de indicar el material", vbCritical: txtMaterial.SetFocus: Exit Sub
    If txtCantidad = "" Then MsgBox "Favor de indicar la cantidad", vbCritical: txtCantidad.SetFocus: Exit Sub
    If txtPrecio = "" Then MsgBox "Favor de indicar el precio", vbCritical: txtPrecio.SetFocus: Exit Sub
    If Text2 = "" Then MsgBox "Favor de indicar el precio", vbCritical: txtPrecio.SetFocus: Exit Sub
    
    With sprEntradas
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        .Col = 2: .Text = 0
        .Col = 3: .Text = lblMaterial
        .Col = 4: .Text = Text2
        
        .Col = 5
        
        varAcumulado = Val(Format(txtCantidad, "#0.00"))
        
        .Col = 5: .Text = Format(varAcumulado, "#,##0.00")
        .Col = 6: .Text = Format(txtPrecio, "#,##0.00")
        .Col = 7: .Text = Format(Val(Format(txtPrecio, "#0.00")) * varAcumulado, "#,##0.00")
    End With

    txtCantidad = ""
    txtMaterial = "0"
    lblMaterial = ""
    txtCantidad = ""
    txtPrecio = ""
    Text2 = ""
    
    
    
    SumaCantidad
    
    optA.Enabled = False
    optB.Enabled = False
    
    lblMaterial.SetFocus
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
    Dim varmaterial As Integer
    Dim varExistencia As Double
    Dim r As Double
    Dim varMotivo As String
    Dim varTipo As String
    Dim varCampos As String
    Dim varRenglon As Integer
    Dim varPU As Double
    Dim varImporte As Double
    Dim varExplosion As String
    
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
    
    ' si es entrsdas por traspaso no se permite su cancelaicón
    If rs!Concepto = 9 Then MsgBox "No se permite cancelar la entradas por traspaso. Si lo desea haga los movimientos respectibos para revertir los cambios en las existencias.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    
    '' verificar si tengo existencia
    validoExistencia
    
    If varValidarExistencia = True Then
      de.cn.RollbackTrans: varTrans = False: Exit Sub
    End If
        
    ''' verificar que no se  registro ningun pago
    If rs.RecordCount > 0 Then
        rsCargo.Open "select * from CargosProv where foliocargo = " & rs!foliocargo, de.cn, adOpenKeyset, adLockReadOnly
        ''isra If rsCargo!monto <> rsCargo!saldo Then: MsgBox "Movimiento ya cuenta con abonos, no se permite cancelar", vbCritical, "Mensaje":  de.cn.CommitTrans: varTrans = False: Exit Sub
        If rsCargo!monto <> rsCargo!saldo Then: MsgBox "Movimiento ya cuenta con abonos, no se permite cancelar", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
               
        varMotivo = InputBox("Motivo de Cancelación:", "Mensaje")
        If Trim(varMotivo) = "" Then
            MsgBox "No indicó el motivo de cancelación. No se canceló la factura", vbInformation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If

        '' cambio el estatus a cancelado de la entrada
        de.cn.Execute "update enckardexmp set estatus = 'C', motivocancelacion = '" & varMotivo & "' where FolioKardexMP = " & Val(txtFolio) & ""
       
        
'       -- seguir revisando este código
       
        ''dejo el saldo en 0  en la tabla cargos prov
        de.cn.Execute "update cargosprov set saldo = 0 where foliocargo = " & rsCargo!foliocargo
       
        '' recupero el folio de AbonosProv
        If rsAbono.State = 1 Then rsAbono.Close
        rsAbono.Open "select isnull(max(FolioAbono),0) + 1 as FolioAbono from AbonosProv ", de.cn, adOpenKeyset, adLockReadOnly
       
        '' Inserto el Abono al proveedor por concepto de cancelación
        de.cn.Execute " insert into abonosProv values ( " & rsAbono!folioabono & ", 3, '" & Trim(txtReferencia) & "', " & rsCargo!monto & ", 'Cancelación en linea' , '" & FechaServidor & "'," & varUsuario & ", '" & FechaServidor & "')"
        de.cn.Execute " Insert into AbonosProvDet values( " & rsAbono!folioabono & ", " & rsCargo!foliocargo & ", " & rsCargo!saldo & ", " & rsCargo!saldo & ", 0 )"
       
        '' en el inventario voy a restarle de lo que voy a cancelar
         
        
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
    Dim varmaterial As Integer
    Dim varDescripcion
    Dim varUnidad
    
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


    
    If Trim(txtConcepto) = "" Then MsgBox "Indique un concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    If Trim(txtReferencia) = "" Then MsgBox "Indique la referencia", vbCritical, "Mensaje": txtReferencia.SetFocus: Exit Sub
    'If Val(txtConcepto) = 6 Then If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    
    If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social.", vbCritical, "Mensaje": txtRazonSocial.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacen", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    'If txtConcepto = 8 Then MsgBox "El concepto " & Val(txtConcepto) & ", cancelación de NC, no  esta permitido en este módulo.", vbCritical, "Mensaje":  Exit Sub
    If sprEntradas.MaxRows <= 0 Then MsgBox "No ha capturado el detalle.", vbCritical, "Mensaje": Exit Sub
    If Val(txtProveedor) = 0 Then MsgBox "Indique un proveedor válido.", vbCritical, "Mensaje": txtProveedor.SetFocus
    If Val(txtRazonSocial) = 0 Then MsgBox "Indique una razón social válida.", vbCritical, "Mensaje": txtRazonSocial.SetFocus
    'If optDir Then MatDir = 1 Else MatDir = 0
    
   
    
    SumaCantidad
    
    If Val(txtConcepto) = 6 Then If Val(Format(txtTotal, "#0.00")) <= 0 Then MsgBox "Compra con importe no valido. Verifique el total. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
    
    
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
    'If txtConcepto = 6 Then
         ''recupero folio de cargos
         If rsFolioCargo.State = 1 Then rsFolioCargo.Close
         rsFolioCargo.Open "select isnull(max(FolioCargo),0) + 1 as foliocargo from CargosProv ", de.cn, adOpenKeyset, adLockReadOnly
         varFolioCargo = rsFolioCargo!foliocargo
         varProveedor = txtProveedor
    'Else
         'varFolioCargo = 0
         'varProveedor = 0
    'End If
    
    'If Trim(Me.txtOrdenCompra) <> "" Then rs.Open "SELECT * from encodcprov where folioodc = " & Val(Me.txtOrdenCompra), de.cn, adOpenKeyset, adLockReadOnly
        
    'If rs.RecordCount > 0 Then varExplosion = rs!Explosion
    Dim Salida As Integer
    Salida = 0

    de.cn.Execute "insert enckardexmp values  (" & rsFolio!folio & ", '" & varTipo & "', " & Val(txtConcepto) & ", " & _
        Val(txtAlmacen) & ", " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", " & Val(txtExplosion) & ", " & Val(txtOrdenCompra) & ", 0, 0, 0, '" & Trim(txtReferencia) & "', '" & FechaFormatoSQL(dtpFechaMov.Value) & "', " & _
        Val(Format(txtSubtotal, "#0.00")) & ", " & Val(txtPorcentajeDesc) & ", " & Val(Format(txtDescuento, "#0.00")) & ", " & Val(Format(txtTasaIVA, "#0.00")) & ", " & Val(Format(txtIVA, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', '" & Trim(txtObservaciones) & "', '', 0, 'A', " & varFolioCargo & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0, 0, 0, '20010101', 'A',0)"

'    If rsCon!pproceso = 1 And rsCon!Efecto = "E" Then
'       de.cn.Execute "update enckardexmp set Salida = " & rsFolio!folio & " where FolioKardexMP = " & txtProceso & ""
'    End If
    ''inserto en cargos si es entrada por compras
    'If Val(txtConcepto) = 6 Then
        If lblGenCxC.Caption = "SI genera cuenta x Pagar" Then
            de.cn.Execute "insert into cargosprov values ( " & varFolioCargo & ", " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", '" & FechaFormatoSQL(dtpFechaMov.Value) & "', 1, '" & Trim(txtReferencia) & "', " & Val(Format(txtTotal, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & " , '" & varTipo & "' , 'Cargo automático por compra', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        End If
    'End If
     
     ''inserto el detalle del kardex
    With sprEntradas
        For r = 1 To .MaxRows
            .Row = r
             varRenglon = varRenglon + 1
            .Col = 2: varmaterial = Val(.Text)
            .Col = 3: varDescripcion = .Text
            .Col = 4: varUnidad = .Text
            .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
            .Col = 6: varPU = Val(Format(.Text, "#0.00"))
            .Col = 7: varImporte = Val(Format(.Text, "#0.00"))
            
            de.cn.Execute "insert into detkardexmpgenerico values(" & varFolio & ", " & varRenglon & ", '" & varmaterial & "', " & varPU & ", " & varCantidad & ", " & varImporte & ",'" & varDescripcion & "','" & varUnidad & "')"
            
            ' afecto inventario
            
        Next
    End With

    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Documento almacenado con éxito", vbInformation, "Mensaje"
    rsNavega.Requery
    txtFolio = varFolio
    MuestraDatos
    If varImpEntradaalGrabar Then btnImprimir_Click
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub btnImprimir_Click()
'    On Error GoTo error
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": txtFolio.SetFocus: Exit Sub
'
'    With arReporteEntradasDeMP
'        .adoDatos.ConnectionString = de.cn.ConnectionString
'        .adoDatos.Source = "select EK.ESTATUS,ek.OC, ek.fechaMov, ek.tipo, ek.foliokardexmp, c.concepto, a.almacen, ek.Explosion, p.cveproveedor, p.proveedor, rs.cverazonsocial, rs.razonsocial, ek.referencia, " & _
'            "dk.renglon, m.cvematerial, m.material, u.unidad, dk.cantidad, dk.pu, dk.importe, ek.subtotal,ek.tasadescuento, ek.descuento, ek.tasaiva, ek.iva, ek.total, ek.autorizo, ek.realizo, ek.recibio " & _
'            "from enckardexmp ek " & _
'            "inner join detkardexmp dk on ek.foliokardexmp = dk.foliokardexmp " & _
'            "inner join almacenes a on ek.almacen = a.cvealmacen " & _
'            "inner join proveedores p on ek.proveedor = p.cveproveedor " & _
'            "inner join razonessocialesprov rs on ek.proveedor = rs.proveedor and ek.razonsocial = rs.cverazonsocial " & _
'            "inner join ConceptosMovMp c on ek.concepto = c.cveconcepto " & _
'            "inner join materiales m on dk.material = m.cvematerial " & _
'            "inner join unidadesmp u on m.unidadcpa = u.cveunidad " & _
'            " where ek.foliokardexmp = " & Val(txtFolio) & " "
'
'        If rs.State = 1 Then rs.Close
'        rs.Open "select * from encKardexMp where foliokardexmp = " & txtFolio & " ", de.cn, adOpenKeyset, adLockReadOnly
'
'        If rs!TasaDescuento <> 0 Then
'            .TasaDescuento.Visible = True
'            .lblPOr1.Visible = True
'        End If
'
'        If rs!Concepto = 6 Then .lblOrdenCompra.Visible = True: .flOrdenCompra.Visible = True Else .flOrdenCompra.Visible = False: .lblOrdenCompra.Visible = False
'        If rs!oc = Null Or rs!oc = 0 Then .flOrdenCompra.Visible = False
'
'
'        .PageSettings.LeftMargin = 500
'        .PageSettings.RightMargin = 50
'        .PageSettings.TopMargin = 800
'        .PageSettings.BottomMargin = 200
'
'        .lblFecImpresa = FechaYHoraNormalServidor
'        .lblImpConLetra = UCase(EnLetras(Format(.adoDatos.Recordset!Total, "#0.00"), "PESOS"))
'
'        If .adoDatos.Recordset!Estatus = "C" Then
'            .lblEstatus = "CANCELADA"
'        End If
'        .Show
'    End With
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub btnImprimir_Click()
On Error GoTo error
     
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": txtFolio.SetFocus: Exit Sub
    
    With arReporteEntradasDeMP
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select EK.ESTATUS,ek.OC, ek.fechaMov, ek.tipo, ek.foliokardexmp, c.concepto, a.almacen, ek.Explosion, p.cveproveedor, p.proveedor, rs.cverazonsocial, rs.razonsocial, ek.referencia, " & _
            "dk.renglon, 0 as cvematerial, dk.descripcion as material, dk.unidad, dk.cantidad, dk.pu, dk.importe, ek.subtotal,ek.tasadescuento, ek.descuento, ek.tasaiva, ek.iva, ek.total, ek.autorizo, ek.realizo, ek.recibio " & _
            "from enckardexmp ek " & _
            "inner join detkardexmpgenerico dk on ek.foliokardexmp = dk.foliokardexmp " & _
            "inner join almacenes a on ek.almacen = a.cvealmacen " & _
            "inner join proveedores p on ek.proveedor = p.cveproveedor " & _
            "inner join razonessocialesprov rs on ek.proveedor = rs.proveedor and ek.razonsocial = rs.cverazonsocial " & _
            "inner join ConceptosMovMp c on ek.concepto = c.cveconcepto " & _
            " where ek.foliokardexmp = " & Val(txtFolio) & " "
        
        If rs.State = 1 Then rs.Close
        rs.Open "select * from encKardexMp where foliokardexmp = " & txtFolio & " ", de.cn, adOpenKeyset, adLockReadOnly
    
        If rs!TasaDescuento <> 0 Then
            .TasaDescuento.Visible = True
            .lblPOr1.Visible = True
        End If
        
        If rs!Concepto = 6 Then .lblOrdenCompra.Visible = True: .flOrdenCompra.Visible = True Else .flOrdenCompra.Visible = False: .lblOrdenCompra.Visible = False
        If rs!oc = Null Or rs!oc = 0 Then .flOrdenCompra.Visible = False
        .Label39 = cboTipo.Text
        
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
    LimpiaCampos
    optA.Enabled = True
    optB.Enabled = True
'    If Frame6.Visible Then
'        optInd.Enabled = True
'        optInd.Value = 0
'        'optdiryind.Enabled = True
'        'optdiryind.Value = 0
'        optDir.Enabled = True
'        optDir.Value = 0
'    End If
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

Private Sub cboTipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    lblMaterial.SetFocus
End If
End Sub

Private Sub Form_Load()
Dim rsCon As ADODB.Recordset
Set rsCon = New ADODB.Recordset
rsCon.Open "Select isnull(impentradaalgrabar,0)as imprime from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
varImpEntradaalGrabar = rsCon!imprime
rsCon.Close
    
    
    On Error GoTo error
    LlenaMonedas
    LlenaIVA

    
    sprEntradas.MaxRows = 0
    txtPorcentajeDesc = ""
    
    dtpFechaMov.Value = Date
    Set rsNavega = New ADODB.Recordset
    cboTipo.ListIndex = 0
    LlenaNavega
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub lblmaterial_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Text2.SetFocus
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

'Private Sub optDir_Click()
'optInd.Enabled = False
'optdiryind.Enabled = False
'End Sub
'
'Private Sub optdiryind_Click()
'optInd.Enabled = False
'optDir.Enabled = False
'End Sub
'
'Private Sub optInd_Click()
'optDir.Enabled = False
'optdiryind.Enabled = False
'End Sub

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

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtPrecio.SetFocus
End Sub

Private Sub txtAutorizo_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtMaterial.SetFocus: Exit Sub
End Sub

'Private Sub txtBanda_Change()
'    lblBanda = ""
'End Sub

'Private Sub txtBanda_KeyPress(KeyAscii As Integer)
'    On Error GoTo error
'    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
'
'    If KeyAscii = 13 Then
'        If Trim(txtBanda) = "" Then
'            If Trim(txtMaquila) = "" Then MsgBox "Indique la maquila", vbCritical, "Mensaje": txtMaquila.SetFocus: Exit Sub
'            If Val(txtMaquila) = 0 Then MsgBox "Indique una maquila válida", vbCritical, "Mensaje": txtMaquila.SetFocus: Exit Sub
'
'            varAyudaFiltro = Val(txtMaquila)
'            varAyudaCatalogo = "BandasProd"
'
'            frmAyudaCatalogos.Show 1
'            txtBanda = varcveAyuda
'        End If
'
'        txtBanda_Validate True
'        If Trim(txtBanda) <> "" Then txtMaterial.SetFocus
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
'
'Private Sub txtBanda_Validate(Cancel As Boolean)
'    On Error GoTo error
'    If Trim(txtBanda) = "" Then Exit Sub
'    If Trim(txtMaquila) = "" Then Exit Sub
'    If Val(txtMaquila) = 0 Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from bandasProd where cvebandaprod = " & Val(txtBanda) & " and cvemaquilador = " & Val(txtMaquila), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        txtBanda = rs!cveBandaProd
'        lblBanda = rs!banda
'    Else
'        MsgBox "No existe banda con la clave indicada o no pertenece a la maquila seleccionada.", vbCritical, "Mensaje"
'        txtBanda = ""
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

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

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    'On Error GoTo error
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
                
                txtProveedor.SetFocus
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
'
'Private Sub txtCortador_Change()
'    lblCortador = ""
'End Sub
'
'Private Sub txtCortador_KeyPress(KeyAscii As Integer)
'    On Error GoTo error
'    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
'
'    If KeyAscii = 13 Then
'        If Trim(txtCortador) = "" Then
'            varAyudaCatalogo = "Empleados"
'            frmAyudaCatalogos.Show 1
'            txtCortador = varcveAyuda
'        End If
'
'        txtCortador_Validate True
'        If Trim(txtCortador) <> "" Then txtMaterial.SetFocus
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
'
'Private Sub txtCortador_Validate(Cancel As Boolean)
'    On Error GoTo error
'    If Trim(txtCortador) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from empleados where cveempleado = " & Val(txtCortador), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        txtCortador = rs!cveempleado
'        lblCortador = rs!empleado
'    Else
'        MsgBox "No existe cortador con la clave indicada.", vbCritical, "Mensaje"
'        txtCortador = ""
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
'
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
'
'Private Sub txtMaquila_Change()
'    lblMaquila = ""
'End Sub
'
'Private Sub txtMaquila_KeyPress(KeyAscii As Integer)
'    On Error GoTo error
'    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
'
'    If KeyAscii = 13 Then
'        If Trim(txtMaquila) = "" Then
'            varAyudaCatalogo = "MaquilasProd"
'            frmAyudaCatalogos.Show 1
'            txtMaquila = varcveAyuda
'        End If
'
'        txtMaquila_Validate True
'        If Trim(txtMaquila) <> "" Then txtBanda.SetFocus
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
'
'Private Sub txtMaquila_Validate(Cancel As Boolean)
'    On Error GoTo error
'    If Trim(txtMaquila) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from maquiladoras where cvemaquilador = " & Val(txtMaquila), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        txtMaquila = rs!cveMaquilador
'        lblMaquila = rs!maquilador
'    Else
'        MsgBox "No existe maquila con la clave indicada", vbCritical, "Mensaje"
'        txtMaquila = ""
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
'
Private Sub txtMaterial_Change()
    txtPrecio = ""
    txtCantidad = ""
    lblMaterial = ""
End Sub



Private Sub txtNuevoSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then cboTipo.SetFocus: Exit Sub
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
        If rs!plazo = 0 Then lblGenCxC = "NO genera cuenta x Pagar" Else lblGenCxC = "SI genera cuenta x Pagar"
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

Private Sub txtTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
