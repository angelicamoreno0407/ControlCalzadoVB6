VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmOrdenesDECompras 
   BackColor       =   &H00BF6624&
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   18210
   Icon            =   "frmOrdenesDECompras.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   18210
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Imprimir"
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
      Height          =   1095
      Left            =   10200
      TabIndex        =   45
      Top             =   8280
      Width           =   2655
      Begin VB.CheckBox cbPrecios 
         BackColor       =   &H00BF6624&
         Caption         =   "Precios"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   47
         Top             =   480
         Value           =   1  'Checked
         Width           =   975
      End
      Begin VB.CommandButton btnImprimir 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Imprimir"
         CausesValidation=   0   'False
         Height          =   735
         Left            =   1800
         Picture         =   "frmOrdenesDECompras.frx":000C
         Style           =   1  'Graphical
         TabIndex        =   46
         ToolTipText     =   "Imprimir"
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.CommandButton btnPDF 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7560
      Picture         =   "frmOrdenesDECompras.frx":048A
      Style           =   1  'Graphical
      TabIndex        =   42
      ToolTipText     =   "Imprimir"
      Top             =   8640
      Width           =   855
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Agregar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   9840
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   2880
      Width           =   1215
   End
   Begin VB.TextBox txtProv 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1680
      TabIndex        =   16
      Top             =   1320
      Width           =   1455
   End
   Begin VB.TextBox txtExplosion 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   1680
      TabIndex        =   15
      Top             =   1800
      Width           =   1455
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   8400
      Picture         =   "frmOrdenesDECompras.frx":0C88
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   8640
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   6045
      Picture         =   "frmOrdenesDECompras.frx":1170
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   8640
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5295
      Picture         =   "frmOrdenesDECompras.frx":175B
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   8640
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Nuevo"
      Height          =   735
      Left            =   4560
      Picture         =   "frmOrdenesDECompras.frx":1BB8
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   8640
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
      Height          =   735
      Left            =   1905
      Picture         =   "frmOrdenesDECompras.frx":20C1
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   8730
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
      Height          =   735
      Left            =   1185
      Picture         =   "frmOrdenesDECompras.frx":24AE
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   8730
      Width           =   735
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Primero"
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
      Height          =   735
      Left            =   435
      Picture         =   "frmOrdenesDECompras.frx":2872
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   8730
      Width           =   735
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Último"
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
      Height          =   735
      Left            =   2655
      Picture         =   "frmOrdenesDECompras.frx":2C5C
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8730
      Width           =   735
   End
   Begin VB.TextBox txtObservaciones 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      TabIndex        =   5
      Top             =   8040
      Width           =   7335
   End
   Begin VB.TextBox txtNumOC 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   465
      Left            =   1560
      TabIndex        =   4
      Top             =   240
      Width           =   1890
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   735
      Left            =   6795
      Picture         =   "frmOrdenesDECompras.frx":3034
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   8640
      Width           =   735
   End
   Begin VB.TextBox txtMaterial 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   1680
      TabIndex        =   2
      Top             =   2340
      Width           =   1440
   End
   Begin VB.TextBox txtCantidad 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   450
      Left            =   7800
      TabIndex        =   1
      Top             =   2880
      Width           =   1665
   End
   Begin VB.TextBox txtPU 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   4440
      TabIndex        =   0
      Top             =   2910
      Width           =   1665
   End
   Begin MSComCtl2.DTPicker dtpFEntrega 
      Height          =   435
      Left            =   15360
      TabIndex        =   6
      Top             =   1080
      Width           =   1920
      _ExtentX        =   3387
      _ExtentY        =   767
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   12583104
      CalendarForeColor=   8388608
      CalendarTitleBackColor=   12582912
      CalendarTitleForeColor=   8388608
      CalendarTrailingForeColor=   4194368
      Format          =   89718785
      CurrentDate     =   43489
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4440
      Left            =   240
      TabIndex        =   17
      Top             =   3480
      Width           =   14295
      _Version        =   524288
      _ExtentX        =   25215
      _ExtentY        =   7832
      _StockProps     =   64
      EditModeReplace =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   8
      MaxRows         =   1
      SpreadDesigner  =   "frmOrdenesDECompras.frx":34BD
   End
   Begin VB.Label lblTipo 
      BackStyle       =   0  'Transparent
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
      Height          =   360
      Left            =   14520
      TabIndex        =   44
      Top             =   240
      Width           =   1920
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo:"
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
      Height          =   360
      Left            =   13200
      TabIndex        =   43
      Top             =   240
      Width           =   1290
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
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
      Height          =   495
      Left            =   15360
      TabIndex        =   40
      Top             =   5640
      Width           =   1845
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor:"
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
      Height          =   360
      Left            =   120
      TabIndex        =   39
      Top             =   1335
      Width           =   1425
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Programa:"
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
      Height          =   360
      Left            =   120
      TabIndex        =   38
      Top             =   1800
      Width           =   1545
   End
   Begin VB.Label lblProveedor 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   480
      Left            =   3240
      TabIndex        =   37
      Top             =   1320
      Width           =   8475
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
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
      Height          =   360
      Left            =   10080
      TabIndex        =   36
      Top             =   240
      Width           =   1290
   End
   Begin VB.Label lblEstatus 
      BackStyle       =   0  'Transparent
      Caption         =   "ACTIVA"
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
      Height          =   360
      Left            =   11400
      TabIndex        =   35
      Top             =   240
      Width           =   1920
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
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   5040
      TabIndex        =   34
      Top             =   240
      Width           =   1815
   End
   Begin VB.Label lblFCancelada 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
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
      Height          =   360
      Left            =   360
      TabIndex        =   33
      Top             =   8040
      Width           =   2085
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Generada:"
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
      Height          =   360
      Left            =   15480
      TabIndex        =   32
      Top             =   1680
      Width           =   1665
   End
   Begin VB.Label lblFGenerada 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   15480
      TabIndex        =   31
      Top             =   2280
      Width           =   1605
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Entrega:"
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
      Height          =   360
      Left            =   15600
      TabIndex        =   30
      Top             =   600
      Width           =   1275
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Subtotal:"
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
      Height          =   495
      Left            =   15240
      TabIndex        =   29
      Top             =   3480
      Width           =   1845
   End
   Begin VB.Label lblSubTotal 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "1000"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   495
      Left            =   15240
      TabIndex        =   28
      Top             =   3960
      Width           =   1845
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "IVA:"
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
      Height          =   375
      Left            =   15360
      TabIndex        =   27
      Top             =   4560
      Width           =   1845
   End
   Begin VB.Label lblIVA 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "20000"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   375
      Left            =   15360
      TabIndex        =   26
      Top             =   5040
      Width           =   1845
   End
   Begin VB.Label lblTotal 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "30000"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   615
      Left            =   15360
      TabIndex        =   25
      Top             =   6120
      Width           =   1845
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "FOLIO"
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
      Height          =   360
      Left            =   360
      TabIndex        =   24
      Top             =   360
      Width           =   1080
   End
   Begin VB.Label lblMaterial 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   480
      Left            =   3240
      TabIndex        =   23
      Top             =   2280
      Width           =   7215
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Material:"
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
      Height          =   360
      Left            =   120
      TabIndex        =   22
      Top             =   2280
      Width           =   1440
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad"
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
      Height          =   360
      Left            =   6360
      TabIndex        =   21
      Top             =   3000
      Width           =   1440
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Unidad:"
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
      Height          =   360
      Left            =   120
      TabIndex        =   20
      Top             =   2985
      Width           =   1365
   End
   Begin VB.Label lblUnidad 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Height          =   480
      Left            =   1440
      TabIndex        =   19
      Top             =   2880
      Width           =   2490
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "PU:"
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
      Height          =   360
      Left            =   3990
      TabIndex        =   18
      Top             =   3000
      Width           =   390
   End
End
Attribute VB_Name = "frmOrdenesDECompras"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim rsNavega As ADODB.Recordset


Function Buscar_Carpeta(Optional Titulo As String, Optional Path_Inicial As Variant) As String
  
    On Local Error GoTo errFunction
      
    Dim objShell As Object
    Dim objFolder As Object
    Dim o_Carpeta As Object
      
    ' Nuevo objeto Shell.Application
    Set objShell = CreateObject("Shell.Application")
      
    On Error Resume Next
    'Abre el cuadro de diálogo para seleccionar
    Set objFolder = objShell.BrowseForFolder( _
                            0, _
                            Titulo, _
                            0, _
                            Path_Inicial)
      
    ' Devuelve solo el nombre de carpeta
    Set o_Carpeta = objFolder.Self
      
    ' Devuelve la ruta completa seleccionada en el diálogo
    Buscar_Carpeta = o_Carpeta.Path
    Exit Function
    
'Error
errFunction:
    MsgBox Err.Description, vbCritical
    Buscar_Carpeta = vbNullString
End Function



Public Sub MuestraDatos()
On Error GoTo error:
    If Trim(txtNumOC) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsD As ADODB.Recordset
    Dim r As Integer
    
    Set rs = New ADODB.Recordset
    Set rsD = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    rs.Open "select *, p.cveproveedor, p.proveedor " & _
        "from EncODCProv e " & _
        "inner join proveedores p on e.proveedor = p.cveproveedor " & _
        " where e.FolioODC = " & Val(txtNumOC), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtProv = rs!cveproveedor
        lblProveedor = rs!Proveedor
        
        txtExplosion = rs!Explosion
        txtObservaciones = rs!Observaciones
        dtpFEntrega.Value = rs!FechaEntrega
        lblFGenerada = rs!fechacaptura
        
        If rs!tipo = "A" Then
            lblTipo = "AUTOMATICA"
        Else
            lblTipo = "MANUAL"
        End If
        
        If rs!Estatus = "A" Then lblEstatus = "Activa"
        If rs!Estatus = "X" Then lblEstatus = "Cancelada"
        
        rsD.Open "select d.*, m.material as des_mate, ump.unidad " & _
            "from DetODCProv d " & _
            "inner join materiales m on d.Material = m.cvematerial " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            " where d.FolioODC = " & Val(txtNumOC), de.cn, adOpenKeyset, adLockReadOnly
        
        If rsD.RecordCount > 0 Then
            With sprDet
                .MaxRows = rsD.RecordCount
                rsD.MoveFirst
                r = 1
                Do While Not rsD.EOF
                    .Row = r
                    
                    .Col = 1: .Text = rsD!material
                    .Col = 2: .Text = rsD!des_mate
                    .Col = 3: .Text = Format(rsD!cantidad, "###,###,##0.0000")
                    
                    .Col = 4: .Text = rsD!unidad
                    .Col = 5: .Text = Format(rsD!pu, "#,##0.00")
                    .Col = 6: .Text = Format(rsD!cantidad * rsD!pu, "#,##0.00")
                    
                    r = r + 1
                    rsD.MoveNext
                Loop
            End With
            
            CalculaTotales
            
'            dtpFEntrega.Enabled = False
            lblIndica = "CONSULTA"
        Else
            MsgBox "No se localiza detalle de la orden de compra", vbCritical, "Mensaje"
        End If
    Else
        MsgBox "No existen datos con el folio indicado", vbCritical, "Mensaje"
        txtNumOC = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub CalculaTotales()
    Dim varSuma As Double
    Dim r As Integer
    Dim varCantidad As Double
    Dim varPU As Double
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: varCantidad = Val(Format(.Text, "#0.0000"))
                .Col = 5: varPU = Val(Format(.Text, "#0.0000"))
                .Col = .MaxCols - 1
                .Text = Format(varCantidad * varPU, "#,##0.00")
                varSuma = varSuma + (varCantidad * varPU)
            Next
            
            lblSubTotal = Format(varSuma, "#,##0.00")
        End If
    End With
    
    lblIVA = Format(varSuma * 0.16, "#,##0.00")
    lblTotal = Format(varSuma + Val(Format(lblIVA, "#0.00")), "#,##0.00")
End Sub

Public Sub GeneraExplosionPorProgyProv()

On Error GoTo error:
 If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de explosión", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    rs.Open "select  m.cveMaterial, m.material, p.cveproveedor as cveProv, p.proveedor as proveedor , " & _
    "sum(a.ExistenciaEnProd) as pares, sum( c.consumo * a.ExistenciaEnProd) as cantidad, " & _
    "ump.unidad, M.COSTOA " & _
    "from lotes a " & _
    "inner join detpedidos dp on a.pedido =  dp.pedido " & _
    "inner join consumosxpieza c on c.producto = dp.producto " & _
    "inner join materiales m on c.material = m.cvematerial " & _
    "inner join UnidadesMp ump on m.unidadcpa = ump.cveunidad " & _
    "inner join deptosprod d on c.departamento = d.cveDepartamento " & _
    "inner join proveedores  p on m.proveedor = p.cveproveedor " & _
    "Where p.cveproveedor = " & Val(Me.txtProv) & " AND programa = " & Val(txtExplosion) & " " & _
    "group by  m.cvematerial, m.material, p.cveproveedor, p.proveedor,ump.unidad , COSTOA " & _
    "order by P.cveproveedor, m.material", de.cn, adOpenKeyset, adLockReadOnly
        
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprDet
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                
                .Col = 1: .Text = rs!cvematerial
                .Col = 2: .Text = rs!material
                .Col = 3: .Text = Format(rs!cantidad, "#,##0.00")
                .Col = 4: .Text = rs!unidad
                .Col = 5: .Text = Format(rs!costoa, "#,##0.00")
                .Col = 6: .Text = Format((rs!costoa * rs!cantidad), "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No hay información para mostrar", vbCritical, "Mensaje": Exit Sub
    End If
    CalculaTotales
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub LimpiaObjetos()
    txtProv = ""
    txtExplosion = ""
    
    lblFGenerada = ""
    lblEstatus = ""
    txtObservaciones = ""
    dtpFEntrega.Value = Date
    
    sprDet.MaxRows = 0
    
    lblSubTotal = "0.00"
    lblIVA = "0.00"
    lblTotal = "0.00"
    lblIndica = ""
    
    dtpFEntrega.Enabled = True
    
    lblIndica = "NUEVO"
End Sub

Private Sub btnAgregaRen_Click()
On Error GoTo error:
    If lblIndica <> "NUEVO" Then Exit Sub
    
    If Trim(txtCantidad) = "" Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCantidad.SetFocus: Exit Sub
    If Trim(txtPU) = "" Then MsgBox "Indique el PU", vbCritical, "Mensaje": txtPU.SetFocus: Exit Sub
    If Trim(txtProv) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
    If Trim(txtMaterial) = "" Then MsgBox "Indique el material", vbCritical, "Mensaje:": Me.txtMaterial.SetFocus: Exit Sub
    
    With sprDet
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
        
        .Col = 1: .Text = txtMaterial
        .Col = 2: .Text = lblMaterial
        .Col = 3: .Text = Val(Format(txtCantidad, "#0.00"))
        .Col = 4: .Text = lblUnidad
        .Col = 5: .Text = Format(txtPU, "#,##0.00")
        .Col = 6: .Text = Format(Val(Format(txtPU, "#0.00")) * Val(Format(txtCantidad, "#0.00")), "#,##0.00")
    End With

    txtMaterial = ""
    txtPU = ""
    txtCantidad = ""
    
    CalculaTotales
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    With rsNavega
        If .RecordCount > 0 Then
            .MovePrevious
            
            If .BOF Then .MoveFirst

            txtNumOC = !Folioodc
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    If lblIndica <> "NUEVO" Then MsgBox "No se permites modificar OC. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    On Error GoTo error
    
    If sprDet.MaxRows = 0 Then MsgBox "No existe detalle para almacenar", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Integer
    Dim varCadena As String
    Dim varTrans As Boolean
    
    varTrans = False
    
    ' validaciones
    If Trim(txtProv) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": Exit Sub
    If MsgBox("Confirme que la fecha de entrega es   :   " & dtpFEntrega.Value & ".  ¿Desea continual ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    If Val(txtExplosion) <= 0 Then If MsgBox("No ha indicado el número de explosón, ¿desea continuar generando la OC ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !") = vbNo Then Exit Sub
    
    ' CONFIRMO SI YA SE GENERÓ UNA OC DEL MISMO PROGRAMA Y PROVEEDOR
    If Val(txtExplosion) > 0 Then
        rs.Open "select * from EncODCprov where proveedor = '" & Trim(txtProv) & "' and Explosion = " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then If MsgBox("Previamente ya se generó una OC para el proveedor y la explosion indicados. ¿ Desea genera una mas ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
        rs.Close
    End If
    
    '   verifico que todos los renglones tengan cantidad
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Col = 1:
                If Val(Format(.Text, "#0.0000")) <= 0 Then
                    MsgBox "El renglón  :   " & r & "   no tiene cantidad. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                End If
            Next
        End If
    End With
    
    'RECALCULO LAS CANTIDADES
    CalculaTotales
    
    If Val(Format(lblTotal, "#0.0000")) < 0 Then MsgBox "Importe no válido. Proceso cancelado", vbCritical, "Mensaje"
    If Val(Format(lblTotal, "#0.0000")) = 0 Then If MsgBox("Importe total en cero, ¿ desea continuar con el proceso ? ", vbQuestion + vbYesNo + vbQuestion + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then
        rs.Open "select isnull(max(folioodc), 0) + 1 as Folio from encODCProv", de.cn, adOpenKeyset, adLockReadOnly
        ' encabezado
        de.cn.Execute "insert EncODCProv values(" & rs!folio & ", " & Val(txtExplosion) & ", '" & Trim(txtProv) & "', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFEntrega.Value) & "', 'A', " & Val(Format(lblSubTotal, "#0.00")) & ", " & Val(Format(lblIVA, "#0.00")) & ", " & Val(Format(lblTotal, "#0.00")) & ", '" & Trim(txtObservaciones) & "', 'M','" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101', '', '20010101')"

        ' detalle
        With sprDet
            For r = 1 To .MaxRows
                .Row = r
                
                varCadena = rs!folio & ", " & r
                
                .Col = 1: varCadena = varCadena & ", " & Val(.Text) ' material
                .Col = 3: varCadena = varCadena & ", " & Val(Format(.Text, "#0.00"))    ' cantidad
                .Col = 5: varCadena = varCadena & ", " & Val(Format(.Text, "#0.00"))  ' PU
                
                de.cn.Execute "insert DetODCProv values(" & varCadena & ")"
            Next
        End With
        
        de.cn.Execute "insert OCGeneradasXProgProv values (" & Val(txtExplosion) & ", '" & Trim(txtProv) & "', " & rs!folio & ")"
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Datos almacenados con éxito", vbInformation, "Mensaje"
        
'    ElseIf lblIndica = "CONSULTA" Then
'        If MsgBox("Confirme que desea modificar la orden de compra", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
'
'        De.cn.Execute "update encocprov set fechaentrega = '" & FechaFormatoSQL(dtpFEntrega.Value) & "', observaciones = '" & Trim(txtObservaciones) & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where folioODC = " & val(txtNumOC)
'
'        De.cn.Execute "delete DetODCProv where folioODC = " & val(txtNumOC)
'
'        ' detalle
'        With sprDet
'            For r = 1 To .MaxRows
'                .Row = r
'
'                varCadena = rs!Folio & ", " & r
'
'                .Col = 2: varCadena = varCadena & ", " & val(.Text) ' material
'                .Col = 1: varCadena = varCadena & ", " & val(Format(.Text, "#0.00"))    ' cantidad
'                .Col = 5: varCadena = varCadena & ", " & val(Format(.Text, "#0.00"))  ' PU
'
'                De.cn.Execute "insert DetODCProv values(" & varCadena & ")"
'            Next
'        End With
        
'        De.cn.CommitTrans
'        varTrans = False
        
'        MsgBox "Datos modificados con éxito", vbInformation, "Mensaje"
    End If
    
    txtNumOC = rs!folio
    MuestraDatos
    'btnImprimir_Click
    
    rsNavega.Requery
    rsNavega.MoveLast
    
    'btnNuevo_Click
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
     On Error GoTo error
    If Val(txtNumOC) = 0 Then MsgBox "Indique el folio", vbCritical, "Mensaje": Exit Sub
    
    
    With arRepODC
        .adoDatos.ConnectionString = de.cn.ConnectionString
        If Me.cbPrecios Then
        .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cvematerial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
            "from EncODCProv e " & _
            "inner join proveedores p on e.proveedor = p.cveproveedor " & _
            "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
            "inner join materiales m on d.material = m.cvematerial " & _
            "Where e.FolioODC = " & Val(txtNumOC)
        Else
        .lblHImporte = ""
        .lblHPU = ""
        .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, '' as subtotal, '' as iva, '' as total, e.Observaciones, d.renglon, m.cvematerial, m.material, d.cantidad, '' as pu , '' as importe " & _
            "from EncODCProv e " & _
            "inner join proveedores p on e.proveedor = p.cveproveedor " & _
            "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
            "inner join materiales m on d.material = m.cvematerial " & _
            "Where e.FolioODC = " & Val(txtNumOC)
        End If
            
        
        '.lblFecImp = FechaYHoraNormalServidor
        
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1200
        .PageSettings.BottomMargin = 300
        
        .Show
    End With

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtNumOC = ""
    lblIndica = "NUEVO"
    txtProv.SetFocus
End Sub

Private Sub btnPDF_Click()
    On Error GoTo error
    Dim oPDF As ActiveReportsPDFExport.ARExportPDF
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If txtNumOC = "" Then MsgBox "Indique una orden de compra", vbCritical, "MENSAJE": Exit Sub
  
    Dim ret As String
    ' Le pasa la leyenda del cuadro de iálogo y el path inicial
    ret = Buscar_Carpeta(" ... Seleccione una carpeta ")
  

   
    With arRepODC
        rs.Open "select * from EncODCProv ", de.cn, adOpenKeyset, adLockReadOnly
        
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cvematerial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
            "from EncODCProv e " & _
            "inner join proveedores p on e.proveedor = p.cveproveedor " & _
            "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
            "inner join materiales m on d.material = m.cvematerial " & _
            "Where e.FolioODC = " & Val(txtNumOC)
        
        '.lblFecImp = FechaYHoraNormalServidor
        
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1200
        .PageSettings.BottomMargin = 300
        
        arRepODC.Run

        Set oPDF = New ActiveReportsPDFExport.ARExportPDF
         oPDF.FileName = ret & "\" & rs!Proveedor & rs!Explosion & " ODC " & rs!Folioodc & ".PDF"
        oPDF.Export arRepODC.Pages
'        rsproveedores.MoveNext
'        arOrdenCompra.Restart
    End With

    MsgBox "Ordenes Generadas Correctamente", vbInformation, "Orden Compra"
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
    On Error GoTo error
    
    With rsNavega
        If .RecordCount > 0 Then
            .MoveLast
            txtNumOC = !Folioodc
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub






Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
     If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub
     If Col = 8 Then    ' se editamos la cantidad a pedir
     
        With sprDet
            .Row = Row
            If .MaxRows > 0 Then
                .Row = Row
                
                .Col = 1: txtMaterial = Val(.Text)
                txtMaterial_Validate True
               
                .Col = 3: txtCantidad = Format(Val(.Text), "#,##0.00")
                .Col = 5: txtPU = Format(Val(.Text), "#,##0.00")
                
                sprDet.DeleteRows Row, 1
                sprDet.MaxRows = sprDet.MaxRows - 1
                txtCantidad.SetFocus
            End If
        End With
        CalculaTotales
    End If
    
    ''' si eliminamos el renglón
    If Col = 7 Then
         If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub
        
        sprDet.DeleteRows Row, 1
        sprDet.MaxRows = sprDet.MaxRows - 1
        txtMaterial.SetFocus
        CalculaTotales
    End If
End Sub

Private Sub txtNumOC_Change()
    LimpiaObjetos
End Sub

Private Sub txtNumOC_KeyPress(KeyAscii As Integer)
    
    
    If KeyAscii = 13 Then
        If Trim(txtNumOC) <> "" Then
            txtNumOC_Validate True
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtNumOC_Validate(Cancel As Boolean)
    If Trim(txtNumOC) = "" Then Exit Sub
    
    MuestraDatos
End Sub

Private Sub txtProv_Change()
    lblProveedor = ""
    txtExplosion = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtProv_Validate True
        txtExplosion.SetFocus
    End If
End Sub

Private Sub txtProv_LostFocus()
    txtProv_Validate True
End Sub

Private Sub txtProv_Validate(Cancel As Boolean)
    If Trim(txtProv) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from proveedores where cveproveedor = '" & Trim(txtProv) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cveproveedor
        lblProveedor = rs!Proveedor
    Else
        MsgBox "No existe poveedor con la clave indicada", vbCritical, "Mensaje"
        Exit Sub
    End If
End Sub
Private Sub txtExplosion_Change()
    sprDet.MaxRows = 0
    CalculaTotales
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtExplosion) <> "" Then GeneraExplosionPorProgyProv
        txtObservaciones.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub Form_Load()
    Set rsNavega = New ADODB.Recordset
    rsNavega.Open "select FolioODC from encodcprov", de.cn, adOpenKeyset, adLockReadOnly
    
    dtpFEntrega.Value = Date
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    With rsNavega
        If .RecordCount > 0 Then
            .MoveFirst
            txtNumOC = !Folioodc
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
        If .RecordCount > 0 Then
            .MoveNext
            
            If .EOF Then .MoveLast

            txtNumOC = !Folioodc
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
    
    If MsgBox("Confirme que desea cancelar la OC", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    de.cn.Execute "update EncODCProv set estatus = 'X' where FolioODC = " & Val(txtNumOC)
    de.cn.Execute "delete OCGeneradasXProgProv where Explosion = " & Val(txtExplosion) & " and proveedor = '" & Trim(txtProv) & "' and numOC = " & Val(txtNumOC)
    
    MsgBox "OC Cancelada correctamente", vbInformation, "Mensaje"
    Exit Sub
    
error:
     MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Change()
    lblMaterial = ""
End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            'frmBusMateriales.Show 1
            'txtMaterial = BusMat
            varAyudaCatalogo = "Materiales"
            frmAyudaCatalogos.Show 1
            txtMaterial = varcveAyuda
        End If
        txtMaterial_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterial) = "" Then Exit Sub
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    rsBus.Open "select m.*,ump.unidad from materiales m INNER join unidadesmp ump ON m.unidadcpa = ump.cveunidad  where cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    If rsBus.RecordCount > 0 Then
        lblMaterial = rsBus!material
        lblUnidad = rsBus!unidad
        txtPU = rsBus!costoa
        txtCantidad.SetFocus
        
    Else
        MsgBox "No existe material con esta clave", vbCritical, "Mensaje"
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
        
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto Trim(txtCantidad), KeyAscii
End Sub


