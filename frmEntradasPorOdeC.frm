VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEntradasPorOdeC 
   BackColor       =   &H00BF6624&
   Caption         =   "Entradas por orden de compra"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   15885
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   15885
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   6600
      Picture         =   "frmEntradasPorOdeC.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   61
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnImprime 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmEntradasPorOdeC.frx":051B
      DownPicture     =   "frmEntradasPorOdeC.frx":0DE5
      DragIcon        =   "frmEntradasPorOdeC.frx":16AF
      Height          =   735
      Left            =   4950
      MouseIcon       =   "frmEntradasPorOdeC.frx":1F79
      Picture         =   "frmEntradasPorOdeC.frx":2843
      Style           =   1  'Graphical
      TabIndex        =   60
      ToolTipText     =   "Imprimir"
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2445
      MaskColor       =   &H80000013&
      Picture         =   "frmEntradasPorOdeC.frx":310D
      Style           =   1  'Graphical
      TabIndex        =   59
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   150
      Picture         =   "frmEntradasPorOdeC.frx":39D7
      Style           =   1  'Graphical
      TabIndex        =   58
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   915
      Picture         =   "frmEntradasPorOdeC.frx":42A1
      Style           =   1  'Graphical
      TabIndex        =   57
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1680
      MaskColor       =   &H80000013&
      Picture         =   "frmEntradasPorOdeC.frx":4B6B
      Style           =   1  'Graphical
      TabIndex        =   56
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   4125
      Picture         =   "frmEntradasPorOdeC.frx":5435
      Style           =   1  'Graphical
      TabIndex        =   55
      Top             =   8550
      Width           =   735
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   12060
      TabIndex        =   53
      Top             =   1425
      Width           =   1875
   End
   Begin VB.TextBox txtTasaIVA 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   12300
      TabIndex        =   51
      Top             =   5775
      Width           =   765
   End
   Begin VB.TextBox txtAlmacen 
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
      Height          =   480
      Left            =   1800
      MaxLength       =   12
      TabIndex        =   49
      Top             =   720
      Width           =   1515
   End
   Begin VB.TextBox txtRazonSocial 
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
      Left            =   1800
      TabIndex        =   46
      Top             =   2400
      Width           =   1500
   End
   Begin VB.TextBox txtPU 
      Alignment       =   2  'Center
      Enabled         =   0   'False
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
      Left            =   3960
      TabIndex        =   41
      Top             =   3750
      Width           =   1665
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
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
      Left            =   12840
      TabIndex        =   40
      Top             =   6720
      Width           =   1935
   End
   Begin VB.TextBox txtIva 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   13425
      TabIndex        =   39
      Top             =   5775
      Width           =   1815
   End
   Begin VB.TextBox txtSubTotal 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   12840
      TabIndex        =   38
      Top             =   3960
      Width           =   1935
   End
   Begin VB.TextBox txtDescto 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   13425
      TabIndex        =   35
      Top             =   4920
      Width           =   1740
   End
   Begin VB.TextBox txtPorcentajeDesc 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   12300
      TabIndex        =   34
      Top             =   4920
      Width           =   765
   End
   Begin VB.TextBox txtFactura 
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
      Height          =   480
      Left            =   9480
      MaxLength       =   12
      TabIndex        =   32
      Top             =   1320
      Width           =   1515
   End
   Begin VB.TextBox txtExplosion 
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
      Height          =   480
      Left            =   6720
      MaxLength       =   12
      TabIndex        =   30
      Top             =   1320
      Width           =   1515
   End
   Begin VB.OptionButton optB 
      BackColor       =   &H00BF6624&
      Caption         =   "B"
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
      Left            =   10320
      TabIndex        =   23
      Top             =   720
      Width           =   735
   End
   Begin VB.OptionButton optA 
      BackColor       =   &H00BF6624&
      Caption         =   "A"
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
      Left            =   9600
      TabIndex        =   22
      Top             =   720
      Width           =   615
   End
   Begin VB.CommandButton btnTraer 
      Height          =   495
      Left            =   3360
      Picture         =   "frmEntradasPorOdeC.frx":5CFF
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   1320
      Width           =   1815
   End
   Begin VB.TextBox txtObs 
      Height          =   315
      Left            =   1560
      TabIndex        =   18
      Top             =   7920
      Width           =   10305
   End
   Begin VB.TextBox txtODC 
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
      Height          =   480
      Left            =   1800
      MaxLength       =   12
      TabIndex        =   16
      Top             =   1320
      Width           =   1515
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
      Left            =   1800
      TabIndex        =   13
      Top             =   1905
      Width           =   1500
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
      Height          =   480
      Left            =   1800
      TabIndex        =   5
      Top             =   2880
      Width           =   1260
   End
   Begin VB.TextBox txtCantidad 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   7440
      TabIndex        =   4
      Top             =   3720
      Width           =   1400
   End
   Begin VB.TextBox txtFolio 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   960
      MaxLength       =   8
      TabIndex        =   3
      Top             =   135
      Width           =   1335
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   3330
      Picture         =   "frmEntradasPorOdeC.frx":64E8
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   8550
      Width           =   735
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   750
      Left            =   9975
      Picture         =   "frmEntradasPorOdeC.frx":6AD3
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8475
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton btnEnviar 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   8880
      Picture         =   "frmEntradasPorOdeC.frx":6F5C
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3720
      Width           =   1935
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3525
      Left            =   120
      TabIndex        =   6
      Top             =   4320
      Width           =   11820
      _Version        =   524288
      _ExtentX        =   20849
      _ExtentY        =   6218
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
      SpreadDesigner  =   "frmEntradasPorOdeC.frx":79E7
   End
   Begin MSComCtl2.DTPicker dtpFEcha 
      Height          =   435
      Left            =   12600
      TabIndex        =   27
      Top             =   2520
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
      Format          =   67371009
      CurrentDate     =   43489
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Moneda:"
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
      Left            =   11250
      TabIndex        =   54
      Top             =   1455
      Width           =   750
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "%"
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
      Height          =   375
      Left            =   13140
      TabIndex        =   52
      Top             =   5775
      Width           =   210
   End
   Begin VB.Label lblAlmacen 
      Alignment       =   2  'Center
      BackColor       =   &H80000009&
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
      Height          =   390
      Left            =   3360
      TabIndex        =   50
      Top             =   720
      Width           =   4965
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacen"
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
      Height          =   375
      Left            =   120
      TabIndex        =   48
      Top             =   840
      Width           =   1620
   End
   Begin VB.Label lblRazonSocial 
      Alignment       =   2  'Center
      BackColor       =   &H80000009&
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
      Height          =   390
      Left            =   3360
      TabIndex        =   47
      Top             =   2400
      Width           =   8085
   End
   Begin VB.Label Label8 
      BackColor       =   &H8000000D&
      BackStyle       =   0  'Transparent
      Caption         =   "Razon social"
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
      Height          =   345
      Left            =   120
      TabIndex        =   45
      Top             =   2400
      Width           =   1620
   End
   Begin VB.Label Label20 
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
      Left            =   3510
      TabIndex        =   44
      Top             =   3840
      Width           =   390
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
      Height          =   360
      Left            =   1440
      TabIndex        =   43
      Top             =   3840
      Width           =   1650
   End
   Begin VB.Label Label19 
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
      TabIndex        =   42
      Top             =   3825
      Width           =   1365
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Decuento:"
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
      Left            =   13080
      TabIndex        =   37
      Top             =   4440
      Width           =   1470
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "%"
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
      Height          =   375
      Left            =   13140
      TabIndex        =   36
      Top             =   4920
      Width           =   210
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Factura "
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
      Height          =   375
      Left            =   8400
      TabIndex        =   33
      Top             =   1440
      Width           =   1620
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Explosión"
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
      Height          =   375
      Left            =   5280
      TabIndex        =   31
      Top             =   1440
      Width           =   1620
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus"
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
      Left            =   12840
      TabIndex        =   29
      Top             =   240
      Width           =   2130
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "FECHA"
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
      Left            =   12960
      TabIndex        =   28
      Top             =   1920
      Width           =   1275
   End
   Begin VB.Label Label11 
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
      Left            =   12750
      TabIndex        =   26
      Top             =   5400
      Width           =   1845
   End
   Begin VB.Label Label10 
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
      Left            =   12840
      TabIndex        =   25
      Top             =   3480
      Width           =   1845
   End
   Begin VB.Label Label9 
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
      Left            =   12960
      TabIndex        =   24
      Top             =   6240
      Width           =   1845
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo"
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
      Height          =   345
      Left            =   8880
      TabIndex        =   21
      Top             =   720
      Visible         =   0   'False
      Width           =   660
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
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
      Left            =   120
      TabIndex        =   19
      Top             =   7920
      Width           =   1290
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "ODC"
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
      Height          =   375
      Left            =   120
      TabIndex        =   17
      Top             =   1440
      Width           =   1620
   End
   Begin VB.Label lblProveedor 
      Alignment       =   2  'Center
      BackColor       =   &H80000009&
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
      Height          =   390
      Left            =   3360
      TabIndex        =   15
      Top             =   1920
      Width           =   8085
   End
   Begin VB.Label lblProv 
      BackColor       =   &H8000000D&
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor:"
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
      Height          =   345
      Left            =   120
      TabIndex        =   14
      Top             =   1950
      Width           =   1500
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Material:"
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
      Height          =   345
      Left            =   105
      TabIndex        =   12
      Top             =   3000
      Width           =   1515
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad:"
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
      Height          =   435
      Left            =   5745
      TabIndex        =   11
      Top             =   3840
      Width           =   1545
   End
   Begin VB.Label lblMaterial 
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
      Height          =   390
      Left            =   3240
      TabIndex        =   10
      Top             =   3000
      Width           =   6975
   End
   Begin VB.Label Label6 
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
      Height          =   360
      Left            =   135
      TabIndex        =   9
      Top             =   225
      Width           =   1080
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
      Height          =   495
      Left            =   2925
      TabIndex        =   8
      Top             =   75
      Width           =   2130
   End
   Begin VB.Label lblEstatus 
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
      ForeColor       =   &H00800000&
      Height          =   495
      Left            =   12840
      TabIndex        =   7
      Top             =   840
      Width           =   2130
   End
End
Attribute VB_Name = "frmEntradasPorOdeC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim subTotal As Double
Dim Descto As Double
Dim varIVA As Double
Dim Total As Double
Dim rsNavega As ADODB.Recordset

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

Private Sub Traer()
    
    If Trim(txtODC) = "" Then Exit Sub
    
    If optA = False And optB = False Then MsgBox "Indique el tipo de documento.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsD As ADODB.Recordset
    Dim rsE As ADODB.Recordset
    Dim rsMat As ADODB.Recordset
    Dim varCantFaltantePorEnt As Double
    
    Set rsE = New ADODB.Recordset
    Set rsMat = New ADODB.Recordset
    
    Dim r As Integer

    Set rs = New ADODB.Recordset
    Set rsD = New ADODB.Recordset

    sprDet.MaxRows = 0
    
    rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtTasaIVA = rs!iva
    Else
        MsgBox "No existen datos de la empresa para obtener la tasa de iva.", vbCritical, "Mensaje"
    End If
    rs.Close
    
    ' obtienen el encabezado de la odc
    rs.Open "select *, p.cveproveedor, p.proveedor " & _
        "from EncODCProv e " & _
        "inner join proveedores p on e.proveedor = p.cveproveedor " & _
        " where e.FolioODC = " & Val(txtODC), de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        If rs!Estatus = "G" Then MsgBox "Este número de orden ya fue aplicada, no se puede dar mas entradas para esta orden.!PROCESO CANCELADO¡", vbExclamation, "Mesaje": txtODC = "": txtODC.SetFocus: Exit Sub
        If rs!Estatus = "X" Then MsgBox "ODC con estatus de cancelada. No se permite dar mas entradas a esta.", vbCritical, "Mensaje": txtODC = "": txtODC.SetFocus: Exit Sub

        txtProv = rs!cveProveedor
        lblProveedor = rs!Proveedor

        txtExplosion = rs!Explosion
        'txtObservaciones = rs!Observaciones
        'dtpFEntrega.Value = rs!FechaEntrega
        'lblFGenerada = rs!fechacaptura

        ' 2020/07/30    ' Si está cancelada la odc pues ya no se puede utilizar, ver con chuy pq bere o luis lo manejan así. en todo caso lblEstatus se usa para el estatus de la entrada, no para el de la odc
        'If rs!Estatus = "A" Then lblEstatus = "Activa"
        'If rs!Estatus = "X" Then lblEstatus = "Cancelada"
        
        
        
        
        ' obtengo las cantidades del detalle de la odc originales
        rsD.Open "select d.*, m.material as des_mate, ump.unidad, m.CostoA, m.costob " & _
            "from DetODCProv d " & _
            "inner join materiales m on d.Material = m.cvematerial " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad" & _
            " where d.FolioODC = " & Val(txtODC), de.cn, adOpenKeyset, adLockReadOnly

        If rsD.RecordCount > 0 Then
            With sprDet
                rsD.MoveFirst
                'r = 1
                
                Do While Not rsD.EOF
                    ' obtengo la cantidad que ya entró del material en comptras anteriores
                    If rsE.State = 1 Then rsE.Close
                    rsE.Open "select det.material,sum(det.cantidad) as dcan_entr " & _
                        "from enckardexmp enc " & _
                        "inner join detkardexmp det on enc.folioKardexMp = det.folioKardexMp " & _
                        "inner join conceptosmovmp c on  enc.concepto = c.cveconcepto " & _
                        "Where c.efecto = 'E' AND enc.OC = " & Val(txtODC) & " And det.material = " & rsD!Material & " group by det.material", de.cn, adOpenKeyset, adLockReadOnly

                    
                    ' calculo lo que falta por entrar del material
                    If rsE.RecordCount > 0 Then
                        varCantFaltantePorEnt = rsD!Cantidad - rsE!dcan_entr
                    Else
                        varCantFaltantePorEnt = rsD!Cantidad
                    End If
                        
                        
                    If varCantFaltantePorEnt > 0 Then
                        .MaxRows = .MaxRows + 1
                        .Row = .MaxRows
                        
                        .Col = 1: .Text = rsD!Material
                        .Col = 2: .Text = rsD!des_mate
                        .Col = 3: .Text = rsD!unidad
                        '.Col = 4: .Text = Format(rsD!Cantidad, "#,##0.00")
                        .Col = 4: .Text = Format(varCantFaltantePorEnt, "#,##0.0000")
                        
                        ' recupero los datos del materia para obtener los precios actuales de su catálogo
                        If rsMat.State = 1 Then rsMat.Close
                        rsMat.Open "select * from materiales where cvematerial = " & rsD!Material, de.cn, adOpenKeyset, adLockReadOnly
                        If rsMat.RecordCount > 0 Then
                            .Col = 5:   ' costo del material
                            If optA Then .Text = (Format((rsMat!costoA), "#,##0.0000"))
                            If optB Then .Text = (Format((rsMat!costoB), "#,##0.0000"))
                        
                            '.Col = 5: .Text = Int(rsD!costoa * 10 ^ Int(rsD!costoa) - rsD!costoa + 1 / 2) / 10 ^ Int(rsD!costoa) - rsD!costoa
                            .Col = 6:   ' importe del renglón
                            If optA Then .Text = Format(varCantFaltantePorEnt * rsMat!costoA, "#,##0.00")
                            If optB Then .Text = Format(varCantFaltantePorEnt * rsMat!costoB, "#,##0.00")
                        Else
                            MsgBox "Error al localizar los datos del material con clave  :  " & rsD!Material & "  Proceso canceldo. ", vbCritical, "Mensaje"
                            .MaxRows = 0
                            Exit Sub
                        End If
                    End If

'                            Else
'                                .MaxRows = .MaxRows + 1
'                                .Row = .MaxRows
'
'                                .Col = 1: .Text = rsD!material
'                                .Col = 2: .Text = rsD!des_mate
'                                .Col = 3: .Text = rsD!unidad
'                                .Col = 4: .Text = Format(rsD!cantidad, "###,###,##0.0000")
'                               ' .Col = 5: .Text = (Format(Round(rsD!pu, 1), "#,##0.00"))
'                                .Col = 5: .Text = Format(CDbl(Int(rsD!pu * 10 ^ 0.501) / 10 ^ 2) + rsD!pu, "###,###,##0.0000")
'                                .Col = 6: .Text = Format(rsD!cantidad * rsD!pu, "#,##0.00")
'                            End If
                        
                    'r = r + 1
                    rsD.MoveNext
                Loop
            End With

            txtExplosion.Enabled = False
        Else
            MsgBox "No se localiza detalle de la orden de compra", vbCritical, "Mensaje"
        End If
    Else
        MsgBox "No existen datos con el folio de ODC indicado.", vbCritical, "Mensaje"
        txtODC = ""
    End If
    
    CalculaTotales
    
    'Me.txtFactura.SetFocus


'    If rsBus.RecordCount > 0 Then
'        With sprDet
'            .MaxRows = .MaxRows + 1
'            .Row = .MaxRows
'
'            .Col = 1: .Text = txtMaterial
'            .Col = 2: .Text = lblMaterial
'            .Col = 3: .Text = lblUnidad
'            .Col = 4: .Text = Format(val(txtCantidad), "###,###,##0.0000")
'            .Col = 5: .Text = Format(txtPU, "#,##0.00")
'            .Col = 6: .Text = Format(val(Format(txtPU, "#0.00")) * val(Format(txtCantidad, "#0.00")), "#,##0.00")
'        End With
'
'        CalculaTotales
'        txtMaterial = ""
'
'    Else
'        MsgBox "No se localiza material con esta clave", vbCritical, "Mensaje"
'    End If
End Sub

'Private Sub LimpiaVacios()
'    Dim r As Double
'    Dim varMaterial As String
'    Dim Col As Long
'    Dim Row As Long
'
'    With sprDet
'        If .MaxRows > 0 Then
'            For r = 1 To .MaxRows
'                .Row = r
'
'                .Col = 1: varMaterial = .Text
'                If varMaterial = "" Then
'                    sprDet.DeleteRows Row, 1
'                    sprDet.MaxRows = sprDet.MaxRows - 1
'                End If
'            Next
'        End If
'    End With
'End Sub


Private Sub MuestraDatos()
    If Trim(txtFolio) = "" Then Exit Sub
    
    Dim i As Double
    Dim rs As ADODB.Recordset
    Dim rsD As ADODB.Recordset
    Dim r As Integer
    
    Set rs = New ADODB.Recordset
    Set rsD = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    rs.Open "select ee.foliokardexmp, a.cvealmacen, a.almacen, ee.fechamov, ee.tipo, ee.moneda, ee.referencia, p.cveproveedor, p.proveedor, " & _
        "rs.cverazonsocial, rs.razonsocial, ee.subtotal, ee.tasadescuento, ee.descuento, ee.tasaiva, ee.iva, ee.total, ee.observaciones, " & _
        "ee.OC, m.cvematerial, m.material, ump.unidad, de.cantidad, de.pu, de.importe, ee.Explosion   " & _
        "from enckardexmp ee " & _
        "inner join almacenes a on ee.almacen = a.cvealmacen " & _
        "inner join detkardexmp de on ee.foliokardexmp = de.foliokardexmp " & _
        "inner join conceptosmovmp con on ee.concepto = con.cveconcepto AND con.efecto = 'E' " & _
        "inner join proveedores p on ee.proveedor = p.cveproveedor " & _
        "inner join razonessociales rs on ee.razonsocial = rs.cverazonsocial " & _
        "inner join materiales m on de.material = m.cvematerial " & _
        "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
        "left join EncODCProv eo on ee.OC = eo.FolioODC   " & _
        "Where ee.foliokardexmp = " & Val(txtFolio) & " order by de.renglon", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        If rs!tipo = "A" Then optA = True
        If rs!tipo = "B" Then optB = True
        
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        txtODC = rs!oc
        txtExplosion = rs!Explosion
        txtFactura = rs!referencia
        With cboMonedas
            For i = 0 To .ListCount - 1
                If .ItemData(i) = rs!Moneda Then
                   .ListIndex = i
                   Exit For
                End If
            Next i
        End With
        txtProv = rs!cveProveedor
        lblProveedor = rs!Proveedor
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
        
        

        txtObs = rs!observaciones
        dtpFEcha.Value = rs!Fechamov
        
        txtTasaIVA = rs!tasaiva
        txtPorcentajeDesc = rs!descuento
        txtIva = rs!iva
        txtPorcentajeDesc = rs!TasaDescuento
        txtDescto = rs!descuento
            
        
        txtSubTotal = rs!subTotal
        txtTotal = rs!Total
    
        With sprDet
            .MaxRows = rs.RecordCount
            rs.MoveFirst
            r = 1
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvematerial
                .Col = 2: .Text = rs!Material
                .Col = 3: .Text = rs!unidad
                .Col = 4: .Text = Format(rs!Cantidad, ",##0.0000")
                .Col = 5: .Text = Format(rs!PU, "#,##0.00")
                .Col = 6: .Text = Format(rs!Importe, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With

        lblIndica = "CONSULTA"
        'CalculaTotales
    Else
        MsgBox "No existen datos con el folio indicado o no es una entrada por orden de compra", vbCritical, "Mensaje"
        txtFolio = ""
    End If
    'CalculaTotales
End Sub



Private Sub limpiaObjetos()
    optA = False
    optB = False
    Me.txtAlmacen = ""
    Me.txtRazonSocial = ""
    txtODC = ""
    txtExplosion = ""
    txtFactura = ""
    txtProv = ""
    txtMaterial = ""
    lblUnidad = ""
    txtPU = ""
    txtCantidad = ""
    txtSubTotal = ""
    txtPorcentajeDesc = ""
    txtDescto = ""
    txtIva = ""
    txtTotal = ""
    txtObs = ""
    sprDet.MaxRows = 0
    lblIndica = "NUEVO"
End Sub


Private Sub CalculaTotales()
    If lblIndica <> "NUEVO" Then Exit Sub
    
    Dim varSubTotal As Double
    Dim varDesctoPesos As Double
    Dim varIVA As Double
    Dim varTotal As Double
    Dim varTasaIVA As Double
    
    Dim r As Integer
    Dim varCantidad As Double
    Dim varPU As Double
    Dim varPorcentajeDesc As Double

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    varIVA = 0
    varDesctoPesos = 0
    varSubTotal = 0
    varTotal = 0
    
    varTasaIVA = Val(Format(txtTasaIVA, "#0.00")) / 100
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 1    ' clave material
                
                ' recupero el precio actual del catálogo
                If rs.State = 1 Then rs.Close
                rs.Open "select * from materiales where cvematerial = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    If optA Then varPU = rs!costoA
                    If optB Then varPU = rs!costoB
                Else
                    MsgBox "Error al localizar el precio del material  :   " & Val(.Text), vbCritical, "Mensaje"
                    varPU = 0
                End If
                
                .Col = 5: .Text = Format(varPU, "#,##0.00") ' precio
                .Col = 4: varCantidad = Val(Format(.Text, "#0.0000"))

                .Col = 6: .Text = Format(varPU * varCantidad, "#,##0.00") ' importe
                 varSubTotal = varSubTotal + Val(Format(.Text, "#0.000"))
                
            Next
'            subTotal = Format(varSuma, "#,##0.00")
'            txtSubTotal = Format(varSuma, "#,##0.00")
        End If
    End With

    txtSubTotal = Format(varSubTotal, "#,##0.00")
    
    ' si el porcentaje de descuento es mayor que cero
    If Val(Format(txtPorcentajeDesc, "#0.00")) > 0 Then
        varPorcentajeDesc = Val(Format(txtPorcentajeDesc, "#0.00")) / 100
        varDesctoPesos = Val(varSubTotal * varPorcentajeDesc)
        txtDescto = Format(varDesctoPesos, "#,##0.00")
    Else    ' si el descuento es directo en pesos sin indicar un porcentaje
        varDesctoPesos = Val(Format(txtDescto, "#0.00"))
    End If
    
    
    If optA = True Then
        varIVA = Format((varSubTotal - varDesctoPesos) * varTasaIVA, "#,##0.00")
    End If
    
    txtIva = Format(varIVA, "#,##0.00")
    varTotal = Format((varSubTotal - varDesctoPesos) + varIVA, "#,##0.00")
    txtTotal = Format(varTotal, "#,##0.00")
    
End Sub



Private Sub btnAnterior_Click()
     On Error GoTo error
    'lblIndica.Caption = ""
    If rsNavega.RecordCount > 0 Then
        rsNavega.MovePrevious
        If rsNavega.BOF Then rsNavega.MoveFirst
        
        txtFolio = rsNavega!foliokardexmp
        MuestraDatos
        
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnCancelar_Click()
'     On Error GoTo error
'
'    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
'
'    Dim varResp As Integer
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'    Dim rsFP As ADODB.Recordset
'    Set rsFP = New ADODB.Recordset
'
'    Dim rsP As ADODB.Recordset
'    Set rsP = New ADODB.Recordset
'
'    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
'    If varResp = 7 Then Exit Sub
'
'    Dim rsBuscar As ADODB.Recordset
'    Set rsBuscar = New ADODB.Recordset
'
'    rs.Open "select * from encentradas where num_entr = " & val(txtFolio), De.cn, adOpenKeyset, adLockReadOnly
'
'    If rs.RecordCount > 0 Then
'        rsP.Open "select * from pagos where fol_pag = rs!fop_entr", De.cn, adOpenKeyset, adLockReadOnly
'        If rsP.RecordCount > 0 Then
'            If rsP!mon_pag <> rsP!sal_pag Then
'                MsgBox "Esta entrada ya tiene pagos realizados,! PROCESO CANCELADO ¡", vbExclamation, "MENSAJE": De.cn.RollbackTrans: Exit Sub
'            End If
'        End If
'    End If
'
'
'    De.cn.Execute "delete encentradas where  num_entr = " & val(Trim(txtFolio))
'    De.cn.Execute "delete detentradas where  dnum_entr = " & val(Trim(txtFolio))
'
'    De.cn.Execute "delete pagos where  fol_pag = " & val(Trim(txtClave))
'
'    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
'
'    btnNuevo_Click
'
'    Exit Sub
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnEnviar_Click()

 If lblIndica <> "NUEVO" Then MsgBox "No se permite la modificación de entradas", vbCritical, "Mensaje": Exit Sub
    If Val(txtCantidad) = 0 Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": Exit Sub
    
    Dim rsBus As ADODB.Recordset
    Dim rsConcepto  As ADODB.Recordset
    
    Set rsBus = New ADODB.Recordset
    Set rsConcepto = New ADODB.Recordset
    
   
    ' busco los datos del material
    
    rsBus.Open "select * from materiales m where m.cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
        
    If rsBus.RecordCount > 0 Then
        With sprDet
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
             
            
            .Col = 1: .Text = txtMaterial
            .Col = 2: .Text = lblMaterial
            .Col = 3: .Text = lblUnidad
            .Col = 4: .Text = Format(Val(txtCantidad), "###,###,##0.0000")
            .Col = 5: .Text = Format(txtPU, "#,##0.00")
            .Col = 6: .Text = Format(Val(Format(txtPU, "#0.00")) * Val(Format(txtCantidad, "#0.00")), "#,##0.00")
        End With
        
       
        
        txtMaterial = ""
        lblMaterial = ""
        txtCantidad = ""
        txtMaterial.SetFocus
        
         CalculaTotales
    Else
        MsgBox "No se localiza material con esta clave", vbCritical, "Mensaje"
    End If


End Sub

Private Sub btnGuardar_Click()

    On Error GoTo error
    Dim rs As ADODB.Recordset
    Dim VarFolEnt As Double
    Dim varFolPag As Double
    Dim varTrans As Boolean
    Dim varTipo As String
    Dim varCadena As String
    
    Dim varMaterial As Double
    Dim varPU As Double
    Dim varCant As Double
    Dim varImporte As Double
    Dim r As Double
    Dim VarFolioSal As Integer
    
    Dim rsBus As ADODB.Recordset
    Dim rsInv As ADODB.Recordset
    
    Set rsInv = New ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    
    If Not (optA Or optB) Then MsgBox "Indique el tipo", vbCritical, "Mensaje": Exit Sub
    If Val(txtAlmacen) = 0 Then MsgBox "Indique el almacén", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
    If Trim(Me.txtRazonSocial) = "" Then MsgBox "Debe indicar una razón social", vbCritical, "Mensaje": Exit Sub
    txtRazonSocial_Validate True
    If Trim(Me.txtRazonSocial) = "" Then MsgBox "Debe indicar una razón social", vbCritical, "Mensaje": Exit Sub
    If txtFactura = "" Then MsgBox "Indica el número de factura", vbCritical, "Mensaje": txtFactura.SetFocus: Exit Sub
    If Trim(txtODC) = "" Then MsgBox "Indique la orden de compra.", vbCritical, "Mensaje": txtODC.SetFocus: Exit Sub
    
    If optA Then
        varTipo = "A"
    Else
        varTipo = "B"
    End If
    
    Set rs = New ADODB.Recordset
    
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar entradas de MP", vbCritical, "Mensaje": Exit Sub
    
    If MsgBox(" ¿Desea generar una entrada al almacén :  " & lblAlmacen & "?", vbQuestion + vbYesNo + vbDefaultButton2, " ¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
    'If txtODC = "" Then MsgBox "Indica la ODC", vbCritical, "Mensaje": Exit Sub
    
    
    If txtExplosion <> "" Then
        rs.Open "select * from ExplosionDeMP  where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If rs!estatusexp = "D" Then
            MsgBox "La explosión " & Val(txtExplosion) & " ya está cerrada", vbExclamation, "Mensaje": rs.Close: Exit Sub
            End If
        End If
        rs.Close
    End If
    
    CalculaTotales
    
    varTrans = False
    
    de.cn.BeginTrans
    varTrans = True
    
    ''genero primero los encabezados de las tablas encentradas y encsalidas
    
    ' 1. recupero el folio de encentradas
    If rs.State = 1 Then rs.Close
    rs.Open "select isnull(max(foliokardexmp), 0) + 1 as folioEnc from enckardexmp ", de.cn, adOpenKeyset, adLockReadOnly
    VarFolEnt = rs!folioenc
        
    ' 2. recupero el folio para pagos
    If rs.State = 1 Then rs.Close
    rs.Open "select isnull(max(foliocargo), 0) + 1 as folioPag from cargosprov ", de.cn, adOpenKeyset, adLockReadOnly
    varFolPag = rs!foliopag
        
    ' 4. genero la entrada a encentradas
    de.cn.Execute "Insert into enckardexmp Values (" & VarFolEnt & ", '" & varTipo & "', 6," & Val(txtAlmacen) & ", " & Val(txtProv) & ", " & Val(txtRazonSocial) & ", " & Val(txtExplosion) & ", " & Val(txtODC) & ", 0, 0, 0, '" & Trim(txtFactura) & "', '" & FechaFormatoSQL(Str(dtpFEcha.Value)) & "', " & Val(Format(txtSubTotal, "#0.00")) & "," & Val(Format(txtPorcentajeDesc, "#0.00")) & ", " & Val(Format(txtDescto, "#0.00")) & ", " & Val(Format(txtTasaIVA, "#0.00")) & ", " & Val(Format(txtIva, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '', '', '', '" & Trim(txtObs) & "', '', 0, 'A'" & varFolPag & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0, 0, 0, '20010101', 'A',0)"
        
    ' 5. genero registro en Pagos
    de.cn.Execute "Insert into cargosprov Values (" & varFolPag & ", " & Val(txtProv) & ", " & Val(txtRazonSocial) & ", '" & FechaFormatoSQL(Str(dtpFEcha.Value)) & "', 6, '" & Trim(txtFactura) & "', " & Val(Format(txtTotal, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & varTipo & "', 'Cargo automático'," & varUsuario & ",'" & FechaYHoraServidor & "'" & ")"
    '---------------------------
    
    ' genero detalle y afecto inventario
    With sprDet
        For r = 1 To sprDet.MaxRows
            .Row = r
            
            .Col = 1: varMaterial = Val(.Text)
            .Col = 4: varCant = Val(Format(.Text, "#0.00"))
            .Col = 5: varPU = Val(Format(.Text, "#0.00"))
            .Col = 6: varImporte = Val(Format(.Text, "#0.00"))
            
            de.cn.Execute "Insert into detkardexmp Values (" & VarFolEnt & ", " & r & ", " & varMaterial & ", " & varPU & ", " & varCant & ", " & varImporte & ")"
               
            ' afecto inventario
            rsInv.Open "SELECT * FROM inventariomp WHERE almacen = " & Val(txtAlmacen) & " and material = " & varMaterial, de.cn, adOpenKeyset, adLockReadOnly
            
            If rsInv.RecordCount > 0 Then
                de.cn.Execute "update inventariomp set existencia = existencia + " & varCant & " WHERE almacen = " & Val(txtAlmacen) & " AND material = " & varMaterial
            Else
                de.cn.Execute "insert inventariomp values(" & Val(txtAlmacen) & ", " & varMaterial & ", " & varCant & ")"
            End If
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    rsNavega.Requery
    If rsNavega.RecordCount > 0 Then rsNavega.MoveLast
   
    
    MsgBox "Entrada generada con éxito", vbInformation, "Mensaje"
    
    txtFolio = VarFolEnt
    txtFolio_Validate True
    'btnImprime_Click
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub btnNuevo_Click()
    limpiaObjetos
    txtExplosion.Enabled = True
     txtFolio = ""
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveFirst
        txtFolio = rsNavega!foliokardexmp
        MuestraDatos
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
        txtFolio = rsNavega!foliokardexmp
        MuestraDatos
        

    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnTraer_Click()
    On Error GoTo error
    Traer
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub




Private Sub btnUltimo_Click()
      On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveLast
        txtFolio = rsNavega!foliokardexmp
        MuestraDatos
        
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub




Private Sub Form_Load()
     On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    If rsNavega.State = 1 Then rsNavega.Close
    rsNavega.Open "select foliokardexmp from enckardexmp ", de.cn, adOpenKeyset, adLockReadOnly
    
     sprDet.MaxRows = 0
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    dtpFEcha = Date
    LlenaMonedas
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optA_Click()
    CalculaTotales
End Sub

Private Sub optB_Click()
    CalculaTotales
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
               
                '.Col = 4: txtCantidad = val(Format(.Text, "###,###,##0.0000"))
                .Col = 4: txtCantidad = Val(Format(.Text))
                .Col = 5: txtPU = Format(Val(.Text), "#,##0.00")
                
                sprDet.DeleteRows Row, 1
                sprDet.MaxRows = sprDet.MaxRows - 1
                txtCantidad.SetFocus
            End If
        End With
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


Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            Me.txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then txtODC.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where cvealmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnEnviar.SetFocus: Exit Sub
       
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto Trim(txtCantidad), KeyAscii
End Sub


Private Sub txtDescto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CalculaTotales: txtMaterial.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtDescto, KeyAscii
End Sub

Private Sub txtFactura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Me.txtProv.SetFocus
End Sub

Private Sub txtFolio_Change()
     limpiaObjetos
End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtFolio) <> "" Then
            txtFolio_Validate True
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtFolio_Validate(Cancel As Boolean)
    If Trim(txtFolio) = "" Then Exit Sub
    
    MuestraDatos
End Sub



Private Sub txtIva_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtODC_Change()
   txtExplosion = ""
    txtFactura = ""
    txtProv = ""
    txtMaterial = ""
    lblUnidad = ""
    txtPU = ""
    txtCantidad = ""
    txtSubTotal = ""
    txtPorcentajeDesc = ""
    txtDescto = ""
    txtIva = ""
    txtTotal = ""
    txtObs = ""
    sprDet.MaxRows = 0
    lblIndica = "NUEVO"
    txtExplosion.Enabled = True
End Sub

Private Sub txtODC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Me.btnTraer.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtPorcentajeDesc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CalculaTotales: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPorcentajeDesc, KeyAscii
End Sub

Private Sub txtExplosion_Change()
    sprDet.MaxRows = 0
    
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then Exit Sub
    
    If KeyAscii = 13 Then If Trim(txtExplosion) <> "" Then txtObs.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub



Private Sub txtProv_Change()
    lblProveedor = ""
    txtRazonSocial = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtprov_Validate True
        txtMaterial.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtprov_Validate(Cancel As Boolean)
    If Trim(txtProv) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from proveedores where cveproveedor = '" & Trim(txtProv) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cveProveedor
        lblProveedor = rs!Proveedor
    Else
        MsgBox "No existe poveedor con la clave indicada", vbCritical, "Mensaje"
        Exit Sub
    End If
End Sub

Private Sub txtMaterial_Change()
    lblMaterial = ""
    txtPU = ""
    lblUnidad = ""
    txtCantidad = ""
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
        If Trim(txtMaterial) <> "" Then txtCantidad.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterial) = "" Then Exit Sub
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    'rsBus.Open "select * from material where num_mate = " & val(txtMaterial), De.cn, adOpenKeyset, adLockReadOnly
    
    rsBus.Open "select  m.cvematerial as clave, m.material as descripcion, ump.unidad, CostoA, m.proveedor " & _
        "from materiales  m " & _
        "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
        "where cvematerial = " & Val(txtMaterial) & _
        " group by  m.cvematerial, m.material, ump.unidad, CostoA order by m.material ", de.cn, adOpenKeyset, adLockReadOnly
   
    If rsBus.RecordCount > 0 Then
        If Val(txtProv) <> rsBus!Proveedor Then MsgBox "Material no pertenece al proveedor seleccionado.", vbCritical, "Mensaje": txtMaterial = "": Exit Sub
        
        lblMaterial = rsBus!Descripcion
        lblUnidad = rsBus!unidad
        txtPU = rsBus!costoA
        txtCantidad.SetFocus
    Else
        MsgBox "No existe material con esta clave o no es material directo", vbCritical, "Mensaje"
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub txtPU_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then txtCantidad.SetFocus: Exit Sub
       
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto Trim(txtCantidad), KeyAscii
End Sub


Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
      On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
            varAyudaCatalogo = "RazonesSocialesProv"
            varAyudaFiltro = Val(txtProv)
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If
        
        txtRazonSocial_Validate True
        If Trim(txtRazonSocial) <> "" Then Me.txtMaterial.SetFocus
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
    
    rs.Open "select * from razonessocialesprov where proveedor = " & Val(txtProv) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
    Else
        MsgBox "No existe la razón social con la clave indicada o no pertenece al proveedor seleccionado.", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtTasaIVA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then CalculaTotales: txtTotal.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtTasaIVA, KeyAscii
End Sub

Private Sub txtTasaIVA_Validate(Cancel As Boolean)
    CalculaTotales
End Sub

Private Sub txtTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
