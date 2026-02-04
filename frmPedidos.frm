VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPedidos 
   BackColor       =   &H00BF6624&
   Caption         =   "Captura de pedidos"
   ClientHeight    =   10215
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16110
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   10215
   ScaleWidth      =   16110
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2595
      MaskColor       =   &H80000013&
      Picture         =   "frmPedidos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   157
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   300
      Picture         =   "frmPedidos.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   156
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1065
      Picture         =   "frmPedidos.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   155
      Top             =   9225
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1830
      MaskColor       =   &H80000013&
      Picture         =   "frmPedidos.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   154
      Top             =   9225
      Width           =   760
   End
   Begin VB.TextBox txtP115 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   2175
      TabIndex        =   12
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP11 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   1575
      TabIndex        =   11
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP105 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   975
      TabIndex        =   10
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP10 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   375
      TabIndex        =   9
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtCombCte 
      Height          =   315
      Left            =   3600
      MaxLength       =   20
      TabIndex        =   148
      Top             =   2580
      Width           =   3915
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Producto"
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
      Height          =   690
      Left            =   375
      TabIndex        =   134
      Top             =   1800
      Width           =   15540
      Begin VB.CheckBox chkPrepack 
         BackColor       =   &H00BF6624&
         Caption         =   "Usar prepack"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   14175
         TabIndex        =   158
         Top             =   225
         Width           =   1290
      End
      Begin VB.TextBox txtMarca 
         Height          =   315
         Left            =   11445
         MaxLength       =   3
         TabIndex        =   145
         Top             =   225
         Width           =   660
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1830
         TabIndex        =   137
         Top             =   255
         Width           =   780
      End
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4995
         MaxLength       =   3
         TabIndex        =   136
         Top             =   255
         Width           =   435
      End
      Begin VB.TextBox txtComb 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6975
         MaxLength       =   5
         TabIndex        =   135
         Top             =   255
         Width           =   885
      End
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   600
         TabIndex        =   7
         Top             =   225
         Width           =   780
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   12150
         TabIndex        =   147
         Top             =   285
         Width           =   1935
      End
      Begin VB.Label Label60 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   10830
         TabIndex        =   146
         Top             =   300
         Width           =   570
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2700
         TabIndex        =   144
         Top             =   300
         Width           =   1695
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Est.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1455
         TabIndex        =   143
         Top             =   330
         Width           =   345
      End
      Begin VB.Label lblCorrida 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   5475
         TabIndex        =   142
         Top             =   315
         Width           =   735
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Comb.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   6450
         TabIndex        =   141
         Top             =   330
         Width           =   615
      End
      Begin VB.Label lblComb 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   7950
         TabIndex        =   140
         Top             =   315
         Width           =   2820
      End
      Begin VB.Label Label53 
         BackStyle       =   0  'Transparent
         Caption         =   "Corr.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4530
         TabIndex        =   139
         Top             =   330
         Width           =   420
      End
      Begin VB.Label Label59 
         BackStyle       =   0  'Transparent
         Caption         =   "Clave:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   75
         TabIndex        =   138
         Top             =   300
         Width           =   570
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   7650
      Picture         =   "frmPedidos.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   133
      Top             =   9225
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   3675
      Picture         =   "frmPedidos.frx":2843
      Style           =   1  'Graphical
      TabIndex        =   132
      Top             =   9225
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   6000
      MaskColor       =   &H8000000D&
      Picture         =   "frmPedidos.frx":310D
      Style           =   1  'Graphical
      TabIndex        =   131
      ToolTipText     =   "Imprimir"
      Top             =   9225
      Width           =   735
   End
   Begin VB.TextBox txtRazonSocial 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1500
      TabIndex        =   5
      Top             =   975
      Width           =   915
   End
   Begin VB.TextBox txtValidaTotPrs 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   14700
      MaxLength       =   30
      TabIndex        =   8
      Top             =   2580
      Width           =   915
   End
   Begin VB.TextBox txtObsRen 
      Height          =   315
      Left            =   1650
      MaxLength       =   250
      TabIndex        =   53
      Top             =   4035
      Width           =   12075
   End
   Begin VB.TextBox txtTiendaCte 
      Height          =   315
      Left            =   10455
      MaxLength       =   30
      TabIndex        =   59
      Top             =   2580
      Width           =   2850
   End
   Begin VB.TextBox txtPedCte 
      Height          =   315
      Left            =   8415
      MaxLength       =   20
      TabIndex        =   58
      Top             =   2580
      Width           =   1395
   End
   Begin VB.CommandButton btnCancelaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar renglón"
      Height          =   315
      Left            =   3210
      Style           =   1  'Graphical
      TabIndex        =   61
      ToolTipText     =   "Ocultar puntos con cero"
      Top             =   8775
      Width           =   1755
   End
   Begin VB.TextBox txtRenACancelar 
      Height          =   315
      Left            =   2430
      MaxLength       =   3
      TabIndex        =   60
      Top             =   8775
      Width           =   675
   End
   Begin VB.CommandButton btnMuestraColumnas 
      BackColor       =   &H00FFFFFF&
      Caption         =   "+"
      Height          =   315
      Left            =   15090
      Style           =   1  'Graphical
      TabIndex        =   56
      ToolTipText     =   "Mostrar todos los puntos"
      Top             =   4065
      Width           =   315
   End
   Begin VB.CommandButton btnOcultaCeros 
      BackColor       =   &H00FFFFFF&
      Caption         =   "-"
      Height          =   315
      Left            =   14790
      Style           =   1  'Graphical
      TabIndex        =   55
      ToolTipText     =   "Ocultar puntos con cero"
      Top             =   4065
      Width           =   315
   End
   Begin VB.TextBox txtEstiloCte 
      Height          =   315
      Left            =   1140
      MaxLength       =   20
      TabIndex        =   57
      Top             =   2580
      Width           =   1590
   End
   Begin VB.TextBox txtP12 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   2775
      TabIndex        =   13
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP125 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   3375
      TabIndex        =   14
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP13 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   3975
      TabIndex        =   15
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP135 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   4575
      TabIndex        =   16
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP14 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   5175
      TabIndex        =   17
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP145 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   5775
      TabIndex        =   18
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP15 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   6375
      TabIndex        =   19
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP155 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   6975
      TabIndex        =   20
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP16 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   7575
      TabIndex        =   21
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP165 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   8175
      TabIndex        =   22
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP17 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   8775
      TabIndex        =   23
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP175 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   9375
      TabIndex        =   24
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP18 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   9975
      TabIndex        =   25
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP185 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   10575
      TabIndex        =   26
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP19 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   11175
      TabIndex        =   27
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP195 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   11775
      TabIndex        =   28
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP20 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   12375
      TabIndex        =   29
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP205 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   12975
      TabIndex        =   30
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP21 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   13575
      TabIndex        =   31
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtP215 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   14175
      TabIndex        =   32
      Top             =   3135
      Width           =   600
   End
   Begin VB.TextBox txtp22 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   375
      TabIndex        =   33
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP225 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   975
      TabIndex        =   34
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP235 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   2175
      TabIndex        =   36
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP24 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   2775
      TabIndex        =   37
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP245 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   3375
      TabIndex        =   38
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP25 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   3975
      TabIndex        =   39
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP255 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   4575
      TabIndex        =   40
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP26 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   5175
      TabIndex        =   41
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP265 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   5775
      TabIndex        =   42
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP27 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   6375
      TabIndex        =   43
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP275 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   6975
      TabIndex        =   44
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP28 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   7575
      TabIndex        =   45
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP285 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   8175
      TabIndex        =   46
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP29 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   8775
      TabIndex        =   47
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP295 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   9375
      TabIndex        =   48
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP30 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   9975
      TabIndex        =   49
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP305 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   10575
      TabIndex        =   50
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP31 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   11175
      TabIndex        =   51
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP315 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   11775
      TabIndex        =   52
      Top             =   3675
      Width           =   600
   End
   Begin VB.TextBox txtP23 
      Alignment       =   2  'Center
      Height          =   300
      Left            =   1575
      TabIndex        =   35
      Top             =   3675
      Width           =   600
   End
   Begin VB.CommandButton btnEnviar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar"
      Height          =   615
      Left            =   13830
      Style           =   1  'Graphical
      TabIndex        =   54
      Top             =   3765
      Width           =   855
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   5190
      Picture         =   "frmPedidos.frx":39D7
      Style           =   1  'Graphical
      TabIndex        =   63
      Top             =   9225
      Width           =   800
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   4395
      Picture         =   "frmPedidos.frx":3FC2
      Style           =   1  'Graphical
      TabIndex        =   62
      Top             =   9225
      Width           =   800
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   750
      Left            =   6735
      Picture         =   "frmPedidos.frx":441F
      Style           =   1  'Graphical
      TabIndex        =   64
      Top             =   9225
      Width           =   800
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   315
      Left            =   1530
      MaxLength       =   250
      TabIndex        =   6
      Top             =   1380
      Width           =   11475
   End
   Begin FPSpreadADO.fpSpread sprDetalle 
      Height          =   4245
      Left            =   300
      TabIndex        =   73
      Top             =   4425
      Width           =   15585
      _Version        =   524288
      _ExtentX        =   27490
      _ExtentY        =   7488
      _StockProps     =   64
      EditEnterAction =   2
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
      MaxCols         =   61
      MaxRows         =   1
      SpreadDesigner  =   "frmPedidos.frx":48A8
   End
   Begin MSComCtl2.DTPicker dtpFPedido 
      Height          =   315
      Left            =   14460
      TabIndex        =   2
      Top             =   90
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67174401
      CurrentDate     =   42171
   End
   Begin VB.TextBox txtReferenciaCte 
      Height          =   315
      Left            =   4950
      MaxLength       =   30
      TabIndex        =   1
      Top             =   180
      Width           =   2175
   End
   Begin VB.TextBox txtCliente 
      Height          =   315
      Left            =   1050
      TabIndex        =   4
      Top             =   585
      Width           =   735
   End
   Begin VB.TextBox txtPedido 
      Height          =   315
      Left            =   1350
      TabIndex        =   0
      Top             =   180
      Width           =   1335
   End
   Begin MSComCtl2.DTPicker dtpFEntrega 
      Height          =   315
      Left            =   14460
      TabIndex        =   3
      Top             =   450
      Width           =   1395
      _ExtentX        =   2461
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67174401
      CurrentDate     =   42171
   End
   Begin VB.Label Label65 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "10"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   375
      TabIndex        =   153
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label64 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   975
      TabIndex        =   152
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label63 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "11"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   1575
      TabIndex        =   151
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label62 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   2175
      TabIndex        =   150
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label61 
      BackStyle       =   0  'Transparent
      Caption         =   "Comb. cte.:"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   2775
      TabIndex        =   149
      Top             =   2640
      Width           =   825
   End
   Begin VB.Label Label58 
      BackStyle       =   0  'Transparent
      Caption         =   "Razón social:"
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   345
      TabIndex        =   130
      Top             =   1020
      Width           =   1215
   End
   Begin VB.Label lblRazonSocial 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   2535
      TabIndex        =   129
      Top             =   1020
      Width           =   7110
   End
   Begin VB.Label Label56 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Total Prs.:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   195
      Left            =   13455
      TabIndex        =   128
      Top             =   2640
      Width           =   1125
   End
   Begin VB.Label lblFechaCancela 
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   9930
      TabIndex        =   127
      Top             =   8940
      Width           =   5235
   End
   Begin VB.Label Label57 
      BackStyle       =   0  'Transparent
      Caption         =   "Motivo de cancelación:"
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
      Height          =   375
      Left            =   8730
      TabIndex        =   126
      Top             =   8940
      Width           =   1155
   End
   Begin VB.Label lblMotivoCancela 
      BackColor       =   &H00C0C0C0&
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
      Height          =   795
      Left            =   9930
      TabIndex        =   125
      Top             =   9150
      Width           =   5235
   End
   Begin VB.Label Label55 
      BackStyle       =   0  'Transparent
      Caption         =   "Obse. renglón:"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   345
      TabIndex        =   124
      Top             =   4095
      Width           =   1155
   End
   Begin VB.Label Label54 
      BackStyle       =   0  'Transparent
      Caption         =   "Tienda:"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   9915
      TabIndex        =   123
      Top             =   2640
      Width           =   555
   End
   Begin VB.Label Label52 
      BackStyle       =   0  'Transparent
      Caption         =   "Ped./Lote:"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   7575
      TabIndex        =   122
      Top             =   2640
      Width           =   885
   End
   Begin VB.Label lblRenCancelado 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   375
      TabIndex        =   121
      Top             =   8775
      Width           =   555
   End
   Begin VB.Label lblCancelaRen 
      BackStyle       =   0  'Transparent
      Caption         =   "Cancelar renglón :"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   1050
      TabIndex        =   120
      Top             =   8850
      Width           =   1335
   End
   Begin VB.Label Label50 
      BackStyle       =   0  'Transparent
      Caption         =   "Estilo cte.:"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   345
      TabIndex        =   119
      Top             =   2640
      Width           =   750
   End
   Begin VB.Label Label51 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Total Prs.:"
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
      Left            =   12495
      TabIndex        =   118
      Top             =   3450
      Width           =   1095
   End
   Begin VB.Label lblTotPrsRen 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Height          =   255
      Left            =   12435
      TabIndex        =   117
      Top             =   3690
      Width           =   1215
   End
   Begin VB.Label Label49 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   11775
      TabIndex        =   116
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label48 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "31"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   11175
      TabIndex        =   115
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label47 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   10575
      TabIndex        =   114
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label46 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "30"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   9975
      TabIndex        =   113
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label45 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   9375
      TabIndex        =   112
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label44 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "29"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   8775
      TabIndex        =   111
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label43 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   8175
      TabIndex        =   110
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label42 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "28"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   7575
      TabIndex        =   109
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label41 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   6975
      TabIndex        =   108
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label40 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "27"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   6375
      TabIndex        =   107
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label39 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   5775
      TabIndex        =   106
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label38 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "26"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   5175
      TabIndex        =   105
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label37 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   4575
      TabIndex        =   104
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label36 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "25"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   3975
      TabIndex        =   103
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label35 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   3375
      TabIndex        =   102
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label34 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "24"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   2775
      TabIndex        =   101
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label33 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   2175
      TabIndex        =   100
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label32 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "23"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   1575
      TabIndex        =   99
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label31 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   975
      TabIndex        =   98
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label30 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   14175
      TabIndex        =   97
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label29 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "21"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   13575
      TabIndex        =   96
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label28 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   12975
      TabIndex        =   95
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label27 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "20"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   12375
      TabIndex        =   94
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label26 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   11775
      TabIndex        =   93
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label25 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "19"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   11175
      TabIndex        =   92
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   10515
      TabIndex        =   91
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label23 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "18"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   9975
      TabIndex        =   90
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label22 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   9375
      TabIndex        =   89
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label21 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "17"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   8775
      TabIndex        =   88
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label20 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   8175
      TabIndex        =   87
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label18 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   6975
      TabIndex        =   86
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label17 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "15"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   6375
      TabIndex        =   85
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label16 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   5775
      TabIndex        =   84
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "14"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   5175
      TabIndex        =   83
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label14 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   4575
      TabIndex        =   82
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "13"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   3975
      TabIndex        =   81
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label12 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "-"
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
      Height          =   195
      Left            =   3375
      TabIndex        =   80
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "12"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   2775
      TabIndex        =   79
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "22"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   375
      TabIndex        =   78
      Top             =   3450
      Width           =   600
   End
   Begin VB.Label Label19 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "16"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   7575
      TabIndex        =   77
      Top             =   2910
      Width           =   600
   End
   Begin VB.Label lblTotPrs 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "0"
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
      Height          =   255
      Left            =   13350
      TabIndex        =   76
      Top             =   8715
      Width           =   1275
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Total Prs."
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
      Height          =   255
      Left            =   12090
      TabIndex        =   75
      Top             =   8715
      Width           =   1095
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   345
      TabIndex        =   74
      Top             =   1440
      Width           =   1155
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Entrega:"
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
      Left            =   12900
      TabIndex        =   72
      Top             =   450
      Width           =   1515
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha  Pedido:"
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
      Left            =   12900
      TabIndex        =   71
      Top             =   90
      Width           =   1515
   End
   Begin VB.Label lblEstatus 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Label6"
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
      Left            =   9330
      TabIndex        =   70
      Top             =   60
      Width           =   1755
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Label6"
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
      Left            =   7290
      TabIndex        =   69
      Top             =   60
      Width           =   1815
   End
   Begin VB.Label lblCliente 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1800
      TabIndex        =   68
      Top             =   645
      Width           =   5505
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Referencia Cliente:"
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
      Left            =   3150
      TabIndex        =   67
      Top             =   240
      Width           =   1815
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   345
      TabIndex        =   66
      Top             =   645
      Width           =   675
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Pedido:"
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
      Height          =   255
      Left            =   345
      TabIndex        =   65
      Top             =   180
      Width           =   975
   End
End
Attribute VB_Name = "frmPedidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset

Private Sub LimpiaPuntos()
    txtP10 = ""
    txtP105 = ""
    txtP11 = ""
    txtP115 = ""
    
    txtP12 = ""
    txtP125 = ""
    txtP13 = ""
    txtP135 = ""
    txtP14 = ""
    txtP145 = ""
    txtP15 = ""
    txtP155 = ""
    txtP16 = ""
    txtP165 = ""
    txtP17 = ""
    txtP175 = ""
    txtP18 = ""
    txtP185 = ""
    txtP19 = ""
    txtP195 = ""
    txtP20 = ""
    txtP205 = ""
    txtP21 = ""
    txtP215 = ""
    txtP22 = ""
    txtP225 = ""
    txtP23 = ""
    txtP235 = ""
    txtP24 = ""
    txtP245 = ""
    txtP25 = ""
    txtP255 = ""
    txtP26 = ""
    txtP265 = ""
    txtP27 = ""
    txtP275 = ""
    txtP28 = ""
    txtP285 = ""
    txtP29 = ""
    txtP295 = ""
    txtP30 = ""
    txtP305 = ""
    txtP31 = ""
    txtP315 = ""
    
    DeshabilitaPuntos
End Sub

Private Sub SumaTotPrsGrid()
    ' SUMA LOS PARES DE CADA RENGLÓN PARA OBTENER EL TOTAL DE PARES DEL PEDIDO
    Dim varPares As Double
    Dim r As Integer
    
    lblTotPrs = "0"
    If sprDetalle.MaxRows <= 0 Then Exit Sub
    
    With sprDetalle
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols - 5
            varPares = varPares + Val(Format(.Text, "#0"))
        Next
        
        lblTotPrs = Format(Val(varPares), "#,##0")
    End With
End Sub

Private Sub SumaPrsRenGrid()
    '   SUMA LOS PARES DE CADA RENGLÓN DEL GRID Y LOS PONE EN LA COLUMNA DEL TOTAL
    Dim varPares As Double
    Dim r As Integer
    Dim c As Integer
    
    With sprDetalle
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                varPares = 0
                For c = 12 To .MaxCols - 6
                    .Col = c
                    varPares = varPares + Val(Format(.Text, "#0"))
                Next
                .Col = .MaxCols - 5: .Text = Format(varPares, "#,##0")
            Next
        End If
    End With
End Sub

Private Sub SumaParesRen()
    '   SUMA LOS PARES DE LAS CAJAS DE TEXTO DEL RENGLÓN QUE SE QUIERE AGREGAR
    Dim varTotal As Double
    
    varTotal = Val(Format(txtP10, "#0")) + Val(Format(txtP105, "#0")) + Val(Format(txtP11, "#0")) + Val(Format(txtP115, "#0")) + Val(Format(txtP12, "#0")) + Val(Format(txtP125, "#0")) + Val(Format(txtP13, "#0")) + Val(Format(txtP135, "#0")) + Val(Format(txtP14, "#0")) + Val(Format(txtP145, "#0"))
    varTotal = varTotal + Val(Format(txtP15, "#0")) + Val(Format(txtP155, "#0")) + Val(Format(txtP16, "#0")) + Val(Format(txtP165, "#0")) + Val(Format(txtP17, "#0")) + Val(Format(txtP175, "#0")) + Val(Format(txtP18, "#0")) + Val(Format(txtP185, "#0")) + Val(Format(txtP19, "#0")) + Val(Format(txtP195, "#0")) + Val(Format(txtP20, "#0")) + Val(Format(txtP205, "#0")) + Val(Format(txtP21, "#0")) + Val(Format(txtP215, "#0")) + Val(Format(txtP22, "#0")) + Val(Format(txtP225, "#0")) + Val(Format(txtP23, "#0")) + Val(Format(txtP235, "#0")) + Val(Format(txtP24, "#0")) + Val(Format(txtP245, "#0")) + Val(Format(txtP25, "#0")) + Val(Format(txtP255, "#0")) + Val(Format(txtP26, "#0")) + Val(Format(txtP265, "#0")) + Val(Format(txtP27, "#0")) + Val(Format(txtP275, "#0")) + Val(Format(txtP28, "#0")) + Val(Format(txtP285, "#0")) + Val(Format(txtP29, "#0")) + Val(Format(txtP295, "#0")) + Val(Format(txtP30, "#0")) + Val(Format(txtP305, "#0")) + Val(Format(txtP31, "#0")) + Val(Format(txtP315, "#0"))
    
    lblTotPrsRen = Format(varTotal, "#,##0")
End Sub

Private Sub MandaEnfoquePunto()
    On Error Resume Next
    Dim varPuntoI As Double
    Dim varPosicion As Integer
    Dim r As Double
    
    varPosicion = InStr(1, Trim(lblCorrida), "/")
    
    varPuntoI = Val(Left(Trim(lblCorrida), varPosicion - 1))
    
    If varPuntoI = 10 Then txtP10.SetFocus
    If varPuntoI = 11 Then txtP11.SetFocus
    If varPuntoI = 12 Then txtP12.SetFocus
    If varPuntoI = 13 Then txtP13.SetFocus
    If varPuntoI = 14 Then txtP14.SetFocus
    If varPuntoI = 15 Then txtP15.SetFocus
    If varPuntoI = 16 Then txtP16.SetFocus
    If varPuntoI = 17 Then txtP17.SetFocus
    If varPuntoI = 18 Then txtP18.SetFocus
    If varPuntoI = 19 Then txtP19.SetFocus
    If varPuntoI = 20 Then txtP20.SetFocus
    If varPuntoI = 21 Then txtP21.SetFocus
    If varPuntoI = 22 Then txtP22.SetFocus
    If varPuntoI = 23 Then txtP23.SetFocus
    If varPuntoI = 24 Then txtP24.SetFocus
    If varPuntoI = 25 Then txtP25.SetFocus
    If varPuntoI = 26 Then txtP26.SetFocus
    If varPuntoI = 27 Then txtP27.SetFocus
    If varPuntoI = 28 Then txtP28.SetFocus
    If varPuntoI = 29 Then txtP29.SetFocus
    If varPuntoI = 30 Then txtP30.SetFocus
    If varPuntoI = 31 Then txtP31.SetFocus
End Sub

Private Sub DeshabilitaPuntos()
    txtP10.Enabled = False: txtP10.BackColor = &HC0C0C0: txtP10 = ""
    txtP105.Enabled = False: txtP105.BackColor = &HC0C0C0: txtP105 = ""
    txtP11.Enabled = False: txtP11.BackColor = &HC0C0C0: txtP11 = ""
    txtP115.Enabled = False: txtP115.BackColor = &HC0C0C0: txtP115 = ""
    
    txtP12.Enabled = False: txtP12.BackColor = &HC0C0C0: txtP12 = ""
    txtP125.Enabled = False: txtP125.BackColor = &HC0C0C0: txtP125 = ""
    txtP13.Enabled = False: txtP13.BackColor = &HC0C0C0: txtP13 = ""
    txtP135.Enabled = False: txtP135.BackColor = &HC0C0C0: txtP135 = ""
    txtP14.Enabled = False: txtP14.BackColor = &HC0C0C0: txtP14 = ""
    txtP145.Enabled = False: txtP145.BackColor = &HC0C0C0: txtP145 = ""
    txtP15.Enabled = False: txtP15.BackColor = &HC0C0C0: txtP15 = ""
    txtP155.Enabled = False: txtP155.BackColor = &HC0C0C0: txtP155 = ""
    txtP16.Enabled = False: txtP16.BackColor = &HC0C0C0: txtP16 = ""
    txtP165.Enabled = False: txtP165.BackColor = &HC0C0C0: txtP165 = ""
    txtP17.Enabled = False: txtP17.BackColor = &HC0C0C0: txtP17 = ""
    txtP175.Enabled = False: txtP175.BackColor = &HC0C0C0: txtP175 = ""
    txtP18.Enabled = False: txtP18.BackColor = &HC0C0C0: txtP18 = ""
    txtP185.Enabled = False: txtP185.BackColor = &HC0C0C0: txtP185 = ""
    txtP19.Enabled = False: txtP19.BackColor = &HC0C0C0: txtP19 = ""
    txtP195.Enabled = False: txtP195.BackColor = &HC0C0C0: txtP195 = ""
    txtP20.Enabled = False: txtP20.BackColor = &HC0C0C0: txtP20 = ""
    txtP205.Enabled = False: txtP205.BackColor = &HC0C0C0: txtP205 = ""
    txtP21.Enabled = False: txtP21.BackColor = &HC0C0C0: txtP21 = ""
    txtP215.Enabled = False: txtP215.BackColor = &HC0C0C0: txtP215 = ""
    txtP22.Enabled = False: txtP22.BackColor = &HC0C0C0: txtP22 = ""
    txtP225.Enabled = False: txtP225.BackColor = &HC0C0C0: txtP225 = ""
    txtP23.Enabled = False: txtP23.BackColor = &HC0C0C0: txtP23 = ""
    txtP235.Enabled = False: txtP235.BackColor = &HC0C0C0: txtP235 = ""
    txtP24.Enabled = False: txtP24.BackColor = &HC0C0C0: txtP24 = ""
    txtP245.Enabled = False: txtP245.BackColor = &HC0C0C0: txtP245 = ""
    txtP25.Enabled = False: txtP25.BackColor = &HC0C0C0: txtP25 = ""
    txtP255.Enabled = False: txtP255.BackColor = &HC0C0C0: txtP255 = ""
    txtP26.Enabled = False: txtP26.BackColor = &HC0C0C0: txtP26 = ""
    txtP265.Enabled = False: txtP265.BackColor = &HC0C0C0: txtP265 = ""
    txtP27.Enabled = False: txtP27.BackColor = &HC0C0C0: txtP27 = ""
    txtP275.Enabled = False: txtP275.BackColor = &HC0C0C0: txtP275 = ""
    txtP28.Enabled = False: txtP28.BackColor = &HC0C0C0: txtP28 = ""
    txtP285.Enabled = False: txtP285.BackColor = &HC0C0C0: txtP285 = ""
    txtP29.Enabled = False: txtP29.BackColor = &HC0C0C0: txtP29 = ""
    txtP295.Enabled = False: txtP295.BackColor = &HC0C0C0: txtP295 = ""
    txtP30.Enabled = False: txtP30.BackColor = &HC0C0C0: txtP30 = ""
    txtP305.Enabled = False: txtP305.BackColor = &HC0C0C0: txtP305 = ""
    txtP31.Enabled = False: txtP31.BackColor = &HC0C0C0: txtP31 = ""
    txtP315.Enabled = False: txtP315.BackColor = &HC0C0C0: txtP315 = ""
End Sub

Private Sub ActivaPuntos()
    If Trim(lblCorrida.Caption) = "" Then MsgBox "Indique una corrida válida", vbCritical, "Mensaje": txtCorrida = "": Exit Sub
    Dim varPuntoI As Double
    Dim varPuntoF As Double
    Dim varPosicion As Integer
    Dim r As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    varPosicion = InStr(1, Trim(lblCorrida.Caption), "/")
    
    varPuntoI = Val(Left(Trim(lblCorrida), varPosicion - 1))
    varPuntoF = Val(Right(Trim(lblCorrida), Len(Trim(lblCorrida)) - varPosicion))
    
    DeshabilitaPuntos
    
    If chkPrepack.Value = 1 Then
        rs.Open "select isnull(sum(cantidad), 0) as cantidad from prepackporcorrida where corrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then txtValidaTotPrs = rs!Cantidad
        rs.Close
        
        rs.Open "select * from prepackporcorrida where corrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe prepack definido para la corrida.", vbExclamation, "Mensaje"
    End If
    
    For r = varPuntoI To varPuntoF + 0.5 Step 0.5
        If r = 10 Then txtP10.Enabled = True: txtP10.BackColor = vbWhite
        If r = 10.5 Then txtP105.Enabled = True: txtP105.BackColor = vbWhite
        If r = 11 Then txtP11.Enabled = True: txtP11.BackColor = vbWhite
        If r = 11.5 Then txtP115.Enabled = True: txtP115.BackColor = vbWhite
        
        If r = 12 Then txtP12.Enabled = True: txtP12.BackColor = vbWhite
        If r = 12.5 Then txtP125.Enabled = True: txtP125.BackColor = vbWhite
        If r = 13 Then txtP13.Enabled = True: txtP13.BackColor = vbWhite
        If r = 13.5 Then txtP135.Enabled = True: txtP135.BackColor = vbWhite
        If r = 14 Then txtP14.Enabled = True: txtP14.BackColor = vbWhite
        If r = 14.5 Then txtP145.Enabled = True: txtP145.BackColor = vbWhite
        If r = 15 Then txtP15.Enabled = True: txtP15.BackColor = vbWhite
        If r = 15.5 Then txtP155.Enabled = True: txtP155.BackColor = vbWhite
        If r = 16 Then txtP16.Enabled = True: txtP16.BackColor = vbWhite
        If r = 16.5 Then txtP165.Enabled = True: txtP165.BackColor = vbWhite
        If r = 17 Then txtP17.Enabled = True: txtP17.BackColor = vbWhite
        If r = 17.5 Then txtP175.Enabled = True: txtP175.BackColor = vbWhite
        If r = 18 Then txtP18.Enabled = True: txtP18.BackColor = vbWhite
        If r = 18.5 Then txtP185.Enabled = True: txtP185.BackColor = vbWhite
        If r = 19 Then txtP19.Enabled = True: txtP19.BackColor = vbWhite
        If r = 19.5 Then txtP195.Enabled = True: txtP195.BackColor = vbWhite
        If r = 20 Then txtP20.Enabled = True: txtP20.BackColor = vbWhite
        If r = 20.5 Then txtP205.Enabled = True: txtP205.BackColor = vbWhite
        If r = 21 Then txtP21.Enabled = True: txtP21.BackColor = vbWhite
        If r = 21.5 Then txtP215.Enabled = True: txtP215.BackColor = vbWhite
        If r = 22 Then txtP22.Enabled = True: txtP22.BackColor = vbWhite
        If r = 22.5 Then txtP225.Enabled = True: txtP225.BackColor = vbWhite
        If r = 23 Then txtP23.Enabled = True: txtP23.BackColor = vbWhite
        If r = 23.5 Then txtP235.Enabled = True: txtP235.BackColor = vbWhite
        If r = 24 Then txtP24.Enabled = True: txtP24.BackColor = vbWhite
        If r = 24.5 Then txtP245.Enabled = True: txtP245.BackColor = vbWhite
        If r = 25 Then txtP25.Enabled = True: txtP25.BackColor = vbWhite
        If r = 25.5 Then txtP255.Enabled = True: txtP255.BackColor = vbWhite
        If r = 26 Then txtP26.Enabled = True: txtP26.BackColor = vbWhite
        If r = 26.5 Then txtP265.Enabled = True: txtP265.BackColor = vbWhite
        If r = 27 Then txtP27.Enabled = True: txtP27.BackColor = vbWhite
        If r = 27.5 Then txtP275.Enabled = True: txtP275.BackColor = vbWhite
        If r = 28 Then txtP28.Enabled = True: txtP28.BackColor = vbWhite
        If r = 28.5 Then txtP285.Enabled = True: txtP285.BackColor = vbWhite
        If r = 29 Then txtP29.Enabled = True: txtP29.BackColor = vbWhite
        If r = 29.5 Then txtP295.Enabled = True: txtP295.BackColor = vbWhite
        If r = 30 Then txtP30.Enabled = True: txtP30.BackColor = vbWhite
        If r = 30.5 Then txtP305.Enabled = True: txtP305.BackColor = vbWhite
        If r = 31 Then txtP31.Enabled = True: txtP31.BackColor = vbWhite
        If r = 31.5 Then txtP315.Enabled = True: txtP315.BackColor = vbWhite
        
        ' si se desea usar el prepack de la corrida
        If chkPrepack.Value = 1 Then
            rs.MoveFirst
            
            If r = 10 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP10 = rs!Cantidad
            If r = 10.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP105 = rs!Cantidad
            If r = 11 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP11 = rs!Cantidad
            If r = 11.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP115 = rs!Cantidad
            
            If r = 12 Then rs.Find "punto = " & r: If Not Not rs.EOF Then txtP12 = rs!Cantidad
            If r = 12.5 Then rs.Find "punto = " & r: If Not Not rs.EOF Then txtP125 = rs!Cantidad
            If r = 13 Then rs.Find "punto = " & r: If Not Not rs.EOF Then txtP13 = rs!Cantidad
            If r = 13.5 Then rs.Find "punto = " & r: If Not Not rs.EOF Then txtP135 = rs!Cantidad
            If r = 14 Then rs.Find "punto = " & r: If Not Not rs.EOF Then txtP14 = rs!Cantidad
            If r = 14.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP145 = rs!Cantidad
            If r = 15 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP15 = rs!Cantidad
            If r = 15.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP155 = rs!Cantidad
            If r = 16 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP16 = rs!Cantidad
            If r = 16.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP165 = rs!Cantidad
            If r = 17 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP17 = rs!Cantidad
            If r = 17.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP175 = rs!Cantidad
            If r = 18 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP18 = rs!Cantidad
            If r = 18.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP185 = rs!Cantidad
            If r = 19 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP19 = rs!Cantidad
            If r = 19.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP195 = rs!Cantidad
            If r = 20 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP20 = rs!Cantidad
            If r = 20.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP205 = rs!Cantidad
            If r = 21 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP21 = rs!Cantidad
            If r = 21.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP215 = rs!Cantidad
            If r = 22 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP22 = rs!Cantidad
            If r = 22.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP225 = rs!Cantidad
            If r = 23 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP23 = rs!Cantidad
            If r = 23.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP235 = rs!Cantidad
            If r = 24 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP24 = rs!Cantidad
            If r = 24.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP245 = rs!Cantidad
            If r = 25 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP25 = rs!Cantidad
            If r = 25.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP255 = rs!Cantidad
            If r = 26 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP26 = rs!Cantidad
            If r = 26.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP265 = rs!Cantidad
            If r = 27 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP27 = rs!Cantidad
            If r = 27.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP275 = rs!Cantidad
            If r = 28 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP28 = rs!Cantidad
            If r = 28.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP285 = rs!Cantidad
            If r = 29 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP29 = rs!Cantidad
            If r = 29.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP295 = rs!Cantidad
            If r = 30 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP30 = rs!Cantidad
            If r = 30.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP305 = rs!Cantidad
            If r = 31 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP31 = rs!Cantidad
            If r = 31.5 Then rs.Find "punto = " & r: If Not rs.EOF Then txtP315 = rs!Cantidad
        End If
    Next
    
    SumaParesRen
End Sub


Private Sub limpiaObjetos()
    Dim c As Double
    
    lblIndica = "NUEVO"
    txtReferenciaCte = ""
    lblEstatus = ""
    sprDetalle.MaxRows = 0
    txtObservaciones = ""
    lblTotPrs = ""
    txtCliente = ""
    lblCliente = ""
    txtEstilo = ""
    txtCorrida = ""
    txtComb = ""
    lblTotPrsRen = ""
    txtEstiloCte = ""
    txtPedCte = ""
    txtTiendaCte = ""
    lblFechaCancela = ""
    lblMotivoCancela = ""
    
    dtpFPedido.Value = Date
    dtpFEntrega.Value = Date
    LimpiaPuntos
    
    txtObsRen = ""
    txtValidaTotPrs = ""
    With sprDetalle
        .Row = 0
        For c = 1 To .MaxCols
            .Col = c
            .FontBold = True
        Next
    End With
    
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Dim rsDet As ADODB.Recordset
    Dim r As Integer
    Dim c As Integer
    
    Set rs = New ADODB.Recordset
    Set rsDet = New ADODB.Recordset
    
    sprDetalle.MaxRows = 0
    
    If Trim(txtPedido) <> "" Then
        rs.Open "select p.pedido, c.cveCliente, c.Cliente, p.fpedido, p.fentrega, p.referenciacte, p.estatus, p.observaciones, p.motivocancela, p.fcancela, rz.cverazonsocial, rz.razonsocial " & _
        "from encpedidos p " & _
        "inner join clientes c on p.cliente = c.cveCliente " & _
        "inner join razonessociales rz on p.cliente = rz.cliente and p.razonsocial = rz.cverazonsocial " & _
        "Where p.pedido = " & Val(txtPedido), de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            lblIndica = "CONSULTA"
            
            If rs!Estatus = "A" Then lblEstatus = "ACTIVO": lblEstatus.ForeColor = vbWhite
            If rs!Estatus = "X" Then lblEstatus = "CANCELADO": lblEstatus.ForeColor = vbYellow
            txtCliente = rs!cvecliente
            lblCliente = rs!cliente
            
            txtRazonSocial = rs!CveRazonSocial
            lblRazonSocial = rs!RazonSocial
            
            dtpFPedido.Value = rs!fpedido
            dtpFEntrega.Value = rs!FEntrega
            txtObservaciones = rs!OBServaciones
            If Trim(rs!motivocancela) <> "" Then
                lblFechaCancela = rs!fcancela
                lblMotivoCancela = rs!motivocancela
            Else
                lblFechaCancela = ""
                lblMotivoCancela = ""
            End If
            
            txtReferenciaCte = rs!referenciacte
            
            rsDet.Open "select d.pedido, d.renglon, d.pedcte, d.tiendacte, d.producto, e.estilo, isnull(eec.estilocte, '') as estilocte, co.cvecorrida, co.corrida, c.cvecombinacion, c.combinacion, isnull(ecc.combinacioncte, '') as combinacioncte, d.p10, d.p105, d.p11, d.p115, d.p12, d.p125, d.p13, d.p135, d.p14, d.p145, d.p15, d.p155, d.p16, d.p165, d.p17, d.p175, d.p18, d.p185, d.p19, d.p195, d.p20, d.p205, d.p21, d.p215, d.p22, d.p225, d.p23, d.p235, d.p24, d.p245, d.p25, d.p255, d.p26, d.p265, d.p27, d.p275, d.p28, d.p285, d.p29, d.p295, d.p30, d.p305, d.p31, d.p315, d.totprsren, d.estatus, d.obsren,m.cvemarca,m.marca " & _
                "from detpedidos d " & _
                "inner join productos p on d.producto = p.cveproducto " & _
                "inner join corridas co on p.corrida = co.cvecorrida " & _
                "inner join estilos e on p.estilo = e.cveestilo " & _
                "inner join marcas m on p.marca=m.cvemarca " & _
                "inner join combinaciones c on p.combinacion = c.cvecombinacion " & _
                "left join EquivalenciaEstilosCtes eec on p.estilo = eec.estilo and eec.cliente = " & Val(txtCliente) & _
                "left join EquivalenciasCombCtes ecc on p.combinacion = ecc.combinacion and ecc.cliente = " & Val(txtCliente) & _
                " Where d.pedido =  " & Val(txtPedido) & _
                " order by d.pedido, d.renglon", de.cn, adOpenKeyset, adLockReadOnly
            
            If rsDet.RecordCount > 0 Then
                rsDet.MoveFirst
                With sprDetalle
                    .MaxRows = rsDet.RecordCount
                    r = 1
                    Do While Not rsDet.EOF
                        .Row = r
                        .Col = 1: .Text = rsDet!renglon
                        .Col = 2: .Text = rsDet!PedCte
                        .Col = 3: .Text = rsDet!tiendacte
                        .Col = 4: .Text = rsDet!producto
                        .Col = 5: .Text = rsDet!Estilo
                        .Col = 6: .Text = rsDet!estilocte
                        .Col = 7: .Text = rsDet!cvecorrida
                        .Col = 8: .Text = rsDet!Corrida
                        .Col = 9: .Text = rsDet!cvecombinacion
                        .Col = 10: .Text = rsDet!Combinacion
                        .Col = 11: .Text = rsDet!CombinacionCte
                        
                        .Col = 12: If rsDet!p10 > 0 Then .Text = rsDet!p10 Else .Text = ""
                        .Col = 13: If rsDet!p105 > 0 Then .Text = rsDet!p105 Else .Text = ""
                        .Col = 14: If rsDet!p11 > 0 Then .Text = rsDet!p11 Else .Text = ""
                        .Col = 15: If rsDet!p115 > 0 Then .Text = rsDet!p115 Else .Text = ""
                    
                        .Col = 16: If rsDet!p12 > 0 Then .Text = rsDet!p12 Else .Text = ""
                        .Col = 17: If rsDet!p125 > 0 Then .Text = rsDet!p125 Else .Text = ""
                        .Col = 18: If rsDet!p13 > 0 Then .Text = rsDet!p13 Else .Text = ""
                        .Col = 19: If rsDet!p135 > 0 Then .Text = rsDet!p135 Else .Text = ""
                        .Col = 20: If rsDet!p14 > 0 Then .Text = rsDet!p14 Else .Text = ""
                        .Col = 21: If rsDet!p145 > 0 Then .Text = rsDet!p145 Else .Text = ""
                        .Col = 22: If rsDet!p15 > 0 Then .Text = rsDet!p15 Else .Text = ""
                        .Col = 23: If rsDet!p155 > 0 Then .Text = rsDet!p155 Else .Text = ""
                        .Col = 24: If rsDet!p16 > 0 Then .Text = rsDet!p16 Else .Text = ""
                        .Col = 25: If rsDet!p165 > 0 Then .Text = rsDet!p165 Else .Text = ""
                        .Col = 26: If rsDet!p17 > 0 Then .Text = rsDet!p17 Else .Text = ""
                        .Col = 27: If rsDet!p175 > 0 Then .Text = rsDet!p175 Else .Text = ""
                        .Col = 28: If rsDet!p18 > 0 Then .Text = rsDet!p18 Else .Text = ""
                        .Col = 29: If rsDet!p185 > 0 Then .Text = rsDet!p185 Else .Text = ""
                        .Col = 30: If rsDet!p19 > 0 Then .Text = rsDet!p19 Else .Text = ""
                        .Col = 31: If rsDet!p195 > 0 Then .Text = rsDet!p195 Else .Text = ""
                        .Col = 32: If rsDet!p20 > 0 Then .Text = rsDet!p20 Else .Text = ""
                        .Col = 33: If rsDet!p205 > 0 Then .Text = rsDet!p205 Else .Text = ""
                        .Col = 34: If rsDet!p21 > 0 Then .Text = rsDet!p21 Else .Text = ""
                        .Col = 35: If rsDet!p215 > 0 Then .Text = rsDet!p215 Else .Text = ""
                        .Col = 36: If rsDet!p22 > 0 Then .Text = rsDet!p22 Else .Text = ""
                        .Col = 37: If rsDet!p225 > 0 Then .Text = rsDet!p225 Else .Text = ""
                        .Col = 38: If rsDet!p23 > 0 Then .Text = rsDet!p23 Else .Text = ""
                        .Col = 39: If rsDet!p235 > 0 Then .Text = rsDet!p235 Else .Text = ""
                        .Col = 40: If rsDet!p24 > 0 Then .Text = rsDet!p24 Else .Text = ""
                        .Col = 41: If rsDet!p245 > 0 Then .Text = rsDet!p245 Else .Text = ""
                        .Col = 42: If rsDet!p25 > 0 Then .Text = rsDet!p25 Else .Text = ""
                        .Col = 43: If rsDet!p255 > 0 Then .Text = rsDet!p255 Else .Text = ""
                        .Col = 44: If rsDet!p26 > 0 Then .Text = rsDet!p26 Else .Text = ""
                        .Col = 45: If rsDet!p265 > 0 Then .Text = rsDet!p265 Else .Text = ""
                        .Col = 46: If rsDet!p27 > 0 Then .Text = rsDet!p27 Else .Text = ""
                        .Col = 47: If rsDet!p275 > 0 Then .Text = rsDet!p275 Else .Text = ""
                        .Col = 48: If rsDet!p28 > 0 Then .Text = rsDet!p28 Else .Text = ""
                        .Col = 49: If rsDet!p285 > 0 Then .Text = rsDet!p285 Else .Text = ""
                        .Col = 50: If rsDet!p29 > 0 Then .Text = rsDet!p29 Else .Text = ""
                        .Col = 51: If rsDet!p295 > 0 Then .Text = rsDet!p295 Else .Text = ""
                        .Col = 52: If rsDet!p30 > 0 Then .Text = rsDet!p30 Else .Text = ""
                        .Col = 53: If rsDet!p305 > 0 Then .Text = rsDet!p305 Else .Text = ""
                        .Col = 54: If rsDet!p31 > 0 Then .Text = rsDet!p31 Else .Text = ""
                        .Col = 55: If rsDet!p315 > 0 Then .Text = rsDet!p315 Else .Text = ""
                    
                        .Col = 56: .Text = rsDet!totprsren
                        .Col = 57: .Text = rsDet!obsren
                        .Col = 58: .Text = rsDet!cvemarca
                        .Col = 59: .Text = rsDet!marca
                    
                        If rsDet!Estatus = "X" Then
                            For c = 1 To .MaxCols   ' COLUMNAS
                               .Col = c
                               .BackColor = RGB(245, 126, 31)
                            Next
                        End If
                        
                        rsDet.MoveNext
                        r = r + 1
                    Loop
                End With
                SumaTotPrsGrid
                btnOcultaCeros_Click
            Else
                MsgBox "No se encuentra detalle del pedido", vbCritical, "Mensaje"
            End If
            
        Else
            MsgBox "No se localizan datos del pedido", vbCritical, "Mensaje"
            txtPedido = ""
        End If
    Else
    End If
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    With rsNavega
        If .RecordCount > 0 Then
            .MovePrevious
            
            If .BOF Then .MoveFirst

            txtPedido = !pedido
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
    If lblIndica <> "CONSULTA" Then MsgBox "Pedido no guardado previamente. Cancelación no permitida", vbCritical, "Mensaje": Exit Sub
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim varMotivo As String
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If MsgBox("¿  Desea CANCELAR el pedido   " & Val(txtPedido) & "    ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡   C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    varMotivo = InputBox("Motivo cancelación:", "Motivo", "", vbOKOnly)
    If Trim(varMotivo) = "" Then MsgBox "Ingrese un motivo", vbCritical, "Mensaje": Exit Sub
    
    If Len(varMotivo) > 250 Then MsgBox "El motivo de cancelación debe ser menor a 250 caracteres. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    ' valido el estatus del pedido
    rs.Open "select * from encpedidos where pedido = " & Val(txtPedido), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!Estatus <> "A" Then MsgBox "Pedido con estatus diferente a activo. Cancelación no permitida", vbCritical, "Mensaje": Exit Sub
    Else
        MsgBox "Pedido no localizado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    ' valido el estatus de los renglones del pedido
    rs.Open "Select * from detpedidos where pedido = " & Val(txtPedido) & " and (lotificado = 'SI' or prelotificado = 'SI') ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "Pedido ya lotificado o seleccionado para lotificar. Cancelación no permitida", vbCritical, "Mensaje": Exit Sub
    rs.Close
    
    
    de.cn.Execute "Update encpedidos set estatus = 'X', motivocancela = '" & varMotivo & "', usuariocancela = '" & varUsuario & "', fcancela = '" & FechaYHoraServidor & "' where pedido = " & Val(txtPedido)
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Pedido cancelado con éxito", vbInformation, "Mensaje"
    MuestraDatos
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnCancelaRen_Click()
    On Error GoTo error
    Dim varRenPed As Integer
    Dim varTrans As Boolean
    Dim rsPedido As ADODB.Recordset
    Set rsPedido = New ADODB.Recordset
    varTrans = False
    
    If lblIndica <> "CONSULTA" Then MsgBox "Pedido no se encuentra en modo de consulta. Cancelación de renglón no permitida", vbCritical, "Mensaje": Exit Sub
    
    varRenPed = Val(txtRenACancelar)
    If MsgBox("Confirme que desea cancelar el renglón " & varRenPed, vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbNo Then Exit Sub
       
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
        
    de.cn.BeginTrans
    varTrans = True
        
    rs.Open "select * from detpedidos where pedido = " & Val(txtPedido) & " and renglon = " & varRenPed, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs.RecordCount > 0 Then
            ' revisa el estatus del renglón
            If rs!Estatus <> "A" Then MsgBox "Renglón con estatus diferente a Activo. Cancelación no permitida", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            '    revisa que el renglón no esté programado
            If rs!lotificado = "SI" Then MsgBox "Renglón ya lotificado. Cancelación no permitida", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            ' reviso que no esté preprogramado
            If rs!prelotificado = "SI" Then MsgBox "Renglón prelotificado. Cancelación no permitida", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            
            de.cn.Execute "update detpedidos set estatus = 'X' where pedido = " & Val(txtPedido) & " and renglon = " & varRenPed
            rsPedido.Open "Select pedido from (Select Pedido, (Select Count(Renglon) as renglones from DetPedidos where pedido = " & Val(txtPedido) & " ) as totRen, (Select COunt(Renglon) from DetPedidos where Estatus = 'X' and Pedido = " & Val(txtPedido) & " ) cancelRen from EncPedidos where pedido = " & Val(txtPedido) & " ) as pedidos where totRen = cancelRen", de.cn, adOpenStatic, adLockReadOnly
            If rsPedido.RecordCount > 0 Then de.cn.Execute "Update  encpedidos set  Estatus = 'X' where pedido = " & Val(txtPedido)
            rsPedido.Close
            MsgBox "Renglón cancelado con éxito", vbInformation, "Mensaje"
        Else
            MsgBox "Rnglón no localizado. Proceso cancelado", vbCritical, "Mensaje"
        End If
    Else
        MsgBox "Renglón no localizado, verifique el número.", vbCritical, "Mensaje"
    End If
    
    de.cn.CommitTrans
    varTrans = False
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnEnviar_Click()
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar el detalle del pedido", vbCritical, "Mensaje": Exit Sub
    On Error GoTo error
    
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    If Val(txtCliente) = 0 Then MsgBox "Indique un cliente válido", vbCritical, "Mensaje": Exit Sub
    If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": Exit Sub
    If Trim(txtCorrida) = "" Then MsgBox "Indique la corrida", vbCritical, "Mensaje": Exit Sub
    If Trim(txtComb) = "" Then MsgBox "Indique la combinación", vbCritical, "Mensaje": Exit Sub
    If Trim(txtValidaTotPrs) = "" Then MsgBox "Indique los pares a validar", vbCritical, "Mensaje": txtValidaTotPrs.SetFocus: Exit Sub
    If Val(lblTotPrsRen) <= 0 Then MsgBox "No hay pares por agregar al renglón", vbCritical, "Mensaje": Exit Sub
    
    If Val(Format(txtValidaTotPrs, "#0")) <> Val(Format(lblTotPrsRen, "#0")) Then MsgBox "No coincide el total de pares capturado contra la cantidad deseada", vbCritical, "Mensaje":  Exit Sub
    
    With sprDetalle
        .MaxRows = .MaxRows + 1
        
        .Row = .MaxRows
        .Col = 2: .Text = Trim(txtPedCte)
        .Col = 3: .Text = Trim(txtTiendaCte)
        .Col = 4: .Text = Trim(txtProducto)
        .Col = 5: .Text = Trim(lblEstilo)
        .Col = 6: .Text = Trim(txtEstiloCte)
        .Col = 7: .Text = Val(txtCorrida)
        .Col = 8: .Text = Trim(lblCorrida)
        .Col = 9: .Text = Val(txtComb)
        .Col = 10: .Text = Trim(lblComb)
        .Col = 11: .Text = Trim(txtCombCte)
        
        If Val(txtP10) > 0 Then .Col = 12: .Text = Val(txtP10)
        If Val(txtP105) > 0 Then .Col = 13: .Text = Val(txtP105)
        If Val(txtP11) > 0 Then .Col = 14: .Text = Val(txtP11)
        If Val(txtP115) > 0 Then .Col = 15: .Text = Val(txtP115)
        
        If Val(txtP12) > 0 Then .Col = 16: .Text = Val(txtP12)
        If Val(txtP125) > 0 Then .Col = 17: .Text = Val(txtP125)
        If Val(txtP13) > 0 Then .Col = 18: .Text = Val(txtP13)
        If Val(txtP135) > 0 Then .Col = 19: .Text = Val(txtP135)
        If Val(txtP14) > 0 Then .Col = 20: .Text = Val(txtP14)
        If Val(txtP145) > 0 Then .Col = 21: .Text = Val(txtP145)
        If Val(txtP15) > 0 Then .Col = 22: .Text = Val(txtP15)
        If Val(txtP155) > 0 Then .Col = 23: .Text = Val(txtP155)
        If Val(txtP16) > 0 Then .Col = 24: .Text = Val(txtP16)
        If Val(txtP165) > 0 Then .Col = 25: .Text = Val(txtP165)
        If Val(txtP17) > 0 Then .Col = 26: .Text = Val(txtP17)
        If Val(txtP175) > 0 Then .Col = 27: .Text = Val(txtP175)
        If Val(txtP18) > 0 Then .Col = 28: .Text = Val(txtP18)
        If Val(txtP185) > 0 Then .Col = 29: .Text = Val(txtP185)
        If Val(txtP19) > 0 Then .Col = 30: .Text = Val(txtP19)
        If Val(txtP195) > 0 Then .Col = 31: .Text = Val(txtP195)
        If Val(txtP20) > 0 Then .Col = 32: .Text = Val(txtP20)
        If Val(txtP205) > 0 Then .Col = 33: .Text = Val(txtP205)
        If Val(txtP21) > 0 Then .Col = 34: .Text = Val(txtP21)
        If Val(txtP215) > 0 Then .Col = 35: .Text = Val(txtP215)
        If Val(txtP22) > 0 Then .Col = 36: .Text = Val(txtP22)
        If Val(txtP225) > 0 Then .Col = 37: .Text = Val(txtP225)
        If Val(txtP23) > 0 Then .Col = 38: .Text = Val(txtP23)
        If Val(txtP235) > 0 Then .Col = 39: .Text = Val(txtP235)
        If Val(txtP24) > 0 Then .Col = 40: .Text = Val(txtP24)
        If Val(txtP245) > 0 Then .Col = 41: .Text = Val(txtP245)
        If Val(txtP25) > 0 Then .Col = 42: .Text = Val(txtP25)
        If Val(txtP255) > 0 Then .Col = 43: .Text = Val(txtP255)
        If Val(txtP26) > 0 Then .Col = 44: .Text = Val(txtP26)
        If Val(txtP265) > 0 Then .Col = 45: .Text = Val(txtP265)
        If Val(txtP27) > 0 Then .Col = 46: .Text = Val(txtP27)
        If Val(txtP275) > 0 Then .Col = 47: .Text = Val(txtP275)
        If Val(txtP28) > 0 Then .Col = 48: .Text = Val(txtP28)
        If Val(txtP285) > 0 Then .Col = 49: .Text = Val(txtP285)
        If Val(txtP29) > 0 Then .Col = 50: .Text = Val(txtP29)
        If Val(txtP295) > 0 Then .Col = 51: .Text = Val(txtP295)
        If Val(txtP30) > 0 Then .Col = 52: .Text = Val(txtP30)
        If Val(txtP305) > 0 Then .Col = 53: .Text = Val(txtP305)
        If Val(txtP31) > 0 Then .Col = 54: .Text = Val(txtP31)
        If Val(txtP315) > 0 Then .Col = 55: .Text = Val(txtP315)
        .Col = 56: .Text = Val(Format(lblTotPrsRen, "#0"))
        .Col = 57: .Text = Trim(txtObsRen)
        .Col = 58: .Text = Trim(txtMarca)
        .Col = 59: .Text = lblMarca
        
        LimpiaPuntos
        SumaPrsRenGrid
        SumaTotPrsGrid
        SumaParesRen
        txtValidaTotPrs = ""
        txtObsRen = ""
        
        btnOcultaCeros_Click
        txtCliente.Enabled = False
        txtProducto = ""
        txtProducto.SetFocus
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varPedido As Double
    Dim r As Integer
    Dim varCadena As String
    Dim varTrans As Boolean
    
    varTrans = False
    
    'If lblIndica <> "Nuevo" Then MsgBox "No se permite la modificción de pedidos", vbCritical, "Mensaje": Exit Sub
    If sprDetalle.MaxRows <= 0 Then MsgBox "No hay detalle de pedido para almacenar", vbCritical, "Mensaje": Exit Sub
    If Val(Format(lblTotPrs, "#0")) <= 0 Then MsgBox "No hay pares capturados en el pedido", vbCritical, "Mensaje": Exit Sub
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
    If dtpFPedido.Value > dtpFEntrega.Value Then MsgBox "La fehca de entrega debe ser mayor que la fecha del pedido", vbCritical, "Mensaje": Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social", vbCritical, "Mensaje": Exit Sub
    txtRazonSocial_Validate True
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social", vbCritical, "Mensaje": Exit Sub
    
    If lblIndica = "NUEVO" Then
        '   Verifico que no exista un pedido con la misma referencia y cliente
        If Trim(txtReferenciaCte) <> "" Then
            rs.Open "select * from encpedidos where razonsocial = " & Val(txtRazonSocial) & " and upper(referenciacte) = '" & Trim(txtReferenciaCte) & "'", de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then MsgBox "Ya existe un pedido con la misma referencia y razon social, el pedido es  :  " & rs!pedido & ". Proceso cancelado", vbCritical, "Mensaje": Exit Sub
            rs.Close
        End If
        
        
        de.cn.BeginTrans
        varTrans = True
        
        ' busco el folio del pedido
        rs.Open "select max(pedido) as pedido from encpedidos", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If Not IsNull(rs!pedido) Then
                varPedido = rs!pedido + 1
            Else
                varPedido = 1
            End If
        Else
            varPedido = 1
        End If
        
        ' Para sql
        de.cn.Execute "insert into encpedidos values(" & varPedido & ", " & Val(txtCliente) & ", " & Val(txtRazonSocial) & ", '" & FechaFormatoSQL(dtpFPedido.Value) & "', '" & FechaFormatoSQL(dtpFEntrega.Value) & "', '" & Trim(txtReferenciaCte) & "', 'A', '" & Trim(txtObservaciones) & "', '', '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101',  '', '20010101', 0)"
        ' para acces
        'De.cn.Execute "insert into encpedidos values(" & varPedido & ", '" & Trim(txtCliente) & "', datevalue('" & dtpFPedido.Value & "'), datevalue('" & dtpFEntrega.Value & "'), '" & Trim(txtReferenciaCte) & "', 'A', '" & Trim(txtobservaciones) & "', '', '" & varUsuario & "', '" & Date & "', '', '01/01/2001',  '', '01/01/2001')"
        
        ' guardo detalle
        With sprDetalle
            For r = 1 To .MaxRows
                .Row = r
                
                varCadena = varPedido & ", " & r & ", 'NO', 0, 'NO'"                                ' PEDIDO Y RENGLÓN, lote y lotetemp en cero
                .Col = 2: varCadena = varCadena & ", '" & Trim(.Text) & "'"     ' ped. cte.
                .Col = 3: varCadena = varCadena & ", '" & Trim(.Text) & "'"     ' tienda cte
                
                .Col = 4: varCadena = varCadena & ", " & Trim(.Text)            ' producto
                
                varCadena = varCadena & ", 'A'"                           ' estatus
                
                ' distribución
                .Col = 12: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))            ' 10
                .Col = 13: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 14: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 15: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 16: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 17: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 18: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 19: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 20: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 21: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 22: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))            ' 15
                .Col = 23: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 24: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 25: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 26: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 27: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 28: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 29: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 30: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 31: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 32: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))            ' 20
                .Col = 33: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 34: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 35: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 36: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 37: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 38: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 39: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 40: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 41: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 42: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))            '25
                .Col = 43: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 44: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 45: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 46: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 47: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 48: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 49: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 50: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 51: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 52: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))            ' 30
                .Col = 53: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 54: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))
                .Col = 55: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))            ' 31.5
                .Col = 56: varCadena = varCadena & ", " & Val(Format(.Text, "#0"))            ' Tot ren
                .Col = 57: varCadena = varCadena & ", '" & Trim(.Text) & "'"
                
                de.cn.Execute "insert into detpedidos values ( " & varCadena & ")"
            Next
            
            de.cn.CommitTrans
            varTrans = False
            
            rsNavega.Requery
            rsNavega.MoveLast
            
            MsgBox "Pedido almacenado correctamente", vbInformation, "Mensaje"
            
            txtPedido = varPedido
            btnImprimir_Click
            btnNuevo_Click
            txtPedido.SetFocus
        End With
    Else
        If MsgBox("¿ Desea actualizar el pedido ?", vbYesNo + vbQuestion + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
        
        Dim varRen As Double
        Dim varPedCte As String
        Dim varTiendaCte As String
        Dim varObsRen As String
        
        de.cn.BeginTrans
        varTrans = True
        
        rs.Open "select * from lotes where pedido = " & Val(txtPedido), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            ' si está lotificado no se permite actualizar el cliente
            MsgBox "Pedido ya lotificado por lo que no se actualizarán todos los datos", vbExclamation, "¡¡  A D V E R T E N C I A  !!"
            de.cn.Execute "update encpedidos set razonsocial = " & Val(txtRazonSocial) & ", fpedido = '" & FechaFormatoSQL(dtpFPedido.Value) & "', fentrega = '" & FechaFormatoSQL(dtpFEntrega.Value) & "', referenciacte = '" & Trim(txtReferenciaCte) & "', usuariomod = '" & varUsuario & "', fmodifica = '" & FechaServidor & "' where pedido = " & Val(txtPedido)
        Else
            de.cn.Execute "update encpedidos set cliente = " & Val(txtCliente) & ", razonsocial = " & Val(txtRazonSocial) & ", fpedido = '" & FechaFormatoSQL(dtpFPedido.Value) & "', fentrega = '" & FechaFormatoSQL(dtpFEntrega.Value) & "', referenciacte = '" & Trim(txtReferenciaCte) & "', usuariomod = '" & varUsuario & "', fmodifica = '" & FechaYHoraServidor & "' where pedido = " & Val(txtPedido)
            
            ' actualizo el detalle, solo algunos campos
            With sprDetalle
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 1: varRen = Val(.Text)
                    .Col = 2: varPedCte = Trim(.Text)
                    .Col = 3: varTiendaCte = Trim(.Text)
                    .Col = .MaxCols - 2: varObsRen = Trim(.Text)
                    
                    de.cn.Execute "update detpedidos set pedcte = '" & varPedCte & "', tiendacte = '" & varTiendaCte & "', obsren = '" & varObsRen & "' where pedido = " & Val(txtPedido) & " and renglon = " & varRen
                Next
            End With
        End If
        
        de.cn.CommitTrans
        varTrans = False
            
        MsgBox "Pedido actualizado correctamente", vbInformation, "Mensaje"
    End If
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
'    probar otro día 2020/05/22  If Err.Description = "Error en la conexión" Then de.cn.Close: de.cn.Open
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    If Trim(txtPedido) = "" Then MsgBox "Indique el pedido", vbCritical, "Mensaje": Exit Sub

    With arPedido
        '.adoDatos.ConnectionString = varConexion
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select e.pedido, cte.cveCliente, cte.Cliente, e.fpedido, e.fentrega, e.referenciacte, e.observaciones, d.renglon, es.estilo, c.cvecorrida, c.corrida, co.cvecombinacion, co.combinacion, d.p10, d.p105, d.p11, d.p115, d.p12, d.p125, d.p13, d.p135, d.p14, d.p145, d.p15, d.p155, d.p16, d.p165, d.p17, d.p175, d.p18, d.p185, d.p19, d.p195, d.p20, d.p205, d.p21, d.p215, d.p22, d.p225, d.p23, d.p235, d.p24, d.p245, d.p25, d.p255, d.p26, d.p265, d.p27, d.p275, d.p28, d.p285, d.p29, d.p295, d.p30, d.p305, d.p31,d.p315, d.totprsren, d.obsRen, d.pedcte, d.tiendacte, ee.estilocte, rz.cverazonsocial, rz.razonsocial " & _
            "from encpedidos e " & _
            "inner join detpedidos d on e.pedido = d.pedido " & _
            "inner join productos p on d.producto = p.cveproducto " & _
            "inner join estilos es on p.estilo = es.cveestilo " & _
            "inner join corridas c on p.corrida = c.cvecorrida " & _
            "inner join combinaciones co on p.combinacion = co.cvecombinacion " & _
            "inner join marcas m on p.marca = m.cvemarca " & _
            "inner join clientes cte on e.cliente = cte.cveCliente " & _
            "inner join razonessociales rz on e.cliente = rz.cliente and e.razonsocial = rz.cverazonsocial " & _
            "left join EquivalenciaEstilosCtes ee on e.cliente = ee.cliente and p.estilo = ee.estilo " & _
            "Where e.pedido = " & Val(txtPedido) & _
            " Order by e.pedido, d.renglon"

        .PageSettings.PaperSize = 1
        .PageSettings.Orientation = ddOLandscape
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 0
        .PageSettings.TopMargin = 900
        .PageSettings.BottomMargin = 200

        .lblFecImpreso = FechaYHoraNormalServidor

        .Show
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMuestraColumnas_Click()
    Dim r As Integer
    Dim c As Integer

    With sprDetalle
        If .MaxRows <= 0 Then Exit Sub
        
        For c = 12 To .MaxCols - 2
            .ColWidth(c) = 4
        Next
    End With
End Sub

Private Sub btnNuevo_Click()
    limpiaObjetos
    txtPedido = ""
    txtProducto = ""
    lblIndica = "NUEVO"
    lblEstatus = ""
    txtCliente.Enabled = True
    txtReferenciaCte.SetFocus
End Sub

Private Sub btnOcultaCeros_Click()
    Dim r As Integer
    Dim c As Integer
    Dim varOculta  As Boolean
    
    With sprDetalle
        If .MaxRows <= 0 Then Exit Sub
        
        For c = 12 To .MaxCols - 3
            .Col = c
            varOculta = True
            For r = 1 To .MaxRows
                .Row = r
                If Val(.Text) > 0 Then varOculta = False
            Next
            
            If varOculta Then .ColWidth(c) = 0 Else .ColWidth(c) = 4
        Next
    End With
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    With rsNavega
        If .RecordCount > 0 Then
            .MoveFirst
            txtPedido = !pedido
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

            txtPedido = !pedido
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
        If .RecordCount > 0 Then
            .MoveLast
            txtPedido = !pedido
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub dtpFEntrega_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then txtCliente.SetFocus
End Sub

Private Sub dtpFPedido_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyReturn Then dtpFEntrega.SetFocus
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select pedido from encpedidos order by pedido", de.cn, adOpenKeyset, adLockReadOnly
    MuestraDatos
    DeshabilitaPuntos
    sprDetalle.MaxRows = 0
    lblRenCancelado.BackColor = RGB(245, 126, 31)
    limpiaObjetos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub Form_Resize()
    sprDetalle.Width = Me.Width - 800
End Sub

Private Sub sprDetalle_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    Select Case Col
        Case sprDetalle.MaxCols - 1
            If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar el detalle del pedido", vbCritical, "Mensaje": Exit Sub
    
            With sprDetalle
                .DeleteRows Row, 1
                .MaxRows = .MaxRows - 1
                SumaTotPrsGrid
                
                If .MaxRows = 0 Then txtCliente.Enabled = True
            End With
        Case sprDetalle.MaxCols
            If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar el detalle del pedido", vbCritical, "Mensaje": Exit Sub
            If MsgBox("¿ Desea copir el renglón seleccionado ? ", vbQuestion + vbYesNo + vbDefaultButton1) = vbNo Then Exit Sub
            
            With sprDetalle
                .Row = Row
                .Col = 2: txtPedCte = .Text
                '.Col = 3: txtTiendaCte = .Text
                .Col = 4: txtProducto = .Text
                
                txtProducto_Validate True
                
'                .Col = 3: txtTiendaCte = .Text
'                .Col = 5: txtEstilo = .Text
'                .Col = 6: txtEstiloCte = .Text
'                .Col = 7: txtCorrida = .Text
'                .Col = 8: lblCorrida = .Text
'                .Col = 9: txtComb = .Text
'                .Col = 10: lblComb = .Text

                .Col = 52: txtObsRen = Trim(.Text)
                ActivaPuntos
                
                .Col = 12: If Val(.Text) > 0 Then txtP10 = Val(.Text)
                .Col = 13: If Val(.Text) > 0 Then txtP105 = Val(.Text)
                .Col = 14: If Val(.Text) > 0 Then txtP11 = Val(.Text)
                .Col = 15: If Val(.Text) > 0 Then txtP115 = Val(.Text)
            
                .Col = 16: If Val(.Text) > 0 Then txtP12 = Val(.Text)
                .Col = 17: If Val(.Text) > 0 Then txtP125 = Val(.Text)
                .Col = 18: If Val(.Text) > 0 Then txtP13 = Val(.Text)
                .Col = 19: If Val(.Text) > 0 Then txtP135 = Val(.Text)
                .Col = 20: If Val(.Text) > 0 Then txtP14 = Val(.Text)
                .Col = 21: If Val(.Text) > 0 Then txtP145 = Val(.Text)
                .Col = 22: If Val(.Text) > 0 Then txtP15 = Val(.Text)
                .Col = 23: If Val(.Text) > 0 Then txtP155 = Val(.Text)
                .Col = 24: If Val(.Text) > 0 Then txtP16 = Val(.Text)
                .Col = 25: If Val(.Text) > 0 Then txtP165 = Val(.Text)
                .Col = 26: If Val(.Text) > 0 Then txtP17 = Val(.Text)
                .Col = 27: If Val(.Text) > 0 Then txtP175 = Val(.Text)
                .Col = 28: If Val(.Text) > 0 Then txtP18 = Val(.Text)
                .Col = 29: If Val(.Text) > 0 Then txtP185 = Val(.Text)
                .Col = 30: If Val(.Text) > 0 Then txtP19 = Val(.Text)
                .Col = 31: If Val(.Text) > 0 Then txtP195 = Val(.Text)
                .Col = 32: If Val(.Text) > 0 Then txtP20 = Val(.Text)
                .Col = 33: If Val(.Text) > 0 Then txtP205 = Val(.Text)
                .Col = 34: If Val(.Text) > 0 Then txtP21 = Val(.Text)
                .Col = 35: If Val(.Text) > 0 Then txtP215 = Val(.Text)
                .Col = 36: If Val(.Text) > 0 Then txtP22 = Val(.Text)
                .Col = 37: If Val(.Text) > 0 Then txtP225 = Val(.Text)
                .Col = 38: If Val(.Text) > 0 Then txtP23 = Val(.Text)
                .Col = 39: If Val(.Text) > 0 Then txtP235 = Val(.Text)
                .Col = 40: If Val(.Text) > 0 Then txtP24 = Val(.Text)
                .Col = 41: If Val(.Text) > 0 Then txtP245 = Val(.Text)
                .Col = 42: If Val(.Text) > 0 Then txtP25 = Val(.Text)
                .Col = 43: If Val(.Text) > 0 Then txtP255 = Val(.Text)
                .Col = 44: If Val(.Text) > 0 Then txtP26 = Val(.Text)
                .Col = 45: If Val(.Text) > 0 Then txtP265 = Val(.Text)
                .Col = 46: If Val(.Text) > 0 Then txtP27 = Val(.Text)
                .Col = 47: If Val(.Text) > 0 Then txtP275 = Val(.Text)
                .Col = 48: If Val(.Text) > 0 Then txtP28 = Val(.Text)
                .Col = 49: If Val(.Text) > 0 Then txtP285 = Val(.Text)
                .Col = 50: If Val(.Text) > 0 Then txtP29 = Val(.Text)
                .Col = 51: If Val(.Text) > 0 Then txtP295 = Val(.Text)
                .Col = 52: If Val(.Text) > 0 Then txtP30 = Val(.Text)
                .Col = 53: If Val(.Text) > 0 Then txtP305 = Val(.Text)
                .Col = 54: If Val(.Text) > 0 Then txtP31 = Val(.Text)
                .Col = 55: If Val(.Text) > 0 Then txtP315 = Val(.Text)
            
                .Col = .MaxCols - 3: txtValidaTotPrs = .Text: lblTotPrsRen = .Text
                
            End With
            
            btnEnviar.SetFocus
    End Select
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDetalle_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then KeyAscii = 0
End Sub



Private Sub txtCliente_Change()
    lblCliente = ""
    txtComb = ""
    txtRazonSocial = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        If Trim(txtCliente) <> "" Then txtRazonSocial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cveCliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!baja = 1 Then MsgBox "Cliente dado de baja, captura de pedido no permitida.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
        
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
        txtObservaciones.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Change()
'    lblComb = ""
End Sub

Private Sub txtComb_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
'    On Error GoTo error
'
'    If KeyAscii = 13 Then
'        If Trim(txtComb) = "" Then
'            If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": Exit Sub
'            varAyudaCatalogo = "Combinaciones"
'            varcveAyuda = ""
'            varDescAyuda = ""
'            varEstiloAyuda = ""
'
'            varEstiloAyuda = Trim(txtEstilo)
'
'            With frmAyudaCatalogos
'                '.lblEtiCliente.Visible = True
'                '.txtCliente.Visible = True
'                '.lblCliente.Visible = True
'
'                '.txtCliente = txtCliente
'                '.lblCliente = lblCliente
'                .Show 1
'            End With
'            txtComb = varcveAyuda
'            lblComb = varDescAyuda
'            ActivaPuntos
'            'MandaEnfoquePunto
'            txtEstiloCte.SetFocus
'        Else
'            If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": txtComb = "": Exit Sub
'            txtComb_Validate True
'        End If
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtComb) = "" Then Exit Sub
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    ' en dkda la combinacion no se asocia al estilo, por lo que todas las combinaciones se pueden usar en todos los estilos
'    rs.Open "select distinct cc.cla_comb, cc.cma_comb + '/' + cc.cdu_comb as DescComb " & _
'        "from consumos c " & _
'        "inner join combinac cc on c.com_cons = cc.cla_comb " & _
'        "where c.est_cons = '" & Trim(txtEstilo) & "' and c.com_cons = " & val(txtComb), De.cn, adOpenKeyset, adLockReadOnly
'    rs.Open "select distinct cc.cla_comb, cc.cma_comb + '/' + cc.cdu_comb as DescComb " & _
'        "from consumos c " & _
'        "inner join combinac cc on c.com_cons = cc.cla_comb " & _
'        "where c.com_cons = " & val(txtComb), De.cn, adOpenKeyset, adLockReadOnly
    rs.Open "select distinct cc.cla_comb, cc.DescComb " & _
        "from consumos c " & _
        "inner join vwcombinaciones cc on c.com_cons = cc.cla_comb " & _
        "where c.com_cons = " & Val(txtComb), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtComb = rs!cla_comb
        lblComb = rs!desccomb
        ActivaPuntos
        'MandaEnfoquePunto
        txtEstiloCte.SetFocus
    Else
        MsgBox "No existe combinación con esta clave para el estilo", vbCritical, "Mensaje"
        txtComb = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombCte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPedCte.SetFocus: Exit Sub
    KeyAscii = 0
End Sub

Private Sub txtCorrida_Change()
'    lblCorrida = ""
'    DeshabilitaPuntos
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
'    On Error GoTo error
'    If KeyAscii = 13 Then
'        If Trim(txtCorrida) = "" Then
'            varAyudaCatalogo = "Corridas"
'            varcveAyuda = ""
'            varDescAyuda = ""
'            frmAyudaCatalogos.Show 1
'            If Trim(varcveAyuda) <> "" Then
'            txtCorrida = varcveAyuda
'                lblCorrida = varDescAyuda
'                ActivaPuntos
'                txtComb.SetFocus
'            End If
'        Else
'            txtCorrida_Validate True
'        End If
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
'    On Error GoTo error
'    If Trim(txtCorrida) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from corridas where cla_corr = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        txtCorrida = rs!cla_corr
'        lblCorrida = rs!Des_Corr
'        txtComb.SetFocus
'    Else
'        MsgBox "No existe corrida con esta clave", vbCritical, "Mensaje"
'        txtCorrida = ""
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
'    txtComb = ""
'    txtEstiloCte = ""
'    DeshabilitaPuntos
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    KeyAscii = 0

'    If KeyAscii = 13 Then txtCorrida.SetFocus: Exit Sub
'    KeyAscii = 0
    
'    On Error GoTo error
'    If KeyAscii = 13 Then
'        If Trim(txtEstilo) = "" Then
'            varAyudaCatalogo = "Estilos"
'            varcveAyuda = ""
'            varDescAyuda = ""
'            frmAyudaCatalogos.Show 1
'            If Trim(varDescAyuda) <> "" Then
'                txtEstilo = varcveAyuda
'            End If
'        End If
'        txtCorrida.SetFocus
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstiloCte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCombCte.SetFocus: Exit Sub
    KeyAscii = 0
End Sub

Private Sub txtMarca_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtProducto.SetFocus
End Sub

Private Sub txtObsRen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnEnviar.SetFocus
End Sub

Private Sub txtP10_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP105.Enabled = True Then txtP105.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP10_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP105_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP11.Enabled = True Then txtP11.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP105_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP11_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP115.Enabled = True Then txtP115.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP11_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP115_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP12.Enabled = True Then txtP12.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP115_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP12_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP125.Enabled = True Then txtP125.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP12_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP125_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP13.Enabled = True Then txtP13.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP125_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP13_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP135.Enabled = True Then txtP135.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP13_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP135_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP14.Enabled = True Then txtP14.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP135_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP14_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP145.Enabled = True Then txtP145.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP14_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP145_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP15.Enabled = True Then txtP15.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP145_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP15_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP155.Enabled = True Then txtP155.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP15_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP155_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP16.Enabled = True Then txtP16.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP155_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP16_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP165.Enabled = True Then txtP165.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP16_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP165_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP17.Enabled = True Then txtP17.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP165_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP17_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP175.Enabled = True Then txtP175.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP17_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP175_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP18.Enabled = True Then txtP18.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP175_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP18_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP185.Enabled = True Then txtP185.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP18_Validate(Cancel As Boolean)
    SumaParesRen
End Sub


Private Sub txtP185_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP19.Enabled = True Then txtP19.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP185_Validate(Cancel As Boolean)
    SumaParesRen
End Sub


Private Sub txtP19_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP195.Enabled = True Then txtP195.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP19_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP195_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP20.Enabled = True Then txtP20.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP195_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP20_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP205.Enabled = True Then txtP205.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP20_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP205_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP21.Enabled = True Then txtP21.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP205_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP21_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP215.Enabled = True Then txtP215.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP21_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP215_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP22.Enabled = True Then txtP22.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP215_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP22_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP225.Enabled = True Then txtP225.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP22_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP225_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP23.Enabled = True Then txtP23.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP225_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP23_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP235.Enabled = True Then txtP235.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP23_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP235_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP24.Enabled = True Then txtP24.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP235_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP24_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP245.Enabled = True Then txtP245.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP24_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP245_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP25.Enabled = True Then txtP25.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP245_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP25_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP255.Enabled = True Then txtP255.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP25_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP255_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP26.Enabled = True Then txtP26.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP255_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP26_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP265.Enabled = True Then txtP265.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP26_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP265_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP27.Enabled = True Then txtP27.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP265_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP27_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP275.Enabled = True Then txtP275.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP27_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP275_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP28.Enabled = True Then txtP28.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP275_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP28_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP285.Enabled = True Then txtP285.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP28_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP285_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP29.Enabled = True Then txtP29.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP285_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP29_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP295.Enabled = True Then txtP295.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP29_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP295_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP30.Enabled = True Then txtP30.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP295_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP30_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP305.Enabled = True Then txtP305.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP30_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP305_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP31.Enabled = True Then txtP31.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP305_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP31_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: If txtP315.Enabled = True Then txtP315.SetFocus: Exit Sub Else btnEnviar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP31_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtP315_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then SumaParesRen: txtObsRen.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtP315_Validate(Cancel As Boolean)
    SumaParesRen
End Sub

Private Sub txtPedCte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTiendaCte.SetFocus: Exit Sub
End Sub

Private Sub txtPedido_Change()
    limpiaObjetos
End Sub

Private Sub txtPedido_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtPedido) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find "pedido = " & Val(txtPedido)
                If Not rsNavega.EOF And Not rsNavega.BOF Then
                    txtPedido = rsNavega!pedido
                    MuestraDatos
                Else
                    limpiaObjetos
                End If
            End If
        Else
            limpiaObjetos
            txtReferenciaCte.SetFocus
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Change()
    txtEstilo = ""
    txtCorrida = ""
    txtComb = ""
    txtEstiloCte = ""
    txtPedCte = ""
    txtTiendaCte = ""
    
    DeshabilitaPuntos
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            If Trim(txtCliente) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": txtProducto = "": txtCliente.SetFocus: Exit Sub
            varProductoAyuda = 0
            varAyudaCteProducto = Val(txtCliente)
            frmAyudaProductos.Show 1
'            varAyudaCatalogo = "Productos"
'            frmAyudaCatalogos.Show 1
'            txtProducto = varcveAyuda
            If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
        End If
        
        txtProducto_Validate True
        If Trim(txtProducto) <> "" Then If chkPrepack Then btnEnviar.SetFocus Else txtValidaTotPrs.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProducto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsEquiv As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsEquiv = New ADODB.Recordset
    
'    rs.Open "select p.cveproducto, p.liberado, p.descontinuado, e.cveestilo, e.estilo, c.cvecorrida, c.corrida, com.cvecombinacion, com.combinacion, m.cvemarca, m.marca " & _
'        "from productos p " & _
'        "inner join estilos e on p.estilo = e.cveestilo " & _
'        "inner join corridas c on p.corrida = c.cvecorrida " & _
'        "inner join combinaciones com on p.combinacion = com.cvecombinacion " & _
'        "inner join marcas m on p.marca = m.cveMarca " & _
'        "where p.cveProducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    rs.Open "select p.cveproducto, p.consumosliberados, p.descontinuado, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca, p.cliente " & _
        "from productos p " & _
        "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
        "where p.cveProducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        ' valido el estatus del producto
        If rs!consumosliberados <> 1 Then MsgBox "Producto no liberado para su producción. ", vbCritical, "Mensaje": txtProducto = "": txtProducto.SetFocus: Exit Sub
        If rs!descontinuado = 1 Then MsgBox "Producto descontinuado por lo que no se permite su producción.", vbCritical, "Mensaje": txtProducto = "": txtProducto.SetFocus: Exit Sub
        
        If rs!cliente > 0 Then
            If rs!cliente <> Val(txtCliente) Then
                MsgBox "Producto no pertenece al cliente del pedido. Proceso cancelado", vbCritical, "Mensaje"
                txtProducto = ""
                Exit Sub
            End If
        End If
        
        txtProducto = rs!Cveproducto
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        txtComb = rs!cvecombinacion
        lblComb = rs!Combinacion
        txtMarca = rs!cvemarca
        lblMarca = rs!marca
        
        rsEquiv.Open "select * from EquivalenciaEstilosCtes where cliente = " & Val(txtCliente) & " and estilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
        If rsEquiv.RecordCount > 0 Then
            txtEstiloCte = rsEquiv!estilocte
        End If
        rsEquiv.Close

        rsEquiv.Open "select * from EquivalenciasCombCtes where cliente = " & Val(txtCliente) & " and combinacion = " & Val(txtComb), de.cn, adOpenKeyset, adLockReadOnly
        If rsEquiv.RecordCount > 0 Then
            txtCombCte = rs!combCte
        End If
        
        ActivaPuntos
    Else
        MsgBox "No existe producto con la clave indicada", vbCritical, "Mensaje"
        txtProducto = ""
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
    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
            
            varAyudaCatalogo = "RazonSocial"
            varAyudaFiltro = Val(txtCliente)
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If
        
        txtRazonSocial_Validate True
        If Trim(txtRazonSocial) <> "" Then txtObservaciones.SetFocus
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
    Dim rsValida As ADODB.Recordset
    Set rsValida = New ADODB.Recordset
    
    rs.Open "select * from razonessociales where cliente = " & Val(txtCliente) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!baja = 1 Then MsgBox "Razón social dada de baja, captura de pedido no permitida.", vbCritical, "Mensaje": txtRazonSocial = "": Exit Sub
        
        lblRazonSocial = rs!RazonSocial
    Else
        MsgBox "No existe registro con los parámetros indicados", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    
    If Trim(txtReferenciaCte.Text) <> "" Then
        rsValida.Open "Select * from encpedidos where referenciacte = '" & txtReferenciaCte & "'", de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount > 0 Then MsgBox "Ya existe un numero de referencia ya ha sido capturado", vbCritical
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtReferenciaCte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dtpFPedido.SetFocus: Exit Sub
End Sub

Private Sub txtRenACancelar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnCancelaRen.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtTiendaCte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then MandaEnfoquePunto: Exit Sub
    
    'ValidaSoloEntero KeyAscii
End Sub

Private Sub txtValidaTotPrs_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then MandaEnfoquePunto
End Sub
