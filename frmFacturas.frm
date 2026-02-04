VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmFacturas 
   BackColor       =   &H00BF6624&
   Caption         =   "Facturación"
   ClientHeight    =   9735
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9735
   ScaleWidth      =   20370
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnAcumulado 
      BackColor       =   &H00FF8080&
      Caption         =   "Renglón Concentrado"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   17700
      Style           =   1  'Graphical
      TabIndex        =   144
      Top             =   8700
      Width           =   1755
   End
   Begin VB.CommandButton btnIndividual 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Renglón Individual"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   17700
      Style           =   1  'Graphical
      TabIndex        =   143
      Top             =   8250
      Width           =   1755
   End
   Begin VB.TextBox txtSalida 
      Height          =   285
      Left            =   10350
      TabIndex        =   140
      Top             =   3000
      Visible         =   0   'False
      Width           =   1290
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFC0C0&
      Caption         =   "Buscar Salida"
      CausesValidation=   0   'False
      Height          =   315
      Left            =   10350
      Style           =   1  'Graphical
      TabIndex        =   139
      Top             =   2625
      Visible         =   0   'False
      Width           =   1290
   End
   Begin VB.Frame Frame7 
      BackColor       =   &H8000000D&
      Caption         =   "V 4.0"
      ForeColor       =   &H8000000E&
      Height          =   2565
      Left            =   17400
      TabIndex        =   129
      Top             =   675
      Width           =   2715
      Begin VB.ComboBox cboPeriodicidad 
         Height          =   315
         Left            =   75
         TabIndex        =   131
         Text            =   "cboMetodoPago"
         Top             =   1050
         Width           =   2580
      End
      Begin VB.ComboBox cboMeses 
         Height          =   315
         Left            =   75
         TabIndex        =   130
         Text            =   "cboMetodoPago"
         Top             =   465
         Width           =   2595
      End
      Begin VB.Label Label41 
         BackColor       =   &H0000C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Periodicidad"
         Height          =   255
         Left            =   75
         TabIndex        =   135
         Top             =   825
         Width           =   2580
      End
      Begin VB.Label Label42 
         BackColor       =   &H0000C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Meses:"
         Height          =   255
         Left            =   75
         TabIndex        =   134
         Top             =   225
         Width           =   2580
      End
      Begin VB.Label Label43 
         BackColor       =   &H0000C0C0&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Reg. Fiscal Cliente"
         Height          =   255
         Left            =   75
         TabIndex        =   133
         Top             =   1425
         Width           =   1575
      End
      Begin VB.Label lblRegimenFiscalReceptor 
         BorderStyle     =   1  'Fixed Single
         Height          =   300
         Left            =   75
         TabIndex        =   132
         Top             =   1680
         Width           =   1575
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3300
      Left            =   120
      TabIndex        =   125
      Top             =   4710
      Width           =   20055
      _ExtentX        =   35375
      _ExtentY        =   5821
      _Version        =   393216
      Tabs            =   2
      TabHeight       =   520
      TabCaption(0)   =   "Renglones Individuales"
      TabPicture(0)   =   "frmFacturas.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "sprDet"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "Renglones Concentrados"
      TabPicture(1)   =   "frmFacturas.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "sprDetAcum"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin FPSpreadADO.fpSpread sprDet 
         Height          =   2790
         Left            =   240
         TabIndex        =   126
         Top             =   375
         Width           =   19425
         _Version        =   524288
         _ExtentX        =   34264
         _ExtentY        =   4921
         _StockProps     =   64
         AllowDragDrop   =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxCols         =   17
         MaxRows         =   1
         SpreadDesigner  =   "frmFacturas.frx":0038
      End
      Begin FPSpreadADO.fpSpread sprDetAcum 
         Height          =   2640
         Left            =   -74850
         TabIndex        =   127
         Top             =   600
         Width           =   19725
         _Version        =   524288
         _ExtentX        =   34793
         _ExtentY        =   4657
         _StockProps     =   64
         AllowDragDrop   =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MaxCols         =   17
         MaxRows         =   1
         SpreadDesigner  =   "frmFacturas.frx":0904
      End
   End
   Begin VB.TextBox txtVendedor 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1050
      MaxLength       =   15
      TabIndex        =   120
      Top             =   2250
      Width           =   855
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2445
      MaskColor       =   &H80000013&
      Picture         =   "frmFacturas.frx":11D8
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   150
      Picture         =   "frmFacturas.frx":1AA2
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   915
      Picture         =   "frmFacturas.frx":236C
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1680
      MaskColor       =   &H80000013&
      Picture         =   "frmFacturas.frx":2C36
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7125
      Picture         =   "frmFacturas.frx":3500
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   8700
      Width           =   735
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Clave prducto SAT"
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
      Height          =   555
      Left            =   7425
      TabIndex        =   117
      Top             =   2625
      Width           =   2595
      Begin VB.OptionButton optEspecificaSAT 
         BackColor       =   &H00BF6624&
         Caption         =   "Específica"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   12
         Top             =   225
         Value           =   -1  'True
         Width           =   1185
      End
      Begin VB.OptionButton optGeneralSAT 
         BackColor       =   &H00BF6624&
         Caption         =   "General"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1575
         TabIndex        =   13
         Top             =   225
         Width           =   915
      End
   End
   Begin VB.ComboBox cboAlmacen 
      Height          =   315
      Left            =   8190
      TabIndex        =   14
      Top             =   2250
      Width           =   3015
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Lista de precios"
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
      Height          =   555
      Left            =   120
      TabIndex        =   115
      Top             =   2635
      Width           =   2595
      Begin VB.OptionButton optLPreciosGeneral 
         BackColor       =   &H00BF6624&
         Caption         =   "General"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1500
         TabIndex        =   9
         Top             =   210
         Width           =   975
      End
      Begin VB.OptionButton optLPreciosPorCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Por cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   8
         Top             =   225
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   5550
      MaskColor       =   &H8000000D&
      Picture         =   "frmFacturas.frx":3A1B
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Imprimir"
      Top             =   8700
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   3280
      Picture         =   "frmFacturas.frx":42E5
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   8700
      Width           =   735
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
      Enabled         =   0   'False
      Height          =   280
      Left            =   15000
      TabIndex        =   37
      Top             =   8880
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
      Left            =   15615
      TabIndex        =   108
      Top             =   8580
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
      Left            =   15000
      TabIndex        =   36
      Top             =   8280
      Width           =   600
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Height          =   1500
      Left            =   120
      TabIndex        =   83
      Top             =   690
      Width           =   10890
      Begin VB.TextBox txtRazonSocial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         TabIndex        =   7
         Top             =   500
         Width           =   540
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   900
         TabIndex        =   6
         Top             =   150
         Width           =   915
      End
      Begin VB.Label lblCP 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   10020
         TabIndex        =   107
         Top             =   1035
         Width           =   735
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "CP:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   9660
         TabIndex        =   106
         Top             =   1020
         Width           =   315
      End
      Begin VB.Label lblPais 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   9060
         TabIndex        =   105
         Top             =   1280
         Width           =   1875
      End
      Begin VB.Label Label39 
         BackStyle       =   0  'Transparent
         Caption         =   "País:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   8580
         TabIndex        =   104
         Top             =   1260
         Width           =   435
      End
      Begin VB.Label lblEstado 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   5520
         TabIndex        =   103
         Top             =   1280
         Width           =   2715
      End
      Begin VB.Label Label37 
         BackStyle       =   0  'Transparent
         Caption         =   "Edo.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   5040
         TabIndex        =   102
         Top             =   1260
         Width           =   435
      End
      Begin VB.Label lblCiudad 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   840
         TabIndex        =   101
         Top             =   1280
         Width           =   4155
      End
      Begin VB.Label Label35 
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
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   120
         TabIndex        =   100
         Top             =   1260
         Width           =   675
      End
      Begin VB.Label lblLocalidad 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   6360
         TabIndex        =   99
         Top             =   1035
         Width           =   3255
      End
      Begin VB.Label Label33 
         BackStyle       =   0  'Transparent
         Caption         =   "Localidad:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   225
         Left            =   5400
         TabIndex        =   98
         Top             =   1020
         Width           =   915
      End
      Begin VB.Label lblColonia 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   900
         TabIndex        =   97
         Top             =   1040
         Width           =   4455
      End
      Begin VB.Label Label31 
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
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   120
         TabIndex        =   96
         Top             =   1020
         Width           =   735
      End
      Begin VB.Label lblExt 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   6840
         TabIndex        =   95
         Top             =   800
         Width           =   1335
      End
      Begin VB.Label Label29 
         BackStyle       =   0  'Transparent
         Caption         =   "Ext.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   6420
         TabIndex        =   94
         Top             =   780
         Width           =   375
      End
      Begin VB.Label lblInt 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   8640
         TabIndex        =   93
         Top             =   795
         Width           =   1455
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Int.:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   8220
         TabIndex        =   92
         Top             =   780
         Width           =   315
      End
      Begin VB.Label lblCalle 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   660
         TabIndex        =   91
         Top             =   800
         Width           =   5715
      End
      Begin VB.Label Label25 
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
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   120
         TabIndex        =   90
         Top             =   780
         Width           =   495
      End
      Begin VB.Label lblRFC 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   8325
         TabIndex        =   89
         Top             =   550
         Width           =   2235
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "RFC:"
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
         Left            =   7725
         TabIndex        =   88
         Top             =   540
         Width           =   495
      End
      Begin VB.Label lblCliente 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1860
         TabIndex        =   87
         Top             =   240
         Width           =   5835
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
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
         Left            =   120
         TabIndex        =   86
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblRazonSocial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1905
         TabIndex        =   85
         Top             =   550
         Width           =   5760
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Razón social:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   220
         Left            =   120
         TabIndex        =   84
         Top             =   540
         Width           =   1215
      End
   End
   Begin VB.Frame fraDatosFE 
      BackColor       =   &H00BF6624&
      Caption         =   "Factura electrónica"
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
      Height          =   2550
      Left            =   12075
      TabIndex        =   79
      Top             =   675
      Visible         =   0   'False
      Width           =   5310
      Begin VB.TextBox txtTipoCambio 
         Height          =   315
         Left            =   4020
         MaxLength       =   15
         TabIndex        =   44
         Top             =   2175
         Width           =   1035
      End
      Begin VB.ComboBox cboCondicion 
         Height          =   315
         Left            =   1725
         TabIndex        =   38
         Top             =   300
         Width           =   2535
      End
      Begin VB.ComboBox cboFormaPago 
         Height          =   315
         Left            =   1350
         TabIndex        =   40
         Top             =   1040
         Width           =   3255
      End
      Begin VB.ComboBox cboUso 
         Height          =   315
         ItemData        =   "frmFacturas.frx":4BAF
         Left            =   1050
         List            =   "frmFacturas.frx":4BB1
         TabIndex        =   42
         Text            =   "Combo1"
         Top             =   1765
         Width           =   3540
      End
      Begin VB.ComboBox cboMonedas 
         Height          =   315
         Left            =   855
         TabIndex        =   43
         Top             =   2155
         Width           =   1875
      End
      Begin VB.TextBox txtCtaBancaria 
         Height          =   315
         Left            =   1370
         MaxLength       =   15
         TabIndex        =   41
         Top             =   1390
         Width           =   1035
      End
      Begin VB.ComboBox cboMetodoPago 
         Height          =   315
         Left            =   1380
         TabIndex        =   39
         Top             =   675
         Width           =   3135
      End
      Begin VB.Label Label34 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de cambio:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2775
         TabIndex        =   113
         Top             =   2220
         Width           =   1215
      End
      Begin VB.Label Label32 
         BackStyle       =   0  'Transparent
         Caption         =   "Forma de pago:"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   120
         TabIndex        =   112
         Top             =   1080
         Width           =   1185
      End
      Begin VB.Label Label30 
         BackStyle       =   0  'Transparent
         Caption         =   "Uso CFDI:"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   120
         TabIndex        =   111
         Top             =   1800
         Width           =   900
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Moneda:"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   120
         TabIndex        =   110
         Top             =   2190
         Width           =   675
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Condiciones de pago:"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   120
         TabIndex        =   82
         Top             =   375
         Width           =   1635
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Cta. bancaria:"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   120
         TabIndex        =   81
         Top             =   1435
         Width           =   1065
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Metodo de pago:"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   120
         TabIndex        =   80
         Top             =   735
         Width           =   1275
      End
   End
   Begin VB.Frame fraNacionalExp 
      BackColor       =   &H00BF6624&
      Height          =   555
      Left            =   5670
      TabIndex        =   78
      Top             =   75
      Visible         =   0   'False
      Width           =   2595
      Begin VB.OptionButton optExportacion 
         BackColor       =   &H00BF6624&
         Caption         =   "Exportación"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1260
         TabIndex        =   5
         Top             =   210
         Width           =   1215
      End
      Begin VB.OptionButton optNacional 
         BackColor       =   &H00BF6624&
         Caption         =   "Nacional"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   4
         Top             =   210
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma"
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
      Height          =   555
      Left            =   2775
      TabIndex        =   77
      Top             =   2625
      Width           =   4545
      Begin VB.OptionButton OptPormedia 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Media"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2925
         TabIndex        =   138
         Top             =   225
         Width           =   1035
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   10
         Top             =   225
         Value           =   -1  'True
         Width           =   915
      End
      Begin VB.OptionButton optPorPares 
         BackColor       =   &H00BF6624&
         Caption         =   "Por pares"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1425
         TabIndex        =   11
         Top             =   225
         Width           =   1035
      End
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
      Left            =   15615
      TabIndex        =   73
      Top             =   9180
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
      Left            =   15615
      TabIndex        =   71
      Top             =   8880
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
      Left            =   15615
      TabIndex        =   69
      Top             =   8280
      Width           =   1500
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
      Left            =   15615
      TabIndex        =   67
      Top             =   7980
      Width           =   1500
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   645
      Left            =   120
      TabIndex        =   65
      Top             =   0
      Width           =   3255
      Begin VB.ComboBox cboSeries 
         Height          =   315
         Left            =   1980
         TabIndex        =   2
         Top             =   225
         Width           =   1095
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   0
         Top             =   255
         Width           =   495
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   720
         TabIndex        =   1
         Top             =   255
         Width           =   495
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Serie:"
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
         Left            =   1320
         TabIndex        =   66
         Top             =   225
         Width           =   615
      End
   End
   Begin VB.TextBox txtFactura 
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
      Height          =   315
      Left            =   4230
      TabIndex        =   3
      Top             =   240
      Width           =   1275
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   540
      Left            =   1530
      MaxLength       =   256
      MultiLine       =   -1  'True
      TabIndex        =   25
      Top             =   8040
      Width           =   8415
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   735
      Left            =   6315
      Picture         =   "frmFacturas.frx":4BB3
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   8700
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4035
      Picture         =   "frmFacturas.frx":503C
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   8700
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4800
      Picture         =   "frmFacturas.frx":5499
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8700
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Detalle de renglón"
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
      Height          =   1440
      Left            =   150
      TabIndex        =   45
      Top             =   3240
      Width           =   19965
      Begin VB.CommandButton btnBus 
         BackColor       =   &H00FFC0C0&
         Caption         =   "Buscar"
         Height          =   315
         Left            =   1725
         Style           =   1  'Graphical
         TabIndex        =   128
         Top             =   300
         Width           =   765
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4950
         MaxLength       =   15
         TabIndex        =   123
         Top             =   300
         Width           =   630
      End
      Begin VB.TextBox txtPedido 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2925
         MaxLength       =   15
         TabIndex        =   121
         Top             =   300
         Width           =   1230
      End
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6075
         MaxLength       =   15
         TabIndex        =   16
         Top             =   300
         Width           =   930
      End
      Begin VB.CommandButton btnConsultaInvt 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Inventario"
         CausesValidation=   0   'False
         Height          =   960
         Left            =   17175
         Picture         =   "frmFacturas.frx":5A84
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   180
         Width           =   885
      End
      Begin VB.TextBox txtObsRen 
         Height          =   315
         Left            =   510
         MaxLength       =   150
         TabIndex        =   20
         Top             =   720
         Width           =   6015
      End
      Begin VB.TextBox txtCant 
         Alignment       =   2  'Center
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#,##0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
         Height          =   315
         Left            =   7500
         MaxLength       =   6
         TabIndex        =   21
         Top             =   720
         Width           =   735
      End
      Begin VB.TextBox txtPU 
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
         Height          =   315
         Left            =   8760
         MaxLength       =   10
         TabIndex        =   22
         Top             =   720
         Width           =   855
      End
      Begin VB.CommandButton btnAgregaRen 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   960
         Left            =   18075
         Picture         =   "frmFacturas.frx":5EE1
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   180
         Width           =   1275
      End
      Begin VB.TextBox txtComb 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   11925
         MaxLength       =   4
         TabIndex        =   19
         Top             =   300
         Width           =   555
      End
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   9675
         MaxLength       =   3
         TabIndex        =   18
         Top             =   300
         Width           =   495
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   7425
         MaxLength       =   15
         TabIndex        =   17
         Top             =   300
         Width           =   705
      End
      Begin VB.TextBox txtLote 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   525
         MaxLength       =   15
         TabIndex        =   15
         Text            =   "209999"
         Top             =   300
         Width           =   1155
      End
      Begin VB.Label lblEquivalente 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H0000FFFF&
         Height          =   255
         Left            =   1575
         TabIndex        =   142
         Top             =   1125
         Width           =   7410
      End
      Begin VB.Label Label45 
         BackStyle       =   0  'Transparent
         Caption         =   "Prod. Equivalente:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   141
         Top             =   1125
         Width           =   1410
      End
      Begin VB.Label lblExis 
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
         ForeColor       =   &H00FFC0C0&
         Height          =   255
         Left            =   16200
         TabIndex        =   137
         Top             =   300
         Width           =   795
      End
      Begin VB.Label Label44 
         BackStyle       =   0  'Transparent
         Caption         =   "Existencia:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   15225
         TabIndex        =   136
         Top             =   300
         Width           =   795
      End
      Begin VB.Label Label40 
         BackStyle       =   0  'Transparent
         Caption         =   "Ren.Ped.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   4200
         TabIndex        =   124
         Top             =   360
         Width           =   735
      End
      Begin VB.Label Label38 
         BackStyle       =   0  'Transparent
         Caption         =   "Ped.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2550
         TabIndex        =   122
         Top             =   360
         Width           =   360
      End
      Begin VB.Label Label26 
         BackStyle       =   0  'Transparent
         Caption         =   "Est.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   7050
         TabIndex        =   118
         Top             =   375
         Width           =   360
      End
      Begin VB.Label Label36 
         BackStyle       =   0  'Transparent
         Caption         =   "Prod."
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   5625
         TabIndex        =   114
         Top             =   300
         Width           =   435
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Obs. Ren.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   90
         TabIndex        =   75
         Top             =   765
         Width           =   735
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Cant."
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   7080
         TabIndex        =   55
         Top             =   760
         Width           =   375
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackColor       =   &H8000000C&
         BackStyle       =   0  'Transparent
         Caption         =   "Importe"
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
         Left            =   10380
         TabIndex        =   54
         Top             =   760
         Width           =   915
      End
      Begin VB.Label lblImporte 
         Alignment       =   2  'Center
         BackColor       =   &H8000000C&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   11325
         TabIndex        =   53
         Top             =   765
         Width           =   1455
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "PU"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   8460
         TabIndex        =   52
         Top             =   760
         Width           =   255
      End
      Begin VB.Label lblComb 
         BackColor       =   &H8000000A&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   12525
         TabIndex        =   51
         Top             =   360
         Width           =   2475
      End
      Begin VB.Label lblDescComb 
         BackStyle       =   0  'Transparent
         Caption         =   "Comb.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   11325
         TabIndex        =   50
         Top             =   360
         Width           =   495
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackColor       =   &H8000000A&
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   10275
         TabIndex        =   49
         Top             =   375
         Width           =   915
      End
      Begin VB.Label lblDescCorrida 
         BackStyle       =   0  'Transparent
         Caption         =   "Corr.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   9300
         TabIndex        =   48
         Top             =   360
         Width           =   390
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   8175
         TabIndex        =   47
         Top             =   375
         Width           =   1110
      End
      Begin VB.Label lblLote 
         BackStyle       =   0  'Transparent
         Caption         =   "Lote Media:"
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   90
         TabIndex        =   46
         Top             =   210
         Width           =   435
      End
   End
   Begin VB.Label lblVendedor 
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
      Left            =   2025
      TabIndex        =   119
      Top             =   2325
      Width           =   4905
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacén:"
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
      Left            =   7350
      TabIndex        =   116
      Top             =   2310
      Width           =   870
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
      Left            =   13740
      TabIndex        =   109
      Top             =   8640
      Width           =   1575
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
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
      Left            =   120
      TabIndex        =   76
      Top             =   2325
      Width           =   855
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
      Left            =   13740
      TabIndex        =   74
      Top             =   9240
      Width           =   555
   End
   Begin VB.Label Label15 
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
      Left            =   13740
      TabIndex        =   72
      Top             =   8940
      Width           =   555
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
      Left            =   13740
      TabIndex        =   70
      Top             =   8340
      Width           =   1275
   End
   Begin VB.Label Label6 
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
      Left            =   13740
      TabIndex        =   68
      Top             =   8040
      Width           =   855
   End
   Begin VB.Label Label1 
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
      Height          =   255
      Left            =   3510
      TabIndex        =   64
      Top             =   240
      Width           =   735
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10215
      TabIndex        =   63
      Top             =   60
      Width           =   555
   End
   Begin VB.Label lblFecha 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10815
      TabIndex        =   62
      Top             =   60
      Width           =   2730
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "NUEVO"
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
      Height          =   315
      Left            =   13140
      TabIndex        =   61
      Top             =   120
      Width           =   1875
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
      Left            =   10875
      TabIndex        =   60
      Top             =   300
      Width           =   2655
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10215
      TabIndex        =   59
      Top             =   360
      Width           =   555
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
      Height          =   255
      Left            =   180
      TabIndex        =   58
      Top             =   8100
      Width           =   1305
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Tot. Prs.:"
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
      Left            =   10020
      TabIndex        =   57
      Top             =   8100
      Width           =   855
   End
   Begin VB.Label lblTotalCant 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10860
      TabIndex        =   56
      Top             =   8100
      Width           =   1395
   End
End
Attribute VB_Name = "frmFacturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset

Private Sub LlenaAlmacenes()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

    rs.Open "select * from almacenes where tipo = 'PT' order by predeterminado desc,cveAlmacen", de.cn, adOpenKeyset, adLockReadOnly

    With cboAlmacen
        .Clear
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                .AddItem rs!almacen
                .ItemData(.NewIndex) = rs!cvealmacen
                rs.MoveNext
            Loop

            .ListIndex = 0
        End If
    End With
End Sub

Private Sub BuscaProducto()
    ' SOLO RECUPERO LOS DATOS DEL PRODUCTO
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select p.cveproducto, e.cveestilo, e.estilo, c.cvecorrida, c.corrida, co.cvecombinacion, co.combinacion,isnull((select descripcioncliente from equivalenciasprodcli where producto=p.cveproducto and cliente=" & txtCliente & "),'') as equivalencia " & _
        "from productos p " & _
        "inner join estilos e on p.estilo = e.cveestilo " & _
        "inner join corridas c on p.corrida = c.cvecorrida " & _
        "inner join combinaciones co on p.combinacion = co.cvecombinacion " & _
        "where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        txtComb = rs!cvecombinacion
        lblComb = rs!Combinacion
        lblEquivalente = rs!equivalencia
    Else
        MsgBox "No se localiza el lote. Verifique los datos. ¡¡ Proceso cancelado !!", vbCritical, "Mensaje"
        txtLote = ""
        Exit Sub
    End If

End Sub

Private Sub BuscaPU()
    If Val(Format(txtPU, "#0.00")) <> 0 Then Exit Sub
    
    If Trim(txtProducto) = "" Then Exit Sub

    ' busco el precio unitario
    Dim rsPU As ADODB.Recordset
    Set rsPU = New ADODB.Recordset
    
    If optLPreciosPorCte Then
        If Trim(txtCliente) = "" Then Exit Sub
        rsPU.Open "select * from ListaPreciosPTPorCte where cliente = " & Val(txtCliente) & " and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    Else
        rsPU.Open "select * from ListaPreciosPTPorCte where cliente = 0 and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    End If
    
    If rsPU.RecordCount > 0 Then
        If optA Then txtPU = rsPU!precioA
        If optB Then txtPU = rsPU!precioB
    End If
End Sub


Private Sub LlenaCondicionesPago()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    With cboCondicion
        .Clear
        rs.Open "select * from CondicionesPagoCFDI", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                .AddItem rs!condicionpago
                rs.MoveNext
            Loop
            .Text = "CREDITO"
        End If
    End With
End Sub

Private Sub LlenaUsoCFDI()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    With cboUso
        .Clear
        rs.Open "select * from usocfdi order by cveUsoCFDI", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                .AddItem rs!cveUsoCFDI + "    " + rs!UsoCFDI
                rs.MoveNext
            Loop
            .Text = "G01    Adquisición de mercancias"
        End If
    End With
End Sub

Private Sub LlenaMetodoPago()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    With cboMetodoPago
        .Clear
        rs.Open "select * from metodoPago order by cvemetodopag", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                .AddItem rs!cveMetodoPag + "    " + rs!MetodoPag
                rs.MoveNext
            Loop
            
            .Text = "PPD    Pago en parcialidades o diferido"
        End If
    End With
End Sub

Private Sub LlenaFormaPago()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    With cboFormaPago
        .Clear
        rs.Open "select * from formasPago order by cveformapag", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            Do While Not rs.EOF
                .AddItem rs!cveFormaPag + "    " + rs!FormaPag
                rs.MoveNext
            Loop
            .Text = "03    Transferencia electrónica de fondos"
        End If
    End With
End Sub

Private Sub MuestraRazonSocial()
    Dim i As Integer

    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
    If Trim(txtRazonSocial) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select rz.*, cd.ciudad as descciudad, e.*, p.*, fp.cveformapag, fp.formapag " & _
        "from RazonesSociales rz " & _
        "inner join Ciudades cd on rz.Ciudad = cd.cveCiudad " & _
        "inner join estados e on cd.Estado = e.cveEstado " & _
        "inner join Paises p on e.Pais = p.cvePais " & _
        "left join formaspago fp on rz.formapago = fp.cveformapag " & _
        "Where rz.Cliente = " & Val(txtCliente) & " And rz.cveRazonSocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        If rs!baja = 1 Then MsgBox "Razón social dada de baja, captura de factura no permitida.", vbCritical, "Mensaje": txtRazonSocial = "": Exit Sub
        
        lblRazonSocial = rs!RazonSocial
        lblRFC = rs!rfc
        lblCalle = rs!calle
        lblExt = rs!exterior
        lblInt = rs!Interior
        lblColonia = rs!colonia
        lblCP = rs!CP
        lblLocalidad = rs!Localidad
        lblCiudad = rs!descciudad
        lblEstado = rs!estado
        lblPais = rs!pais
        txtCtaBancaria = rs!ctabancaria
        cboFormaPago = rs!cveFormaPag & "     " & rs!FormaPag
        If IsNull(rs!regimenfiscalreceptor) Then lblRegimenFiscalReceptor = "" Else lblRegimenFiscalReceptor = rs!regimenfiscalreceptor
        
'        With cboMetodoPago
'            For I = 0 To .ListCount - 1
'                If .ItemData(I) = rs!metodopago Then
'                   .ListIndex = I
'                   Exit For
'                End If
'            Next I
'        End With
    Else
        MsgBox "No se localiza razón social con la clave indicada", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
End Sub

Private Sub LimpiaRazonSocial()
    lblRazonSocial = ""
    lblRFC = ""
    lblCalle = ""
    lblExt = ""
    lblInt = ""
    lblColonia = ""
    lblLocalidad = ""
    lblCP = ""
    lblCiudad = ""
    lblEstado = ""
    lblPais = ""
    txtCtaBancaria = ""
End Sub

'Private Sub LlenaMetodoPago()
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    Dim I
'
'    rs.Open "select * from metodopago", De.cn, adOpenKeyset, adLockReadOnly
'
'    With cboMetodoPago
'        .Clear
'        If rs.RecordCount > 0 Then
'            rs.MoveFirst
'            Do While Not rs.EOF
'                .AddItem rs!metodo
'                .ItemData(.NewIndex) = rs!cvemetodo
'                rs.MoveNext
'            Loop
'
'            .ListIndex = 0
'        End If
'    End With
'End Sub

Private Sub MuestraDatos()
    If Trim(txtFactura) = "" Then Exit Sub

    Dim rsEnc As ADODB.Recordset
    Dim rsDet As ADODB.Recordset
    Dim varTipo As String
    Dim i As Integer
    Dim r As Integer
    Dim rs As ADODB.Recordset
    
    Set rsEnc = New ADODB.Recordset
    Set rsDet = New ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If optA = False And optB = False Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

    If optA Then varTipo = "A"
    If optB Then varTipo = "B"

    rsEnc.Open "select e.*, c.cvecliente, c.cliente, rz.cverazonsocial, rz.rfc, rz.razonsocial, rz.calle, rz.exterior, rz.interior, rz.colonia, rz.localidad, cd.ciudad, edo.estado, p.pais, v.cvevendedor, v.vendedor,e.salida " & _
        "from EncFacturas e " & _
        "inner join clientes c on e.Cliente = c.cvecliente " & _
        "inner join razonessociales rz on e.cliente = rz.cliente and e.razonsocial = rz.cverazonsocial " & _
        "inner join ciudades cd on rz.ciudad = cd.cveciudad " & _
        "inner join estados edo on cd.estado = edo.cveestado " & _
        "inner join paises p on edo.pais = p.cvepais " & _
        "inner join vendedores v on e.vendedor = v.cvevendedor " & _
        "where numfactura = " & Val(txtFactura) & " and tipo = '" & varTipo & "' and serie = '" & cboSeries.Text & "'", de.cn, adOpenKeyset, adLockReadOnly

    If rsEnc.RecordCount > 0 Then
        lblIndica = "CONSULTA"

'        txtFactura = rsEnc!numfactura
'        If rsEnc!TIPO = "A" Then optA.Value = True
'        If rsEnc!TIPO = "B" Then optB.Value = True
'        cboSeries.Text = rsEnc!serie

        If rsEnc!Estatus = "A" Then lblEstatus = "ACTIVA": lblEstatus.ForeColor = vbWhite
        If rsEnc!Estatus = "C" Then lblEstatus = "CANCELADA": lblEstatus.ForeColor = vbRed

        lblFecha = rsEnc!Fecalta

        If IsNull(rsEnc!Salida) Then txtSalida = 0 Else txtSalida = rsEnc!Salida
        txtCliente = rsEnc!cvecliente
        lblCliente = rsEnc!cliente

        'If rsEnc!razonsocial > 0 Then
            txtRazonSocial = rsEnc!CveRazonSocial
        '    MuestraRazonSocial
        'Else
            lblRFC = rsEnc!rfc
            lblRazonSocial = rsEnc!RazonSocial
            lblCalle = rsEnc!calle
            lblExt = rsEnc!exterior
            lblInt = rsEnc!Interior
            lblColonia = rsEnc!colonia
            lblLocalidad = rsEnc!Localidad
            lblCiudad = rsEnc!ciudad
            lblEstado = rsEnc!estado
            lblPais = rsEnc!pais
        'End If

        txtPorcentajeDesc = rsEnc!porcentajedesc

        With cboMonedas
            For i = 0 To .ListCount - 1
                If .ItemData(i) = rsEnc!Moneda Then
                   .ListIndex = i
                   Exit For
                End If
            Next i
        End With

        If rsEnc!tipo = "A" Then
'            fraDatosFE.Visible = True
'            With cboMetodoPago
'                For I = 0 To .ListCount - 1
'                    If .ItemData(I) = rsEnc!metodopago Then
'                       .ListIndex = I
'                       Exit For
'                    End If
'                Next I
'            End With

            rs.Open "Select d.folio, d.serie, fp.cveformapag, fp.formapag, mp.cvemetodopag, mp.metodopag, u.cveusocfdi, u.usocfdi, d.condicion " & _
                "from documentos d " & _
                "inner join formaspago fp on d.formadepago = fp.cveformapag " & _
                "inner join metodopago mp on d.metododepago = mp.cvemetodopag  " & _
                "inner join usoCFDI u on d.usocfdi = u.cveusocfdi " & _
                "where d.folio = " & Val(txtFactura) & " and serie = '" & cboSeries.Text & "'", de.cn, adOpenKeyset, adLockReadOnly
            
            If rs.RecordCount > 0 Then
                cboFormaPago = rs!cveFormaPag & "     " & rs!FormaPag
                cboUso = rs!cveUsoCFDI & "   " & rs!UsoCFDI
                cboMetodoPago = rs!cveMetodoPag & "   " & rs!MetodoPag
                cboCondicion = rs!Condicion
            Else
                'MsgBox "Error al localizar la REGISTRO EN DOCUMENTOS CFDI para mostrar la información", vbCritical, "Mensaje"
                cboFormaPago = ""
                cboUso = ""
                cboMetodoPago = ""
                txtCtaBancaria = ""
                cboCondicion = ""
            End If
        Else
            fraDatosFE.Visible = False
        End If

        If rsEnc!Forma = "POR PARES" Then optPorPares.Value = 1
        If rsEnc!Forma = "POR LOTES" Then optPorLote.Value = 1
        If rsEnc!Forma = "POR MEDIA" Then OptPormedia.Value = 1

        With cboAlmacen
            For i = 0 To .ListCount - 1
                If .ItemData(i) = rsEnc!almacen Then
                   .ListIndex = i
                   Exit For
                End If
            Next i
        End With

'        With cboVendedores
'            For i = 0 To .ListCount - 1
'                If .ItemData(i) = rsEnc!vendedor Then
'                   .ListIndex = i
'                   Exit For
'                End If
'            Next i
'        End With
        txtVendedor = rsEnc!cvevendedor
        lblVendedor = rsEnc!vendedor
        
        txtObservaciones = rsEnc!OBServaciones
        
        optA.Enabled = False
        optB.Enabled = False
        optPorPares.Enabled = False
        optPorLote.Enabled = False
        cboAlmacen.Enabled = False
        optNacional.Enabled = False
        optExportacion.Enabled = False
        btnAgregaRen.Enabled = False
        'txtTipoCambio.Enabled = False
        txtVendedor.Enabled = False
        
        cboMetodoPago.Enabled = False
        cboCondicion.Enabled = False
        cboSeries.Enabled = False
        cboMonedas.Enabled = False
        cboMetodoPago.Enabled = False
        cboUso.Enabled = False
        cboFormaPago.Enabled = False
        txtCtaBancaria.Enabled = False
        'optUnaSolaExhibicion.Enabled = False
        'optParcialidades.Enabled = False
        
        ' muestro el detalle
'        rsDet.Open "select d.renglon, d.lote, d.estilo + '-' + convert(varchar(3), cc.cla_comb) as Estilo, cor.Cla_Corr, cor.Des_Corr, cc.cla_comb,  cc.cma_comb +'/' + cc.Cdu_Comb as DescComb, d.precio, d.cantidad, d.importe, d.Observaciones " & _
'            "from DetFacturas d " & _
'            "inner join corridas cor on d.Corrida = cor.Cla_Corr " & _
'            "inner join COMBINAC cc on d.estilo = cc.est_comb and d.Combinacion = cc.Cla_Comb " & _
'            "where numfactura = " & val(txtFactura) & " and tipo = '" & varTipo & "' and serie = '" & cboSeries.Text & "' " & _
'            "order by d.renglon ", De.cn, adOpenKeyset, adLockReadOnly

        'rsDet.Open "select d.renglon, d.lote, vwp.cveproducto, vwP.estilo, vwP.cveCorrida, vwPCorrida, vwP.cveCombinacion, vwP.Combinacion, d.precio, d.cantidad, d.importe, d.Observaciones, isnull(dd.descuento, 0) as descuento, isnull(dd.iva, 0) as iva, isnull(dd.cveProdServSAT, '') as cveProdServSAT, isnull(dd.cveUnidadSAT, '') as cveUnidadSAT " & _


        rsDet.Open "select d.renglon, d.pedido, d.lote, vwp.cveproducto, vwP.estilo, vwP.cveCorrida, vwP.Corrida, vwP.cveCombinacion, vwP.Combinacion, d.precio, d.cantidad, d.descuento, d.iva, d.importe, d.Observaciones, isnull(dd.cveProdServSAT, '') as cveProdServSAT, isnull(dd.cveUnidadSAT, '') as cveUnidadSAT, isnull(d.DescripcionCliente, '') as Equivalencia " & _
            "from DetFacturas d " & _
            "inner join vwProductos vwP on d.producto = vwP.cveproducto " & _
            "left join documentosdetalle dd on d.numfactura = dd.folio and d.serie = dd.serie and d.renglon = dd.renglon " & _
            "where d.numfactura = " & Val(txtFactura) & " and d.tipo = '" & varTipo & "' and d.serie = '" & cboSeries.Text & "' " & _
            "order by d.renglon ", de.cn, adOpenKeyset, adLockReadOnly
            
        If rsDet.RecordCount > 0 Then
            With sprDet
                .MaxRows = rsDet.RecordCount
                rsDet.MoveFirst
                r = 1
                Do While Not rsDet.EOF
                    .Row = r
                    .Col = 1: .Text = rsDet!renglon
                    .Col = 2: .Text = rsDet!pedido
                    .Col = 3: .Text = rsDet!LOTE
                    .Col = 4: .Text = rsDet!Cveproducto
                    .Col = 5: .Text = rsDet!Estilo
                    
                    .Col = 6: .Text = rsDet!Corrida
                    
                    .Col = 7: .Text = rsDet!Combinacion
                    .Col = 8: .Text = Trim(rsDet!OBServaciones)
                    .Col = 9: .Text = Format(rsDet!Cantidad, "#,##0")
                    .Col = 10: .Text = Format(rsDet!Precio, "#,##0.00")

                    .Col = 11: .Text = Format(rsDet!Importe, "#,##0.00")
                    .Col = 12: .Text = Format(rsDet!descuento, "#,##0.00")
                    .Col = 13: .Text = Format(rsDet!iva, "#,##0.00")
                    .Col = 14: .Text = rsDet!cveprodservsat
                    .Col = 15: .Text = rsDet!cveunidadsat
                    .Col = 17: .Text = rsDet!equivalencia
                
                    rsDet.MoveNext
                    r = r + 1
                Loop
            End With
        End If
'***********************aqui voy agregar para mostrar el grid acumulado
Dim rsDetAcum As New ADODB.Recordset
Set rsDetAcum = New ADODB.Recordset

rsDetAcum.Open "select d.renglon, d.pedido, d.lote, vwp.cveproducto, vwP.estilo, vwP.cveCorrida, vwP.Corrida, vwP.cveCombinacion, vwP.Combinacion, d.precio, d.cantidad, d.descuento, d.iva, d.importe, d.Observaciones, isnull(dd.cveProdServSAT, '') as cveProdServSAT, isnull(dd.cveUnidadSAT, '') as cveUnidadSAT,isnull(d.DescripcionCliente, '') as Equivalencia " & _
            "from DetFacturasacum d " & _
            "inner join vwProductos vwP on d.producto = vwP.cveproducto " & _
            "left join documentosdetalle dd on d.numfactura = dd.folio and d.serie = dd.serie and d.renglon = dd.renglon " & _
            "where d.numfactura = " & Val(txtFactura) & " and d.tipo = '" & varTipo & "' and d.serie = '" & cboSeries.Text & "' " & _
            "order by d.renglon ", de.cn, adOpenKeyset, adLockReadOnly
            SSTab1.TabCaption(1) = " Acumulados ( 0 )"
        If rsDetAcum.RecordCount > 0 Then
            With sprDetAcum
                .MaxRows = rsDetAcum.RecordCount
                rsDetAcum.MoveFirst
                r = 1
                Do While Not rsDetAcum.EOF
                    .Row = r
                    .Col = 1: .Text = rsDetAcum!renglon
                    .Col = 2: .Text = rsDetAcum!pedido
                    .Col = 3: .Text = rsDetAcum!LOTE
                    .Col = 4: .Text = rsDetAcum!Cveproducto
                    .Col = 5: .Text = rsDetAcum!Estilo
                    
                    .Col = 6: .Text = rsDetAcum!Corrida
                    
                    .Col = 7: .Text = rsDetAcum!Combinacion
                    .Col = 8: .Text = Trim(rsDetAcum!OBServaciones)
                    .Col = 9: .Text = Format(rsDetAcum!Cantidad, "#,##0")
                    .Col = 10: .Text = Format(rsDetAcum!Precio, "#,##0.00")

                    .Col = 11: .Text = Format(rsDetAcum!Importe, "#,##0.00")
                    .Col = 12: .Text = Format(rsDetAcum!descuento, "#,##0.00")
                    .Col = 13: .Text = Format(rsDetAcum!iva, "#,##0.00")
                    .Col = 14: .Text = rsDetAcum!cveprodservsat
                    .Col = 15: .Text = rsDetAcum!cveunidadsat
                    .Col = 17: .Text = rsDetAcum!equivalencia
                
                    rsDetAcum.MoveNext
                    r = r + 1
                Loop
            End With
            SSTab1.TabCaption(1) = " Acumulados ( " & lblTotalCant & " )"
        End If



'*******************fin de agregar el acumulado
        SumaTotales
    Else
        MsgBox "No se localiza factura con este número, tipo y serie", vbCritical, "Mensaje"
    End If
End Sub

Private Sub LlenaNavega()
    'cboSeries.Clear
    If optA = False And optB = False Then: Exit Sub
    
    
    If rsNavega.State = 1 Then rsNavega.Close
    If optA Then rsNavega.Open "select numfactura from encfacturas where tipo = 'A' and serie = '" & cboSeries.Text & "'", de.cn, adOpenKeyset, adLockReadOnly
    If optB Then rsNavega.Open "select numfactura from encfacturas where tipo = 'B' and serie = '" & cboSeries.Text & "'", de.cn, adOpenKeyset, adLockReadOnly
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

'Private Sub LlenaMetodoPago()
'    Dim rs As adoDB.Recordset
'    Set rs = New adoDB.Recordset
'
'    Dim I
'
'    rs.Open "select * from metodopago", De.cn, adOpenKeyset, adLockReadOnly
'    cboMetodoPago.Clear
'
'    With cboMetodoPago
'        If rs.RecordCount > 0 Then
'            rs.MoveFirst
'            Do While Not rs.EOF
'                .AddItem rs!metodo
'                .ItemData(.NewIndex) = rs!Clave
'                rs.MoveNext
'            Loop
'            cboMetodoPago.ListIndex = 0
'        End If
'    End With
'End Sub

Private Sub limpiaObjetos()
    btnAgregaRen.Enabled = True
    btnBus.Enabled = True
    txtLote.Enabled = True
    txtCliente = ""
    lblRFC = ""
    lblRazonSocial = ""
    lblCalle = ""
    lblExt = ""
    lblInt = ""
    lblColonia = ""
    lblLocalidad = ""
    lblCP = ""
    lblCiudad = ""
    lblEstado = ""
    lblPais = ""

    txtEstilo = ""
    txtCorrida = ""
    txtComb = ""
    lblExis = ""
    txtPU = ""
    txtCant = ""
    txtObservaciones = ""
    lblImporte = ""
    lblEquivalente = ""
    sprDet.MaxRows = 0
    sprDetAcum.MaxRows = 0
    SSTab1.TabCaption(1) = "Acumulados ( 0 ) "
    lblTotalCant = ""
    lblFecha = ""
    txtLote = ""
    txtObsRen = ""
    btnAgregaRen.Enabled = True
cboMeses.ListIndex = Month(Date) - 1
cboPeriodicidad.ListIndex = 0
lblRegimenFiscalReceptor = ""

    LlenaUsoCFDI
    LlenaMonedas
    LlenaMetodoPago
    LlenaUsoCFDI
    LlenaFormaPago
    LlenaCondicionesPago
    txtSalida = ""
    SumaTotales
    lblIndica = "NUEVO"
End Sub

Private Sub CalculaImporteRen()
    
    lblImporte = ""
    If Trim(txtPU) = "" Then Exit Sub
    If Trim(txtCant) = "" Then Exit Sub

    lblImporte = Format(Val(Format(txtPU, "#0.00")) * Val(Format(txtCant, "#0")), "#,##0.00")
End Sub

Private Sub LlenaSeries()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

'    If optA Then rs.Open "select * from seriesfolios where tiposerie = 'FACTURA'", De.cn, adOpenKeyset, adLockReadOnly
'    If optB Then rs.Open "select * from seriesfolios where tipo = 'B'", De.cn, adOpenKeyset, adLockReadOnly

    If optA Then rs.Open "select * from SeriesyFolios where documento = 'FACTURA' and tipo = 'A' ", de.cn, adOpenKeyset, adLockReadOnly
    If optB Then rs.Open "select * from SeriesyFolios where documento = 'FACTURA' and tipo = 'B' ", de.cn, adOpenKeyset, adLockReadOnly

    With cboSeries
        .Clear
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                .AddItem rs!serie
                rs.MoveNext
            Loop

            .ListIndex = 0
        End If
    End With
End Sub

Private Sub SumaTotales()
'    Dim varTotPrs As Double
'    Dim varTotImp As Double
'    Dim r As Integer
'    Dim varTasaIVA As Double
'    Dim rsEmpresa As adodb.Recordset
'    Set rsEmpresa = New adodb.Recordset
'
'    Dim varSubtotal As Double
'    Dim varDescuentoPesos As Double
'    Dim varNuevoSubtotal As Double
'    Dim varPorcentajeDesc As Double
'    Dim varImporteIVA As Double
'    Dim varTotal As Double
'
'    'txtDescuento = ""
'    txtNuevoSubtotal = "0"
'    lblTotalCant = "0"
'    txtSubtotal = "0"
'    txtIVA = "0"
'    txtTotal = "0"
'
'    varSubtotal = 0
'    varDescuentoPesos = 0
'    varNuevoSubtotal = 0
'    varImporteIVA = 0
'    varTotal = 0
'
'    If optA Then
'        ' obtengo los datos de la empresa
'        rsEmpresa.Open "select * from empresa", De.cn, adOpenKeyset, adLockReadOnly
'        If optNacional Then varTasaIVA = rsEmpresa!Iva / 100 Else varTasaIVA = 0
'    Else
'        varTasaIVA = 0
'    End If
'
'    txtTasaIVA = varTasaIVA * 100
'
'    With sprDet
'        If .MaxRows > 0 Then
'
'            For r = 1 To .MaxRows
'                .Row = r
'                .Col = 9: varTotPrs = varTotPrs + val(Format(.Text, "#0"))
'                .Col = 11: varTotImp = varTotImp + val(Format(.Text, "#0.00"))
'            Next
'        End If
'
'        varSubtotal = Format(varTotImp, "#0.00")
'
'        If val(Format(txtPorcentajeDesc, "#0.00")) > 0 Then ' si se quiere manejar porcentaje de descuento
'            varPorcentajeDesc = val(Format(txtPorcentajeDesc, "#0.00"))
'            varDescuentoPesos = varSubtotal * (varPorcentajeDesc / 100)
'        End If
'
'        varNuevoSubtotal = varSubtotal - varDescuentoPesos
'
'        ' si es A le calculo el IVA
'        If varTasaIVA > 0 Then varImporteIVA = varNuevoSubtotal * varTasaIVA Else varImporteIVA = "0"
'
'        '' si es exportación le quito el iva
'        'If optExportacion Then txtIVA = "0.00"
'
'        txtSubtotal = Format(varSubtotal, "#,##0.00")
'        txtDescuento = Format(varDescuentoPesos, "#,##0.00")
'        txtNuevoSubtotal = Format(varSubtotal - varDescuentoPesos, "#,##0.00")
'        txtIVA = Format(varImporteIVA, "#,##0.00")
'        txtTotal = Format(varNuevoSubtotal + varImporteIVA, "#,##0.00")
'        lblTotalCant = Format(varTotPrs, "#,##0")
'    End With

    Dim r As Double
    Dim varImporte As Double
    Dim varDescuento As Double
    Dim varIVA As Double
    Dim varTotPrs As Double
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 9: varTotPrs = varTotPrs + Val(Format(.Text, "#0"))
                .Col = 11: varImporte = varImporte + Val(Format(.Text, "#0.00"))
                .Col = 12: varDescuento = varDescuento + Val(Format(.Text, "#0.00"))
                .Col = 13: varIVA = varIVA + Val(Format(.Text, "#0.00"))
            Next
        End If
    End With
    
    lblTotalCant = Format(varTotPrs, "#,##0")
    txtSubtotal = Format(varImporte, "#,##0.00")
    txtDescuento = Format(varDescuento, "#,##0.00")
    txtNuevoSubtotal = Format(varImporte - varDescuento, "#,##0.00")
    txtIVA = Format(varIVA, "#,##0.00")
    txtTotal = Format((varImporte - varDescuento) + varIVA, "#,##0.00")
End Sub

Private Sub btnAcumulado_Click()
    On Error GoTo errores
    
    Dim x, Y
    sprDetAcum.MaxRows = 0
    SSTab1.TabCaption(1) = "Acumulados ( " & lblTotalCant & " ) "
    sprDetAcum.MaxRows = sprDet.MaxRows
    SSTab1.Tab = 1
    
    de.cn.BeginTrans

    de.cn.Execute "CREATE TABLE #DetFacturastmp( " & _
        "[dato0] [varchar](100) NOT NULL, " & _
        "[dato1] [varchar](100) NOT NULL, " & _
        "[dato2] [varchar](100) NOT NULL, " & _
        "[dato3] [varchar](100) NOT NULL, " & _
        "[dato4] [varchar](100) NOT NULL, " & _
        "[dato5] [varchar](100) NOT NULL, " & _
        "[dato6] [varchar](100) NOT NULL, " & _
        "[dato7] [varchar](100) NOT NULL, " & _
        "[dato8] [varchar](100) NOT NULL, " & _
        "[dato9] [int] NOT NULL, " & _
        "[dato10] [decimal](18, 2), " & _
        "[dato11] [decimal](18, 2), " & _
        "[dato12] [decimal](18, 2), " & _
        "[dato13] [decimal](18, 2), " & _
        "[dato14] [varchar](100) NOT NULL, " & _
        "[dato15] [varchar](100) NOT NULL, " & _
        "[dato17] [varchar](250) NOT NULL) "
        
    For x = 1 To sprDet.MaxRows
        Dim dato(17)
        sprDet.Row = x
        sprDetAcum.Row = x
        dato(0) = x
        
        For Y = 1 To 17
            If Y <> 16 Then
                sprDet.Col = Y
                sprDetAcum.Col = Y
                'sprDetAcum.Text = sprDet.Text
                If Y >= 9 And Y <= 13 Then   ' campos numericos
                    dato(Y) = Val(Format(sprDet.Text, "#0.00"))
                Else    ' campos de texto
                    dato(Y) = Trim(sprDet.Text)
                End If
            End If
        Next Y
        de.cn.Execute "insert into #DetFacturastmp values('" & dato(0) & "','" & dato(1) & "','" & dato(2) & "','" & dato(3) & "','" & dato(4) & "','" & dato(5) & "','" & dato(6) & "','" & dato(7) & "','" & dato(8) & "'," & dato(9) & "," & dato(10) & "," & dato(11) & "," & dato(12) & "," & dato(13) & ",'" & dato(14) & "','" & dato(15) & "','" & dato(17) & "')"
        
    
    Next x
    'áqui tengo que agrupar todos los datos
    Dim rsgroup As ADODB.Recordset
    
    Set rsgroup = New ADODB.Recordset
    
    rsgroup.Open "select dato4,dato5,dato6,dato7,dato8,sum(dato9) as dato9,dato10,sum(dato11) as dato11,sum(dato12) as dato11,sum(dato13) as dato13,dato14,dato15,dato17 from #detfacturastmp group by dato4,dato5,dato6,dato7,dato8,dato10,dato14,dato15,dato17 ", de.cn, adOpenKeyset, adLockPessimistic
    
    
    
    sprDetAcum.MaxRows = 0
    sprDetAcum.MaxRows = rsgroup.RecordCount

    For x = 1 To rsgroup.RecordCount
        sprDet.Row = x
        sprDetAcum.Row = x
        For Y = 4 To 17
            If Y <> 16 Then
                sprDet.Col = Y
                sprDetAcum.Col = Y
                If Y >= 10 And Y <= 13 Then
                    sprDetAcum.Text = Format(rsgroup.Fields(Y - 4), "###,###,##0.00")
                Else
                    If Y = 17 Then
                        sprDetAcum.Text = rsgroup.Fields(Y - 5)
                    Else
                        sprDetAcum.Text = rsgroup.Fields(Y - 4)
                    End If
                End If
            End If
        Next Y
        rsgroup.MoveNext
        
    
    Next x

    de.cn.Execute "drop table #detfacturastmp "
    de.cn.CommitTrans
    Exit Sub
    
errores:
    de.cn.RollbackTrans
    MsgBox Err.Description

End Sub

Public Sub btnAgregaRen_Click()
    On Error GoTo error
    'quita el acumulado
    sprDetAcum.MaxRows = 0
    SSTab1.Tab = 0
    
    SSTab1.TabCaption(1) = "Acumulados ( 0 ) "
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar documentos", vbCritical, "Mensaj": Exit Sub

    If optA = False And optB = False Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub


    If optPorLote Or OptPormedia Then
        If Trim(txtLote) = "" Then MsgBox "Indique el lote.", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
        If optPorLote Then
            If Trim(txtPedido) = "" Then MsgBox "Indique el pedido a surtir.", vbCritical, "Mensaje": txtPedido.SetFocus: Exit Sub
        End If
    End If
    If Val(txtProducto) <= 0 Then MsgBox "No se ha indicado el producto.", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    If Val(txtPU) <= 0 Then MsgBox "No ha capturado el precio ", vbCritical, "  A D V E R T E N C I A   !!": Exit Sub
    'If MsgBox("No ha capturado el precio, ¿ Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  A D V E R T E N C I A   !!") = vbNo Then txtPU.SetFocus: Exit Sub
    If Trim(txtCant) = "" Or Val(Format(txtCant, "#0")) = 0 Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCant.SetFocus: Exit Sub
    'If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    'If Trim(txtCorrida) = "" Then MsgBox "Indique la corroda", vbCritical, "Mensaje": txtCorrida.SetFocus: Exit Sub
    'If Trim(txtComb) = "" Then MsgBox "Indique la combinación", vbCritical, "Mensaje": txtComb.SetFocus: Exit Sub

    Dim rs As ADODB.Recordset

    Dim varCantAgregada As Double
    Dim varCantEnRen As Double
    
    'Dim varEstilo As String
    'Dim varComb As Integer
    'Dim varCorr As Integer
    
    Dim varProducto As Double
    Dim r As Integer
    Dim varAlmacen As Integer
    Dim varLote As Double
    Dim varcveProdSAT As String
    Dim varcveUnidadSAT As String
    Dim varImporte As Double
    Dim varDescuento As Double
    Dim varIVA As Double
    Dim varEntregados As Double
    Dim varPrsProgramados As Double
    Dim varPedido As Double
    Dim varClientePed As Integer
    Dim varDevoluciones
    
    Set rs = New ADODB.Recordset

    ' deshabilito los opt de tipo y el combo de almacen para que no se puedanmodificar cuando ya agregaron renglones y con esto pierda una correcta validación de las existencias
    
    
    If optA Then    ' si es Factura
        If optNacional Then ' si es Nacional
            rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                varIVA = rs!iva / 100
            Else
                MsgBox "No existen datos de la empresa para recuperar el IVA. Verifíquelo", vbCritical, "Mensaje"
                Exit Sub
            End If
            rs.Close
        Else    ' si es exportación
            varIVA = 0
        End If
    Else    ' si es venta B
        varIVA = 0
    End If
    
    If optPorLote Or OptPormedia Then
        varLote = Val(txtLote)
        varPedido = Val(txtPedido)
        
        ' verifico que el lote exista para tomar la existencia que tienen actuelmente el lote
        If optPorLote Then
            'aqui voy a cambiar para que lo busque tambien para que ademas del almacen indicado, sea del cliente indicado en el pedido
            'rs.Open "select * from inventarioptporloteS where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
            'busco quien es el cliente del pedido
'***************************************************************aqui me quede*****************
            Dim rsbusCliente As ADODB.Recordset
            Set rsbusCliente = New ADODB.Recordset
            varClientePed = 0
            rsbusCliente.Open "Select cliente from vwLotesxPedido where pedido= " & txtPedido & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
            If rsbusCliente.RecordCount > 0 Then
            varClientePed = rsbusCliente!cliente
                rs.Open "select * from inventarioptporloteS where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and cvecliente= " & varClientePed & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
            Else
                MsgBox "No se encontro la informacion del pedido indicado. No puede continuar ", vbCritical, "Error"
                Exit Sub
            End If
            rsbusCliente.Close
        End If
        If OptPormedia Then
            rs.Open "select * from inventarioptpormedia where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and media = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
        End If
        If rs.RecordCount <= 0 Then
            MsgBox "No se localiza lote o la media para validar los pares", vbCritical, "Mensaje"
            Exit Sub
        End If

        ' valido los pares a vender contra la existencia del lote
        
        varCantAgregada = 0
        With sprDet
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2
                Dim checapedido
                checapedido = Val(.Text)
                .Col = 3:
                Dim checalote
                checalote = Val(.Text)
                
                
                If varLote = checalote And varPedido = checapedido Then
                    .Col = 9   ' cantidad
                    varCantAgregada = varCantAgregada + Val(Format(.Text, "#0"))
                End If
            Next

            If varCantAgregada + Val(Format(txtCant, "#0")) > rs!Existencia Then MsgBox "La cantidad deseada mas la cantidad ya agregada del mismo producto excede la cantidad de la existencia" & vbCr & vbCr & "Existencia:  " & rs!Existencia & vbCr & "Agregada :  " & varCantAgregada & vbCr & "Desea agregar:  " & txtCant & vbCr & "Permitido : " & rs!Existencia - varCantAgregada, vbCritical, "Mensaje": Exit Sub
        End With
        
        If optPorLote Then
            ' valido que no se permita vender mas pares de los pedidos en el pedido para el lote indicado
            ' busco los pares que ya se entregaron de ese pedido
            If rs.State = 1 Then rs.Close
            rs.Open "select isnull(sum(Cantidad), 0) as Entregados " & _
                "from encfacturas e " & _
                "inner join detfacturas d on e.tipo = d.tipo and e.serie = d.serie and e.numfactura = d.NumFactura " & _
                "where e.estatus = 'A' and d.lote = " & varLote & " and pedido = " & varPedido, de.cn, adOpenKeyset, adLockReadOnly
            
            varEntregados = rs!entregados
            rs.Close
            'devoluciones
            varDevoluciones = 0
               If rs.State = 1 Then rs.Close
              rs.Open "select isnull(sum(cantidad),0) as Devoluciones from DetNCCtes " & _
                    "inner join EncNCCtes on DetNCCtes.FolioNC =EncNCCtes.FolioNC " & _
                    " where EncNCCtes.Estatus='A' and DetNCCtes.lote=" & varLote & " and DetNCCtes.PedidoFac=" & varPedido, de.cn, adOpenKeyset, adLockReadOnly
            
                varDevoluciones = rs!devoluciones
            rs.Close
 
            
            'fin devoluciones
            
            
            
            ' busco los pares que tiene el lote para el pedido indicado
            rs.Open "select sum(totprsprogramados) as totprsprogramados from lotes where lote = " & varLote & " and pedido = " & varPedido, de.cn, adOpenKeyset, adLockReadOnly
            
            If rs.RecordCount > 0 Then
                varPrsProgramados = rs!TotPrsProgramados
            Else
                MsgBox "Errorl al validar el lote : " & Val(txtLote), vbCritical, "Mensaje": Exit Sub
            End If
            'aqui tengo que checar si hubo devoluciones
            
            
            
            ' busco los pares que ya se agregaron del pedido y lote indicados
            varCantAgregada = 0
            With sprDet
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 2:
                    If varPedido = Val(.Text) Then
                        .Col = 3
                        If varLote = Val(.Text) Then
                            .Col = 9   ' cantidad
                            varCantAgregada = varCantAgregada + Val(Format(.Text, "#0"))
                        End If
                    End If
                Next
    
                
                If varCantAgregada + Val(Format(txtCant, "#0")) + varEntregados - varDevoluciones > varPrsProgramados Then MsgBox "La cantidad deseada mas la cantidad ya agregada a la factura mas la cantidad ya facturada previamente del mismo lote y pedido, excede la cantidad programada. " & vbCr & vbCr & "Programada:  " & varPrsProgramados & vbCr & "Agregada :  " & varCantAgregada & vbCr & "Facturada previamente : " & varEntregados & vbCr & "Desea agregar:  " & txtCant & vbCr & "Permitido : " & varPrsProgramados - varCantAgregada - varEntregados, vbCritical, "Mensaje": Exit Sub
            End With
        End If
    Else
        ' sumo los pares ya agregados del estilo, corrida y combinación que se va a agregar actualmente
        With sprDet
            If .MaxRows > 0 Then
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 4: varProducto = Val(.Text)
'                    .Col = 3: varEstilo = Trim(.Text)
'                    .Col = 4: varCorr = Val(.Text)
'                    .Col = 6: varComb = Val(.Text)
                    .Col = 9: varCantEnRen = Val(Format(.Text, "#0"))
                    'If varEstilo = Trim(txtEstilo) And varCorr = Val(txtCorrida) And varComb = Val(txtComb) Then varCantAgregada = varCantAgregada + varCantEnRen
                    If varProducto = Val(txtProducto) Then varCantAgregada = varCantAgregada + varCantEnRen
                Next
            End If
        End With

        ' busco la existencia
        If optPorPares Then
            rs.Open "select * from inventariopt where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        End If
        If OptPormedia Then
            rs.Open "select * from inventarioptpormedia where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and media = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
        End If
        If rs.RecordCount > 0 Then
            If rs!Existencia < (Val(Format(txtCant, "#0")) + varCantAgregada) Then MsgBox "La cantidad deseada mas la cantidad ya agregada del mismo producto excede la cantidad de la existencia" & vbCr & "Existencia:  " & rs!Existencia & vbCr & "Agregada :  " & varCantAgregada & vbCr & "Desea agregar:  " & txtCant & vbCr & "Permitido : " & rs!Existencia - varCantAgregada, vbCritical, "Mensaje": Exit Sub
        Else
            MsgBox "No se localiza producto para validar existencia o no existe en este almacén", vbCritical, "Mensaje"
            Exit Sub
        End If
    End If

    varImporte = Val(Format(lblImporte, "#0.00"))
    varcveProdSAT = ""
    varcveUnidadSAT = ""
    
    If optA Then
        ' busco los datos del sat
        If rs.State = 1 Then rs.Close
        rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            If optGeneralSAT Then
                varcveProdSAT = Trim(rs!prodsatgeneral)
            Else
                varcveProdSAT = Trim(rs!prodsatespecifica)
            End If
            
            varcveUnidadSAT = Trim(rs!unidadsat)
            
            If varcveUnidadSAT = "" Then MsgBox "No se localiza clave de unidad para el SAT. Asignelo en las combinaciones. Proceso canceldo", vbCritical, "Mensaje": Exit Sub
            If varcveProdSAT = "" Then MsgBox "No se localiza clave de producto para el SAT. Asignelo en las combinaciones. Proceso canceldo", vbCritical, "Mensaje": Exit Sub
        Else
            MsgBox "No se localiza registro en combinaciones para recuperar la clave del producto y de la unidad para el SAT. Verifique la combinación", vbCritical, "Mensaje"
            Exit Sub
        End If
    End If
    
    With sprDet
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
        .Col = 2: .Text = Val(txtPedido)
        .Col = 3: If optPorLote Or OptPormedia Then .Text = Trim(txtLote) Else .Text = "0"
        .Col = 4: .Text = Val(txtProducto)
        .Col = 5: .Text = Trim(lblEstilo)

        .Col = 6: .Text = Trim(lblCorrida)

        .Col = 7: .Text = Trim(lblComb)
        .Col = 8: .Text = Trim(txtObsRen)
        .Col = 9: .Text = Trim(txtCant)
        .Col = 10: .Text = Trim(txtPU)

        .Col = 11: .Text = Format(varImporte, "#,##0.00")
        
        varDescuento = Val(Format(lblImporte, "#0.00")) * (Val(Format(txtPorcentajeDesc, "#0.00")) / 100)
        '.Col = 12: .Text = cboAlmacen.ListIndex
        '.Col = 13: .Text = cboAlmacen.Text
        .Col = 12: .Text = Format(varDescuento, "#,##0.00")
        .Col = 13: .Text = Format((varImporte - varDescuento) * varIVA, "#,##0.00")
        .Col = 14: .Text = varcveProdSAT
        .Col = 15: .Text = varcveUnidadSAT
        .Col = 17: .Text = lblEquivalente
    End With

    SumaTotales
    
    txtProducto = ""
    txtLote = ""
    txtCant = ""
    txtObsRen = ""
    lblEquivalente = ""
    
    ' DESHABILITO LO SIGUIENTE PARA QUE UNA VEZ QUE SE AGREGUE UN RENGLÒN, NO SE PERMITA MODIFICAR ESTOS Y QUE LAS VALIDACIONES DE ALMACEN, DE TIPO A O B, LISTA DE PRECIOS, Y SI ES POR LOTES O PARES YA NO CAMBIEN
    optNacional.Enabled = False
    optExportacion.Enabled = False
    
    optA.Enabled = False
    optB.Enabled = False
    optPorPares.Enabled = False
    optPorLote.Enabled = False
    
    optLPreciosPorCte.Enabled = False
    optLPreciosGeneral.Enabled = False
    
    cboAlmacen.Enabled = False
'    If frmLotesXCli.Visible = False Then
'        If optPorPares Then txtProducto.SetFocus Else txtLote.SetFocus
'    End If
 Dim bnd
       If optPorLote Then
       
        bnd = False
        Dim objform As Form
        For Each objform In Forms
        
            If objform.Name = "frmAyudaBuscaPedidoDeLote" Then
            ' Esta abierto (cargado)
            bnd = True
            Exit For
            Else
            ' No esta cargado
            bnd = False
            End If
        Next
        
        
        If bnd = False Then
            If optPorPares Then txtProducto.SetFocus Else txtLote.SetFocus
        End If
        End If
If OptPormedia Then
       
        bnd = False
        'Dim objform As Form
        For Each objform In Forms
        
            If objform.Name = "frmBusMedias" Then
            ' Esta abierto (cargado)
            bnd = True
            Exit For
            Else
            ' No esta cargado
            bnd = False
            End If
        Next
        
        
        If bnd = False Then
            If optPorPares Then txtProducto.SetFocus Else txtLote.SetFocus
        End If
        End If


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
            txtFactura = !NUMFACTURA
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub btnBus_Click()
    txtLote = ""
    If Trim(txtCliente) = "" Then MsgBox "Ingrese una clave de cliente", vbExclamation: Exit Sub
    varLotCli = txtCliente
    If optA Then
        varTipoDoc = "A"
    Else
        varTipoDoc = "B"
    End If
    If optPorLote Then
        'frmLotesXCli.Show 1
        varFilLotBus = ""
        'llena la informacion de los lotes ya insertados
            Dim rd
            For rd = 1 To sprDet.MaxRows
                sprDet.Row = rd
                sprDet.Col = 3
                varFilLotBus = varFilLotBus + "," + sprDet.Text
            Next rd
            If varFilLotBus <> "" Then varFilLotBus = "and vwlotesprogvenddev.lote not in (0" + varFilLotBus + ")"
            
        frmAyudaBuscaPedidoDeLote.Label2.Visible = True
        frmAyudaBuscaPedidoDeLote.txtCliente.Visible = True
        frmAyudaBuscaPedidoDeLote.Option1.Value = True
        frmAyudaBuscaPedidoDeLote.txtCliente = txtCliente.Text
        'frmAyudaBuscaPedidoDeLote.Label1 = ""
        frmAyudaBuscaPedidoDeLote.txtLote = ""
        frmAyudaBuscaPedidoDeLote.Label1.Visible = False
        frmAyudaBuscaPedidoDeLote.txtLote.Visible = False
        frmAyudaBuscaPedidoDeLote.Option2.Enabled = True
        frmAyudaBuscaPedidoDeLote.sprDet.Col = 17
        frmAyudaBuscaPedidoDeLote.sprDet.ColHidden = True
        frmAyudaBuscaPedidoDeLote.sprDet.Col = 16
        frmAyudaBuscaPedidoDeLote.sprDet.ColHidden = False
        frmAyudaBuscaPedidoDeLote.btnEnviar.Visible = True
        frmAyudaBuscaPedidoDeLote.Show 1
'        txtLote = varAyudaLoteBus
'        txtLote_Validate True
'        txtPedido = varAyudaPedido
'        txtPedido_Validate True
'        btnAgregaRen_Click
    'Else
        'frmBusMedias.Show 1
    End If
    
End Sub

Private Sub btnBuscar_Click()
    varSerieAyuda = ""
    varTipoAyuda = ""
    varFolioAyuda = 0
    varSerieAyuda = Trim(cboSeries.Text)
    
    frmConsultaRelacionVtas.Show 1

    If varTipoAyuda = "A" Then optA.Value = True
    If varTipoAyuda = "B" Then optB.Value = True

    cboSeries.Text = varSerieAyuda
    txtFactura = varFolioAyuda

    txtFactura_Validate True
End Sub

Private Sub btnCancelar_Click()
    On Error GoTo error
    Dim varTrans As Boolean
    varTrans = False

    If lblIndica <> "CONSULTA" Then MsgBox "Para cancelar el documento debe estar en modo de consulta. Proceso no permitido", vbCritical, "Mensaje": Exit Sub
    If lblEstatus = "CANCELADA" Then MsgBox "DOCUMENTO YA FUE CANCELADO", vbCritical, "Mensaje": Exit Sub
    ' valido usuario
    'If optA Then varProceso = "Cancela Factura"
    'If optB Then varProceso = "Cancela Remision"
    
    varProceso = "Cancela Venta"
    
    varUsuarioCancela = 0
    varAutorizado = ""
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then
        MsgBox "Usuario no autorizado para este procecso", vbCritical, "Mensaje"
        Exit Sub
    End If

    Dim varTipo As String
    Dim varFolioCob As Double
    Dim varFolioCobDet As Double
    Dim varMotivo As String
    Dim r As Integer
    Dim varLote As Double
    Dim varProducto As Double
    Dim varPedido As Double
    Dim varClientePed
    
'    Dim varEstilo As String
'    Dim varCorrida As Integer
'    Dim varComb As Double
    Dim varCantidad As Double
    Dim varFormaFAC As String
    Dim varSaldoDoc As Double
    Dim varPU As Double
    Dim varImporte As Double

    Dim rs As ADODB.Recordset
    Dim rsAbono As ADODB.Recordset
    Dim rsCargo As ADODB.Recordset
    Dim rsFolKardex As ADODB.Recordset

    Set rs = New ADODB.Recordset
    Set rsAbono = New ADODB.Recordset
    Set rsCargo = New ADODB.Recordset
    Set rsFolKardex = New ADODB.Recordset

    If optA Then varTipo = "A"
    If optB Then varTipo = "B"

    If optPorPares Then varFormaFAC = "POR PARES"
    If optPorLote Then varFormaFAC = "POR LOTES"
    If OptPormedia Then varFormaFAC = "POR MEDIA"

    

    rs.Open "select * from encfacturas where numfactura = " & Val(txtFactura) & " and tipo = '" & varTipo & "' and serie = '" & cboSeries.Text & "'", de.cn, adOpenKeyset, adLockReadOnly
    If optPorLote Then
        'aqui voy a validar que no tenga devoluciones activas
        Dim rsv As ADODB.Recordset
        Set rsv = New ADODB.Recordset
        rsv.Open "Select Lote from detfacturas where numfactura = " & Val(txtFactura) & " and tipo = '" & varTipo & "' and serie = '" & cboSeries.Text & "' and lote in (select dnc.lote from detncctes dnc inner join encncctes enc on dnc.folionc=enc.folionc where  enc.estatus='A')", de.cn, adOpenKeyset, adLockReadOnly
            Dim lt
            Dim xt
        If rsv.RecordCount > 0 Then
            
            For xt = 1 To rsv.RecordCount
                lt = lt + Str(rsv!LOTE) + " - "
                rsv.MoveNext
            Next
            rsv.Close
            MsgBox "Los Lotes: " & lt & " tienen Devolución Activa. No se puede cancelar el documento"
            btnNuevo_Click
            Exit Sub
        
        End If
        rsv.Close
    End If





    de.cn.BeginTrans
    varTrans = True
    
'**************************************************************CANCELA FACTURA DIRECTA
If rs!Salida = 0 Or IsNull(rs!Salida) Then
        If rs.RecordCount > 0 Then
            If rs!Estatus <> "A" Then MsgBox "Documento con estatus diferente a Activo. Proceso cancelado", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
            If rs!refacturacion = "SI" Then MsgBox "Este dcumento es una refacturación. No se permite cancelarlo", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
        Else
            MsgBox "No se localiza documento para cancelar. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        End If
    
        rsCargo.Open "select * from CargosCli where FolioCargo = " & rs!foliocob, de.cn, adOpenKeyset, adLockReadOnly
        If rsCargo.RecordCount > 0 Then
            If rsCargo!monto <> rsCargo!saldo Then MsgBox "Documento ya tienen movimientos en cobranza. Proceso cancelado", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
        Else
            MsgBox "No se localiza registro en cobranza. Proceso cancelado", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
        End If
    
        varSaldoDoc = rsCargo!saldo
    
        varMotivo = InputBox("Motivo de Cancelación:", "Mensaje")
        If Trim(varMotivo) = "" Then
            MsgBox "No indicó el motivo de cancelación. No se canceló la factura", vbInformation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
    
        ' cancelo encabezados
        de.cn.Execute "update encfacturas set estatus = 'C', motivocancel = '" & Trim(varMotivo) & "', usuariocancel = '" & varUsuarioCancela & "', feccancel = '" & FechaYHoraServidor & "' where numfactura = " & Val(txtFactura) & " and tipo = '" & varTipo & "' and serie = '" & cboSeries.Text & "'"
        ' si es  tipo A cancelar en documentos
        If optA Then
            de.cn.Execute "update documentos set estatus=0, fechacancel ='" & FechaYHoraServidor & "' where FOLIO=" & Val(txtFactura) & " AND SERIE= '" & cboSeries.Text & "'"
            MsgBox "Para terminar de cancelar el documento, debe cancelar también el documento en el módulo de timbrado", vbExclamation, "Mensaje"
        End If
        
        ' genero encabezado de kardex
        
        If optPorPares Then
            rsFolKardex.Open "select isnull(max(foliokardexpt), 0) +1  as FolioKardex from enckardexpt", de.cn, adOpenKeyset, adLockReadOnly
            de.cn.Execute "insert enckardexpt values(" & rsFolKardex!foliokardex & ", 4, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & txtFactura & "-" & cboSeries.Text & "', 'CANCELACIÓN EN LÍNEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
        Else
            If optPorLote Then
                rsFolKardex.Open "select isnull(max(foliokardexpt), 0) +1  as FolioKardex from enckardexptporlotes", de.cn, adOpenKeyset, adLockReadOnly
                de.cn.Execute "insert enckardexptporlotes values(" & rsFolKardex!foliokardex & ", 4, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & cboSeries.Text & "-" & txtFactura & "', 'CANCELACIÓN EN LÍNEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
            Else
                If OptPormedia Then
                    rsFolKardex.Open "select isnull(max(foliokardexpt), 0) +1  as FolioKardex from enckardexptporMEDIA", de.cn, adOpenKeyset, adLockReadOnly
                    de.cn.Execute "insert enckardexptporMEDIA values(" & rsFolKardex!foliokardex & ", 4, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & cboSeries.Text & "-" & txtFactura & "', 'CANCELACIÓN EN LÍNEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
                End If
            End If
        End If
        'If optPorLote Then de.cn.Execute "insert enckardexptporlotes values(" & rsFolKardex!foliokardex & ", 4, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & txtFactura & "-" & cboSeries.Text & "', 'CANCELACIÓN EN LÍNEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "')"
        
        
        ' genero movimiento de abono al documento en cobranza
        ' busco folio de cobranza
        If rsAbono.State = 1 Then rsAbono.Close
        rsAbono.Open "select isnull(max(FolioAbono), 0) + 1 as FolioAbono from AbonosCli", de.cn, adOpenKeyset, adLockReadOnly
    
        ' genero abono en cobranza
        de.cn.Execute "update CargosCli set saldo = 0 where foliocargo = " & rs!foliocob
        
        de.cn.Execute "insert AbonosCli values(" & rsAbono!folioabono & ", 3, '" & varTipo & "-" & cboSeries.Text & "-" & txtFactura & "', " & rsCargo!monto & ", 'CANCELACIÓN EN LINEA', '" & FechaServidor & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        de.cn.Execute "insert abonosclidet values(" & rsAbono!folioabono & ", " & rsCargo!foliocargo & ", " & rsCargo!monto & ", " & rsCargo!saldo & ", 0)"
        
        With sprDet
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: varLote = Val(.Text)
                .Col = 4: varProducto = Val(.Text)
                .Col = 2: varPedido = Trim(.Text)
    '            .Col = 4: varCorrida = Val(.Text)
    '            .Col = 6: varComb = Val(.Text)
                .Col = 9: varCantidad = Val(Format(.Text, "#0.00"))
                .Col = 10: varPU = Val(Format(.Text, "#0.00"))
                .Col = 11: varImporte = Val(Format(.Text, "#0.00"))
                
                ' afecto inventario y kardex
                'If varLote > 0 Then
                If optPorLote Then
                    'aqui tengo que buscar de que cliente es ese lote a traves del pedido para saber de donde agregar la existencia
                        Dim rsBusCliPed As ADODB.Recordset
                        Set rsBusCliPed = New ADODB.Recordset
                        varClientePed = 0
                        rsBusCliPed.Open "Select cliente from vwLotesxPedido where lote= " & varLote & " and pedido = " & varPedido & " ", de.cn, adOpenKeyset, adLockReadOnly
                        If rsBusCliPed.RecordCount = 0 Then
                            MsgBox "No se localiza el cliente del pedido indicado. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                            
                        Else
                            varClientePed = rsBusCliPed!cliente
                        End If
                        If varClientePed = 0 Then
                            MsgBox "No se localiza el cliente del pedido indicado. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        End If
                    de.cn.Execute "update inventarioptporLotes set existencia = existencia + " & varCantidad & " where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and lote = " & varLote & " and cvecliente = " & varClientePed
                    ' 2020/09/04  Isra.  la siguiente línea no tiene razón de ser, ya que al cancelar el documento solo se tiene que afectar las existencias en l inventario, no la existencia de producción
                    'de.cn.Execute "update lotes set existenciaenprod = existenciaenprod + " & varCantidad & " where lote = " & varLote & " and pedido = " & varPedido
                    de.cn.Execute "insert detkardexptporlotes values(" & rsFolKardex!foliokardex & ", " & r & ", " & varLote & ", " & varCantidad & ")"
                Else
                    If optPorPares Then
                        de.cn.Execute "insert detkardexpt values(" & rsFolKardex!foliokardex & ", " & r & ", " & varProducto & ", " & varCantidad & ",0)"
                        de.cn.Execute "update inventariopt set existencia = existencia + " & varCantidad & " where producto = " & varProducto & " and almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex)
                    Else
                        If OptPormedia Then
                            de.cn.Execute "update inventarioptporMEDIA set existencia = existencia + " & varCantidad & " where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and MEDIA = " & varLote
                            de.cn.Execute "insert detkardexptporMEDIA values(" & rsFolKardex!foliokardex & ", " & r & "," & varProducto & ", " & varLote & ", " & varCantidad & ")"
                        End If
                    End If
                End If
            Next
        End With
    End If
'******************************************FIN DE CANCELAR FACTURA DIRECTA

'**************************************************************CANCELA FACTURA CON SALIDA
'AQUI NO GENERA MOVIMIENTO DE KARDEX PARA PODER LIBERAR LA SALIDA
'SOLO PONE LA FACTURA CON ESTATUS DE CANCELADA
'Y CANCELA EN LA COBRANZA

If rs!Salida > 0 Then
        If rs.RecordCount > 0 Then
            If rs!Estatus <> "A" Then MsgBox "Documento con estatus diferente a Activo. Proceso cancelado", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
            If rs!refacturacion = "SI" Then MsgBox "Este dcumento es una refacturación. No se permite cancelarlo", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
        Else
            MsgBox "No se localiza documento para cancelar. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        End If
    
        rsCargo.Open "select * from CargosCli where FolioCargo = " & rs!foliocob, de.cn, adOpenKeyset, adLockReadOnly
        If rsCargo.RecordCount > 0 Then
            If rsCargo!monto <> rsCargo!saldo Then MsgBox "Documento ya tienen movimientos en cobranza. Proceso cancelado", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
        Else
            MsgBox "No se localiza registro en cobranza. Proceso cancelado", vbCritical, "Mensaje":  de.cn.RollbackTrans: Exit Sub
        End If
    
        varSaldoDoc = rsCargo!saldo
    
        varMotivo = InputBox("Motivo de Cancelación:", "Mensaje")
        If Trim(varMotivo) = "" Then
            MsgBox "No indicó el motivo de cancelación. No se canceló la factura", vbInformation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
    
        ' cancelo encabezados
        de.cn.Execute "update encfacturas set estatus = 'C', motivocancel = '" & Trim(varMotivo) & "', usuariocancel = '" & varUsuarioCancela & "', feccancel = '" & FechaYHoraServidor & "' where numfactura = " & Val(txtFactura) & " and tipo = '" & varTipo & "' and serie = '" & cboSeries.Text & "'"
        ' si es  tipo A cancelar en documentos
        If optA Then
            de.cn.Execute "update documentos set estatus=0, fechacancel ='" & FechaYHoraServidor & "' where FOLIO=" & Val(txtFactura) & " AND SERIE= '" & cboSeries.Text & "'"
            MsgBox "Para terminar de cancelar el documento, debe cancelar también el documento en el módulo de timbrado", vbExclamation, "Mensaje"
        End If
        
        ' genero encabezado de kardex
        
        
        
        ' genero movimiento de abono al documento en cobranza
        ' busco folio de cobranza
        If rsAbono.State = 1 Then rsAbono.Close
        rsAbono.Open "select isnull(max(FolioAbono), 0) + 1 as FolioAbono from AbonosCli", de.cn, adOpenKeyset, adLockReadOnly
    
        ' genero abono en cobranza
        de.cn.Execute "update CargosCli set saldo = 0 where foliocargo = " & rs!foliocob
        
        de.cn.Execute "insert AbonosCli values(" & rsAbono!folioabono & ", 3, '" & varTipo & "-" & cboSeries.Text & "-" & txtFactura & "', " & rsCargo!monto & ", 'CANCELACIÓN EN LINEA', '" & FechaServidor & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        de.cn.Execute "insert abonosclidet values(" & rsAbono!folioabono & ", " & rsCargo!foliocargo & ", " & rsCargo!monto & ", " & rsCargo!saldo & ", 0)"
        
       
    End If
'******************************************FIN DE CANCELAR FACTURA CON SALIDA
    de.cn.CommitTrans
    varTrans = False
    MsgBox "Documento cancelado con éxito", vbInformation, "Mensaje"
    MuestraDatos
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnConsultaInvt_Click()
    frmConsultaInventarioPT.Show
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar documentos", vbCritical, "Mensaje": Exit Sub
    
    'If ValidaLicencia = "Vencida" Then MsgBox "Licencia vencida", vbCritical, "Proceso cancelado": End
    
    Dim varTrans As Boolean
    varTrans = False
    If sprDetAcum.MaxRows < 1 Then MsgBox "Antes de guardar,debe indicar si los renglones son individuales o concentrados.", vbCritical, "Mensaje": Exit Sub
    If sprDet.MaxRows < 1 Then MsgBox "No hay detalle para guardar", vbCritical, "Mensaje": Exit Sub
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social", vbCritical, "Mensaje": Exit Sub
    'txtRazonSocial_Validate True
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social", vbCritical, "Mensaje": Exit Sub
    
    If optA = False And optB = False Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

    Dim varFolioFac As Double
    Dim varFolioCob As Double
    Dim varFolioKardexPT As Double

    Dim varTipo As String
    Dim varConceptoCob As Integer
    'Dim varFormaSal As String
    Dim varSerie As String

    Dim varTasaIVA As Double
    Dim varTasaIVARet  As Double
    Dim varTasaISRRet As Double
    Dim varRetenciones As Double
    Dim varMontoIVARet As Double
    Dim varMontoISRRet As Double
    'Dim varFormaPago As String
    Dim varParcialidadI As Integer
    Dim varParcialidadF As Integer

    Dim varFormaFAC As String
    Dim r As Integer
    
    Dim varPedido As Double
    Dim varClientePed
    Dim varLote As Double
    Dim varEstilo As String
    Dim varCorr As Integer
    Dim varDescCorr As String
    Dim varComb As Integer
    Dim varDescComb As String
    Dim varObsRen As String
    Dim varPU As Double
    Dim varCant As Double
    Dim varImporte As Double
    Dim varDescuento As Double
    Dim varIVA As Double
    Dim varNacional As String
    
    'Dim varMetodoPago As String
    Dim varMonedaSAT As String
    Dim varPaisSAT As String
    'Dim varUsoCFDI As String
    Dim varcveProdSAT As String
    Dim varcveUnidadSAT As String
    Dim varDescripcion As String
    Dim varTipoFactorIVA As String
    Dim varProducto As Double
    Dim varEquivalencia As String
    
    Dim rs As ADODB.Recordset
    Dim rsEmpresa As ADODB.Recordset
    Dim rsExistencias As ADODB.Recordset
    Dim rsBus As ADODB.Recordset
    
    Dim varCorrida As Integer
    
    Set rs = New ADODB.Recordset
    Set rsExistencias = New ADODB.Recordset
    Set rsEmpresa = New ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    ' 2019/01/05  ISRA.  YA SOLO USAR EL CONCEPTO DE VENTA EN COBRANZA, LO DE A Y B SE PUEDE FILTRAR CON EL TIPO DE MOVIMIENTO
    If optA Then varTipo = "A"
    If optB Then varTipo = "B"
    
    varConceptoCob = 1  ' ' cargos por ventas
    
    
    If MsgBox("Desea generar el documentos como tipo  :   " & varTipo, vbQuestion + vbDefaultButton2 + vbYesNo, "Mensaje") = vbNo Then Exit Sub
    
    If MsgBox("Desea obtener las existencias del almacén  :   " & UCase(cboAlmacen.Text), vbQuestion + vbDefaultButton2 + vbYesNo, "Mensaje") = vbNo Then Exit Sub
    If Trim(cboSeries.Text) = "" Then MsgBox "Indique la serie del documento", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    
    If optA Then
        If Trim(cboCondicion.Text) = "" Then MsgBox "Indique la condición de pago de la venta", vbCritical, "Mensaje": Exit Sub
        'If Val(txtParcialidadI) > Val(txtParcialidadF) Then MsgBox "La parcialidad inicial debe ser menor o igual que la parcialidad final", vbCritical, "Mensaje": Exit Sub
        If Trim(cboMetodoPago.Text) = "" Then MsgBox "Indique el metodo de pago", vbCritical, "Mensaje": cboMetodoPago.SetFocus: Exit Sub
        If Trim(lblRegimenFiscalReceptor) = "" Then MsgBox "El regimen fiscal del cliente es obligatorio", vbCritical, "Mensaje": cboMetodoPago.SetFocus: Exit Sub
    End If
    
    If cboMonedas.ItemData(cboMonedas.ListIndex) <> 1 Then
        If Val(txtTipoCambio) <= 0 Then MsgBox "Indique el tipo de cambio", vbCritical, "Mensaje": Exit Sub
    Else
        txtTipoCambio = "1"
    End If
    
    ' reviso que no haya renglones en blanco
    If sprDet.MaxRows > 0 Then
        With sprDet
            For r = 1 To .MaxRows
                .Col = 3: If Trim(.Text) = "" Then MsgBox "El renglón  :  " & r & "  no tiene PRODUCTO asignado. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                '.Col = 4: If Val(.Text) = 0 Then MsgBox "El renglón  :  " & r & "  no tiene una corrida válida. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                '.Col = 6: If Val(.Text) = 0 Then MsgBox "El renglón  :  " & r & "  no tiene una combinación válida. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                '.Col = 4: If Val(.Text) = 0 Then MsgBox "El renglón  :  " & r & "  no tiene una corrida válida. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                .Col = 9: If Val(.Text) = 0 Then MsgBox "El renglón  :  " & r & "  no tiene canitdad asignada. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                .Col = 10: If Val(Format(.Text, "#0.00")) = 0 Then MsgBox "El renglón  :  " & r & "  no tiene precio asignado. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                .Col = 11: If Val(Format(.Text, "#0.00")) <= 0 Then MsgBox "El renglón   :   " & r & "   no tiene importe generado. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                
                If optA Then
                    .Col = 13: If Val(Format(.Text, "#0.00")) <= 0 Then MsgBox "El renglón   :   " & r & "    no tienen iva calculado. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                    .Col = 14: If Trim(.Text) = "" Then MsgBox "El renglón   :   " & r & "    no tienen clave de producto para el SAT. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                    .Col = 15: If Trim(.Text) = "" Then MsgBox "El renglón   :   " & r & "    no tienen clave de unidad para el SAT. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
                End If
            Next
        End With
    Else
        MsgBox "No hay productos para agregar a la factura", vbCritical, "Mensaje": Exit Sub
    End If

    ' busco la clave de moneda para el SAT
    rs.Open "select * from monedas where cvemoneda = " & cboMonedas.ItemData(cboMonedas.ListIndex), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If IsNull(rs!claveSAT) Then MsgBox "No se ha asignado la clave del sat a la moneda seleccionada. Asignelo en el catálogo de monedas", vbCritical, "Mensaje": Exit Sub
        varMonedaSAT = rs!claveSAT
    Else
        MsgBox "No se localiza registro de la moneda seleccionada. Proceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    ' recupero la clave del SAT para el pais del cliente
    rs.Open "select p.ClaveSAT " & _
        "from razonessociales rz " & _
        "inner join ciudades cd on rz.ciudad = cd.cveCiudad " & _
        "inner join Estados e on cd.Estado = e.cveEstado " & _
        "inner join Paises p on e.Pais = p.cvePais  " & _
        " where rz.cliente = " & Val(txtCliente) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        If IsNull(rs!claveSAT) Then MsgBox "No se ha asignado la clave del SAT al país seleccionado. Asignelo en el catálogo de paises", vbCritical, "Mensaje": Exit Sub
        varPaisSAT = rs!claveSAT
    Else
        MsgBox "No se localiza registro para recuperar la clave del SAT para el país", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    de.cn.BeginTrans
    varTrans = True

    ' 2019/01/05  ISRA   VER SI ESTO SE SIGUE MANEJANDO O MEJOR SE HACE UN MÒDULO PARA EL MANEJO DE LAS LISTAS DE PRECIOS
'    ' Genero lista de precios   ---------------------------
'    ' 2014/3/1   Actualizar los precios en las listas de precios de los clientes
'    With sprDet
'        If .MaxRows > 0 Then
'            For r = 1 To .MaxRows
'                .Row = r
'                .Col = 9    ' veo si hay pares en el renglón
'                If Val(.Text) > 0 Then
'                    .Col = 3: varEstilo = Trim(.Text)
'                    .Col = 4: varCorrida = Val(.Text)
'                    .Col = 6: varComb = Val(.Text)
'                    .Col = 10: varPU = Val(Format(.Text, "#0.00"))
'
'                    If rsBus.State = 1 Then rsBus.Close
'                    rsBus.Open "select * from listapreciosXcte where cliente = " & Val(txtCliente) & " and estilo = '" & varEstilo & "' and corrida = " & varCorrida & " and combinacion = " & varComb, de.cn, adOpenKeyset, adLockReadOnly
'                    If rsBus.RecordCount > 0 Then
'                        ' siempre se tiene que actualizar el campo de ùltima venta, sin importar el tipo de documento
'                        de.cn.Execute "update listapreciosxcte set fecultvta = '" & FechaYHoraServidor & "' where cliente = " & Val(txtCliente) & " and estilo = '" & varEstilo & "' and corrida = " & varCorrida & " and combinacion = " & varComb
'
'                        ' actualizo el precio, dependiento del tipo de documento
'                        If optB Then
'                            If varPU <> rsBus!precioB Then
'                                de.cn.Execute "update listapreciosxcte set precioB = " & varPU & ", fecultmodif = '" & FechaYHoraServidor & "' where cliente = " & Val(txtCliente) & " and estilo = '" & varEstilo & "' and corrida = " & varCorrida & " and combinacion = " & varComb
'                            End If
'                        ElseIf optA Then
'                            If varPU <> rsBus!precioA Then
'                                de.cn.Execute "update listapreciosxcte set precioA = " & varPU & ", fecultmodif = '" & FechaYHoraServidor & "' where cliente = " & Val(txtCliente) & " and estilo = '" & varEstilo & "' and corrida = " & varCorrida & " and combinacion = " & varComb
'                            End If
'                        End If
'                    Else
'                        de.cn.Execute "insert into listapreciosxcte values('" & Val(txtCliente) & "', '" & varEstilo & "', " & varCorrida & ", " & varComb & ", 0, " & varPU & ", '" & FechaYHoraServidor & "', '" & FechaYHoraServidor & "')"
'                    End If
'                End If
'            Next
'        End If
'    End With
'    '   ---------------------------------------------------

    If optPorLote Then
        varFormaFAC = "POR LOTES"
    Else
        If optPorPares Then
            varFormaFAC = "POR PARES"
        Else
            varFormaFAC = "POR MEDIA"
        End If
    End If

    varSerie = cboSeries.Text

    ' RECUPERO LOS FOLIOS SIGUIENTES y los datos fiscales en caso de que sea tipo A
    If optB Then
        rs.Open "select isnull(max(numfactura), 0) + 1 as FolioFac from encfacturas WHERE TIPO = '" & varTipo & "' AND SERIE = '" & varSerie & "'", de.cn, adOpenKeyset, adLockReadOnly
        varTasaIVA = 0
        varTasaIVA = 0
        varTasaIVARet = 0
        varTasaISRRet = 0

        varRetenciones = 0
        varMontoIVARet = 0
        varMontoISRRet = 0
        'varMetodoPago = 0
        
    ElseIf optA Then
        rs.Open "select isnull(folioactual, 0) + 1 as FolioFac from SeriesyFolios where documento = 'FACTURA' and tipo = '" & varTipo & "' and serie = '" & varSerie & "'", de.cn, adOpenKeyset, adLockReadOnly
        ' actualizo el folio de las facturas fiscales
        de.cn.Execute "update SeriesyFolios set folioactual = " & rs!FolioFac & " where documento = 'FACTURA' and tipo = '" & varTipo & "' and serie = '" & varSerie & "'"
        ' validar los datos para diferenciar cuando es la venta de tipo A

        If Trim(lblRFC) = "" Then MsgBox "RFC del cliente inválido", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        If Trim(lblRazonSocial) = "" Then MsgBox "Razón social del cliente inválida", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        If Trim(lblCP) = "" Then MsgBox "Indique el código del postal del cliente", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub

        'varMetodoPago = cboMetodoPago.ItemData(cboMetodoPago.ListIndex)
        'varMetodoPago = Trim(Left(cboMetodoPago.Text, 5))
        'varFormaPago = Trim(Left(cboFormaPago.Text, 5))
        'varUsoCFDI = Trim(Left(cboUso.Text, 5))
    
        ' si es metodo de pago con cheque, transferencia, tarjeta de credito, o díbito pedir la cuenta bacaria
'        If varMetodoPago = 2 Or varMetodoPago = 3 Or varMetodoPago = 4 Or varMetodoPago = 28 Then
'            If Trim(txtCtaBancaria) = "" Then MsgBox "Indique el número de cuenta bancaria", vbCritical, "Mensaje": De.cn.RollbackTrans: Exit Sub
'            If Not IsNumeric(txtCtaBancaria) Then MsgBox "La cuenta debe ser numérica", vbCritical, "Mensaje": De.cn.RollbackTrans: Exit Sub
'        End If


        'varMetodoPago = cboMetodoPago.ItemData(cboMetodoPago.ListIndex)
        ' 2019/01/05  ISRA.  PARA CFDI 3.3 YA NO APLICA LO DE LAS PARCIALIDADES
'        If optUnaSolaExhibicion Then
'            'varFormaPago = "UNA SOLA EXHIBICION"
'            varParcialidadI = 1
'            varParcialidadF = 1
'        Else
'            'varFormaPago = "PAGO EN PARCIALIDADES"
'            varParcialidadI = Val(txtParcialidadI)
'            varParcialidadF = Val(txtParcialidadF)
'
'            'varTasaIVA = 0
'            'varTasaIVARet = 0
'
'        End If
        
        ' 2020/01/28  Isra. Valido que tenga claves de producto y de unidad del sat
        With sprDet
            For r = 1 To .MaxRows
                .Col = 13
                If Trim(.Text) = "" Then MsgBox "No indicó la clave de producto para el SAT en el renglón   " & r & ". Elimine el renglón y agregue nuevamente la información. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                .Col = 14
                If Trim(.Text) = "" Then MsgBox "No indicó la clave de unidad para el SAT en el renglón   " & r & ". Elimine el renglón y agregue nuevamente la información. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            Next
        End With
        

        ' obtengo los datos de la empresa
        rsEmpresa.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
        If rsEmpresa.RecordCount <= 0 Then MsgBox "No existen datos de la empresa necesarios para generar el CFDI", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
        If optNacional Then
            varTipoFactorIVA = "Tasa"
            varTasaIVA = rsEmpresa!iva / 100
        Else
            varTipoFactorIVA = "Excento"
            varTasaIVA = 0
        End If
        
        
        varTasaIVARet = rsEmpresa!ivaretenido

        varTasaISRRet = 0
        varRetenciones = 0
        varMontoIVARet = 0
        varMontoISRRet = 0

        If Trim(rsEmpresa!regimen) = "" Then MsgBox "La empresa no cuenta con REGIMEN FISCAL. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        If Trim(rsEmpresa!lugarexpedicion) = "" Then MsgBox "La empresa no cuenta con LUGAR DE EXPEDICION. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    End If

    ' Folio factura
    varFolioFac = rs!FolioFac
    rs.Close
    
    ' folio cobranza
    rs.Open "select isnull(max(foliocargo), 0) + 1 as Foliocob from CargosCli", de.cn, adOpenKeyset, adLockReadOnly
    varFolioCob = rs!foliocob
    rs.Close
    
    If optExportacion Then varNacional = "NO" Else varNacional = "SI"
    
    ' folio Y ENCABEZADO DE kardex
    
    'If optPorPares Then
    '    rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardex from enckardexpt", de.cn, adOpenKeyset, adLockReadOnly
    '    varFolioKardexPT = rs!foliokardex
    '    de.cn.Execute "insert enckardexpt values(" & varFolioKardexPT & ", 5," & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & varSerie & "-" & varFolioFac & "', 'VENTA EN LINEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "')"
    'Else
    '    rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardex from enckardexptPORLOTES", de.cn, adOpenKeyset, adLockReadOnly
    '    varFolioKardexPT = rs!foliokardex
    '    de.cn.Execute "insert enckardexptPORLOTES values(" & varFolioKardexPT & ", 5," & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & varSerie & "-" & varFolioFac & "', 'VENTA EN LINEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "')"
    'End If

    ' inserto encabezados si la factura es directa
    Dim VarSal
    If Trim(txtSalida) = "" Then VarSal = 0 Else VarSal = Trim(txtSalida)
    If VarSal = 0 Then
    
        If optPorPares Then
            rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardex from enckardexpt", de.cn, adOpenKeyset, adLockReadOnly
            varFolioKardexPT = rs!foliokardex
            de.cn.Execute "insert enckardexpt values(" & varFolioKardexPT & ", 5," & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & varSerie & "-" & varFolioFac & "', 'VENTA EN LINEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
        Else
            If optPorLote Then
                rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardex from enckardexptporlotes", de.cn, adOpenKeyset, adLockReadOnly
                varFolioKardexPT = rs!foliokardex
                de.cn.Execute "insert enckardexptporlotes values(" & varFolioKardexPT & ", 5," & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & varSerie & "-" & varFolioFac & "', 'VENTA EN LINEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
            Else
                rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardex from enckardexptporMEDIA", de.cn, adOpenKeyset, adLockReadOnly
                varFolioKardexPT = rs!foliokardex
                de.cn.Execute "insert enckardexptporMEDIA values(" & varFolioKardexPT & ", 5," & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & varTipo & "-" & varSerie & "-" & varFolioFac & "', 'VENTA EN LINEA', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
    
            End If
        End If
    End If
    
    de.cn.Execute "insert encfacturas values('" & varTipo & "', '" & cboSeries.Text & "', " & varFolioFac & ", '" & varFormaFAC & "', " & Val(txtCliente) & ", " & Val(txtRazonSocial) & ", " & Val(Format(txtSubtotal, "#0.00")) & ", " & Val(Format(txtPorcentajeDesc, "#0.00")) & ", " & Val(Format(txtDescuento, "#0.00")) & ", " & Val(Format(txtIVA, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & varNacional & "', '" & FechaServidor & "', " & Val(txtVendedor) & ", 'A', 'NO', " & varFolioCob & ", " & varFolioKardexPT & ", " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & Trim(txtObservaciones) & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101', ''," & VarSal & ")"
    de.cn.Execute "insert CargosCli values( " & varFolioCob & ", " & Val(txtCliente) & ", " & Val(txtRazonSocial) & ", '" & FechaServidor & "', " & varConceptoCob & ", '" & varTipo & "-" & cboSeries.Text & "-" & varFolioFac & "', " & Val(Format(txtTotal, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", " & Val(txtVendedor) & ", '" & varTipo & "', 'FACTURA EN LINEA', '" & varUsuario & "', '" & FechaYHoraServidor & "')"
    
    

    If optA Then
        de.cn.Execute "insert documentos values('FACTURA', '" & varSerie & "', " & varFolioFac & ", '" & FechaServidor & "', 1, '20010101', " & Val(Format(txtDescuento, "#0.00")) & ", 'NINGUNO', '" & cboCondicion.Text & "', " & varRetenciones & ", " & varTasaIVA & ", " & varTasaIVARet & ", " & varTasaISRRet & ", " & Val(Format(txtSubtotal, "#0.00")) & ", " & Val(Format(txtIVA, "#0.00")) & ", " & varMontoIVARet & ", " & varMontoISRRet & ", " & Val(Format(txtTotal, "#0.00")) & ", " & Val(txtCliente) & ", '" & Trim(lblRazonSocial) & "', '" & UCase(Trim(lblRFC)) & "', '" & Trim(lblCalle) & "', '" & Trim(lblExt) & "', '" & Trim(lblInt) & "', '" & Trim(lblColonia) & "', '" & Trim(lblLocalidad) & "', '', '" & Trim(lblCiudad) & "', '" & Trim(lblEstado) & "', '" & Trim(varPaisSAT) & "', '" & Trim(lblCP) & "', '', '', '', '', '', '', '', '', '', '', '', '', '" & Trim(txtObservaciones) & "', '', '', 0, 0, 0, '" & varMonedaSAT & "', " & Val(txtTipoCambio) & ", 0, '20000101', '" & _
        Trim(Left(cboFormaPago.Text, 5)) & "', '" & Trim(Left(cboMetodoPago.Text, 5)) & "', '" & rsEmpresa!lugarexpedicion & "', '" & Trim(txtCtaBancaria) & "', " & varParcialidadI & ", " & varParcialidadF & ", '" & rsEmpresa!regimen & "', 0, '', '20000101', '', '20000101', '', '', '', '', '" & Trim(Left(cboUso.Text, 5)) & "', '" & varTipoFactorIVA & "','" & Year(Date) & "','" & Trim(Left(cboMeses.Text, 2)) & "','" & Trim(Left(cboPeriodicidad.Text, 2)) & "','" & Trim(lblRegimenFiscalReceptor) & "','','')"
    End If
    
    '  INSERTO EL DETALLE
    With sprDet
        For r = 1 To .MaxRows
            varImporte = 0
            varDescuento = 0
            varIVA = 0
            varcveProdSAT = ""
            varcveUnidadSAT = ""
            varEquivalencia = ""
            
            .Row = r
            .Col = 2: varPedido = Val(.Text)
            .Col = 3: varLote = Val(.Text)
            
            .Col = 4: varProducto = Val(.Text)
            .Col = 5: varEstilo = Trim(.Text)
            '.Col = 5: varCorr = Val(.Text)
            .Col = 6: varDescCorr = Trim(.Text)
            '.Col = 6: varComb = Val(.Text)
            .Col = 7: varDescComb = Trim(.Text)
            .Col = 8: varObsRen = Trim(.Text)

            .Col = 9: varCant = Val(Format(.Text, "#0.00"))
            .Col = 10: varPU = Val(Format(.Text, "#0.00"))

            .Col = 11: varImporte = Val(Format(.Text, "#0.00"))
            .Col = 12: varDescuento = Val(Format(.Text, "#0.00"))
            .Col = 13: varIVA = Val(Format(.Text, "#0.00"))
            .Col = 14: varcveProdSAT = Trim(.Text)
            .Col = 15: varcveUnidadSAT = Trim(.Text)
            .Col = 17: varEquivalencia = Trim(.Text)
            
            ' reviso por último las existencias e inserto detalles en kardex y afecto inventarios
            'si hay salida previa omite esta parte
            If VarSal = 0 Then
                If optPorPares Then
                    If rsExistencias.State = 1 Then rsExistencias.Close
                    rsExistencias.Open "select existencia from inventariopt where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and producto = " & varProducto, de.cn, adOpenKeyset, adLockReadOnly
                    If rs.RecordCount > 0 Then
                        If rsExistencias!Existencia < varCant Then MsgBox "No hay existencia suficiente para  " & vbCr & " Estilo : " & varEstilo & vbCr & "Corria : " & varCorr & vbCr & "Combinación : " & varComb & vbCr & "Almacén : " & cboAlmacen.ItemData(cboAlmacen.ListIndex), vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    Else
                        MsgBox "No se localiza producto :" & vbCr & "Estilo : " & varEstilo & vbCr & "Corria : " & varCorr & vbCr & "Combinación : " & varComb & vbCr & "Almacén : " & cboAlmacen.ItemData(cboAlmacen.ListIndex), vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                    
                    de.cn.Execute "insert detkardexpt values(" & varFolioKardexPT & ", " & r & ", " & varProducto & ", " & varCant & ",0)"
                Else
                    If optPorLote Then
                        If varLote < 1 Then MsgBox "El renglón :  " & r & "  no tiene lote asignado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        If varPedido < 1 Then MsgBox "El renglón :  " & r & "  no tiene pedido asignado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        varClientePed = 0
                        'aqui tengo que buscar de que cliente es ese lote a traves del pedido para saber de donde descontar
                        Dim rsBusCliPed As ADODB.Recordset
                        Set rsBusCliPed = New ADODB.Recordset
                        rsBusCliPed.Open "Select cliente from vwLotesxPedido where lote= " & varLote & " and pedido = " & varPedido & " ", de.cn, adOpenKeyset, adLockReadOnly
                        If rsBusCliPed.RecordCount = 0 Then
                            MsgBox "No se localiza el cliente del pedido indicado. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                            
                        Else
                            varClientePed = rsBusCliPed!cliente
                        End If
                        rsBusCliPed.Close
                        If varClientePed = 0 Then MsgBox "El Cliente del pedido " & varPedido & " no es valido ", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        If rsExistencias.State = 1 Then rsExistencias.Close
                        rsExistencias.Open "select existencia from INVENTARIOPTPORLOTES where ALMACEN = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and lote = " & varLote & " and cveCliente= " & varClientePed & " ", de.cn, adOpenKeyset, adLockReadOnly
                        If rsExistencias.RecordCount > 0 Then
                            If rsExistencias!Existencia < varCant Then MsgBox "No hay existencia suficiente para el lote  " & varLote & " con el pedido " & varPedido & " ", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        Else
                            MsgBox "No se localiza existencia del lote en el almacén indicado. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        End If
                        
                        de.cn.Execute "insert detkardexptporlotes values(" & varFolioKardexPT & ", " & r & ", " & varLote & ", " & varCant & ")"
                     Else
                        If OptPormedia Then
                            If varLote < 1 Then MsgBox "El renglón :  " & r & "  no tiene MEDIA asignada", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                            If rsExistencias.State = 1 Then rsExistencias.Close
                            rsExistencias.Open "select existencia from INVENTARIOPTPORmedia where ALMACEN = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and media = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                            If rsExistencias.RecordCount > 0 Then
                                If rsExistencias!Existencia < varCant Then MsgBox "No hay existencia suficiente para la media con serie  " & varLote, vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                            Else
                                MsgBox "No se localiza existencia de la media en el almacén indicado. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                            End If
                            
                            de.cn.Execute "insert detkardexptpormedia values(" & varFolioKardexPT & ", " & r & "," & varProducto & ", " & varLote & ", " & varCant & ")"
                        End If
                     End If
                End If
            End If

            ' inserto detalle de factura
            de.cn.Execute "insert detfacturas values('" & varTipo & "', '" & cboSeries.Text & "', '" & varFolioFac & "', " & r & ", " & varPedido & ", " & varLote & ", " & varProducto & ", " & varPU & ", " & varCant & ", " & varDescuento & ", " & varIVA & ", " & varImporte & ", '" & varObsRen & "', '" & varEquivalencia & "')"
            
            
            ' si es fiscal, insert en documentosdetalle
            '-- 2017/04/17 agregar el lote a la descripciòn en FEL
            '************comente este modulo para que lo guarde desde el grid acumulado
'            If optA Then
'                'varDescripcion = Trim("L. " & VarLote & " - " & Trim(varEstilo) & "-" & Trim(varComb) & " " & Trim(varDescCorr) & " " & Trim(varDescComb) & " - " & varObsRen)
'                If optPorLote Then
'                    varDescripcion = Trim("L. " & varLote & " - " & Trim(varEstilo) & "-" & Trim(varComb) & " " & Trim(varDescCorr) & " " & Trim(varDescComb) & " - " & varObsRen)
'                Else
'                    varDescripcion = "Est. " & Trim(Trim(varEstilo) & " - " & Trim(varDescCorr) & " " & Trim(varDescComb))
'                    If Trim(varObsRen) <> "" Then varDescripcion = varDescripcion & " - " & Trim(varObsRen)
'                End If
'                'aqui tengo que guardar del grid acumulado
'                de.cn.Execute "insert documentosdetalle values('FACTURA', '" & varSerie & "', " & varFolioFac & ", " & r & ", 0, " & varCant & ", '" & varDescripcion & "', 0, 'PRS', " & varPU & ", 0, '', " & varImporte & ", " & varDescuento & ", " & varIVA & ", '" & varcveProdSAT & "', '" & varcveUnidadSAT & "')"
'            End If
            '*****************hasta aqui comente todo
            'igua aqui si hay salida previa no descuenta la existencia
            If VarSal = 0 Then
                If optPorPares Then ' si es por pares, afecto kardex e inventario
                    de.cn.Execute "update inventariopt set existencia = existencia - " & varCant & " where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and producto = " & varProducto
                Else
                    If optPorLote Then
                    ' si es por lote solo afecto tabla de programa para descontar la existencia del lote
                    de.cn.Execute "update inventarioptPORLOTES set existencia = existencia - " & varCant & " where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and lote = " & varLote & " and cvecliente= " & varClientePed
                    Else
                       If OptPormedia Then
                    
                        de.cn.Execute "update inventarioptPORMEDIA set existencia = existencia - " & varCant & " where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and MEDIA = " & varLote
                       End If
                    End If
                End If
            End If
        Next
    End With
    
    '+++++++++++++++++++++++agregado x lupita monjaraz para el grid acumulado
    With sprDetAcum
        For r = 1 To .MaxRows
            varImporte = 0
            varDescuento = 0
            varIVA = 0
            varcveProdSAT = ""
            varcveUnidadSAT = ""
            varEquivalencia = ""
            
            .Row = r
            .Col = 2: varPedido = Val(.Text)
            .Col = 3: varLote = Val(.Text)
            
            .Col = 4: varProducto = Val(.Text)
            .Col = 5: varEstilo = Trim(.Text)
            '.Col = 5: varCorr = Val(.Text)
            .Col = 6: varDescCorr = Trim(.Text)
            '.Col = 6: varComb = Val(.Text)
            .Col = 7: varDescComb = Trim(.Text)
            .Col = 8: varObsRen = Trim(.Text)

            .Col = 9: varCant = Val(Format(.Text, "#0.00"))
            .Col = 10: varPU = Val(Format(.Text, "#0.00"))

            .Col = 11: varImporte = Val(Format(.Text, "#0.00"))
            .Col = 12: varDescuento = Val(Format(.Text, "#0.00"))
            .Col = 13: varIVA = Val(Format(.Text, "#0.00"))
            .Col = 14: varcveProdSAT = Trim(.Text)
            .Col = 15: varcveUnidadSAT = Trim(.Text)
            .Col = 17: varEquivalencia = Trim(.Text)
            

            ' inserto detalle de factura
            de.cn.Execute "insert detfacturasacum values('" & varTipo & "', '" & cboSeries.Text & "', " & varFolioFac & ", " & r & ", " & varPedido & ", " & varLote & ", " & varProducto & ", " & varPU & ", " & varCant & ", " & varDescuento & ", " & varIVA & ", " & varImporte & ", '" & varObsRen & "', '" & varEquivalencia & "')"
        
            
            ' si es fiscal, insert en documentosdetalle
            '-- 2017/04/17 agregar el lote a la descripciòn en FEL
            If optA Then
                'varDescripcion = Trim("L. " & VarLote & " - " & Trim(varEstilo) & "-" & Trim(varComb) & " " & Trim(varDescCorr) & " " & Trim(varDescComb) & " - " & varObsRen)
                If optPorLote Then
                    varDescripcion = Trim("L. " & varLote & " - " & Trim(varEstilo) & "-" & Trim(varComb) & " " & Trim(varDescCorr) & " " & Trim(varDescComb) & " - " & varObsRen)
                Else
                    If optPorPares Then
                        varDescripcion = "Est. " & Trim(Trim(varEstilo) & " - " & Trim(varDescCorr) & " " & Trim(varDescComb))
                        If Trim(varObsRen) <> "" Then varDescripcion = varDescripcion & " - " & Trim(varObsRen)
                    Else
                        If OptPormedia Then
                            varDescripcion = Trim("M. " & varLote & " - " & Trim(varEstilo) & "-" & Trim(varComb) & " " & Trim(varDescCorr) & " " & Trim(varDescComb) & " - " & varObsRen)
                        End If
                    
                    End If
                End If
                'aqui tengo que guardar del grid acumulado
                'aqui debo agregar la modificacion, si el producto tiene equivalencia entonce en lugar de vardescripcion guarda varequivalencia
                If Trim(varEquivalencia) <> "" Then
                    'suplanta la descripcion
                    varDescripcion = varEquivalencia
                End If
                de.cn.Execute "insert documentosdetalle values('FACTURA', '" & varSerie & "', " & varFolioFac & ", " & r & ", 0, " & varCant & ", '" & varDescripcion & "', 0, 'PRS', " & varPU & ", 0, '', " & varImporte & ", " & varDescuento & ", " & varIVA & ", '" & varcveProdSAT & "', '" & varcveUnidadSAT & "')"
            End If
            
        Next
    End With

    
    
    '+++++++++++++++++++++++++fin
    
    
    de.cn.CommitTrans
    varTrans = False
    MsgBox "Documento almacenado con éxito", vbInformation, "Mensaje"
    rsNavega.Requery
    txtFactura = varFolioFac
    MuestraDatos
    If optA Then
        MsgBox "Para terminar el documento, debe TIMBRARLO", vbExclamation, "Mensaje"
    Else
        btnImprimir_Click
    End If

    'btnNuevo_Click
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error

    If lblIndica <> "CONSULTA" Then MsgBox "No está en modo de cunsulta. Impresión no permitida", vbCritical, "Error": Exit Sub
    If Trim(txtFactura) = "" Then MsgBox "Indique el número de factura", vbCritical, "Mensaje": Exit Sub

    Dim varTipo As String

'    Dim rs As ADODB.Recordset
'
'    Set rs = New ADODB.Recordset

    If optA Then varTipo = "A"
    If optB Then varTipo = "B"
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select * from configuraciones", de.cn, adOpenStatic, adLockReadOnly
    With arRemision
        If rs.RecordCount > 0 Then
            If rs!mostrarpagare Then .Shape12.BackStyle = ddBKTransparent Else .Shape12.BackStyle = ddBKNormal
        End If
        .adoDatos.ConnectionString = de.cn.ConnectionString
        'aqui cambie de detfacturas a detfacturasacum ' Lupita Monjaraz
        .adoDatos.Source = "select e.Tipo + '-' + ltrim(rtrim(e.Serie)) as TipoSerie, ltrim(rtrim(convert(varchar, e.NumFactura))) as folio " & _
            ", c.cveCliente, c.cliente " & _
            ", rs.cverazonsocial, rs.razonsocial, rs.calle  + ' Ext. ' + rs.exterior + ' Int. ' + rs.interior + ', ' + rs.colonia + ', ' + cd.ciudad + ', ' + edo.estado + ', ' +  p.pais + ', ' + rs.cp as Direccion, rs.RFC, e.Observaciones as ObsFactura" & _
            ", e.estatus, e.FechaEmision, e.subtotal, e.porcentajedesc, e.descuento, e.iva, e.total " & _
            ", d.renglon, " & _
            "case when isnull(d.DescripcionCliente,'')='' then 'L.' + ltrim(rtrim(convert(varchar, d.lote))) + ', Est. ' + vwP.estilo + ', ' + vwP.corrida + ', '  + vwP.Combinacion else d.Descripcioncliente end   as descripcion, " & _
            " d.Precio, d.Cantidad, d.Importe, d.Observaciones as ObsRen, 'PRS' as Unidad " & _
            "from EncFacturas e " & _
            "inner join CLIENTES c on e.Cliente = c.cvecliente " & _
            "inner join razonessociales rs on e.Cliente = rs.cliente and e.razonsocial = rs.cverazonsocial " & _
            "inner join ciudades cd on rs.ciudad = cd.cveciudad " & _
            "inner join estados edo on cd.estado = edo.cveestado " & _
            "inner join paises p on edo.pais = p.cvepais " & _
            "inner join DetFacturasAcum d on e.numfactura = d.numfactura and e.tipo = d.tipo and e.serie = d.Serie " & _
            "inner join productos pr on d.producto = pr.cveproducto " & _
            "inner join vwProductos vwP on pr.cveProducto = vwp.cveProducto " & _
            "where e.tipo = '" & varTipo & "' and e.serie = '" & cboSeries.Text & "' and e.NumFactura = " & Val(txtFactura) & _
            " order by d.renglon "
        
'        rs.Open "select razonsocial from encfacturas where tipo = '" & varTipo & "' and serie = '" & cboSeries.Text & "' and NumFactura = " & Val(txtFactura), de.cn, adOpenKeyset, adLockReadOnly
'        If rs!razonsocial > 0 Then
'            .adoDatos.Source = "select e.Tipo + '-' + ltrim(rtrim(e.Serie)) as TipoSerie, ltrim(rtrim(convert(varchar, e.NumFactura))) as folio, c.num_cli, c.nom_cli, rs.cverazonsocial, rs.razonsocial, rs.calle  + ' Ext. ' + rs.exterior + ' Int. ' + rs.interior + ', ' + rs.colonia + ', ' + cd.ciudad + ', ' + edo.estado + ', ' +  p.pais + ', ' + c.cop_cli as Direccion, c.RFC_CLI, e.Observaciones, e.estatus, e.FechaEmision, e.subtotal, e.porcentajedesc, e.descuento, e.iva, e.total , d.renglon, 'L.' + ltrim(rtrim(convert(varchar(7), d.lote))) + '  ' + d.estilo + '-' + convert(varchar(3), cc.cla_comb) + ' ' + cr.des_corr + ' '  + cc.cma_comb  as descripcion, d.Precio, d.Cantidad, d.Importe, d.Observaciones as ObsRen, 'PRS' as Unidad " & _
'                ", d.renglon, d.estilo + '-' + convert(varchar(3), cc.cla_comb) + ' ' + cr.des_corr + ' '  + cc.cma_comb  as descripcion, d.Precio, d.Cantidad, d.Importe, d.Observaciones as ObsRen, 'PRS' as Unidad " & _
'                "from EncFacturas e " & _
'                "inner join CLIENTES c on e.Cliente = c.NUM_CLI " & _
'                "inner join razonessociales rs on e.Cliente = rs.cliente and e.razonsocial = rs.cverazonsocial " & _
'                "inner join ciudades cd on rs.ciudad = cd.cveciudad " & _
'                "inner join estados edo on cd.estado = edo.cveestado " & _
'                "inner join paises p on edo.pais = p.cvepais " & _
'                "inner join DetFacturas d on e.numfactura = d.numfactura and e.tipo = d.tipo and e.serie = d.Serie " & _
'                "inner join corridas cr on d.Corrida = cr.Cla_Corr " & _
'                "inner join COMBINAC cc on d.Combinacion = cc.Cla_Comb and d.Estilo = cc.Est_Comb " & _
'                "where e.tipo = '" & varTipo & "' and e.serie = '" & cboSeries.Text & "' and e.NumFactura = " & Val(txtFactura) & _
'                " order by d.renglon "
'        Else
'            .adoDatos.Source = "select e.Tipo + '-' + ltrim(rtrim(e.Serie)) as TipoSerie, ltrim(rtrim(convert(varchar, e.NumFactura))) as folio, c.num_cli, c.nom_cli, c.cal_cli + ' Ext. ' + c.numext + ' Int. ' + c.numint + ', ' + c.col_cli + ', ' + cd.ciudad + ', ' + edo.estado + ', ' +  p.pais + ', ' + c.cop_cli as Direccion, c.RFC_CLI, e.Observaciones, e.estatus, e.FechaEmision, e.subtotal, e.porcentajedesc, e.descuento, e.iva, e.total, '' as cverazonsocial, '' as razonsocial " & _
'                ", d.renglon, d.estilo + '-' + convert(varchar(3), cc.cla_comb) + ' ' + cr.des_corr + ' '  + cc.cma_comb  as descripcion, d.Precio, d.Cantidad, d.Importe, d.Observaciones as ObsRen, 'PRS' as Unidad " & _
'                "from EncFacturas e " & _
'                "inner join CLIENTES c on e.Cliente = c.NUM_CLI " & _
'                "inner join ciudades cd on c.ciu_cli = cd.cveciudad " & _
'                "inner join estados edo on cd.estado = edo.cveestado " & _
'                "inner join paises p on edo.pais = p.cvepais " & _
'                "inner join DetFacturas d on e.numfactura = d.numfactura and e.tipo = d.tipo and e.serie = d.Serie " & _
'                "inner join corridas cr on d.Corrida = cr.Cla_Corr " & _
'                "inner join COMBINAC cc on d.Combinacion = cc.Cla_Comb and d.Estilo = cc.Est_Comb " & _
'                "where e.tipo = '" & varTipo & "' and e.serie = '" & cboSeries.Text & "' and e.NumFactura = " & Val(txtFactura) & _
'                " order by d.renglon "
'        End If

        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200

        .lblFecImpresa = FechaYHoraNormalServidor

        .lblImpConLetra = UCase(EnLetras(Format(.adoDatos.Recordset!Total, "#0.00"), "PESOS"))
        
        ' datos del pagaré
        .lblDia = Day(.adoDatos.Recordset!Fechaemision)
        
'        Select Case Month(.adoDatos.Recordset!FECHAEMISION)
'            Case 1
'                varMes = "Enero"
'            Case 2
'                varMes = "Febrero"
'            Case 3
'                varMes = "Marzo"
'            Case 4
'                varMes = "Abril"
'            Case 5
'                varMes = "Mayo"
'            Case 6
'                varMes = "Junio"
'            Case 7
'                varMes = "Julio"
'            Case 8
'                varMes = "Agosto"
'            Case 9
'                varMes = "Septiembre"
'            Case 10
'                varMes = "Octubre"
'            Case 11
'                varMes = "Noviembre"
'            Case 12
'                varMes = "Diciembre"
'        End Select
'
'        .lblAño = Year(.adoDatos.Recordset!FECHAEMISION)
'        .lblMonto = Format(.adoDatos.Recordset!Total, "#,##0.00")
'        .lblImporteLetraPagare = UCase(EnLetras(Format(.adoDatos.Recordset!Total, "#0.00"), "PESOS"))
'        .lblInteres = "0.00"
        
        .Show
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnIndividual_Click()
    Dim x, Y
    sprDetAcum.MaxRows = 0
    sprDetAcum.MaxRows = sprDet.MaxRows
    
    For x = 1 To sprDet.MaxRows
        sprDet.Row = x
        sprDetAcum.Row = x
        For Y = 1 To 17
            If Y <> 16 Then
                sprDet.Col = Y
                sprDetAcum.Col = Y
                sprDetAcum.Text = sprDet.Text
            End If
        Next Y
        
    
    Next x
    SSTab1.TabCaption(1) = " Acumulados ( " & lblTotalCant & " )"
    SSTab1.Tab = 1
End Sub

Private Sub btnNuevo_Click()
    txtFactura = ""
    limpiaObjetos
    
    SSTab1.Tab = 0
    
    optA.Enabled = True
    optB.Enabled = True
    optPorPares.Enabled = True
    optPorLote.Enabled = True
    optNacional.Enabled = True
    optExportacion.Enabled = True

    cboMonedas.Enabled = True
    cboAlmacen.Enabled = True
    cboAlmacen.ListIndex = 0
    txtVendedor.Enabled = True
    txtVendedor = ""
    cboMetodoPago.Enabled = True
    cboCondicion.Enabled = True
    cboSeries.Enabled = True
    cboUso.Enabled = True
    cboFormaPago.Enabled = True
    txtCtaBancaria.Enabled = True
        
    'txtTipoCambio.Enabled = True
    txtDescuento.Enabled = True
    txtDescuento = "0"
    
    txtPorcentajeDesc = "0"
    cboSeries.Enabled = True
    
    optNacional.Enabled = True
    optExportacion.Enabled = True
    
    optLPreciosPorCte.Enabled = True
    optLPreciosGeneral.Enabled = True
    
    'optUnaSolaExhibicion.Enabled = True
    'optParcialidades.Enabled = True
        
    lblIndica = "NUEVO"
    lblEstatus = ""
    txtCliente.SetFocus
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MoveFirst
            txtFactura = !NUMFACTURA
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
            txtFactura = !NUMFACTURA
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

            txtFactura = !NUMFACTURA
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cboAlmacen_KeyPress(KeyAscii As Integer)
    If lblIndica = "NUEVO" Then sprDet.MaxRows = 0
End Sub

Private Sub cboCondicion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboMetodoPago.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub cboFormaPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCtaBancaria.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub cboMetodoPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboFormaPago.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub cboMonedas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLote.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub cboSeries_Click()
    On Error GoTo error
    If lblIndica = "NUEVO" Then
        sprDet.MaxRows = 0
        SumaTotales
    Else
        btnNuevo_Click
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cboSeries_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
End Sub

Private Sub cboUso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboMonedas.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub Command1_Click()
'If optPorPares = False And optporlotes = False And OptPormedia = False Then
'    MsgBox "Seleccione primero la forma del movimiento"
'    Exit Sub
'End If
txtSalida.Text = ""
If txtCliente <> "" Then
    frmSalidasxAplicar.txtCliente = txtCliente
    'frmSalidasxAplicar.txtCliente_Validate True
Else
    frmSalidasxAplicar.Option2 = True
End If

frmSalidasxAplicar.Show 1

If txtSalida.Text = "" Then
    Exit Sub
Else
    txtSalida_Validate True
End If



End Sub

Private Sub Form_Load()
    On Error GoTo error

   ' LlenaVendedores
    LlenaAlmacenes
    
    LlenaUsoCFDI
    LlenaMonedas
    LlenaMetodoPago
    LlenaUsoCFDI
    LlenaFormaPago
    LlenaCondicionesPago
    'version 4.0 meses y peridicidad
Dim rsMeses As ADODB.Recordset
Dim rsperiodicidad As ADODB.Recordset
Set rsMeses = New ADODB.Recordset
rsMeses.Open "select * from meses order by clavemes ", de.cn, adOpenKeyset, adLockReadOnly

Do While Not rsMeses.EOF
    cboMeses.AddItem rsMeses!clavemes + ". " + rsMeses!Mes
    cboMeses.ItemData(cboMeses.NewIndex) = CInt(rsMeses.Fields(0).Value)
    rsMeses.MoveNext
Loop

Set rsperiodicidad = New ADODB.Recordset
rsperiodicidad.Open "select * from periodicidad order by claveperiodo ", de.cn, adOpenKeyset, adLockReadOnly

Do While Not rsperiodicidad.EOF
    cboPeriodicidad.AddItem rsperiodicidad!claveperiodo + ". " + rsperiodicidad!periodo
    cboPeriodicidad.ItemData(cboPeriodicidad.NewIndex) = CInt(rsperiodicidad.Fields(0).Value)
    rsperiodicidad.MoveNext
Loop
cboMeses.ListIndex = Month(Date) - 1
cboPeriodicidad.ListIndex = 0
'fin version 40
    
    
    sprDet.MaxRows = 0

    Set rsNavega = New ADODB.Recordset
    LlenaNavega
    Dim rsUs As ADODB.Recordset
    Set rsUs = New ADODB.Recordset
    rsUs.Open "Select modificaprecio from usuarios where cveusuario= " & varUsuario & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rsUs!modificaprecio <> 1 Then
        txtPU.Locked = True
    Else
        txtPU.Locked = False
    End If
    rsUs.Close
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    SSTab1.Width = Me.Width - 800
    sprDet.Width = SSTab1.Width - 400
    sprDetAcum.Width = sprDet.Width
End Sub

Private Sub optA_Click()
    On Error GoTo error
    btnNuevo_Click
    LlenaSeries
    LlenaNavega
    fraDatosFE.Visible = True
    fraNacionalExp.Visible = True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optB_Click()
    On Error GoTo error
    btnNuevo_Click
    LlenaSeries
    LlenaNavega
    fraDatosFE.Visible = False
    optNacional.Enabled = True
    fraNacionalExp.Visible = False
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optExportacion_Click()
    If lblIndica = "NUEVO" Then SumaTotales
End Sub

Private Sub optNacional_Click()
    If lblIndica = "NUEVO" Then SumaTotales
End Sub

Private Sub optPorLote_Click()
    txtEstilo = ""
    txtCorrida = ""
    txtComb = ""
    txtPU = ""
    txtCant = ""
    txtProducto = ""
    lblExis = ""
    btnBus.Visible = True
    txtLote.Visible = True
    lblLote.Visible = True
    Label38.Visible = True
    txtPedido.Visible = True
    sprDet.MaxRows = 0
    txtLote.SetFocus
End Sub

Private Sub OptPorMedia_Click()
 txtEstilo = ""
    txtCorrida = ""
    txtComb = ""
    txtPU = ""
    txtCant = ""
    txtProducto = ""
    lblExis = ""
    btnBus.Visible = True
    txtLote.Visible = True
    lblLote.Visible = True
    sprDet.MaxRows = 0
    
    txtLote.SetFocus
End Sub

Private Sub optPorPares_Click()
On Error Resume Next
    lblLote.Visible = False
    txtLote.Visible = False
    btnBus.Visible = False
    txtProducto = ""
    
    sprDet.MaxRows = 0
    txtProducto.SetFocus
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    If Col = 16 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub

        sprDet.DeleteRows Row, 1
        sprDet.MaxRows = sprDet.MaxRows - 1
        'quita el acumulado
        sprDetAcum.MaxRows = 0
        SSTab1.TabCaption(1) = "Acumulados ( 0 ) "
        SumaTotales
        If optPorPares Then txtProducto.SetFocus Else txtLote.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub TabStrip1_Click()

End Sub

Private Sub txtCant_Change()
    On Error GoTo error
    CalculaImporteRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCant_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPU.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    txtRazonSocial = ""
    LimpiaRazonSocial
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub

    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
            lblCliente = varDescAyuda
        End If
        txtCliente_Validate True
        If Trim(txtCliente) <> "" Then txtRazonSocial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    If lblIndica <> "NUEVO" Then Exit Sub

    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    Dim i As Integer
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If Val(txtCliente) = 0 Then MsgBox "Indique un cliente válido.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If rs!baja = 1 Then MsgBox "Cliente dado de baja, captura de factura no permitida.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
        
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente

        txtPorcentajeDesc = rs!descuento

        txtVendedor = rs!vendedor
        txtVendedor_Validate True
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Change()
    lblComb = ""
End Sub

Private Sub txtComb_GotFocus()
    SeleccionaTexto txtComb
End Sub

Private Sub txtComb_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
'    On Error GoTo error
'    If optPorLote Then KeyAscii = 0: Exit Sub
'    If KeyAscii = 13 Then
'        If Trim(txtComb) = "" Then
'            varAyudaCatalogo = "Combinaciones"
'            varEstiloAyuda = Trim(txtEstilo)
'            frmAyudaCatalogos.Show 1
'            txtComb = varcveAyuda
'            lblComb = varDescAyuda
'            txtObsRen.SetFocus
'        End If
'
'        txtComb_Validate True
'        BuscaPU
'        Exit Sub
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub txtComb_Validate(Cancel As Boolean)
'    On Error GoTo error
'    If Trim(txtComb) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from combinac where est_comb = '" & Trim(txtEstilo) & "' and cla_comb  = " & Val(txtComb), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        txtComb = rs!cla_comb
'        'lblComb = rs!mat_comb & "/" & rs!cma_comb & "/" & rs!cdu_comb
'        lblComb = rs!cma_comb
'        txtObsRen.SetFocus
'        BuscaPU
'    Else
'        MsgBox "No existe combinación con esta clave o no existe para el estilo indicado", vbCritical, "Mensaje"
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub txtctaBancaria_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then cboUso.SetFocus: KeyAscii = 0: Exit Sub
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtDescuento_Change()
    SumaTotales
End Sub

Private Sub txtDescuento_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub

    On Error GoTo error
    If KeyAscii = 13 Then txtDescuento_Validate True: Exit Sub

    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtDescuento, KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescuento_Validate(Cancel As Boolean)
    SumaTotales
End Sub

Private Sub txtEstilo_Change()
    lblEstilo = ""
End Sub

'Private Sub txtEstilo_Validate(Cancel As Boolean)
'    BuscaPU
'End Sub

Private Sub txtFactura_Change()
    limpiaObjetos
End Sub

Private Sub txtFactura_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtFactura) = "" Then Exit Sub

    MuestraDatos
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtIva_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtNuevoSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtObsRen_GotFocus()
    BuscaPU
End Sub

Private Sub txtObsRen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCant.SetFocus
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then If optPorLote Then txtLote.SetFocus Else txtProducto.SetFocus
End Sub

Private Sub txtPedido_Change()
    txtCant = ""
End Sub

Private Sub txtPedido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If optPorLote Then
            If Trim(txtPedido) = "" Then
                If Trim(txtLote) = "" Then MsgBox "Indique el lote.", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
                frmAyudaBuscaPedidoDeLote.Label1.Visible = True
                frmAyudaBuscaPedidoDeLote.txtLote.Visible = True
                'frmAyudaBuscaPedidoDeLote.Label1 = ""
                frmAyudaBuscaPedidoDeLote.txtLote = ""
                frmAyudaBuscaPedidoDeLote.Option1.Enabled = True
                frmAyudaBuscaPedidoDeLote.Option2.Enabled = True
                frmAyudaBuscaPedidoDeLote.Option2.Value = True
                
                
                frmAyudaBuscaPedidoDeLote.txtLote = Val(txtLote)
                frmAyudaBuscaPedidoDeLote.txtCliente = "" 'txtCliente
                varFilLotBus = ""
                frmAyudaBuscaPedidoDeLote.sprDet.Col = 17
                frmAyudaBuscaPedidoDeLote.sprDet.ColHidden = False
                frmAyudaBuscaPedidoDeLote.sprDet.Col = 16
                frmAyudaBuscaPedidoDeLote.sprDet.ColHidden = True
                frmAyudaBuscaPedidoDeLote.btnEnviar.Visible = False
                frmAyudaBuscaPedidoDeLote.Show 1
                txtPedido = varAyudaPedido
            End If
            
            txtPedido_Validate True
            If Trim(txtPedido) <> "" Then txtCant.SetFocus
        Else
            txtProducto.SetFocus
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Public Sub txtPedido_Validate(Cancel As Boolean)
    If Trim(txtPedido) = "" Then Exit Sub
    ' solo validar el pedido cuando se está vendiendo por lotes, ya que cuando es por pares no se indica un lote en particular, por lo que no tengo manera de relacionar el pedido con algún lote y entonces el pedido es opcional, ya que con la venta puede o no surtir un pedido
    If optPorLote Then
        Dim rs As ADODB.Recordset
        Dim rsPrsPendientes As ADODB.Recordset
        
        Set rs = New ADODB.Recordset
        Set rsPrsPendientes = New ADODB.Recordset
        
        rs.Open "select * from lotes where lote = " & Val(txtLote) & " and pedido = " & Val(txtPedido), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then
            MsgBox "No existe el pedido indicado o no pertenece al lote que desea vender.", vbCritical, "Mensaje"
            txtPedido = ""
            Exit Sub
        Else
            rsPrsPendientes.Open "select l.lote, l.pedido, sum(l.TotPrsProgramados) as TotPrsProgramados, isnull(Entregados.Entregados, 0) as Entregados, sum(l.TotPrsProgramados) - isnull(Entregados.Entregados, 0)+  (select isnull(sum(cantidad),0) from DetNCCtes  " & _
                " inner join EncNCCtes on DetNCCtes.FolioNC =EncNCCtes.FolioNC " & _
                " where EncNCCtes.Estatus='A' and DetNCCtes.lote=l.Lote and DetNCCtes.PedidoFac=l.Pedido ) as pendientes " & _
                "from lotes l " & _
                "left join(select d.lote, sum(d.Cantidad) as Entregados " & _
                        "from encfacturas e " & _
                        "inner join detfacturas d on e.tipo = d.tipo and e.Serie = d.Serie and e.NumFactura = d.NumFactura " & _
                        "where e.estatus = 'A' and d.lote = " & Val(txtLote) & " and pedido = " & Val(txtPedido) & _
                        "group by d.Lote) Entregados on l.lote = entregados.lote " & _
                "Where l.Lote = " & Val(txtLote) & " and pedido = " & Val(txtPedido) & _
                "group by l.lote, l.pedido, Entregados.Entregados", de.cn, adOpenKeyset, adLockReadOnly
                
            If rsPrsPendientes.RecordCount > 0 Then
                If rsPrsPendientes!pendientes <= 0 Then MsgBox "Pares completamente entregados de el lote y pedido indicados.", vbCritical, "Mensaje": txtPedido = "": Exit Sub
                
                txtCant = rsPrsPendientes!pendientes
            Else
                MsgBox "No se localiza información con el lote y pedido indicado. ", vbCritical, "Mensaje"
                txtPedido = ""
            End If
        End If
    End If
End Sub

Private Sub txtPorcentajeDesc_Change()
    On Error GoTo error
    
    sprDetAcum.MaxRows = 0
    SSTab1.Tab = 0
    
    SSTab1.TabCaption(1) = "Acumulados ( 0 ) "
    
    'SumaTotales
    Dim varDescuento As Double
    Dim r As Double
    Dim varIVA As Double
    Dim varImporte As Double
    
    Dim rs As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    
    If optA Then
        rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            varIVA = rs!iva / 100
        Else
            MsgBox "No existen datos de la empresa para recuperar el IVA. Verifíquelo", vbCritical, "Mensaje"
            Exit Sub
        End If
        rs.Close
    Else
        varIVA = 0
    End If
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 11: varImporte = Val(Format(.Text, "#0.00"))
                varDescuento = varImporte * (Val(Format(txtPorcentajeDesc, "#0.00")) / 100)
                .Col = 12: .Text = Format(varDescuento, "#,##0.00")
                .Col = 13: .Text = Format((varImporte - varDescuento) * varIVA, "#,##0.00")
            Next
        End If
    End With
    
    SumaTotales
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPorcentajeDesc_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
End Sub

Private Sub txtProducto_Change()
    txtEstilo = ""
    txtCorrida = ""
    txtComb = ""
    txtPU = ""
    txtCant = ""
    lblExis = ""
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If optPorLote Then KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            varAyudaCatalogo = "Productos"
            'frmAyudaCatalogos.Show 1
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
        End If
        
        txtProducto_Validate True
        txtCant.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProducto) = "" Then Exit Sub
    
    BuscaProducto
    BuscaPU
    If optPorPares Then
        buscaEx
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub buscaEx()
Dim rsbusex As ADODB.Recordset
Set rsbusex = New ADODB.Recordset
rsbusex.Open "select * from inventariopt where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly

        If rsbusex.RecordCount > 0 Then
            lblExis = Format(rsbusex!Existencia, "#0")
        Else
            lblExis = "0"
            
        End If
rsbusex.Close
End Sub
Private Sub txtPU_Change()
    On Error GoTo error
    
    CalculaImporteRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPU_GotFocus()
    SeleccionaTexto txtPU
End Sub

Private Sub txtPU_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
    
        txtPU_Validate False
        Exit Sub
    End If
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto Trim(txtPU), KeyAscii
End Sub

Private Sub txtCorrida_Change()
    lblCorrida = ""
End Sub

Private Sub txtCorrida_GotFocus()
    SeleccionaTexto txtCorrida
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
'    On Error GoTo error
'    If optPorLote Then KeyAscii = 0: Exit Sub
'
'    If KeyAscii = 13 Then
'        If Trim(txtCorrida) = "" Then
'            varAyudaCatalogo = "Corridas"
'            frmAyudaCatalogos.Show 1
'            txtCorrida = varcveAyuda
'            lblCorrida = varDescAyuda
'            txtComb.SetFocus
'            Exit Sub
'        End If
'
'        txtCorrida_Validate True
'        BuscaPU
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub txtCorrida_Validate(Cancel As Boolean)
'    On Error GoTo error
'    If Trim(txtCorrida) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from corridas where cla_corr = " & Trim(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        txtCorrida = rs!cla_corr
'        lblCorrida = rs!Des_Corr
'        txtComb.SetFocus
'        BuscaPU
'    Else
'        MsgBox "No existe corrida con esta clave", vbCritical, "Mensaje"
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub txtEstilo_GotFocus()
    SeleccionaTexto txtEstilo
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
'    On Error GoTo error
'    If optPorLote Then KeyAscii = 0: Exit Sub
'
'    If KeyAscii = 13 Then
'        If Trim(txtEstilo) = "" Then
'            varAyudaCatalogo = "Estilos"
'            frmAyudaCatalogos.Show 1
'            txtEstilo = varDescAyuda
'            txtCorrida.SetFocus
'        Else
'            txtCorrida.SetFocus
'        End If
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFactura_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtFactura) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find "numfactura = " & Val(txtFactura)
            End If

            txtFactura_Validate True
            txtCliente.SetFocus: Exit Sub
        End If
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtLote_Change()
    txtProducto = ""
    txtPedido = ""
End Sub

Private Sub txtlote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtLote_Validate True
        
        If Trim(txtLote) <> "" Then
            If Trim(txtPedido) <> "" Then
                txtCant.SetFocus
            Else
                'txtPedido.SetFocus
                txtPedido_KeyPress 13
                Exit Sub
            End If
        End If
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
End Sub

Public Sub txtLote_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtLote) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Dim rsProd As ADODB.Recordset
    Dim rsPed As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsProd = New ADODB.Recordset
    Set rsPed = New ADODB.Recordset
    
'*******************aqui es por lotes
If optPorLote Then
    rs.Open "select almacen,lote,sum(existencia) as existencia from inventarioptporlotes where almacen = '" & cboAlmacen.ItemData(cboAlmacen.ListIndex) & "' and lote = " & Val(txtLote) & " group by almacen,lote ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        'BUSCO DEL PRODUCTO
        rsProd.Open "select distinct producto " & _
            "from lotes l " & _
            "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "where l.lote = " & rs!LOTE, de.cn, adOpenKeyset, adLockReadOnly
            
        If rsProd.RecordCount > 0 Then
            txtProducto = rsProd!producto
            BuscaProducto
            BuscaPU
            lblExis = Format(rs!Existencia, "###0")
        Else
            MsgBox "No se localiza el producto del lote, verifique los datos", vbCritical, "Mensaje"
            txtLote = ""
            lblExis = "0"
            Exit Sub
        End If
        
        ' busco el pedido
            txtPedido = ""
        rsPed.Open "select distinct pedido from lotes where lote = " & rs!LOTE, de.cn, adOpenKeyset, adLockReadOnly
        
        If rsPed.RecordCount > 0 Then
            If rsPed.RecordCount = 1 Then
                txtPedido = rsPed!pedido
            End If
        Else
            MsgBox "Error al localizar el pedido. ", vbCritical, "Mensaje"
        End If
        
        ' lleno los datos de la existencia tomandola del inventario por lotes
        txtCant = rs!Existencia
        CalculaImporteRen
        Dim bnd
        bnd = False
        Dim objform As Form
        For Each objform In Forms
        
            If objform.Name = "frmAyudaBuscaPedidoDeLote" Then
            ' Esta abierto (cargado)
            bnd = True
            Exit For
            Else
            ' No esta cargado
            bnd = False
            End If
        Next
        
        
        If bnd = False Then
            btnAgregaRen.SetFocus
        End If
    Else
        MsgBox "No se localiza el lote en el inventario de PT por lotes del almacen indicado", vbCritical, "Mensaje"
        txtLote = ""
        Exit Sub
    End If
End If
'*************************************fin de lotes
'************************************inicia por medias
If OptPormedia Then
    rs.Open "select * from inventarioptpormedia where almacen = '" & cboAlmacen.ItemData(cboAlmacen.ListIndex) & "' and media = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
               
        
            txtProducto = rs!producto
            BuscaProducto
            BuscaPU
            lblExis = Format(rs!Existencia, "###0")
        
        
        ' no hay pedido
        
            
                txtPedido = ""
            
        
        
        ' lleno los datos de la existencia tomandola del inventario por lotes
        txtCant = rs!Existencia
        CalculaImporteRen
        Dim bnd2
        bnd2 = False
        Dim objform2 As Form
        For Each objform2 In Forms
        
            If objform2.Name = "frmBusMedias" Then
            ' Esta abierto (cargado)
            bnd2 = True
            Exit For
            Else
            ' No esta cargado
            bnd2 = False
            End If
        Next
        
        
        If bnd2 = False Then
            btnAgregaRen.SetFocus
        End If
        
    Else
        MsgBox "No se localiza la media en el inventario de PT por Media", vbCritical, "Mensaje"
        txtLote = ""
        Exit Sub
    End If
End If
'*************************************fin de medias
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPU_Validate(Cancel As Boolean)

If txtPU <> "" And txtPU.Locked = False Then
    Dim rsBuspre As ADODB.Recordset
    Set rsBuspre = New ADODB.Recordset
        
    If optLPreciosPorCte Then
        rsBuspre.Open "select * from ListaPreciosptporcte where cliente=" & txtCliente & "  and producto= " & txtProducto & " ", de.cn, adOpenKeyset, adLockReadOnly
    Else
        rsBuspre.Open "select * from ListaPreciosptporcte where cliente=0  and producto= " & txtProducto & " ", de.cn, adOpenKeyset, adLockReadOnly
    
    End If
    Dim resp
    If rsBuspre.RecordCount > 0 Then
        If optA Then
            If rsBuspre!precioA <> CDbl(txtPU) Then
                resp = MsgBox(" PRECIO DE FACTURA ES DIFERENTE AL DE LA LISTA DE PRECIOS " & rsBuspre!precioA & " DESEA MODIFICAR LA LISTA DE PRECIOS PARA ESTE PRODUCTO?", vbYesNo, "REVISE ")
                If resp = vbYes Then
                    If optLPreciosPorCte Then
                        de.cn.Execute "Update Listapreciosptporcte set precioA=" & CCur(txtPU) & ", usuariomod= " & varUsuario & ",FECHAMOD= '" & FechaYHoraServidor & "',MODULOMOD='Factura' where cliente=" & txtCliente & "  and producto= " & txtProducto & " "
                    Else
                        de.cn.Execute "Update Listapreciosptporcte set precioA=" & CCur(txtPU) & ", usuariomod= " & varUsuario & ",FECHAMOD= '" & FechaYHoraServidor & "',MODULOMOD='Factura' where cliente=0  and producto= " & txtProducto & " "
                    End If
                End If
             End If
         Else
            If optB Then
                If rsBuspre!precioB <> CDbl(txtPU) Then
                    resp = MsgBox(" PRECIO DE NOTA ES DIFERENTE AL DE LA LISTA DE PRECIOS " & rsBuspre!precioB & " DESEA MODIFICAR LA LISTA DE PRECIOS PARA ESTE PRODUCTO?", vbYesNo, "REVISE ")
                    If resp = vbYes Then
                        If optLPreciosPorCte Then
                            de.cn.Execute "Update Listapreciosptporcte set precioB=" & CCur(txtPU) & ", usuariomod= " & varUsuario & ",FECHAMOD= '" & FechaYHoraServidor & "',MODULOMOD='Factura' where cliente=" & txtCliente & "  and producto= " & txtProducto & " "
                        Else
                            de.cn.Execute "Update Listapreciosptporcte set precioB=" & CCur(txtPU) & ", usuariomod= " & varUsuario & ",FECHAMOD= '" & FechaYHoraServidor & "',MODULOMOD='Factura' where cliente=0  and producto= " & txtProducto & " "
                        End If
                    End If
                End If
            End If
         End If
    Else
    'AGREGAR PORQUE NO EXISTE
        resp = MsgBox("EL PRECIO NO EXISTE PARA ESTE PRODUCTO Y CLIENTE DESEA AGREGARLO?", vbYesNo, "REVISE")
            If resp = vbYes Then
                    If optA Then
                    
                        If optLPreciosPorCte Then
                            de.cn.Execute "INSERT INTO  Listapreciosptporcte  VALUES(" & txtCliente & " , " & txtProducto & " ," & CCur(txtPU) & " ,0," & varUsuario & ",'" & FechaYHoraServidor & "',0,'20010101','Factura','Factura') "
                            
                        Else
                            de.cn.Execute "INSERT INTO  Listapreciosptporcte  VALUES(0, " & txtProducto & " ," & CCur(txtPU) & " ,0," & varUsuario & ",'" & FechaYHoraServidor & "',0,'20010101','Factura','Factura') "
                            
                        End If
                    End If
            
                    If optB Then
                
                        If optLPreciosPorCte Then
                            de.cn.Execute "INSERT INTO  Listapreciosptporcte  VALUES(" & txtCliente & " , " & txtProducto & "  ,0," & CCur(txtPU) & "," & varUsuario & ",'" & FechaYHoraServidor & "',0,'20010101','Factura','Factura') "
                            
                        Else
                            de.cn.Execute "INSERT INTO  Listapreciosptporcte  VALUES(0, " & txtProducto & " ,0," & CCur(txtPU) & " ," & varUsuario & ",'" & FechaYHoraServidor & "',0,'20010101','Factura','Factura') "
                            
                        End If

                    End If
             End If
    End If
  
    
End If
btnAgregaRen.SetFocus
End Sub

Private Sub txtRazonSocial_Change()
    LimpiaRazonSocial
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub

    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
            varAyudaCatalogo = "RazonSocial"
            varAyudaFiltro = txtCliente
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If

        txtRazonSocial_Validate True
        If Trim(txtRazonSocial) <> "" Then If optPorLote Then txtLote.SetFocus Else txtEstilo.SetFocus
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

    MuestraRazonSocial
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtSalida_KeyPress(KeyAscii As Integer)
On Error GoTo error
    If KeyAscii = 13 Then
        If txtSalida = "" Then
            If txtCliente <> "" Then
                frmSalidasxAplicar.txtCliente = txtCliente
        
            Else
                frmSalidasxAplicar.Option2 = True
            End If
            
            frmSalidasxAplicar.Show 1
            
            If txtSalida.Text = "" Then
                Exit Sub
            Else
                txtSalida_Validate True
            End If
        Else
            txtSalida_Validate True
        End If
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtSalida_Validate(Cancel As Boolean)
'MsgBox "hola"
Dim RsSalida As ADODB.Recordset
Set RsSalida = New ADODB.Recordset
Dim rsEncSal As ADODB.Recordset
Set rsEncSal = New ADODB.Recordset

If optPorLote Then
    RsSalida.Open "select * from detkardexptporlotes d inner join vwsalidasxaplicarafactura vw on d.foliokardexpt=vw.foliokardexpt  where d.foliokardexpt=" & txtSalida & " and vw.forma='POR LOTES'", de.cn, adOpenKeyset, adLockReadOnly
    rsEncSal.Open "select * from enckardexptporlotes d inner join vwsalidasxaplicarafactura vw on d.foliokardexpt=vw.foliokardexpt  where d.foliokardexpt=" & txtSalida & " and vw.forma='POR LOTES'", de.cn, adOpenKeyset, adLockReadOnly
    
Else
    If optPorPares Then
        RsSalida.Open "select * from detkardexpt d inner join vwsalidasxaplicarafactura vw on d.foliokardexpt=vw.foliokardexpt  where d.foliokardexpt=" & txtSalida & " AND vw.forma='POR PARES'", de.cn, adOpenKeyset, adLockReadOnly
        rsEncSal.Open "select * from enckardexpt d inner join vwsalidasxaplicarafactura vw on d.foliokardexpt=vw.foliokardexpt  where d.foliokardexpt=" & txtSalida & " AND vw.forma='POR PARES'", de.cn, adOpenKeyset, adLockReadOnly
    Else
        If OptPormedia Then
            RsSalida.Open "select * from detkardexptpormedia d inner join vwsalidasxaplicarafactura vw on d.foliokardexpt=vw.foliokardexpt  where d.foliokardexpt=" & txtSalida & " AND vw.forma='POR MEDIA' ", de.cn, adOpenKeyset, adLockReadOnly
            rsEncSal.Open "select * from enckardexptpormedia d inner join vwsalidasxaplicarafactura vw on d.foliokardexpt=vw.foliokardexpt  where d.foliokardexpt=" & txtSalida & " AND vw.forma='POR MEDIA'", de.cn, adOpenKeyset, adLockReadOnly
        End If
    End If
End If
sprDet.MaxRows = 0
If RsSalida.RecordCount > 0 Then
    'por pares
    Dim x
    For x = 1 To RsSalida.RecordCount
        If OptPormedia Or optPorLote Then
            If optPorLote Then
                validaLote RsSalida!LOTE
            Else
                validaLote RsSalida!media
            End If
            txtCant = RsSalida!Cantidad
            CalculaImporteRen
            If optPorLote Then
                AgregaRen RsSalida!LOTE
            Else
                AgregaRen RsSalida!media
            End If
        Else
           txtProducto = RsSalida!producto
           txtProducto_Validate True
           txtCant = RsSalida!Cantidad
            CalculaImporteRen
           AgregaRen 0
        End If
        txtProducto = ""
        txtPedido = ""
        RsSalida.MoveNext
    Next x
    Dim i
    With cboAlmacen
        For i = 0 To .ListCount - 1
            If .ItemData(i) = rsEncSal!almacen Then
               .ListIndex = i
               Exit For
            End If
        Next i
    End With
    btnAgregaRen.Enabled = False
    btnBus.Enabled = False
    txtLote.Enabled = False

Else
    MsgBox "La salida no es valida o no existe", vbCritical, "Error"
    txtSalida = ""
    sprDet.MaxRows = 0
    Exit Sub
End If
End Sub

Private Sub txtSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtTipoCambio_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then btnConsultaInvt.SetFocus: KeyAscii = 0: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtTipoCambio, KeyAscii
End Sub

Private Sub txtTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtVendedor_Change()
    lblVendedor = ""
End Sub

Private Sub txtVendedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtVendedor) = "" Then
            varAyudaCatalogo = "Vendedores"
            frmAyudaCatalogos.Show 1
            txtVendedor = varcveAyuda
        End If
        
        txtVendedor_Validate True
        If Trim(txtVendedor) <> "" Then cboAlmacen.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVendedor_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtVendedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from vendedores where cvevendedor = " & Val(txtVendedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVendedor = rs!cvevendedor
        lblVendedor = rs!vendedor
    Else
        MsgBox "No existe vendedor con la clave indicada.", vbCritical, "Mensaje"
        txtVendedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Public Sub validaLote(l As Long)
    On Error GoTo error
    

    Dim rs As ADODB.Recordset
    Dim rsProd As ADODB.Recordset
    Dim rsPed As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsProd = New ADODB.Recordset
    Set rsPed = New ADODB.Recordset
    
'*******************aqui es por lotes
If optPorLote Then
    rs.Open "select * from inventarioptporlotes where almacen = '" & cboAlmacen.ItemData(cboAlmacen.ListIndex) & "' and lote = " & l, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        'BUSCO DEL PRODUCTO
        rsProd.Open "select distinct producto " & _
            "from lotes l " & _
            "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "where l.lote = " & rs!LOTE, de.cn, adOpenKeyset, adLockReadOnly
            
        If rsProd.RecordCount > 0 Then
            txtProducto = rsProd!producto
            BuscaProducto
            BuscaPU
            lblExis = Format(rs!Existencia, "###0")
        Else
            MsgBox "No se localiza el producto del lote, verifique los datos", vbCritical, "Mensaje"
            txtLote = ""
            lblExis = "0"
            Exit Sub
        End If
        
        ' busco el pedido
        rsPed.Open "select distinct pedido from lotes where lote = " & rs!LOTE, de.cn, adOpenKeyset, adLockReadOnly
        
        If rsPed.RecordCount > 0 Then
            If rsPed.RecordCount = 1 Then
                txtPedido = rsPed!pedido
            End If
        Else
            MsgBox "Error al localizar el pedido. ", vbCritical, "Mensaje"
        End If
        
        ' lleno los datos de la existencia tomandola del inventario por lotes
        'txtCant = rs!Existencia
        'CalculaImporteRen
        
    Else
        MsgBox "No se localiza el lote en el inventario de PT por lotes", vbCritical, "Mensaje"
        txtLote = ""
        Exit Sub
    End If
End If
'*************************************fin de lotes
'************************************inicia por medias
If OptPormedia Then
    rs.Open "select * from inventarioptpormedia where almacen = '" & cboAlmacen.ItemData(cboAlmacen.ListIndex) & "' and media = " & l, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
               
        
            txtProducto = rs!producto
            BuscaProducto
            BuscaPU
            lblExis = Format(rs!Existencia, "###0")
        
        
        ' no hay pedido
        
            
                txtPedido = ""
            
        
        
        ' lleno los datos de la existencia tomandola del inventario por lotes
        'txtCant = rs!Existencia
        'CalculaImporteRen
        
    Else
        MsgBox "No se localiza la media en el inventario de PT por Media", vbCritical, "Mensaje"
        txtLote = ""
        Exit Sub
    End If
End If
'*************************************fin de medias
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub







Public Sub AgregaRen(l As Long)
    On Error GoTo error
    'quita el acumulado
    sprDetAcum.MaxRows = 0
    SSTab1.Tab = 0
    
    SSTab1.TabCaption(1) = "Acumulados ( 0 ) "
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar documentos", vbCritical, "Mensaj": Exit Sub

    If optA = False And optB = False Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub


    If optPorLote Or OptPormedia Then
        'If Trim(txtLote) = "" Then MsgBox "Indique el lote.", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
        If optPorLote Then
            If Trim(txtPedido) = "" Then MsgBox "Indique el pedido a surtir.", vbCritical, "Mensaje": txtPedido.SetFocus: Exit Sub
        End If
    End If
    If Val(txtProducto) <= 0 Then MsgBox "No se ha indicado el producto.", vbCritical, "Mensaje":  Exit Sub
    If Val(txtPU) <= 0 Then MsgBox "No ha capturado el precio ", vbCritical, "  A D V E R T E N C I A   !!": Exit Sub
    If Trim(txtCant) = "" Or Val(Format(txtCant, "#0")) = 0 Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": Exit Sub
    'If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    'If Trim(txtCorrida) = "" Then MsgBox "Indique la corroda", vbCritical, "Mensaje": txtCorrida.SetFocus: Exit Sub
    'If Trim(txtComb) = "" Then MsgBox "Indique la combinación", vbCritical, "Mensaje": txtComb.SetFocus: Exit Sub

    Dim rs As ADODB.Recordset

    Dim varCantAgregada As Double
    Dim varCantEnRen As Double
    
    'Dim varEstilo As String
    'Dim varComb As Integer
    'Dim varCorr As Integer
    
    Dim varProducto As Double
    Dim r As Integer
    Dim varAlmacen As Integer
    Dim varLote As Double
    Dim varcveProdSAT As String
    Dim varcveUnidadSAT As String
    Dim varImporte As Double
    Dim varDescuento As Double
    Dim varIVA As Double
    Dim varEntregados As Double
    Dim varPrsProgramados As Double
    Dim varPedido As Double
    
    Set rs = New ADODB.Recordset

    ' deshabilito los opt de tipo y el combo de almacen para que no se puedanmodificar cuando ya agregaron renglones y con esto pierda una correcta validación de las existencias
    
    
    If optA Then    ' si es Factura
        If optNacional Then ' si es Nacional
            rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                varIVA = rs!iva / 100
            Else
                MsgBox "No existen datos de la empresa para recuperar el IVA. Verifíquelo", vbCritical, "Mensaje"
                Exit Sub
            End If
            rs.Close
        Else    ' si es exportación
            varIVA = 0
        End If
    Else    ' si es venta B
        varIVA = 0
    End If
    
    If optPorLote Or OptPormedia Then
        varLote = l
        varPedido = Val(txtPedido)
        
        ' verifico que el lote exista para tomar la existencia que tienen actuelmente el lote
        If optPorLote Then
            rs.Open "select * from inventarioptporloteS where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
        End If
        If OptPormedia Then
            rs.Open "select * from inventarioptpormedia where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and media = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
        End If
        If rs.RecordCount <= 0 Then
            MsgBox "No se localiza lote o la media para validar los pares", vbCritical, "Mensaje"
            Exit Sub
        End If

        ' valido los pares a vender contra la existencia del lote
        
        varCantAgregada = 0
'        With sprDet
'            For r = 1 To .MaxRows
'                .Row = r
'                .Col = 3:
'                If varLote = Val(.Text) Then
'                    .Col = 9   ' cantidad
'                    varCantAgregada = varCantAgregada + Val(Format(.Text, "#0"))
'                End If
'            Next
'
'            If varCantAgregada + Val(Format(txtCant, "#0")) > rs!Existencia Then MsgBox "La cantidad deseada mas la cantidad ya agregada del mismo producto excede la cantidad de la existencia" & vbCr & vbCr & "Existencia:  " & rs!Existencia & vbCr & "Agregada :  " & varCantAgregada & vbCr & "Desea agregar:  " & txtCant & vbCr & "Permitido : " & rs!Existencia - varCantAgregada, vbCritical, "Mensaje": Exit Sub
'        End With
'
        If optPorLote Then
            ' valido que no se permita vender mas pares de los pedidos en el pedido para el lote indicado
            ' busco los pares que ya se entregaron de ese pedido
            If rs.State = 1 Then rs.Close
            rs.Open "select isnull(sum(Cantidad), 0) as Entregados " & _
                "from encfacturas e " & _
                "inner join detfacturas d on e.tipo = d.tipo and e.serie = d.serie and e.numfactura = d.NumFactura " & _
                "where e.estatus = 'A' and d.lote = " & varLote & " and pedido = " & varPedido, de.cn, adOpenKeyset, adLockReadOnly
            
            varEntregados = rs!entregados
            rs.Close
            
            ' busco los pares que tiene el lote para el pedido indicado
            rs.Open "select sum(totprsprogramados) as totprsprogramados from lotes where lote = " & varLote & " and pedido = " & varPedido, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                varPrsProgramados = rs!TotPrsProgramados
            Else
                MsgBox "Errorl al validar el lote : " & Val(txtLote), vbCritical, "Mensaje": Exit Sub
            End If
            
            ' busco los pares que ya se agregaron del pedido y lote indicados
            varCantAgregada = 0
            With sprDet
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 2:
                    If varPedido = Val(.Text) Then
                        .Col = 3
                        If varLote = Val(.Text) Then
                            .Col = 9   ' cantidad
                            varCantAgregada = varCantAgregada + Val(Format(.Text, "#0"))
                        End If
                    End If
                Next
    
                
                If varCantAgregada + Val(Format(txtCant, "#0")) + varEntregados > varPrsProgramados Then MsgBox "La cantidad deseada mas la cantidad ya agregada a la factura mas la cantidad ya facturada previamente del mismo lote y pedido, excede la cantidad programada. " & vbCr & vbCr & "Programada:  " & varPrsProgramados & vbCr & "Agregada :  " & varCantAgregada & vbCr & "Facturada previamente : " & varEntregados & vbCr & "Desea agregar:  " & txtCant & vbCr & "Permitido : " & varPrsProgramados - varCantAgregada - varEntregados, vbCritical, "Mensaje": Exit Sub
            End With
        End If
    Else
        ' sumo los pares ya agregados del estilo, corrida y combinación que se va a agregar actualmente
        With sprDet
            If .MaxRows > 0 Then
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3: varProducto = Val(.Text)
'                    .Col = 3: varEstilo = Trim(.Text)
'                    .Col = 4: varCorr = Val(.Text)
'                    .Col = 6: varComb = Val(.Text)
                    .Col = 8: varCantEnRen = Val(Format(.Text, "#0"))
                    'If varEstilo = Trim(txtEstilo) And varCorr = Val(txtCorrida) And varComb = Val(txtComb) Then varCantAgregada = varCantAgregada + varCantEnRen
                    If varProducto = Val(txtProducto) Then varCantAgregada = varCantAgregada + varCantEnRen
                Next
            End If
        End With

        ' busco la existencia
'        If optPorPares Then
'            rs.Open "select * from inventariopt where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
'        End If
'        If OptPorMedia Then
'            rs.Open "select * from inventarioptpormedia where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and media = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
'        End If
'        If rs.RecordCount > 0 Then
'            If rs!Existencia < (Val(Format(txtCant, "#0")) + varCantAgregada) Then MsgBox "La cantidad deseada mas la cantidad ya agregada del mismo producto excede la cantidad de la existencia" & vbCr & "Existencia:  " & rs!Existencia & vbCr & "Agregada :  " & varCantAgregada & vbCr & "Desea agregar:  " & txtCant & vbCr & "Permitido : " & rs!Existencia - varCantAgregada, vbCritical, "Mensaje": Exit Sub
'        Else
'            MsgBox "No se localiza producto para validar existencia o no existe en este almacén", vbCritical, "Mensaje"
'            Exit Sub
'        End If
    End If

    varImporte = Val(Format(lblImporte, "#0.00"))
    varcveProdSAT = ""
    varcveUnidadSAT = ""
    
    If optA Then
        ' busco los datos del sat
        If rs.State = 1 Then rs.Close
        rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            If optGeneralSAT Then
                varcveProdSAT = Trim(rs!prodsatgeneral)
            Else
                varcveProdSAT = Trim(rs!prodsatespecifica)
            End If
            
            varcveUnidadSAT = Trim(rs!unidadsat)
            
            If varcveUnidadSAT = "" Then MsgBox "No se localiza clave de unidad para el SAT. Asignelo en las combinaciones. Proceso canceldo", vbCritical, "Mensaje": Exit Sub
            If varcveProdSAT = "" Then MsgBox "No se localiza clave de producto para el SAT. Asignelo en las combinaciones. Proceso canceldo", vbCritical, "Mensaje": Exit Sub
        Else
            MsgBox "No se localiza registro en combinaciones para recuperar la clave del producto y de la unidad para el SAT. Verifique la combinación", vbCritical, "Mensaje"
            Exit Sub
        End If
    End If
    
    With sprDet
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
        .Col = 2: .Text = Val(txtPedido)
        .Col = 3: If optPorLote Or OptPormedia Then .Text = l Else .Text = "0"
        .Col = 4: .Text = Val(txtProducto)
        .Col = 5: .Text = Trim(lblEstilo)

        .Col = 6: .Text = Trim(lblCorrida)

        .Col = 7: .Text = Trim(lblComb)
        .Col = 8: .Text = Trim(txtObsRen)
        .Col = 9: .Text = Trim(txtCant)
        .Col = 10: .Text = Trim(txtPU)

        .Col = 11: .Text = Format(varImporte, "#,##0.00")
        
        varDescuento = Val(Format(lblImporte, "#0.00")) * (Val(Format(txtPorcentajeDesc, "#0.00")) / 100)
        '.Col = 12: .Text = cboAlmacen.ListIndex
        '.Col = 13: .Text = cboAlmacen.Text
        .Col = 12: .Text = Format(varDescuento, "#,##0.00")
        .Col = 13: .Text = Format((varImporte - varDescuento) * varIVA, "#,##0.00")
        .Col = 14: .Text = varcveProdSAT
        .Col = 15: .Text = varcveUnidadSAT
    End With

    SumaTotales
    
    txtProducto = ""
    txtLote = ""
    txtCant = ""
    txtObsRen = ""
    
    ' DESHABILITO LO SIGUIENTE PARA QUE UNA VEZ QUE SE AGREGUE UN RENGLÒN, NO SE PERMITA MODIFICAR ESTOS Y QUE LAS VALIDACIONES DE ALMACEN, DE TIPO A O B, LISTA DE PRECIOS, Y SI ES POR LOTES O PARES YA NO CAMBIEN
    optNacional.Enabled = False
    optExportacion.Enabled = False
    
    optA.Enabled = False
    optB.Enabled = False
    optPorPares.Enabled = False
    optPorLote.Enabled = False
    
    optLPreciosPorCte.Enabled = False
    optLPreciosGeneral.Enabled = False
    
    cboAlmacen.Enabled = False
'    If frmLotesXCli.Visible = False Then
'        If optPorPares Then txtProducto.SetFocus Else txtLote.SetFocus
'    End If
 

    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


