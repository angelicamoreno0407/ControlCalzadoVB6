VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmSalidasAlmacenPT 
   BackColor       =   &H00BF6624&
   Caption         =   "Salida de Almacen PT"
   ClientHeight    =   9465
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14790
   LinkTopic       =   "Form1"
   ScaleHeight     =   9465
   ScaleWidth      =   14790
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Height          =   1500
      Left            =   225
      TabIndex        =   49
      Top             =   975
      Width           =   14115
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   900
         TabIndex        =   51
         Top             =   150
         Width           =   915
      End
      Begin VB.TextBox txtRazonSocial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         TabIndex        =   50
         Top             =   500
         Width           =   540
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
         TabIndex        =   75
         Top             =   540
         Width           =   1215
      End
      Begin VB.Label lblRazonSocial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1905
         TabIndex        =   74
         Top             =   550
         Width           =   5760
      End
      Begin VB.Label Label9 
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
         TabIndex        =   73
         Top             =   240
         Width           =   735
      End
      Begin VB.Label lblCliente 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1860
         TabIndex        =   72
         Top             =   240
         Width           =   5835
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
         TabIndex        =   71
         Top             =   540
         Width           =   495
      End
      Begin VB.Label lblRFC 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   8325
         TabIndex        =   70
         Top             =   550
         Width           =   2235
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
         TabIndex        =   69
         Top             =   780
         Width           =   495
      End
      Begin VB.Label lblCalle 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   660
         TabIndex        =   68
         Top             =   800
         Width           =   5715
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
         TabIndex        =   67
         Top             =   780
         Width           =   315
      End
      Begin VB.Label lblInt 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   8640
         TabIndex        =   66
         Top             =   795
         Width           =   1455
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
         TabIndex        =   65
         Top             =   780
         Width           =   375
      End
      Begin VB.Label lblExt 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   6840
         TabIndex        =   64
         Top             =   800
         Width           =   1335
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
         TabIndex        =   63
         Top             =   1020
         Width           =   735
      End
      Begin VB.Label lblColonia 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   900
         TabIndex        =   62
         Top             =   1040
         Width           =   4455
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
         TabIndex        =   61
         Top             =   1020
         Width           =   915
      End
      Begin VB.Label lblLocalidad 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   6360
         TabIndex        =   60
         Top             =   1035
         Width           =   3255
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
         TabIndex        =   59
         Top             =   1260
         Width           =   675
      End
      Begin VB.Label lblCiudad 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   840
         TabIndex        =   58
         Top             =   1280
         Width           =   4155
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
         TabIndex        =   57
         Top             =   1260
         Width           =   435
      End
      Begin VB.Label lblEstado 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   5520
         TabIndex        =   56
         Top             =   1280
         Width           =   2715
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
         TabIndex        =   55
         Top             =   1260
         Width           =   435
      End
      Begin VB.Label lblPais 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   9060
         TabIndex        =   54
         Top             =   1280
         Width           =   1875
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
         TabIndex        =   53
         Top             =   1020
         Width           =   315
      End
      Begin VB.Label lblCP 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   10020
         TabIndex        =   52
         Top             =   1035
         Width           =   735
      End
   End
   Begin VB.CommandButton btnExportar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Exportar"
      Height          =   780
      Left            =   6900
      Picture         =   "frmSalidasAlmacenPT.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   48
      Top             =   8625
      Visible         =   0   'False
      Width           =   810
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma de Salida"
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
      Height          =   915
      Left            =   3525
      TabIndex        =   42
      Top             =   0
      Width           =   10815
      Begin VB.OptionButton optmedias 
         BackColor       =   &H8000000D&
         Caption         =   "Salidas x Medias"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   7275
         TabIndex        =   47
         Top             =   225
         Width           =   1890
      End
      Begin VB.OptionButton optPares 
         BackColor       =   &H8000000D&
         Caption         =   "Salida x Pares"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   3750
         TabIndex        =   45
         Top             =   225
         Width           =   1440
      End
      Begin VB.OptionButton optLotes 
         BackColor       =   &H8000000D&
         Caption         =   "Salida x Lotes"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   225
         TabIndex        =   44
         Top             =   225
         Width           =   1590
      End
   End
   Begin VB.TextBox txtAlmacen 
      Height          =   315
      Left            =   1575
      TabIndex        =   40
      Top             =   2550
      Width           =   795
   End
   Begin VB.TextBox txtConcepto 
      Height          =   315
      Left            =   1050
      Locked          =   -1  'True
      TabIndex        =   38
      Top             =   975
      Visible         =   0   'False
      Width           =   795
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2520
      MaskColor       =   &H80000013&
      Picture         =   "frmSalidasAlmacenPT.frx":06FF
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   225
      Picture         =   "frmSalidasAlmacenPT.frx":0FC9
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   990
      Picture         =   "frmSalidasAlmacenPT.frx":1893
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1755
      MaskColor       =   &H80000013&
      Picture         =   "frmSalidasAlmacenPT.frx":215D
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   3825
      Picture         =   "frmSalidasAlmacenPT.frx":2A27
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   8625
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7875
      Picture         =   "frmSalidasAlmacenPT.frx":32F1
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8625
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   6075
      MaskColor       =   &H8000000D&
      Picture         =   "frmSalidasAlmacenPT.frx":380C
      Style           =   1  'Graphical
      TabIndex        =   31
      ToolTipText     =   "Imprimir"
      Top             =   8625
      Width           =   735
   End
   Begin VB.Frame Frame1 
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
      Height          =   1185
      Left            =   225
      TabIndex        =   17
      Top             =   3300
      Width           =   13890
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   990
         MaxLength       =   15
         TabIndex        =   3
         Top             =   300
         Width           =   1305
      End
      Begin VB.TextBox txtLote 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3225
         MaxLength       =   15
         TabIndex        =   2
         Top             =   300
         Visible         =   0   'False
         Width           =   1755
      End
      Begin VB.CommandButton btnAgregaRen 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   960
         Left            =   12375
         Picture         =   "frmSalidasAlmacenPT.frx":40D6
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   150
         Width           =   1275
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
         Left            =   6000
         MaxLength       =   6
         TabIndex        =   4
         Top             =   300
         Width           =   960
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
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
         Height          =   220
         Left            =   150
         TabIndex        =   43
         Top             =   750
         Width           =   510
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   9000
         TabIndex        =   30
         Top             =   750
         Width           =   2625
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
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
         Left            =   8325
         TabIndex        =   29
         Top             =   750
         Width           =   720
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto:"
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
         Left            =   150
         TabIndex        =   28
         Top             =   345
         Width           =   870
      End
      Begin VB.Label lblLote 
         BackStyle       =   0  'Transparent
         Caption         =   "Lote o Media:"
         ForeColor       =   &H00FFFFFF&
         Height          =   405
         Left            =   2550
         TabIndex        =   24
         Top             =   225
         Visible         =   0   'False
         Width           =   585
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   750
         TabIndex        =   23
         Top             =   750
         Width           =   1710
      End
      Begin VB.Label lblDescCorrida 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida:"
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
         Left            =   2475
         TabIndex        =   22
         Top             =   750
         Width           =   690
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   3150
         TabIndex        =   21
         Top             =   750
         Width           =   900
      End
      Begin VB.Label lblDescComb 
         BackStyle       =   0  'Transparent
         Caption         =   "Comb.:"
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
         Left            =   4275
         TabIndex        =   20
         Top             =   750
         Width           =   570
      End
      Begin VB.Label lblComb 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   4950
         TabIndex        =   19
         Top             =   750
         Width           =   3375
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Cant.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   5595
         TabIndex        =   18
         Top             =   330
         Width           =   375
      End
   End
   Begin VB.TextBox txtReferencia 
      Height          =   315
      Left            =   1200
      Locked          =   -1  'True
      TabIndex        =   0
      Top             =   600
      Width           =   2145
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5310
      Picture         =   "frmSalidasAlmacenPT.frx":48E6
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   8625
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4575
      Picture         =   "frmSalidasAlmacenPT.frx":4ED1
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8625
      Width           =   735
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   315
      Left            =   1425
      TabIndex        =   1
      Top             =   2925
      Width           =   12585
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
      Height          =   390
      Left            =   1080
      TabIndex        =   9
      Top             =   105
      Width           =   1365
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3780
      Left            =   225
      TabIndex        =   6
      Top             =   4650
      Width           =   13935
      _Version        =   524288
      _ExtentX        =   24580
      _ExtentY        =   6667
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
      SpreadDesigner  =   "frmSalidasAlmacenPT.frx":532E
   End
   Begin VB.Label lblAlmacenDestino 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   7650
      TabIndex        =   46
      Top             =   2625
      Width           =   2790
   End
   Begin VB.Label lblAlmacen 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2400
      TabIndex        =   41
      Top             =   2625
      Width           =   2790
   End
   Begin VB.Label lblConcepto 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1875
      TabIndex        =   39
      Top             =   1050
      Width           =   2790
   End
   Begin VB.Label lblFecha 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12525
      TabIndex        =   27
      Top             =   2475
      Width           =   1905
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Concepto:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   26
      Top             =   1050
      Visible         =   0   'False
      Width           =   825
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacén Origen:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   25
      Top             =   2625
      Width           =   1200
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Referencia:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   16
      Top             =   645
      Width           =   915
   End
   Begin VB.Label lblTotalCant 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12945
      TabIndex        =   15
      Top             =   8535
      Width           =   915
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
      Left            =   11985
      TabIndex        =   14
      Top             =   8535
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   13
      Top             =   2985
      Width           =   1155
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Left            =   11700
      TabIndex        =   12
      Top             =   975
      Width           =   1875
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   11925
      TabIndex        =   11
      Top             =   2475
      Width           =   555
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
      Left            =   300
      TabIndex        =   10
      Top             =   150
      Width           =   735
   End
End
Attribute VB_Name = "frmSalidasAlmacenPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim rsPar As ADODB.Recordset

Private Sub LlenaRsNavega()
    If rsNavega.State = 1 Then rsNavega.Close
    If optLotes Then
        rsNavega.Open "select foliokardexpt from enckardexptporlotes where concepto in (5)", de.cn, adOpenKeyset, adLockReadOnly
    End If
    If optmedias Then
        rsNavega.Open "select foliokardexpt from enckardexptpormedia where concepto in (5)", de.cn, adOpenKeyset, adLockReadOnly
    End If
    If optPares Then
        rsNavega.Open "select foliokardexpt from enckardexpt where concepto in (5)", de.cn, adOpenKeyset, adLockReadOnly
    End If
    
End Sub

Private Sub MuestraDatos()
    Dim i As Integer
    If Trim(txtFolio) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Dim rsDet As ADODB.Recordset
    Dim r As Integer
    Set rs = New ADODB.Recordset
    Set rsDet = New ADODB.Recordset

    limpiaObjetos
    
    If optLotes Then
        rs.Open "select e.FolioKardexPT, e.fechamov, e.referencia, e.observaciones, e.almacen, c.cveconcepto, c.concepto, a.cvealmacen, a.almacen, e.fechareg,e.cliente,e.razonsocial " & _
            "from enckardexptporlotes e " & _
            "inner join conceptosmovpt c on e.concepto = c.cveconcepto " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "Where e.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    Else
        If optPares Then
        rs.Open "select e.FolioKardexPT, e.fechamov, e.referencia, e.observaciones, e.almacen, c.cveconcepto, c.concepto, a.cvealmacen, a.almacen, e.fechareg,e.cliente,e.razonsocial " & _
            "from enckardexpt e " & _
            "inner join conceptosmovpt c on e.concepto = c.cveconcepto " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "Where e.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
        Else
            rs.Open "select e.FolioKardexPT, e.fechamov, e.referencia, e.observaciones, e.almacen, c.cveconcepto, c.concepto, a.cvealmacen, a.almacen, e.fechareg,e.cliente,e.razonsocial " & _
            "from enckardexptpormedia e " & _
            "inner join conceptosmovpt c on e.concepto = c.cveconcepto " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "Where e.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly

        End If
    End If
    
    If rs.RecordCount > 0 Then
        txtReferencia = rs!referencia
        txtObservaciones = rs!OBServaciones
'        If rs!Estatus = "C" Then lblEstatus = "ACTIVA"
'        If rs!Estatus = "X" Then lblEstatus = "CANCELADA"
'        If rs!Estatus = "A" Then lblEstatus = "APLICADA"
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        If IsNull(rs!cliente) Then txtCliente = "" Else txtCliente = rs!cliente
        If IsNull(rs!RazonSocial) Then txtRazonSocial = "" Else txtRazonSocial = rs!RazonSocial
        txtRazonSocial_Validate True
        
        lblFecha = rs!fechareg
        btnAgregaRen.Enabled = False
        'SumaTotales

        lblIndica = "CONSULTA"

        If optLotes Then
            rsDet.Open "select distinct d.foliokardexpt, d.renglon, d.lote, dp.producto, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.combinacion, vwp.marca, d.Cantidad " & _
                "from detkardexptporlotes d " & _
                "inner join lotes l on d.lote = l.lote " & _
                "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                "inner join vwProductos vwP on dp.producto = vwp.cveproducto " & _
                "Where d.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
        Else
            If optPares Then
                rsDet.Open "select d.foliokardexpt, d.renglon, d.lote, d.producto, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.combinacion, vwp.marca, d.Cantidad " & _
                "from detkardexpt d " & _
                "inner join vwProductos vwP on d.producto = vwp.cveproducto " & _
                "Where d.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
            Else
                rsDet.Open "select distinct d.foliokardexpt, d.renglon, d.media as Lote, d.producto, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.combinacion, vwp.marca, d.Cantidad " & _
                "from detkardexptpormedia d " & _
                "inner join vwProductos vwP on d.producto = vwp.cveproducto " & _
                "Where d.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
            End If
            
            
        End If
        
        If rsDet.RecordCount > 0 Then
            rsDet.MoveFirst
            With sprDet
                .MaxRows = rsDet.RecordCount
                r = 1
                Do While Not rsDet.EOF
                    .Row = r
                    .Col = 1: .Text = rsDet!renglon
                    .Col = 2
                    If IsNull(rsDet!LOTE) Then .Text = "" Else .Text = rsDet!LOTE
                    .Col = 3: .Text = rsDet!producto
                    .Col = 4: .Text = rsDet!Estilo
                    .Col = 5: .Text = rsDet!Corrida
                    .Col = 6: .Text = rsDet!Combinacion
                    .Col = 7: .Text = rsDet!marca
                    .Col = 8: .Text = Format(rsDet!Cantidad, "#,##0")

                    rsDet.MoveNext
                    r = r + 1
                Loop
            End With

            SumaTotales
        End If

        'optPorLote.Enabled = False
        'optPorPares.Enabled = False
    Else
        limpiaObjetos
    End If
End Sub


Private Sub SumaTotales()
    Dim varTotPrs As Double
    Dim varTotImp As Double
    Dim r As Integer

    lblTotalCant = ""

    With sprDet
        If .MaxRows <= 0 Then Exit Sub

        For r = 1 To .MaxRows
            .Row = r
            .Col = 8: varTotPrs = varTotPrs + Val(Format(.Text, "#0"))
        Next

        lblTotalCant = Format(varTotPrs, "#,##0")
    End With
End Sub

Private Sub limpiaObjetos()
    txtCliente = ""
    txtRazonSocial = ""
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


    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtReferencia = ""
    txtObservaciones = ""
    sprDet.MaxRows = 0
    lblTotalCant = ""
    lblFecha = ""
    txtLote = ""
    btnAgregaRen.Enabled = True
    
    optLotes.Enabled = True
    optmedias.Enabled = True
    optPares.Enabled = True
    
'    txtAlmacenDestino = ""
'    lblAlmacenDestino = ""
'    txtAlmacenDestino.Visible = True
'    lblAlmacenDestino.Visible = True
    
    txtConcepto = ""
    txtAlmacen = ""
    txtConcepto.Enabled = True
    txtAlmacen.Enabled = True
    
    lblIndica = "NUEVO"
End Sub

Private Sub btnAgregaRen_Click()
If Trim(txtCant) = "" Or Val(Format(txtCant, "#0")) = 0 Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCant.SetFocus: Exit Sub
'If Trim(txtAlmacenDestino) = "" Then MsgBox "Indique el almacén", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub

If optLotes Then
        If Trim(txtLote) = "" Then MsgBox "Indique el lote", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
        Dim RsLI As ADODB.Recordset
        Set RsLI = New ADODB.Recordset
        RsLI.Open "select * from inventarioptporlotes where lote=" & txtLote & "", de.cn, adOpenKeyset, adLockReadOnly
        If RsLI.RecordCount > 0 Then
            If RsLI!almacen <> CInt(txtAlmacen) Then
                MsgBox "El amacen de origen no corresponde a la ubicación del LOTE. el Origen es " & RsLI!almacen & "", vbCritical, "Error"
                RsLI.Close
                Exit Sub
                
            End If
            
            If RsLI!Existencia <= 0 Then
                MsgBox "El LOTE no tiene existencia. el Origen es " & RsLI!almacen & "", vbCritical, "Error"
                RsLI.Close
                Exit Sub
                
            End If
            
        Else
            MsgBox "El Lote no ha sido ingresado al almacen de PRODUCTO TERMINADO", vbInformation, "  Error "
            RsLI.Close
            Exit Sub
        
        End If
   
    'VERIFICO QUE NO SE HAYA INTRODUCIDO OTRA VEZ ESE LOTE
    Dim r
    With sprDet
            If .MaxRows > 0 Then
                r = 1
                .Col = 2
                For r = 1 To .MaxRows
                    .Row = r
                    If Val(.Text) = Val(txtLote) Then MsgBox "Lote ya agregado con anterioridad", vbCritical, "Mensaje": txtLote = "": txtLote.SetFocus: Exit Sub
                Next
            End If
        End With
        
    'aGREGO AL GRID
    With sprDet
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows

            .Col = 2: .Text = Val(txtLote)
            .Col = 3: .Text = Val(txtProducto)
            .Col = 4: .Text = Trim(lblEstilo)
            .Col = 5: .Text = Trim(lblCorrida)
            .Col = 6: .Text = Trim(lblComb)
            .Col = 7: .Text = Trim(lblMarca)
            .Col = 8: .Text = Format(Val(Format(txtCant, "#0")), "#,##0")
        End With

End If

'************************************optParesmedias
If optPares Then
        Dim varProducto As Double

        Dim varCantAgregada As Double
        Dim varAgregado As Boolean
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        varAgregado = False

        varProducto = Val(txtProducto)

        ' verifico si ya se agregó el estilo, corrida y combinación
        With sprDet

'            '  verifico si el producto ya está agregado al grid, si es así, obtengo la acantidad agregada para las validaciones posteriores
            varCantAgregada = 0
            If .MaxRows > 0 Then
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3:
                    If Trim(.Text) = varProducto Then .Col = 8: varCantAgregada = varCantAgregada + Val(Format(.Text, "#0"))
                Next
            End If

            '    cuando es por pares, solo se valida los movimientos de las salidas, ya que las entradas, pueden darle entradas a las cantidades que ellos quieran
             ' si es salida, verifico existencias
                rs.Open "select * from inventariopt where almacen = " & Val(txtAlmacen) & " and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    If rs!Existencia < (varCantAgregada + Val(Format(txtCant, "#0"))) Then MsgBox "La cantidad deseada supera la existencia del producto", vbCritical, "Mensaje":  Exit Sub
                Else
                    MsgBox "No existe el producto en el inventario para el almacén seleccionado. Proceso cancelado", vbCritical, "Mensaje"
                    'de.cn.RollbackTrans
                    Exit Sub
                End If
            

            ' si todo es correcto, verifico si ya existe el producto para agregar la cantidad, si no es asi, agrego el renglón nuevo
            If .MaxRows > 0 Then
                    varProducto = Val(txtProducto)

                    For r = 1 To .MaxRows
                        .Row = r
                        .Col = 3:
                        If Trim(.Text) = varProducto Then
                            .Col = 8
                            .Text = Format(Val(Format(.Text, "#0")) + Val(Format(txtCant, "#0")), "#,##0")
                            varAgregado = True
                        End If
                    Next
            End If

                If varAgregado = False Then ' si no se agregó a un producto ya existente, agrego un renglón nuevo
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    .Col = 2: .Text = Val(txtLote)
                    .Col = 3: .Text = Val(txtProducto)
                    .Col = 4: .Text = lblEstilo
                    .Col = 5: .Text = lblCorrida
                    .Col = 6: .Text = lblComb
                    .Col = 7: .Text = lblMarca
                    .Col = 8: .Text = Val(Format(txtCant, "#0"))
                End If
        End With
    End If


'*****************************finparesmedias

'******************************medias pares
If optmedias Then
        If Trim(txtLote) = "" Then MsgBox "Indique la SERIE DE LA MEDIA", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
        Dim RsLM As ADODB.Recordset
        Set RsLM = New ADODB.Recordset
        RsLM.Open "select * from inventarioptporMEDIA where MEDIA=" & txtLote & "", de.cn, adOpenKeyset, adLockReadOnly
        If RsLM.RecordCount > 0 Then
            If RsLM!almacen <> CInt(txtAlmacen) Then
                MsgBox "El aLmacen de origen no corresponde a la ubicación de LA MEDIA. el Origen es " & RsLM!almacen & "", vbCritical, "Error"
                RsLM.Close
                Exit Sub
                
            End If
            
            If RsLM!Existencia <= 0 Then
                MsgBox "LA MEDIA no tiene existencia. el Origen es " & RsLM!almacen & "", vbCritical, "Error"
                RsLM.Close
                Exit Sub
                
            End If
            
        Else
            MsgBox "LA MEDIA no ha sido ingresado al almacen de PRODUCTO TERMINADO", vbInformation, "  Error "
            RsLM.Close
            Exit Sub
        
        End If
   
    'VERIFICO QUE NO SE HAYA INTRODUCIDO OTRA VEZ ESA MEDIA
    Dim r2
    With sprDet
            If .MaxRows > 0 Then
                r2 = 1
                .Col = 2
                For r2 = 1 To .MaxRows
                    .Row = r2
                    If Val(.Text) = Val(txtLote) Then MsgBox "MEDIA ya agregada con anterioridad", vbCritical, "Mensaje": txtLote = "": txtLote.SetFocus: Exit Sub
                Next
            End If
        End With
        
    'aGREGO AL GRID
    With sprDet
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows

            .Col = 2: .Text = Val(txtLote)
            .Col = 3: .Text = Val(txtProducto)
            .Col = 4: .Text = Trim(lblEstilo)
            .Col = 5: .Text = Trim(lblCorrida)
            .Col = 6: .Text = Trim(lblComb)
            .Col = 7: .Text = Trim(lblMarca)
            .Col = 8: .Text = Format(Val(Format(txtCant, "#0")), "#,##0")
        End With

End If



'*****************************fin MediasPares










    SumaTotales

    txtProducto = ""
    txtCant = ""
    txtLote = ""

    
    optLotes.Enabled = False
    optmedias.Enabled = False
    optPares.Enabled = False
    ' deshabilito los combo de conceptos y almcèn para evitar errores en las valdiaciones
    txtConcepto.Enabled = False
    txtAlmacen.Enabled = False


    If optLotes Or optmedias Then txtLote.SetFocus Else txtProducto.SetFocus

End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error

    With rsNavega
        If .RecordCount > 0 Then
            .MovePrevious

            If .BOF Then .MoveFirst
            txtFolio = !Foliokardexpt
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnExportar_Click()
'Dim rsetiq As ADODB.Recordset
'Set rsetiq = New ADODB.Recordset
'If OptMediasPares = False Then
'    MsgBox "Seleccione conversion de Medias a Pares para buscar el movimiento", vbInformation, "Error"
'    Exit Sub
'
'End If
'
'rsetiq.Open "Select * from vwmedias where foliokardexpt=" & txtFolio & "", de.cn, adOpenKeyset, adLockReadOnly
'If rsetiq.RecordCount < 1 Then
'    MsgBox "El movimiento no genero etiquetas para medias", vbInformation, "Error"
'    Exit Sub
'End If
'
'de.cn.Execute "Truncate table etiquetamedia"
'de.cn.Execute "insert  into etiquetamedia select * from vwmedias where foliokardexpt=" & txtFolio & " order by media"
'
'MsgBox "Exportación correcta de etiquetas", vbInformation, "Control Calzado"
'

End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error

    If lblIndica <> "NUEVO" Then MsgBox "No se permite modifica movimientos", vbCritical, "Mensaje": Exit Sub

    If MsgBox(" ¿  Desea generar una salida al almacén  :  " & UCase(Trim(lblAlmacenDestino)) & "   ?", vbQuestion + vbYesNo + vbDefaultButton2, " ¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub

    If Val(Format(lblTotalCant)) <= 0 Then MsgBox "No hay pares capturados ", vbCritical, "Mensaje": Exit Sub
    If sprDet.MaxRows <= 0 Then MsgBox "No hay detalle ", vbCritical, "Mensaje": Exit Sub

    ' si es salida por lotes no se debe permitir en este módulo
    'If Val(txtConcepto) >= 50 And optPorLote Then MsgBox "No se permite realizar salidas por lotes en este módulo, ya que el inventario se encuentra por pares. Proceso cancelado", vbCritical, "Mensaje": Exit Sub

    '  2020/08/22 ISRA. No permitir dar entradas por devolución  en este mòdulo, ya que al usar ese concepto se debe generar una NC para el cliente, para eso usar el módulo de devoluciones.
    

    Dim varFolioKardexPT As Double
    Dim varFolioKardexPTE As Double
    Dim varCadenaK As String
    Dim varTrans As Boolean
    Dim varAlmacen As Integer
    Dim varEstilo As String
    Dim varCorrida As Integer
    Dim varDescCorr As String
    Dim varDescComb As String
    Dim varComb As Integer
    Dim varCantPrs As Integer
    Dim varEfecto As String
    Dim varLote As Double
    Dim varFormaES As String
    Dim r As Integer
    Dim varParesRen As Double
    Dim varProducto As Double
    Dim varParesOriginalesDelLote As Double
    Dim varPrsYaIngresadosDeProd As Double
    Dim varPrsAIngresarXLote As Double
    Dim varPrsRestantes As Double
    
    Dim rsInv As ADODB.Recordset
    Dim rs As ADODB.Recordset
    Dim rsLotesAgrupados As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsInv = New ADODB.Recordset
    Set rsLotesAgrupados = New ADODB.Recordset
    
    

    de.cn.BeginTrans
    varTrans = True

    

    ' valido las existencias    &&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&

If optLotes Then   ' MOVIMEINTO POR LOTES
    With sprDet
    'vuelve a validar que la exixtenciay el lote cuadren
    For r = 1 To .MaxRows
        .Row = r
        .Col = 2: varLote = Val(.Text)  ' columna del lote
        .Col = 8: varParesRen = Val(Format(.Text, "#0"))    ' columna de total de pares en el renglón
        
        If rs.State = 1 Then rs.Close
        rs.Open "select * from inventarioptporlotes where almacen = " & Val(txtAlmacen) & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If varParesRen > rs!Existencia Then MsgBox "La cantidad ingresada es mayor que la existencia del lote  " & varLote & ".   Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        Else
            MsgBox "No se localiza lote en el inventrio de PT para validar su existencia. Proceso cancelado", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
    Next

   
'   fin de validaciones de la existencia    &&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    
    '   SI LAS EXISTENCIAS SON CORRECTAS AHORA SI AFECTO LOS INVENTARIOS
    
    ' OBTENGO LOS FOLIOS DEL KARDEX
    If rs.State = 1 Then rs.Close
    'AQUI OBTENGO EL FOLIO PARA EL MOVIMIENTO SALIDA
    rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardexPT from enckardexptPORLOTES", de.cn, adOpenKeyset, adLockReadOnly
    varFolioKardexPT = rs!Foliokardexpt
      ' inserto encabezados
    'aqui comienza la salida
    ''''''''aqui me quede
    de.cn.Execute "insert enckardexptporlotes values(" & varFolioKardexPT & ", 5, " & Val(txtAlmacen) & ", '" & Trim(txtReferencia) & "', '" & Trim(txtObservaciones) & "', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0," & txtCliente & "," & txtRazonSocial & ")"
    
    ' inserto detalles
   
    For r = 1 To .MaxRows
        .Row = r
    
        varCadenaK = varFolioKardexPT & ", " & r
    
        .Col = 2:   ' lote
            varLote = Val(.Text)
            varCadenaK = varCadenaK & ", " & Val(.Text)
        .Col = 3:   ' producto
            
            varProducto = Trim(.Text)
        .Col = 8:   ' Cantidad pares
        varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0"))
        varCantPrs = Val(Format(.Text, "#0"))
        de.cn.Execute "insert detkardexptporlotes values(" & varCadenaK & ")"
        de.cn.Execute "update inventarioPTPorLotes set existencia = existencia - " & varCantPrs & " where almacen = " & Val(txtAlmacen) & " and lote = " & varLote
        
    Next
    End With 'hasta aqui genera la pura salida
    
End If 'fin de lotes a pares jujui




If optPares Then   ' MOVIMEINTO POR pares
    
    With sprDet
    'vuelve a validar que la exixtenciay el lote cuadren
    For r = 1 To .MaxRows
        .Row = r
        .Col = 3: varProducto = Trim(.Text)  ' columna del producto
        .Col = 8: varParesRen = Val(Format(.Text, "#0"))    ' columna de total de pares en el renglón
        
        If rs.State = 1 Then rs.Close
        rs.Open "select * from inventariopt where almacen = " & Val(txtAlmacen) & " and producto = " & varProducto, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If varParesRen > rs!Existencia Then MsgBox "La cantidad ingresada es mayor que la existencia del lote  " & varLote & ".   Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        Else
            MsgBox "No se localiza lote en el inventrio de PT para validar su existencia. Proceso cancelado", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
    Next

   
'   fin de validaciones de la existencia    &&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    
    '   SI LAS EXISTENCIAS SON CORRECTAS AHORA SI AFECTO LOS INVENTARIOS
    
    ' OBTENGO LOS FOLIOS DEL KARDEX
    If rs.State = 1 Then rs.Close
    'AQUI OBTENGO EL FOLIO PARA EL MOVIMIENTO SALIDA
    rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardexPT from enckardexpt", de.cn, adOpenKeyset, adLockReadOnly
    varFolioKardexPT = rs!Foliokardexpt
    'AQUI OBTENGO EL FOLIO PARA EL MOVIMIENTO DE ENTRADA
    
    ' inserto encabezados
    'aqui comienza la salida
    de.cn.Execute "insert enckardexpt values(" & varFolioKardexPT & ", 5, " & Val(txtAlmacen) & ", '" & Trim(txtReferencia) & "', '" & Trim(txtObservaciones) & "', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0," & txtCliente & "," & txtRazonSocial & ")"
    
    ' inserto detalles
    
    For r = 1 To .MaxRows
        .Row = r
    
        varCadenaK = varFolioKardexPT & ", " & r
    
        .Col = 2:   ' lote
            varLote = Val(.Text)
            
        .Col = 3:   ' producto
            
            varProducto = Trim(.Text)
            varCadenaK = varCadenaK & ", " & Val(.Text)
        .Col = 8:   ' Cantidad pares
        varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0"))
        varCantPrs = Val(Format(.Text, "#0"))
        varCadenaK = varCadenaK & ",0 "
        de.cn.Execute "insert detkardexpt values(" & varCadenaK & ")"
        de.cn.Execute "update inventarioPT set existencia = existencia - " & varCantPrs & " where almacen = " & Val(txtAlmacen) & " and producto = " & varProducto
        
        'aqui voy a insertar en una tabla temporal para despues hacer agrupamiento
        
        
    Next
    
        End With 'hasta aqui genera la pura salida
    
    
End If 'fin de lotes a pares jujui


'***************************Medias a pares
If optmedias Then   ' MOVIMEINTO POR LOTES
    With sprDet
    'vuelve a validar que la exixtenciay la media cuadren
    For r = 1 To .MaxRows
        .Row = r
        .Col = 2: varLote = Val(.Text)  ' columna del lote
        .Col = 8: varParesRen = Val(Format(.Text, "#0"))    ' columna de total de pares en el renglón
        
        If rs.State = 1 Then rs.Close
        rs.Open "select * from inventarioptpormedia where almacen = " & Val(txtAlmacen) & " and media = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If varParesRen > rs!Existencia Then MsgBox "La cantidad ingresada es mayor que la existencia dela media  " & varLote & ".   Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        Else
            MsgBox "No se localiza lote en el inventrio de PT para validar su existencia. Proceso cancelado", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
    Next

   
'   fin de validaciones de la existencia    &&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    
    '   SI LAS EXISTENCIAS SON CORRECTAS AHORA SI AFECTO LOS INVENTARIOS
    
    ' OBTENGO LOS FOLIOS DEL KARDEX
    If rs.State = 1 Then rs.Close
    'AQUI OBTENGO EL FOLIO PARA EL MOVIMIENTO SALIDA
    rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardexPT from enckardexptPORmedia", de.cn, adOpenKeyset, adLockReadOnly
    varFolioKardexPT = rs!Foliokardexpt
    
    ' inserto encabezados
    'aqui comienza la salida
    de.cn.Execute "insert enckardexptpormedia values(" & varFolioKardexPT & ", 5, " & Val(txtAlmacen) & ", '" & Trim(txtReferencia) & "', '" & Trim(txtObservaciones) & "', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0," & txtCliente & "," & txtRazonSocial & ")"
    
    ' inserto detalles
   
    For r = 1 To .MaxRows
        .Row = r
    
        varCadenaK = varFolioKardexPT & ", " & r
        .Col = 3:   ' producto
            
            varProducto = Trim(.Text)
            varCadenaK = varCadenaK & ", " & Val(.Text)
        .Col = 2:   ' lote
            varLote = Val(.Text)
            varCadenaK = varCadenaK & ", " & Val(.Text)
        
        .Col = 8:   ' Cantidad pares
        varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0"))
        varCantPrs = Val(Format(.Text, "#0"))
        de.cn.Execute "insert detkardexptpormedia values(" & varCadenaK & ")"
        de.cn.Execute "update inventarioPTPormedia set existencia = existencia - " & varCantPrs & " where almacen = " & Val(txtAlmacen) & " and media = " & varLote
    Next r
    End With 'hasta aqui genera la pura salida
    
End If 'fin de lotes a pares jujui


'***************************fin Medias pares



    de.cn.CommitTrans
    varTrans = False
    MsgBox "Salida Generada correctamente", vbInformation, "Mensaje"
    

    limpiaObjetos
    txtFolio = varFolioKardexPT
    
    MuestraDatos
    rsNavega.Requery
    rsNavega.MoveLast
    
    Exit Sub

error:
    de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    If lblIndica = "NUEVO" Then MsgBox "Folio no almacenado. No se permite imprimirlo", vbCritical, "Mensaje": Exit Sub
    If Trim(txtFolio) = "" Then MsgBox "Induque el folio", vbCritical, "Mensaje"

    With arMovAlmacenPT
        .adoDatos.ConnectionString = de.cn.ConnectionString
        If optPares Then
            .adoDatos.Source = "select e.foliokardexpt, e.referencia, c.Concepto, a.cvealmacen, a.Almacen, 'POR PARES' as formaes, e.observaciones, e.fechareg, d.renglon, 0 AS Lote, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.Combinacion, d.cantidad, e.observaciones,e.cliente as cvecliente,cl.cliente, e.razonsocial as cveRS,rs.Razonsocial  " & _
                "from enckardexpt e " & _
                "inner join clientes cl on e.cliente = cl.cvecliente " & _
                "inner join RazonesSociales RS on e.RazonSocial = RS.cveRazonSocial " & _
                "inner join Almacenes a on e.Almacen = a.cveAlmacen " & _
                "inner join ConceptosMovPT c on e.Concepto = c.cveconcepto " & _
                "inner join detkardexpt d on e.foliokardexpt = d.FolioKardexPT " & _
                "inner join vwProductos vwP on d.producto = vwp.cveproducto " & _
                "where e.FolioKardexPT = " & Val(txtFolio)
        Else
            If optLotes Then
            .adoDatos.Source = "select e.foliokardexpt, e.referencia, c.Concepto, a.cvealmacen, a.Almacen, 'POR LOTES' as formaes, e.observaciones, e.fechareg " & _
                ", d.renglon, d.lote, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.Combinacion, d.cantidad, e.observaciones,e.cliente as cvecliente,cl.cliente, e.razonsocial as cveRS,rs.Razonsocial  " & _
                "from EncKardexPTPorLotes e " & _
                "inner join clientes cl on e.cliente = cl.cvecliente " & _
                "inner join RazonesSociales RS on e.RazonSocial = RS.cveRazonSocial " & _
                "inner join Almacenes a on e.Almacen = a.cveAlmacen " & _
                "inner join ConceptosMovPT c on e.Concepto = c.cveconcepto " & _
                "inner join DetKardexPTPorLotes d on e.foliokardexpt = d.FolioKardexPT " & _
                "inner join (select distinct lote, pedido, renPedido from lotes) l on d.Lote = l.Lote " & _
                "inner join DetPedidos dp on l.pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
                "inner join vwProductos vwP on dp.producto = vwp.cveproducto " & _
                "Where e.FolioKardexPT = " & Val(txtFolio)
            Else
                .adoDatos.Source = "select e.foliokardexpt, e.referencia, c.Concepto, a.cvealmacen, a.Almacen, 'POR MEDIA' as formaes, e.observaciones, e.fechareg " & _
                ", d.renglon, d.media as lote, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.Combinacion, d.cantidad, e.observaciones,e.cliente as cvecliente,cl.cliente, e.razonsocial as cveRS,rs.Razonsocial  " & _
                "from EncKardexPTPorMedia e " & _
                "inner join clientes cl on e.cliente = cl.cvecliente " & _
                "inner join RazonesSociales RS on e.RazonSocial = RS.cveRazonSocial " & _
                "inner join Almacenes a on e.Almacen = a.cveAlmacen " & _
                "inner join ConceptosMovPT c on e.Concepto = c.cveconcepto " & _
                "inner join DetKardexPTPorMedia d on e.foliokardexpt = d.FolioKardexPT " & _
                "inner join vwProductos vwP on d.producto = vwp.cveproducto " & _
                "Where e.FolioKardexPT = " & Val(txtFolio)
            
            
            End If
        End If

        .lblFecImp = FechaYHoraNormalServidor
        .PageSettings.LeftMargin = 700
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 600
        .PageSettings.BottomMargin = 200
        .PageSettings.PaperSize = 1

        .Show

    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtFolio = ""
    limpiaObjetos
    lblIndica = "NUEVO"
    txtReferencia.SetFocus
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .RecordCount > 0 Then
            .MoveFirst
            txtFolio = !Foliokardexpt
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
            txtFolio = !Foliokardexpt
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
        If rsNavega.RecordCount > 0 Then
            .MoveLast

            txtFolio = !Foliokardexpt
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
    If KeyAscii = 13 Then txtObservaciones.SetFocus: Exit Sub
    KeyAscii = 0
End Sub

Private Sub Form_Load()
    'informativo
    'concepto 11 y 12 salida y entrada x cambio de lotes a pares
    On Error GoTo error
    sprDet.MaxRows = 0
    lblIndica = "NUEVO"

    Set rsNavega = New ADODB.Recordset
    LlenaRsNavega
    Set rsPar = New ADODB.Recordset
    rsPar.Open "Select parcialidadespt from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub optLotes_Click()
lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtAlmacen = ""
    lblAlmacen = ""
    lblAlmacenDestino = ""
'    txtAlmacenDestino = ""
'    lbldestino.Visible = True
'    txtAlmacenDestino.Visible = True
'    lblAlmacenDestino.Visible = True
    
    txtLote.Visible = True
    lblLote.Visible = True
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub OptMedias_Click()
lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtAlmacen = ""
    lblAlmacen = ""
'    lblAlmacenDestino = ""
'    txtAlmacenDestino = ""
'    lbldestino.Visible = True
'    txtAlmacenDestino.Visible = True
'    lblAlmacenDestino.Visible = True
    
    txtLote.Visible = True
    lblLote.Visible = True
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub OptPares_Click()
lblLote.Visible = False
    txtLote.Visible = False
    txtAlmacen = ""
    lblAlmacen = ""
'    lblAlmacenDestino = ""
'    txtAlmacenDestino = ""
'    lbldestino.Visible = True
'    txtAlmacenDestino.Visible = True
'    lblAlmacenDestino.Visible = True
    
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub





Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    If Col = 9 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub

        sprDet.DeleteRows Row, 1
        sprDet.MaxRows = sprDet.MaxRows - 1

        SumaTotales
        'If optLotesStock Or optLotesMedias Then txtLote.SetFocus Else txtProducto.SetFocus
    End If
End Sub


Private Sub txtAlmacen_Change()
    lblAlmacen = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesPT"
            frmAyudaCatalogos.Show 1
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then txtObservaciones.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    If Trim(txtAlmacen) = "" Then Cancel = True
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where tipo = 'PT' and cvealmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        

        If optLotes Then
            If rs!clase <> "L" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para  Lotes"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        
        If optPares Then
            If rs!clase <> "S" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para Pares"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        If optmedias Then
            If rs!clase <> "M" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para medias"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
    Else
        MsgBox "No existe almacen con la clave indicada", vbCritical, "Mensaje"
        txtAlmacen = ""
        lblAlmacen = ""
    End If
End Sub

'Private Sub txtAlmacenDestino_KeyPress(KeyAscii As Integer)
'If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
'
'    If KeyAscii = 13 Then
'        If Trim(txtAlmacenDestino) = "" Then
'            varAyudaCatalogo = "AlmacenesPT"
'            frmAyudaCatalogos.Show 1
'            txtAlmacenDestino = varcveAyuda
'        End If
'
'        txtAlmacenDestino_Validate True
'        If Trim(txtAlmacenDestino) <> "" Then txtObservaciones.SetFocus
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'End Sub
'
'Private Sub txtAlmacenDestino_Validate(Cancel As Boolean)
'If Trim(txtAlmacenDestino) = "" Then Cancel = True
'    If optLotesStock = False And optLotesMedias = False And OptParesMedias = False And OptMediasPares = False Then
'        MsgBox "seleccione primero La forma de movimiento"
'        Cancel = True
'        txtAlmacenDestino = ""
'        txtAlmacenDestino.SetFocus
'        Exit Sub
'    End If
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from almacenes where tipo = 'PT' and cvealmacen = " & Val(txtAlmacenDestino), de.cn, adOpenKeyset, adLockReadOnly
'
'    If rs.RecordCount > 0 Then
'
'
'
'        If optLotesStock Then
'            If rs!clase <> "S" And rs!clase <> "A" Then
'                MsgBox "Almacen no valido ya que no es para  Pares"
'                txtAlmacenDestino = ""
'                lblAlmacenDestino = ""
'                Exit Sub
'            End If
'        End If
'        If optLotesMedias Then
'            If rs!clase <> "M" And rs!clase <> "A" Then
'                MsgBox "Almacen no valido ya que no es para  Medias"
'                txtAlmacenDestino = ""
'                lblAlmacenDestino = ""
'                Exit Sub
'            End If
'        End If
'        If OptParesMedias Then
'            If rs!clase <> "M" And rs!clase <> "A" Then
'                MsgBox "Almacen no valido ya que no es para entrada x Medias"
'                txtAlmacenDestino = ""
'                lblAlmacenDestino = ""
'                Exit Sub
'            End If
'        End If
'        If OptMediasPares Then
'            If rs!clase <> "S" And rs!clase <> "A" Then
'                MsgBox "Almacen no valido ya que no es para entrada x Pares"
'                txtAlmacenDestino = ""
'                lblAlmacenDestino = ""
'                Exit Sub
'            End If
'        End If
'        txtAlmacenDestino = rs!cvealmacen
'        lblAlmacenDestino = rs!almacen
'    Else
'        MsgBox "No existe almacen con la clave indicada", vbCritical, "Mensaje"
'        txtAlmacenDestino = ""
'        lblAlmacenDestino = ""
'    End If
'End Sub

Private Sub txtCant_Change()
    ' 2020/02/20  Alma me comenta que cuando es por lotes, no se permite editar la cantidad, ya que el lote siempre debe entrar en su totalidad
    
    'CalculaImprteRen
End Sub

Private Sub txtCant_GotFocus()
    SeleccionaTexto txtCant
End Sub

Private Sub txtCant_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    'If optPorLote Then KeyAscii = 0: Exit Sub
    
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
    If optLotes = False And optPares = False And optmedias = False Then
        MsgBox "seleccione primero La forma de movimiento"
        Cancel = True
        txtCliente = ""
        txtCliente.SetFocus
        Exit Sub
    End If

    
    If Val(txtCliente) = 0 Then MsgBox "Indique un cliente válido.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If rs!baja = 1 Then MsgBox "Cliente dado de baja, captura de factura no permitida.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
        
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente

        

        
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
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
        If Trim(txtRazonSocial) <> "" Then txtAlmacen.SetFocus Else txtRazonSocial.SetFocus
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
        'txtCtaBancaria = rs!ctabancaria
        'cboFormaPago = rs!cveFormaPag & "     " & rs!FormaPag
        'If IsNull(rs!regimenfiscalreceptor) Then lblRegimenFiscalReceptor = "" Else lblRegimenFiscalReceptor = rs!regimenfiscalreceptor
        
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
    'txtCtaBancaria = ""
End Sub

'Private Sub txtComb_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
''    On Error GoTo error
''    If optPorLote Then KeyAscii = 0: Exit Sub
''    If KeyAscii = 13 Then
''        If Trim(txtComb) = "" Then
''            varAyudaCatalogo = "Combinaciones"
''            varEstiloAyuda = Trim(txtEstilo)
''            frmAyudaCatalogos.Show 1
''            txtComb = varcveAyuda
''            lblComb = varDescAyuda
''            txtCant.SetFocus
''        End If
''
''        txtComb_Validate True
''        Exit Sub
''    End If
''    Exit Sub
''
''error:
''    MsgBox Err.Description, vbCritical, "Error"
'End Sub

'Private Sub txtConcepto_Change()
'    lblConcepto = ""
'    sprDet.MaxRows = 0
'End Sub
'
'Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
'    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
'
'    If KeyAscii = 13 Then
'        If Trim(txtConcepto) = "" Then
'            varAyudaCatalogo = "ConceptosMovPT"
'            frmAyudaCatalogos.Show 1
'            txtConcepto = varcveAyuda
'        End If
'
'        txtConcepto_Validate True
'        If Trim(txtConcepto) <> "" Then txtAlmacen.SetFocus
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'End Sub

'Private Sub txtConcepto_Validate(Cancel As Boolean)
'    If Trim(txtConcepto) = "" Then Cancel = True
'    If optPorLote = False And optPorPares = False And optLotesStock = False And optLotesMedias = False And OptParesMedias = False Then
'        MsgBox "seleccione primero La forma de movimiento"
'        Cancel = True
'        txtConcepto = ""
'        txtConcepto.SetFocus
'        Exit Sub
'    End If
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    ' 2020/08/22  Isra.  No permitir usar los siguientes conceptos en este mòdulo, ya que al usar estos conceptos se deben generar notasde crèdito a los clientes o a los proveedores en su caso
'    If Val(txtConcepto) = 3 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de devoluciones de clientes.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
'    If Val(txtConcepto) = 7 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de devoluciones a CLIENTES.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
'    If Val(txtConcepto) = 5 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de VENTAS a CLIENTES.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
'
'    If Val(txtConcepto) = 4 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de VENTAS a CLIENTES.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
'    rs.Open "select * from conceptosmovpt where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        'If optLotesStock Or optLotesMedias Then
'            If rs!Efecto = "S" Then
'                'MsgBox "La forma de movimiento Lotes a Pares solo es para Entradas a Stock. NO SE PERMITEN SALIDAS", vbInformation, "ERROR"
'                MsgBox "Este Modulo es solo para Entradas. NO SE PERMITEN SALIDAS", vbInformation, "ERROR"
'                txtConcepto = ""
'                lblConcepto = ""
'                Exit Sub
'            End If
'        'End If
'        txtConcepto = rs!cveconcepto
'        lblConcepto = rs!Concepto
'    Else
'        MsgBox "No existe concepto con la clave indicada", vbCritical, "Mensaje"
'        txtConcepto = ""
'    End If
'End Sub



Private Sub txtFolio_Change()
    limpiaObjetos
End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
    'If Trim(txtFolio) = "" Then txtReferencia.SetFocus: Exit Sub

    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtFolio) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find "FolioKardexPT = " & Val(txtFolio)
            End If
            txtFolio_Validate True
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

Private Sub txtLote_Change()
    txtProducto = ""
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
End Sub

Private Sub txtlote_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtLote_Validate True: Exit Sub

    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtLote_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtLote) = "" Then Exit Sub
    
    Dim varEfecto As String
    
    Dim rs As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    
    If optLotes Then
   '  checo la existencia en el invetario por lotes
            rs.Open "select vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca, i.existencia, i.almacen " & _
            "from InventarioPTPorLotes i " & _
            "inner join lotes l on i.lote = l.lote " & _
            "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "inner join vwproductos vwp on dp.producto = vwp.cveproducto " & _
            "Where  i.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
    
    
            If rs.RecordCount > 0 Then
                
                If rs!Existencia <= 0 Then MsgBox "Lote sin existencia en inventario de PT.", vbCritical, "Mensaje": txtLote = "": Exit Sub
                If rs!almacen <> CInt(txtAlmacen) Then MsgBox "El Lote no se encuentra en el almacen indicado. Cambie el Almacen y vuelva a intentar", vbCritical, "Mensaje": txtLote = "": Exit Sub
                txtProducto = rs!Cveproducto
                lblEstilo = rs!Estilo
                lblCorrida = rs!Corrida
                lblComb = rs!Combinacion
                lblMarca = rs!marca
                txtCant = rs!Existencia
                If IsNull(rsPar!parcialidadespt) Then MsgBox "Falta configuracion de parcialidades a Entradas de PT", vbInformation, "Verifique": Exit Sub
                If rsPar!parcialidadespt = True Then
                    btnAgregaRen.SetFocus
                Else
                    btnAgregaRen_Click
                End If
            Else
                MsgBox "El Lote no ha sido ingresado al almacen de PT", vbCritical, "Mensae": txtLote = "": Exit Sub
            End If
    End If
    
    
    If optmedias Then
   '  checo la existencia en el invetario por medias
            rs.Open "select vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca, i.existencia, i.almacen " & _
            "from InventarioPTPorMedia i " & _
            "inner join vwproductos vwp on i.producto = vwp.cveproducto " & _
            "Where  i.media = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
    
    
            If rs.RecordCount > 0 Then
                
                If rs!Existencia <= 0 Then MsgBox "Media sin existencia en inventario de PT.", vbCritical, "Mensaje": txtLote = "": Exit Sub
                If rs!almacen <> CInt(txtAlmacen) Then MsgBox "La Media no se encuentra en el almacen indicado. Cambie el Almacen y vuelva a intentar", vbCritical, "Mensaje": txtLote = "": Exit Sub
                txtProducto = rs!Cveproducto
                lblEstilo = rs!Estilo
                lblCorrida = rs!Corrida
                lblComb = rs!Combinacion
                lblMarca = rs!marca
                txtCant = rs!Existencia
                If IsNull(rsPar!parcialidadespt) Then MsgBox "Falta configuracion de parcialidades a Entradas de PT", vbInformation, "Verifique": Exit Sub
                If rsPar!parcialidadespt = True Then
                    btnAgregaRen.SetFocus
                Else
                    btnAgregaRen_Click
                End If
            Else
                MsgBox "El Lote no ha sido ingresado al almacen de PT", vbCritical, "Mensae": txtLote = "": Exit Sub
            End If
    End If
    
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub





Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        If optPares Then txtProducto.SetFocus
        If optLotes Or optmedias Then txtLote.SetFocus
    End If
End Sub

Private Sub txtProducto_Change()
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    lblMarca = ""
    txtCant = ""
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If optLotes Or optmedias Then KeyAscii = 0: Exit Sub
    
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            varProductoAyuda = 0
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
        End If

        txtProducto_Validate True
        If Trim(txtProducto) <> "" Then txtCant.SetFocus Else txtProducto.SetFocus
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
    If optLotes Or optmedias Then Exit Sub
    
    Dim rs As ADODB.Recordset

    Set rs = New ADODB.Recordset

    rs.Open "select p.cveproducto, p.consumosliberados, p.descontinuado, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca " & _
        "from productos p " & _
        "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
        "where p.cveProducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        ' valido el estatus del producto
        If rs!consumosliberados <> 1 Then MsgBox "Producto no liberado para su producción. ", vbCritical, "Mensaje": txtProducto = "": txtProducto.SetFocus: Exit Sub
        If rs!descontinuado = 1 Then MsgBox "Producto descontinuado por lo que no se permite su producción.", vbCritical, "Mensaje": txtProducto = "": txtProducto.SetFocus: Exit Sub

        txtProducto = rs!Cveproducto
        lblEstilo = rs!Estilo
        lblCorrida = rs!Corrida
        lblComb = rs!Combinacion
        lblMarca = rs!marca
    Else
        MsgBox "No existe producto con la clave indicada", vbCritical, "Mensaje"
        txtProducto = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtCliente.SetFocus: Exit Sub
End Sub
