VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepExplosionMP 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de explosion de MP"
   ClientHeight    =   10740
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15570
   LinkTopic       =   "Form1"
   ScaleHeight     =   10740
   ScaleWidth      =   15570
   StartUpPosition =   2  'CenterScreen
   Begin FPSpreadADO.fpSpread sprLotes 
      Height          =   4815
      Left            =   7050
      TabIndex        =   59
      Top             =   675
      Width           =   3840
      _Version        =   524288
      _ExtentX        =   6773
      _ExtentY        =   8493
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
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmRepExplosionMP.frx":0000
   End
   Begin VB.Frame frDesmarcar 
      BackColor       =   &H00BF6624&
      Caption         =   "Desmarcar preexplosión"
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
      Height          =   840
      Left            =   7050
      TabIndex        =   65
      Top             =   4650
      Visible         =   0   'False
      Width           =   4215
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Desmarcar"
         Height          =   260
         Left            =   3150
         Style           =   1  'Graphical
         TabIndex        =   70
         Top             =   300
         Width           =   915
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1875
         TabIndex        =   67
         Top             =   300
         Width           =   1140
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   375
         TabIndex        =   66
         Top             =   300
         Width           =   1140
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   75
         TabIndex        =   69
         Top             =   300
         Width           =   360
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1650
         TabIndex        =   68
         Top             =   300
         Width           =   210
      End
   End
   Begin VB.CommandButton btnNingunLote 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ninguno"
      Height          =   260
      Left            =   9750
      Style           =   1  'Graphical
      TabIndex        =   61
      Top             =   150
      Width           =   990
   End
   Begin VB.CommandButton btnTodosLotes 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Todos"
      Height          =   260
      Left            =   8700
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   150
      Width           =   990
   End
   Begin VB.Frame fraPedidos 
      BackColor       =   &H00BF6624&
      Caption         =   "Pedidos"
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
      Left            =   7050
      TabIndex        =   53
      Top             =   2550
      Visible         =   0   'False
      Width           =   3765
      Begin VB.OptionButton optSinPP 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin marcar como pre-explosionado"
         ForeColor       =   &H00FFFFFF&
         Height          =   600
         Left            =   225
         TabIndex        =   64
         Top             =   750
         Value           =   -1  'True
         Visible         =   0   'False
         Width           =   1590
      End
      Begin VB.OptionButton optConPP 
         BackColor       =   &H00BF6624&
         Caption         =   "Marcar como pre-explosionado"
         ForeColor       =   &H00FFFFFF&
         Height          =   450
         Left            =   1875
         TabIndex        =   63
         Top             =   750
         Visible         =   0   'False
         Width           =   1590
      End
      Begin VB.TextBox txtPedidoF 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2175
         MaxLength       =   8
         TabIndex        =   56
         Top             =   300
         Width           =   1320
      End
      Begin VB.TextBox txtPedidoI 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   600
         MaxLength       =   8
         TabIndex        =   54
         Top             =   300
         Width           =   1245
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1950
         TabIndex        =   57
         Top             =   360
         Width           =   210
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   225
         TabIndex        =   55
         Top             =   360
         Width           =   360
      End
   End
   Begin VB.Frame Frame4 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   225
      TabIndex        =   50
      Top             =   900
      Width           =   5790
      Begin VB.OptionButton optExplosionDeProgramacion 
         BackColor       =   &H00BF6624&
         Caption         =   "De programación"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   52
         Top             =   225
         Value           =   -1  'True
         Width           =   1590
      End
      Begin VB.OptionButton optPreExplosion 
         BackColor       =   &H00BF6624&
         Caption         =   "Pre-explosión por pedido"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2025
         TabIndex        =   51
         Top             =   225
         Width           =   2115
      End
   End
   Begin VB.Frame fraCliente 
      BackColor       =   &H00BF6624&
      Caption         =   "Clientes"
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
      Height          =   840
      Left            =   7050
      TabIndex        =   45
      Top             =   1650
      Visible         =   0   'False
      Width           =   4215
      Begin VB.OptionButton optUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1575
         TabIndex        =   48
         Top             =   225
         Width           =   1215
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   47
         Top             =   225
         Value           =   -1  'True
         Width           =   1365
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   2925
         TabIndex        =   46
         Top             =   225
         Visible         =   0   'False
         Width           =   1140
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   49
         Top             =   525
         Visible         =   0   'False
         Width           =   3990
      End
   End
   Begin VB.Frame fraAlmacen 
      BackColor       =   &H00BF6624&
      Caption         =   "Almacén de MP para tomar existencia"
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
      Height          =   765
      Left            =   225
      TabIndex        =   24
      Top             =   4725
      Width           =   6615
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   885
         TabIndex        =   25
         Top             =   300
         Width           =   795
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Almacen:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   27
         Top             =   360
         Width           =   735
      End
      Begin VB.Label lblAlmacen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1785
         TabIndex        =   26
         Top             =   360
         Width           =   4455
      End
   End
   Begin VB.Frame fraReportes 
      BackColor       =   &H00BF6624&
      Caption         =   "Reportes"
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
      Height          =   4740
      Left            =   225
      TabIndex        =   8
      Top             =   5550
      Width           =   10740
      Begin VB.Frame FrameCosto 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   465
         Left            =   3600
         TabIndex        =   75
         Top             =   150
         Width           =   2940
         Begin VB.OptionButton opta 
            BackColor       =   &H00BF6624&
            Caption         =   "A"
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   150
            TabIndex        =   77
            Top             =   150
            Value           =   -1  'True
            Width           =   1365
         End
         Begin VB.OptionButton optb 
            BackColor       =   &H00BF6624&
            Caption         =   "B"
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1575
            TabIndex        =   76
            Top             =   150
            Width           =   1215
         End
      End
      Begin VB.OptionButton optCosteado 
         BackColor       =   &H00BF6624&
         Caption         =   "Explosión de MP por proveedor Costeado"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   74
         Top             =   225
         Value           =   -1  'True
         Width           =   3615
      End
      Begin VB.ComboBox cboDepto 
         Height          =   315
         Left            =   3150
         TabIndex        =   62
         Top             =   750
         Width           =   1965
      End
      Begin VB.Frame fraProveedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Proveedor"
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
         Height          =   840
         Left            =   6150
         TabIndex        =   40
         Top             =   675
         Width           =   4215
         Begin VB.TextBox txtProv 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2925
            TabIndex        =   43
            Top             =   225
            Visible         =   0   'False
            Width           =   1140
         End
         Begin VB.OptionButton optTodosProv 
            BackColor       =   &H00BF6624&
            Caption         =   "Todos"
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   150
            TabIndex        =   42
            Top             =   225
            Value           =   -1  'True
            Width           =   1365
         End
         Begin VB.OptionButton optUnProv 
            BackColor       =   &H00BF6624&
            Caption         =   "Solo uno"
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1575
            TabIndex        =   41
            Top             =   225
            Width           =   1215
         End
         Begin VB.Label lblProv 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   150
            TabIndex        =   44
            Top             =   525
            Visible         =   0   'False
            Width           =   3990
         End
      End
      Begin VB.Frame fraFormaSuela 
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
         Height          =   615
         Left            =   3150
         TabIndex        =   37
         Top             =   675
         Visible         =   0   'False
         Width           =   2940
         Begin VB.OptionButton optSuelaDesglozado 
            BackColor       =   &H00BF6624&
            Caption         =   "Desglozado"
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   1575
            TabIndex        =   39
            Top             =   225
            Width           =   1215
         End
         Begin VB.OptionButton optSuelaConcentrado 
            BackColor       =   &H00BF6624&
            Caption         =   "Concentrado"
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   150
            TabIndex        =   38
            Top             =   225
            Value           =   -1  'True
            Width           =   1365
         End
      End
      Begin VB.Frame fraPorMaterial 
         BackColor       =   &H00BF6624&
         Caption         =   "Por material"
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
         Height          =   3615
         Left            =   150
         TabIndex        =   29
         Top             =   1575
         Visible         =   0   'False
         Width           =   10290
         Begin VB.TextBox txtTipoMat 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1875
            TabIndex        =   72
            Top             =   450
            Visible         =   0   'False
            Width           =   795
         End
         Begin VB.OptionButton optTipoMat 
            BackColor       =   &H00BF6624&
            Caption         =   "Por tipo de material"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   150
            TabIndex        =   71
            Top             =   450
            Width           =   1740
         End
         Begin VB.CommandButton btnLlenaMP 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Mostrar materiales"
            Height          =   330
            Left            =   6825
            Style           =   1  'Graphical
            TabIndex        =   36
            Top             =   450
            Width           =   1440
         End
         Begin VB.CheckBox chkSoloEnteros 
            BackColor       =   &H00BF6624&
            Caption         =   "Solo enteros"
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   4875
            TabIndex        =   35
            Top             =   525
            Width           =   1215
         End
         Begin VB.OptionButton optTodosMat 
            BackColor       =   &H00BF6624&
            Caption         =   "Todos"
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   150
            TabIndex        =   34
            Top             =   225
            Value           =   -1  'True
            Width           =   990
         End
         Begin VB.OptionButton optAlgunosMat 
            BackColor       =   &H00BF6624&
            Caption         =   "Algunos"
            ForeColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   4875
            TabIndex        =   33
            Top             =   225
            Visible         =   0   'False
            Width           =   990
         End
         Begin VB.CommandButton btnTodosMat 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Todos"
            Height          =   260
            Left            =   8775
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   225
            Width           =   990
         End
         Begin VB.CommandButton btnNingunMat 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Ninguno"
            Height          =   260
            Left            =   8775
            Style           =   1  'Graphical
            TabIndex        =   30
            Top             =   525
            Width           =   990
         End
         Begin FPSpreadADO.fpSpread sprMateriales 
            Height          =   2640
            Left            =   150
            TabIndex        =   32
            Top             =   825
            Width           =   9840
            _Version        =   524288
            _ExtentX        =   17357
            _ExtentY        =   4657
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
            MaxCols         =   5
            MaxRows         =   1
            SpreadDesigner  =   "frmRepExplosionMP.frx":04D4
         End
         Begin VB.Label lblTipoMat 
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   2775
            TabIndex        =   73
            Top             =   525
            Width           =   1905
         End
      End
      Begin VB.OptionButton optPorMaterial 
         BackColor       =   &H00BF6624&
         Caption         =   "Por material"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   28
         Top             =   1260
         Width           =   1665
      End
      Begin VB.OptionButton optExplosionMPPorProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Explosión de MP por proveedor"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   11
         Top             =   450
         Width           =   2715
      End
      Begin VB.OptionButton optExplosionMPPorDepto 
         BackColor       =   &H00BF6624&
         Caption         =   "Explosión de MP por Departamento"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   10
         Top             =   705
         Width           =   2940
      End
      Begin VB.OptionButton optExplosionSuela 
         BackColor       =   &H00BF6624&
         Caption         =   "Explosión de suela "
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   150
         TabIndex        =   9
         Top             =   975
         Width           =   1740
      End
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   700
      Picture         =   "frmRepExplosionMP.frx":0A0D
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame fraFiltros 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtros"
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
      Height          =   3015
      Left            =   225
      TabIndex        =   4
      Top             =   1650
      Width           =   6615
      Begin VB.OptionButton optExplosion 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Explosion"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   78
         Top             =   300
         Width           =   1365
      End
      Begin VB.OptionButton optSeleccionLotes 
         BackColor       =   &H00BF6624&
         Caption         =   "Por Lotes de programas"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   58
         Top             =   1275
         Width           =   2115
      End
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2925
         MaxLength       =   4
         TabIndex        =   21
         Top             =   2025
         Visible         =   0   'False
         Width           =   915
      End
      Begin MSComCtl2.DTPicker dtpFechaI 
         Height          =   315
         Left            =   2775
         TabIndex        =   18
         Top             =   1545
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   43706
      End
      Begin VB.OptionButton optPorSemana 
         BackColor       =   &H00BF6624&
         Caption         =   "Por semana"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   15
         Top             =   1950
         Width           =   1215
      End
      Begin VB.OptionButton optPorPrograma 
         BackColor       =   &H00BF6624&
         Caption         =   "Por programa"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   14
         Top             =   600
         Value           =   -1  'True
         Width           =   1365
      End
      Begin VB.OptionButton optPorRangoLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   13
         Top             =   975
         Width           =   990
      End
      Begin VB.OptionButton optInicioProd 
         BackColor       =   &H00BF6624&
         Caption         =   "Por inicio de producción"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   12
         Top             =   1605
         Width           =   2115
      End
      Begin VB.TextBox txtAl 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4680
         TabIndex        =   1
         Top             =   750
         Width           =   1410
      End
      Begin VB.TextBox txtDel 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   0
         Top             =   750
         Width           =   1485
      End
      Begin MSComCtl2.DTPicker dtpFechaF 
         Height          =   315
         Left            =   4575
         TabIndex        =   19
         Top             =   1575
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70385665
         CurrentDate     =   43706
      End
      Begin VB.Label lblSemanaI 
         BackStyle       =   0  'Transparent
         Caption         =   "semana de la"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1725
         TabIndex        =   23
         Top             =   2565
         Visible         =   0   'False
         Width           =   1035
      End
      Begin VB.Label lblSemanaF 
         BackStyle       =   0  'Transparent
         Caption         =   "a la"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   22
         Top             =   2550
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.Label lblAño 
         BackStyle       =   0  'Transparent
         Caption         =   "Año:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   20
         Top             =   2025
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.Label lblFechaI 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   17
         Top             =   1665
         Visible         =   0   'False
         Width           =   285
      End
      Begin VB.Label lblFechaF 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   16
         Top             =   1650
         Visible         =   0   'False
         Width           =   225
      End
      Begin VB.Label lblAl 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4425
         TabIndex        =   6
         Top             =   810
         Width           =   225
      End
      Begin VB.Label lblDel 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   5
         Top             =   825
         Width           =   285
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1410
      Picture         =   "frmRepExplosionMP.frx":0E6A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   -30
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepExplosionMP.frx":1385
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmRepExplosionMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaLotes2()
    If Trim(txtDel) = "" Then txtDel.SetFocus: Exit Sub
    If Trim(txtAl) = "" Then txtAl.SetFocus: Exit Sub
    If Val(txtDel) > Val(txtAl) Then MsgBox "El lote inicial deb ser menor o igual que el lote final.", vbCritical, "Mensaje": txtDel.SetFocus: txtDel.SetFocus: txtAl = "": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprLotes.MaxRows = 0
    sprLotes.Row = 0
    sprLotes.Col = 1
    sprLotes.Text = "Programa"
    sprLotes.Col = 2
    sprLotes.Text = "Lote"
    
    rs.Open "select distinct programa, lote from lotes where lote between " & Val(txtDel) & " and " & Val(txtAl) & " order by lote", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprLotes
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!Programa
                .Col = 2: .Text = rs!LOTE
                .Col = 3: .Value = 1
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen lotes para mostrar.", vbExclamation, "Mensaje"
    End If
End Sub
Private Sub LlenaExplosiones()
    If Trim(txtDel) = "" Then txtDel.SetFocus: Exit Sub
    If Trim(txtAl) = "" Then txtAl.SetFocus: Exit Sub
    If Val(txtDel) > Val(txtAl) Then MsgBox "El Número inicial deb ser menor o igual que el número final.", vbCritical, "Mensaje": txtDel.SetFocus: txtDel.SetFocus: txtAl = "": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprLotes.MaxRows = 0
    sprLotes.Row = 0
    sprLotes.Col = 1
    sprLotes.Text = "Explosion"
    sprLotes.Col = 2
    sprLotes.Text = " "
    rs.Open "select distinct Explosion from lotes where explosion between " & Val(txtDel) & " and " & Val(txtAl) & " order by explosion", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprLotes
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!Explosion
                .Col = 2: .Text = ""
                .Col = 3: .Value = 1
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen explosiones para mostrar.", vbExclamation, "Mensaje"
    End If
End Sub
Private Sub LlenaProgramas()
    If Trim(txtDel) = "" Then txtDel.SetFocus: Exit Sub
    If Trim(txtAl) = "" Then txtAl.SetFocus: Exit Sub
    If Val(txtDel) > Val(txtAl) Then MsgBox "El Número inicial deb ser menor o igual que el número final.", vbCritical, "Mensaje": txtDel.SetFocus: txtDel.SetFocus: txtAl = "": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprLotes.MaxRows = 0
    sprLotes.Row = 0
    sprLotes.Col = 1
    sprLotes.Text = "Programa"
    sprLotes.Col = 2
    sprLotes.Text = " "
    rs.Open "select distinct Programa from lotes where programa between " & Val(txtDel) & " and " & Val(txtAl) & " order by programa", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprLotes
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!Programa
                .Col = 2: .Text = ""
                .Col = 3: .Value = 1
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen programas para mostrar.", vbExclamation, "Mensaje"
    End If
End Sub
Private Sub LlenaLotes()
    If Trim(txtDel) = "" Then txtDel.SetFocus: Exit Sub
    If Trim(txtAl) = "" Then txtAl.SetFocus: Exit Sub
    If Val(txtDel) > Val(txtAl) Then MsgBox "El Número inicial deb ser menor o igual que el número final.", vbCritical, "Mensaje": txtDel.SetFocus: txtDel.SetFocus: txtAl = "": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprLotes.MaxRows = 0
    sprLotes.Row = 0
    sprLotes.Col = 1
    sprLotes.Text = "Programa"
    sprLotes.Col = 2
    sprLotes.Text = "Lote"
    rs.Open "select distinct Programa,Lote from lotes where programa between " & Val(txtDel) & " and " & Val(txtAl) & " order by lote", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprLotes
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!Programa
                .Col = 2: .Text = rs!LOTE
                .Col = 3: .Value = 1
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen Lotes para mostrar.", vbExclamation, "Mensaje"
    End If
End Sub

Private Sub LlenaGrid()
    Dim r As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varFiltro As String
    sprMateriales.MaxRows = 0
    
    ' validaciones y filtro
    If optExplosion Then
        If Trim(txtDel) = "" Then MsgBox "Indique explosion inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique explosion final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "La explosion inicial debe ser menor o igual que la explosion final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " Where l.explosion between " & Val(txtDel) & " and " & Val(txtAl)
        'varFiltroSuela = " Where m.suela = 1 and l.Programa between " & Val(txtDel) & " and " & Val(txtAl)
    End If

    If optPorPrograma Then
        If Trim(txtDel) = "" Then MsgBox "Indique el programa inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique el programa final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "El programa inicial debe ser menor o igual que el programa final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " Where l.Programa between " & Val(txtDel) & " and " & Val(txtAl)
        'varFiltroSuela = " Where m.suela = 1 and l.Programa between " & Val(txtDel) & " and " & Val(txtAl)
    End If

    If optPorRangoLote Then
        If Trim(txtDel) = "" Then MsgBox "Indique el lote inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique el lote final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "El lote inicial debe ser menor o igual que el lote final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " Where l.lote between " & Val(txtDel) & " and " & Val(txtAl)
        'varFiltroSuela = " Where m.suela = 1 and l.lote between " & Val(txtDel) & " and " & Val(txtAl)
    End If
    
    If optInicioProd Then
        If dtpFechaI.Value > dtpFechaF.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": dtpFechaI.SetFocus: Exit Sub
        varFiltro = " where l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "'"
        'varFiltroSuela = " where l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "'"
    End If
    
    If optPorSemana Then
        If Trim(txtAño) = "" Then MsgBox "Indique el año", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
        If Val(txtAño) < 2000 Or Val(txtAño) > 2500 Then MsgBox "Indique un año válido", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "La semana inicial debe ser menor o igual que el semana final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " where l.año = " & Val(txtAño) & " and l.semana between " & Val(txtDel) & " and " & Val(txtAl)
    End If
    
    If optTipoMat = True Then varFiltro = varFiltro & " and tipoMat = " & txtTipoMat & ""
    
    If optSeleccionLotes Then
        With sprLotes
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                
                If .Value = 1 Then
                    .Col = 2
                    
                    If Trim(varFiltro) = "" Then
                        varFiltro = " where l.lote in(" & Val(.Text)
                    Else
                        varFiltro = varFiltro & ", " & Val(.Text)
                    End If
                End If
            Next
            
            If Trim(varFiltro) <> "" Then varFiltro = varFiltro & ")" Else MsgBox "Indique por lo menos un lotes", vbCritical, "Mensaje": Exit Sub
        End With
    End If
        
    
    rs.Open "select distinct prov.cveproveedor, prov.proveedor, m.cveMaterial, m.Material " & _
        "from lotes l " & _
        "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
        "inner join Productos p on dp.Producto = p.cveProducto " & _
        "inner join ConsumosXPieza cxp on p.cveProducto = cxp.Producto " & _
        "inner join Materiales m on cxp.Material = m.cveMaterial " & _
        "inner join proveedores prov on m.proveedor = prov.cveproveedor " & _
        varFiltro & _
        " order by m.material", de.cn, adOpenKeyset, adLockReadOnly
        
    
    If rs.RecordCount > 0 Then
        With sprMateriales
            rs.MoveFirst
            
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!cveProveedor
                .Col = 2: .Text = rs!Proveedor
                .Col = 3: .Text = rs!cvematerial
                .Col = 4: .Text = rs!Material
                
                rs.MoveNext
            Loop
        End With
    End If

End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    frmConsultaProgramasGenerados.Show
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim r As Double
    
    Dim varFiltro As String
    Dim varDescLotes As String
    
    'Dim varFiltroSuela As String
    If txtAl.Visible And sprLotes.MaxRows = 0 Then
        txtAl_Validate True
    End If
    If optExplosionDeProgramacion Then
        If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén del que desea tomar la existencia.", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
        
        ' validaciones
        If optExplosion Then
            If Trim(txtDel) = "" Then MsgBox "Indique el valor inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
            If Trim(txtAl) = "" Then MsgBox "Indique el valor final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
            If Val(txtDel) > Val(txtAl) Then MsgBox "El valor inicial debe ser menor o igual que el valor final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
            With sprLotes
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3
                    
                    If .Value = 1 Then
                        .Col = 1
                        
                        If Trim(varFiltro) = "" Then
                            varFiltro = " where l.explosion in(" & Val(.Text)
                            'varDescLotes = "Lotes : (" & Val(.Text)
                        Else
                            varFiltro = varFiltro & ", " & Val(.Text)
                            'varDescLotes = varDescLotes & ", " & Val(.Text)
                        End If
                    End If
                Next
                
                If Trim(varFiltro) <> "" Then varFiltro = varFiltro & ")" Else MsgBox "Indique por lo menos una explosion", vbCritical, "Mensaje": Exit Sub
            End With
            'varFiltro = " Where (l.explosion between " & Val(txtDel) & " and " & Val(txtAl) & ")"
            'varFiltroSuela = " Where m.suela = 1 and l.Programa between " & Val(txtDel) & " and " & Val(txtAl)
        End If
        
        If optPorPrograma Then
            If Trim(txtDel) = "" Then MsgBox "Indique el valor inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
            If Trim(txtAl) = "" Then MsgBox "Indique el valor final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
            If Val(txtDel) > Val(txtAl) Then MsgBox "El valor inicial debe ser menor o igual que el valor final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
            
            With sprLotes
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3
                    
                    If .Value = 1 Then
                        .Col = 1
                        
                        If Trim(varFiltro) = "" Then
                            varFiltro = " where l.Programa in(" & Val(.Text)
                            
                        Else
                            varFiltro = varFiltro & ", " & Val(.Text)
                            
                        End If
                    End If
                Next
                
                If Trim(varFiltro) <> "" Then varFiltro = varFiltro & ")" Else MsgBox "Indique por lo menos un programa", vbCritical, "Mensaje": Exit Sub
            End With
            
            'varFiltro = " Where (l.Programa between " & Val(txtDel) & " and " & Val(txtAl) & ")"
            'varFiltroSuela = " Where m.suela = 1 and l.Programa between " & Val(txtDel) & " and " & Val(txtAl)
            
            
            
            
            
            
            
        End If

        If optPorRangoLote Then
            If Trim(txtDel) = "" Then MsgBox "Indique el valor inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
            If Trim(txtAl) = "" Then MsgBox "Indique el valor final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
            If Val(txtDel) > Val(txtAl) Then MsgBox "El valor inicial debe ser menor o igual que el valor final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
            With sprLotes
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3
                    
                    If .Value = 1 Then
                        .Col = 2
                        
                        If Trim(varFiltro) = "" Then
                            varFiltro = " where l.lote in(" & Val(.Text)
                            
                        Else
                            varFiltro = varFiltro & ", " & Val(.Text)
                            
                        End If
                    End If
                Next
                
                If Trim(varFiltro) <> "" Then varFiltro = varFiltro & ")" Else MsgBox "Indique por lo menos un lote", vbCritical, "Mensaje": Exit Sub
            End With
            
            
            'varFiltro = " Where (l.lote between " & Val(txtDel) & " and " & Val(txtAl) & ")"
            'varFiltroSuela = " Where m.suela = 1 and l.lote between " & Val(txtDel) & " and " & Val(txtAl)
        End If
        
        If optInicioProd Then
            If dtpFechaI.Value > dtpFechaF.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": dtpFechaI.SetFocus: Exit Sub
            varFiltro = " where (l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "')"
            'varFiltroSuela = " where l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "'"
        End If
        
        If optPorSemana Then
            If Trim(txtAño) = "" Then MsgBox "Indique el año", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
            If Val(txtAño) < 2000 Or Val(txtAño) > 2500 Then MsgBox "Indique un año válido", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
            If Val(txtDel) > Val(txtAl) Then MsgBox "La semana inicial debe ser menor o igual que el semana final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
            
            varFiltro = " where (l.año = " & Val(txtAño) & " and l.semana between " & Val(txtDel) & " and " & Val(txtAl) & ")"
        End If
        
        If optSeleccionLotes Then
            With sprLotes
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3
                    
                    If .Value = 1 Then
                        .Col = 2
                        
                        If Trim(varFiltro) = "" Then
                            varFiltro = " where l.lote in(" & Val(.Text)
                            varDescLotes = "Lotes : (" & Val(.Text)
                        Else
                            varFiltro = varFiltro & ", " & Val(.Text)
                            varDescLotes = varDescLotes & ", " & Val(.Text)
                        End If
                    End If
                Next
                
                If Trim(varFiltro) <> "" Then varFiltro = varFiltro & ")": varDescLotes = varDescLotes & ")" Else MsgBox "Indique por lo menos un lotes", vbCritical, "Mensaje": Exit Sub
            End With
        End If
        
        
        
        
        
        
        
        If optCosteado Then
    
            If optUnProv Then
                If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
                varFiltro = varFiltro & " and prov.cveproveedor = " & Val(txtProv)
            End If
            
            With arExplosionMPPorProvCosteado
                .adoDatos.ConnectionString = de.cn.ConnectionString
                If optA Then
                .adoDatos.Source = "select cveMaterial,cveproveedor, Proveedor, cveMaterial, d.Material,costoa as costo,sum(TotalConsumo)*costoa as Totalcosteado, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs, isnull(i.existencia, 0) AS existencia " & _
                    "from ( " & _
                        "select dp.producto, prov.cveproveedor, prov.Proveedor, m.cvematerial, m.material,m.costoa,m.costob, ump.unidad, c.consumo, l.totprsprogramados as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                        "from Lotes l " & _
                        "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                        "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                        "inner join Materiales m on c.material = m.cvematerial " & _
                        "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                        "inner join proveedores prov on m.Proveedor = prov.cveProveedor " & _
                        varFiltro & _
                    ") d " & _
                    "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                    "group by cveMaterial,cveproveedor, Proveedor, cveMaterial, d.Material,costoa,i.existencia, unidad " & _
                    " order by proveedor, material "
                Else
                .adoDatos.Source = "select cveMaterial,cveproveedor, Proveedor, cveMaterial, d.Material,costob as costo,sum(TotalConsumo)*costob as Totalcosteado, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs, isnull(i.existencia, 0) AS existencia " & _
                    "from ( " & _
                        "select dp.producto, prov.cveproveedor, prov.Proveedor, m.cvematerial, m.material,m.costoa,m.costob, ump.unidad, c.consumo, l.totprsprogramados as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                        "from Lotes l " & _
                        "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                        "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                        "inner join Materiales m on c.material = m.cvematerial " & _
                        "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                        "inner join proveedores prov on m.Proveedor = prov.cveProveedor " & _
                        varFiltro & _
                    ") d " & _
                    "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                    "group by cveMaterial,cveproveedor, Proveedor, cveMaterial, d.Material,costob ,i.existencia, unidad " & _
                    " order by proveedor, material "
                
                
                
                End If
                .PageSettings.TopMargin = 800
                .PageSettings.LeftMargin = 400
                .PageSettings.RightMargin = 50
                .PageSettings.BottomMargin = 300
                
                .lblFecImp = FechaYHoraNormalServidor
                
                If optPorPrograma Then .lblParam1 = "Del programa " & Replace(varFiltro, "where l.Programa in", "")
                If optExplosion Then .lblParam1 = "De explosion " & Replace(varFiltro, "where l.explosion in", "")
                If optPorRangoLote Then .lblParam1 = "Del lote  " & Trim(txtDel) & "   al   " & Trim(txtAl)
                If optInicioProd Then .lblParam1 = "Pares con ingreso a producción del  " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
                If optPorSemana Then .lblParam1 = "Año  :  " & Val(txtAño) & ",   semana de la  " & Val(txtDel) & "  a la  " & Val(txtAl)
                If optSeleccionLotes Then .txtParam1 = varDescLotes
                .lblParam2 = "Almacén para tomar existencia :  " & txtAlmacen & "  " & lblAlmacen
                
                .Show
            End With
        End If
        
        
        
        
        
        If optExplosionMPPorProv Then
    
            If optUnProv Then
                If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
                varFiltro = varFiltro & " and prov.cveproveedor = " & Val(txtProv)
            End If
            
            With arExplosionMPPorProv
                .adoDatos.ConnectionString = de.cn.ConnectionString
                .adoDatos.Source = "select cveMaterial,cveproveedor, Proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs, isnull(i.existencia, 0) AS existencia " & _
                    "from ( " & _
                        "select dp.producto, prov.cveproveedor, prov.Proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, l.totprsprogramados as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                        "from Lotes l " & _
                        "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                        "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                        "inner join Materiales m on c.material = m.cvematerial " & _
                        "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                        "inner join proveedores prov on m.Proveedor = prov.cveProveedor " & _
                        varFiltro & _
                    ") d " & _
                    "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                    "group by cveMaterial,cveproveedor, Proveedor, cveMaterial, d.Material, i.existencia, unidad " & _
                    " order by proveedor, material "
                
                .PageSettings.TopMargin = 800
                .PageSettings.LeftMargin = 400
                .PageSettings.RightMargin = 50
                .PageSettings.BottomMargin = 300
                
                .lblFecImp = FechaYHoraNormalServidor
                
                If optPorPrograma Then .lblParam1 = "Del programa  " & Trim(txtDel) & "   al   " & Trim(txtAl)
                If optPorRangoLote Then .lblParam1 = "Del lote  " & Trim(txtDel) & "   al   " & Trim(txtAl)
                If optInicioProd Then .lblParam1 = "Pares con ingreso a producción del  " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
                If optPorSemana Then .lblParam1 = "Año  :  " & Val(txtAño) & ",   semana de la  " & Val(txtDel) & "  a la  " & Val(txtAl)
                If optSeleccionLotes Then .txtParam1 = varDescLotes
                .lblParam2 = "Almacén para tomar existencia :  " & txtAlmacen & "  " & lblAlmacen
                
                .Show
            End With
        End If
        
        If optExplosionMPPorDepto Then
            With arExplosionMPPorDepto
                If cboDepto.ListIndex <> 0 Then varFiltro = varFiltro & " and cveDepartamento =  " & cboDepto.ListIndex
                .adoDatos.ConnectionString = de.cn.ConnectionString
                .adoDatos.Source = "select cvedepartamento, departamento, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs, isnull(i.existencia, 0) AS existencia " & _
                    "from ( " & _
                        "select dp.producto, dpt.cvedepartamento, dpt.departamento, m.cvematerial, m.material, ump.unidad, c.consumo, l.totprsprogramados as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                        "from Lotes l " & _
                        "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                        "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                        "inner join materiales m on c.material = m.cvematerial " & _
                        "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                        "inner join deptosprod dpt on c.Departamento = dpt.cvedepartamento " & _
                        varFiltro & _
                    ") d " & _
                    "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                    "group by cvedepartamento, departamento, cveMaterial, d.Material, i.existencia, unidad " & _
                    "order by departamento, material "
                
                .PageSettings.TopMargin = 800
                .PageSettings.LeftMargin = 400
                .PageSettings.RightMargin = 50
                .PageSettings.BottomMargin = 300
                
                .lblFecImp = FechaYHoraNormalServidor
                
                If optPorPrograma Then .lblParam1 = "Del programa  " & Trim(txtDel) & "   al   " & Trim(txtAl)
                If optPorRangoLote Then .lblParam1 = "Del lote  " & Trim(txtDel) & "   al   " & Trim(txtAl)
                If optInicioProd Then .lblParam1 = "Pares con ingreso a producción del  " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
                If optPorSemana Then .lblParam1 = "Año  :  " & Val(txtAño) & ",   semana de la  " & Val(txtDel) & "  a la  " & Val(txtAl)
                If optSeleccionLotes Then .txtParam1 = varDescLotes
                
                .lblParam2 = "Almacén para tomar existencia :  " & txtAlmacen & "  " & lblAlmacen
                
                .Show
            End With
        End If
        
        ' para la suela
        If optExplosionSuela Then
            If optUnProv Then
                If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
                varFiltro = varFiltro & " and p.cveproveedor = " & Val(txtProv)
            End If
            
            With arExplosionMPSuela
                .adoDatos.ConnectionString = de.cn.ConnectionString
                If optSuelaConcentrado Then
                    .adoDatos.Source = "select 0 as lote, cveProveedor, proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs " & _
                        ", sum(p10) + sum(p105) as p10, sum(p11) + sum(p115) as p11, sum(p12) + sum(p125) as p12, sum(p13) + sum(p135) as p13, sum(p14) + sum(p145) as p14, sum(p15) + sum(p155) as p15, sum(p16) + sum(p165) as p16, sum(p17) + sum(p175) as p17, sum(p18) + sum(p185) as p18, sum(p19) + sum(p195) as p19, sum(p20) + sum(p205) as p20, sum(p21) + sum(p215) as p21, sum(P22) + sum(p225) as p22, sum(p23) + sum(p235) as p23, sum(p24) + sum(p245) as p24, sum(p25) + sum(p255) as p25, sum(p26) + sum(p265) as p26, sum(p27) + sum(p275) as p27, sum(p28) + sum(p285) as p28, sum(p29) + sum(p295) as p29, sum(p30) + sum(p305) as p30, sum(p31) + sum(p315) as p31 " & _
                        " , (sum(p10) + sum(p105) + sum(p11) + sum(p115) + sum(p12) + sum(p125) + sum(p13) + sum(p135) + sum(p14) + sum(p145) + sum(p15) + sum(p155) + sum(p16) + sum(p165) + sum(p17) + sum(p175) + sum(p18) + sum(p185) + sum(p19) + sum(p195) + " & _
                        "sum(p20) + sum(p205) + sum(p21) + sum(p215) + sum(P22) + sum(p225) + sum(p23) + sum(p235) + sum(p24) + sum(p245) + sum(p25) + sum(p255) + sum(p26) + sum(p265) + sum(p27) + sum(p275) + sum(p28) + sum(p285) + sum(p29) + sum(p295) + sum(p30) + sum(p305) + sum(p31) + sum(p315)) as TotalPrs, isnull(i.existencia, 0) AS existencia " & _
                        "from ( " & _
                            "select dp.producto, p.cveproveedor, p.proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, l.totprsprogramados as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                            ", isnull(l.p10, 0) as P10, isnull(l.p105, 0) as p105, isnull(l.p11, 0) as p11, isnull(l.p115, 0) as p115, isnull(l.p12, 0) as P12, isnull(l.p125, 0) as P125, isnull(l.p13, 0) as P13, isnull(l.p135, 0) as P135, isnull(l.p14, 0) as P14, isnull(l.p145, 0) as P145, isnull(l.p15, 0) as P15, isnull(l.p155, 0) as P155, isnull(l.p16, 0) as P16, isnull(l.p165, 0) as P165, isnull(l.p17, 0) as P17, isnull(l.p175, 0) as P175, isnull(l.p18, 0) as P18, isnull(l.p185, 0) as P185, isnull(l.p19, 0) as P19, isnull(l.p195, 0) as P195 " & _
                            ", isnull(l.p20, 0) as P20, isnull(l.p205, 0) as P205, isnull(l.p21, 0) as P21, isnull(l.p215, 0) as P215, isnull(l.P22, 0) as P22, isnull(l.p225, 0) as P225, isnull(l.P23, 0) as P23, isnull(l.p235, 0) as P235, isnull(l.p24, 0) as P24, isnull(l.p245, 0) as P245, isnull(l.p25, 0) as P25, isnull(l.p255, 0) as P255, isnull(l.p26, 0) as P26, isnull(l.p265, 0) as P265, isnull(l.p27, 0) as P27, isnull(l.p275, 0) as P275, isnull(l.p28, 0) as P28, isnull(l.p285, 0) as P285, isnull(l.p29, 0) as P29, isnull(l.p295, 0) as P295, isnull(l.p30, 0) as P30, isnull(l.p305, 0) as P305, isnull(l.p31, 0) as P31, isnull(l.p315, 0) as P315 " & _
                            "from Lotes l " & _
                            "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                            "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                            "inner join (select * from Materiales where suela = 1) m on c.material = m.cvematerial " & _
                            "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                            "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
                            varFiltro & _
                        ") d " & _
                        "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                        "group by cveproveedor, proveedor, cveMaterial, d.Material, unidad, i.existencia " & _
                        "order by proveedor, material "
                Else
                    .adoDatos.Source = "select lote, fentrega, cveProveedor, proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs " & _
                        ", sum(p10) + sum(p105) as p10, sum(p11) + sum(p115) as p11, sum(p12) + sum(p125) as p12, sum(p13) + sum(p135) as p13, sum(p14) + sum(p145) as p14, sum(p15) + sum(p155) as p15, sum(p16) + sum(p165) as p16, sum(p17) + sum(p175) as p17, sum(p18) + sum(p185) as p18, sum(p19) + sum(p195) as p19, sum(p20) + sum(p205) as p20, sum(p21) + sum(p215) as p21, sum(P22) + sum(p225) as p22, sum(p23) + sum(p235) as p23, sum(p24) + sum(p245) as p24, sum(p25) + sum(p255) as p25, sum(p26) + sum(p265) as p26, sum(p27) + sum(p275) as p27, sum(p28) + sum(p285) as p28, sum(p29) + sum(p295) as p29, sum(p30) + sum(p305) as p30, sum(p31) + sum(p315) as p31 " & _
                        " , (sum(p10) + sum(p105) + sum(p11) + sum(p115) + sum(p12) + sum(p125) + sum(p13) + sum(p135) + sum(p14) + sum(p145) + sum(p15) + sum(p155) + sum(p16) + sum(p165) + sum(p17) + sum(p175) + sum(p18) + sum(p185) + sum(p19) + sum(p195) + " & _
                        "sum(p20) + sum(p205) + sum(p21) + sum(p215) + sum(P22) + sum(p225) + sum(p23) + sum(p235) + sum(p24) + sum(p245) + sum(p25) + sum(p255) + sum(p26) + sum(p265) + sum(p27) + sum(p275) + sum(p28) + sum(p285) + sum(p29) + sum(p295) + sum(p30) + sum(p305) + sum(p31) + sum(p315)) as TotalPrs, isnull(i.existencia, 0) AS existencia " & _
                        "from ( " & _
                            "select l.lote, e.fentrega, dp.producto, p.cveproveedor, p.proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, l.totprsprogramados as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                            ", isnull(l.p10, 0) as P10, isnull(l.p105, 0) as p105, isnull(l.p11, 0) as p11, isnull(l.p115, 0) as p115, isnull(l.p12, 0) as P12, isnull(l.p125, 0) as P125, isnull(l.p13, 0) as P13, isnull(l.p135, 0) as P135, isnull(l.p14, 0) as P14, isnull(l.p145, 0) as P145, isnull(l.p15, 0) as P15, isnull(l.p155, 0) as P155, isnull(l.p16, 0) as P16, isnull(l.p165, 0) as P165, isnull(l.p17, 0) as P17, isnull(l.p175, 0) as P175, isnull(l.p18, 0) as P18, isnull(l.p185, 0) as P185, isnull(l.p19, 0) as P19, isnull(l.p195, 0) as P195 " & _
                            ", isnull(l.p20, 0) as P20, isnull(l.p205, 0) as P205, isnull(l.p21, 0) as P21, isnull(l.p215, 0) as P215, isnull(l.P22, 0) as P22, isnull(l.p225, 0) as P225, isnull(l.P23, 0) as P23, isnull(l.p235, 0) as P235, isnull(l.p24, 0) as P24, isnull(l.p245, 0) as P245, isnull(l.p25, 0) as P25, isnull(l.p255, 0) as P255, isnull(l.p26, 0) as P26, isnull(l.p265, 0) as P265, isnull(l.p27, 0) as P27, isnull(l.p275, 0) as P275, isnull(l.p28, 0) as P28, isnull(l.p285, 0) as P285, isnull(l.p29, 0) as P29, isnull(l.p295, 0) as P295, isnull(l.p30, 0) as P30, isnull(l.p305, 0) as P305, isnull(l.p31, 0) as P31, isnull(l.p315, 0) as P315 " & _
                            "from Lotes l " & _
                            "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                            "inner join EncPedidos e on dp.pedido = e.pedido " & _
                            "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                            "inner join (select * from Materiales where suela = 1) m on c.material = m.cvematerial " & _
                            "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                            "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
                            varFiltro & _
                        ") d " & _
                        "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                        "group by lote, cveproveedor, proveedor, cveMaterial, d.Material, unidad, i.existencia, fentrega " & _
                        "order by proveedor, material,LOTE "
                End If
                
                .PageSettings.Orientation = ddOLandscape
                
                .PageSettings.TopMargin = 500
                .PageSettings.RightMargin = 20
                .PageSettings.LeftMargin = 200
                .PageSettings.BottomMargin = 300
                
                .lblFecImp = FechaYHoraNormalServidor
                
                If optPorPrograma Then .lblParam1 = "Del  programa   " & Trim(txtDel) & "    al    " & Trim(txtAl)
                If optPorRangoLote Then .lblParam1 = "Del  lote   " & Trim(txtDel) & "    al    " & Trim(txtAl)
                If optInicioProd Then .lblParam1 = "Pares con ingreso a producción del  " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
                If optPorSemana Then .lblParam1 = "Año   :   " & Val(txtAño) & ",   semana  de  la   " & Val(txtDel) & "   a  la   " & Val(txtAl)
                If optSeleccionLotes Then .txtParam1 = varDescLotes
                
                '.lblParam2 = "Almacén para tomar existencia :  " & txtAlmacen & "  " & lblAlmacen
                If optUnProv Then .lblParam2 = "Proveedor :  " & lblProv Else .lblParam2 = "Proveedor  :  TODOS"
                
                .Show
            End With
        End If
        
        
        If optPorMaterial Then
            Dim varMaterialesSel As String
            Dim varCadenaPuntos As String
            
            If optUnProv Then
                If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
                varFiltro = varFiltro & " and p.cveproveedor = " & Val(txtProv)
            End If
            
            ' generar cadena de los materiales seleccionados en el grid
            With sprMateriales
                If .MaxRows > 0 Then
                    For r = 1 To .MaxRows
                        .Row = r
                        .Col = 5
                        If .Value = 1 Then
                            .Col = 3
                            
                            If Trim(varMaterialesSel) = "" Then
                                varMaterialesSel = " where cvematerial in(" & Val(.Text)
                            Else
                                varMaterialesSel = varMaterialesSel & ", " & Val(.Text)
                            End If
                        End If
                    Next
                    
                    If Trim(varMaterialesSel) <> "" Then
                        varMaterialesSel = varMaterialesSel & ")"
                    Else
                        MsgBox "Debe seleccionar por lo menos un material. Proceso cancelado.", vbCritical, "Mensaje"
                        Exit Sub
                    End If
                Else
                    MsgBox "No hay materiales seleccionados.", vbCritical, "Mensaje": Exit Sub
                End If
            End With
     
            If chkSoloEnteros Then
                varCadenaPuntos = ", sum(p10) + sum(p105) as p10, 0 as p105, sum(p11) + sum(p115) as p11, 0 as p115, sum(p12) + sum(p125) as p12, 0 as p125, sum(p13) + sum(p135) as p13, 0 as p135, sum(p14) + sum(p145) as p14, 0 as p145, sum(p15) + sum(p155) as p15, 0 as p155, sum(p16) + sum(p165) as p16, 0 as p165, sum(p17) + sum(p175) as p17, 0 as p175, sum(p18) + sum(p185) as p18, 0 as p185, sum(p19) + sum(p195) as p19, 0 as p195, sum(p20) + sum(p205) as p20, 0 as p205, sum(p21) + sum(p215) as p21, 0 as p215, sum(P22) + sum(p225) as p22, 0 as p225, sum(p23) + sum(p235) as p23, 0 as p235, sum(p24) + sum(p245) as p24, 0 as p245, sum(p25) + sum(p255) as p25, 0 as p255, sum(p26) + sum(p265) as p26, 0 as p265, sum(p27) + sum(p275) as p27, 0 as p275, sum(p28) + sum(p285) as p28, 0 as p285, sum(p29) + sum(p295) as p29, 0 as p295, sum(p30) + sum(p305) as p30, 0 as p305, sum(p31) + sum(p315) as p31 , 0 as p315 "
            Else
                varCadenaPuntos = ", sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12)  as p12, sum(p125) as p125, sum(p13)  as p13, sum(p135) as p135, sum(p14)  as p14, sum(p145) as p145, sum(p15)  as p15, sum(p155) as p155, sum(p16)  as p16, sum(p165) as p165, sum(p17)  as p17, sum(p175) as p175, sum(p18)  as p18, sum(p185) as p185, sum(p19)  as p19, sum(p195) as p195, sum(p20)  as p20, sum(p205) as p205, sum(p21)  as p21, sum(p215) as p215, sum(P22)  as p22, sum(p225) as p225, sum(p23)  as p23, sum(p235) as p235, sum(p24)  as p24, sum(p245) as p245, sum(p25)  as p25, sum(p255) as p255, sum(p26)  as p26, sum(p265) as p265, sum(p27)  as p27, sum(p275) as p275, sum(p28)  as p28, sum(p285) as p285, sum(p29)  as p29, sum(p295) as p295, sum(p30)  as p30, sum(p305) as p305, sum(p31)  as p31 , sum(p315) as p315 "
            End If
            
            If optSuelaConcentrado Then
                With arExplosionMPPorMaterial
                    .adoDatos.ConnectionString = de.cn.ConnectionString
                    
                    .adoDatos.Source = "select cveProveedor, proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs " & _
                        varCadenaPuntos & _
                        ", (sum(p10) + sum(p105) + sum(p11) + sum(p115) + sum(p12) + sum(p125) + sum(p13) + sum(p135) + sum(p14) + sum(p145) + sum(p15) + sum(p155) + sum(p16) + sum(p165) + sum(p17) + sum(p175) + sum(p18) + sum(p185) + sum(p19) + sum(p195) + sum(p20) + sum(p205) + sum(p21) + sum(p215) + sum(P22) + sum(p225) + sum(p23) + sum(p235) + sum(p24) + sum(p245) + sum(p25) + sum(p255) + sum(p26) + sum(p265) + sum(p27) + sum(p275) + sum(p28) + sum(p285) + sum(p29) + sum(p295) + sum(p30) + sum(p305) + sum(p31) + sum(p315)) as TotalPrs, isnull(i.existencia, 0) AS existencia " & _
                        "from ( " & _
                                "select dp.producto, p.cveproveedor, p.proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, l.totprsprogramados as TotPares " & _
                                ", (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                                ", isnull(l.p10, 0) as P10, isnull(l.p105, 0) as p105, isnull(l.p11, 0) as p11, isnull(l.p115, 0) as p115, isnull(l.p12, 0) as P12, isnull(l.p125, 0) as P125, isnull(l.p13, 0) as P13, isnull(l.p135, 0) as P135, isnull(l.p14, 0) as P14, isnull(l.p145, 0) as P145, isnull(l.p15, 0) as P15, isnull(l.p155, 0) as P155, isnull(l.p16, 0) as P16, isnull(l.p165, 0) as P165, isnull(l.p17, 0) as P17, isnull(l.p175, 0) as P175, isnull(l.p18, 0) as P18, isnull(l.p185, 0) as P185, isnull(l.p19, 0) as P19, isnull(l.p195, 0) as P195 , isnull(l.p20, 0) as P20, isnull(l.p205, 0) as P205, isnull(l.p21, 0) as P21, isnull(l.p215, 0) as P215 " & _
                                ", isnull(l.P22, 0) as P22, isnull(l.p225, 0) as P225, isnull(l.P23, 0) as P23, isnull(l.p235, 0) as P235, isnull(l.p24, 0) as P24, isnull(l.p245, 0) as P245, isnull(l.p25, 0) as P25, isnull(l.p255, 0) as P255, isnull(l.p26, 0) as P26, isnull(l.p265, 0) as P265, isnull(l.p27, 0) as P27, isnull(l.p275, 0) as P275, isnull(l.p28, 0) as P28, isnull(l.p285, 0) as P285, isnull(l.p29, 0) as P29, isnull(l.p295, 0) as P295, isnull(l.p30, 0) as P30, isnull(l.p305, 0) as P305, isnull(l.p31, 0) as P31, isnull(l.p315, 0) as P315 " & _
                                "from Lotes l " & _
                                "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                                "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                                "inner join (select * from Materiales " & varMaterialesSel & ") m on c.material = m.cvematerial " & _
                                "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                                "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
                                varFiltro & _
                                ") d " & _
                                "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                                                        "group by cveproveedor, proveedor, cveMaterial, d.Material, unidad, i.existencia " & _
                        "order by proveedor, material "
                    
                    .PageSettings.Orientation = ddOLandscape
                    
                    .PageSettings.TopMargin = 500
                    .PageSettings.RightMargin = 20
                    .PageSettings.LeftMargin = 100
                    .PageSettings.BottomMargin = 300
                    
                    .lblFecImp = FechaYHoraNormalServidor
                    
                    If optPorPrograma Then .lblParam1 = "Del  programa   " & Trim(txtDel) & "    al    " & Trim(txtAl)
                    If optPorRangoLote Then .lblParam1 = "Del  lote   " & Trim(txtDel) & "    al    " & Trim(txtAl)
                    If optInicioProd Then .lblParam1 = "Pares con ingreso a producción del  " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
                    If optPorSemana Then .lblParam1 = "Año   :   " & Val(txtAño) & ",   semana  de  la   " & Val(txtDel) & "   a  la   " & Val(txtAl)
                    If optSeleccionLotes Then .txtParam1 = varDescLotes
                    
                    '.lblParam2 = "Almacén para tomar existencia :  " & txtAlmacen & "  " & lblAlmacen
                    .lblParam2 = "Solo algunos materiales de la explosión."
                    .Show
                End With
            Else 'si es desglozado
                With arExplosionMPPorMaterialDesglo
                    .adoDatos.ConnectionString = de.cn.ConnectionString
                    
                    .adoDatos.Source = "select Lote,cveProveedor, proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs " & _
                        varCadenaPuntos & _
                        ", (sum(p10) + sum(p105) + sum(p11) + sum(p115) + sum(p12) + sum(p125) + sum(p13) + sum(p135) + sum(p14) + sum(p145) + sum(p15) + sum(p155) + sum(p16) + sum(p165) + sum(p17) + sum(p175) + sum(p18) + sum(p185) + sum(p19) + sum(p195) + sum(p20) + sum(p205) + sum(p21) + sum(p215) + sum(P22) + sum(p225) + sum(p23) + sum(p235) + sum(p24) + sum(p245) + sum(p25) + sum(p255) + sum(p26) + sum(p265) + sum(p27) + sum(p275) + sum(p28) + sum(p285) + sum(p29) + sum(p295) + sum(p30) + sum(p305) + sum(p31) + sum(p315)) as TotalPrs, isnull(i.existencia, 0) AS existencia " & _
                        "from ( " & _
                                "select l.lote,dp.producto, p.cveproveedor, p.proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, l.totprsprogramados as TotPares " & _
                                ", (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
                                ", isnull(l.p10, 0) as P10, isnull(l.p105, 0) as p105, isnull(l.p11, 0) as p11, isnull(l.p115, 0) as p115, isnull(l.p12, 0) as P12, isnull(l.p125, 0) as P125, isnull(l.p13, 0) as P13, isnull(l.p135, 0) as P135, isnull(l.p14, 0) as P14, isnull(l.p145, 0) as P145, isnull(l.p15, 0) as P15, isnull(l.p155, 0) as P155, isnull(l.p16, 0) as P16, isnull(l.p165, 0) as P165, isnull(l.p17, 0) as P17, isnull(l.p175, 0) as P175, isnull(l.p18, 0) as P18, isnull(l.p185, 0) as P185, isnull(l.p19, 0) as P19, isnull(l.p195, 0) as P195 , isnull(l.p20, 0) as P20, isnull(l.p205, 0) as P205, isnull(l.p21, 0) as P21, isnull(l.p215, 0) as P215 " & _
                                ", isnull(l.P22, 0) as P22, isnull(l.p225, 0) as P225, isnull(l.P23, 0) as P23, isnull(l.p235, 0) as P235, isnull(l.p24, 0) as P24, isnull(l.p245, 0) as P245, isnull(l.p25, 0) as P25, isnull(l.p255, 0) as P255, isnull(l.p26, 0) as P26, isnull(l.p265, 0) as P265, isnull(l.p27, 0) as P27, isnull(l.p275, 0) as P275, isnull(l.p28, 0) as P28, isnull(l.p285, 0) as P285, isnull(l.p29, 0) as P29, isnull(l.p295, 0) as P295, isnull(l.p30, 0) as P30, isnull(l.p305, 0) as P305, isnull(l.p31, 0) as P31, isnull(l.p315, 0) as P315 " & _
                                "from Lotes l " & _
                                "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                                "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                                "inner join (select * from Materiales " & varMaterialesSel & ") m on c.material = m.cvematerial " & _
                                "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                                "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
                                varFiltro & _
                                ") d " & _
                                "left join (select * from inventariomp where almacen = 1) i on d.cvematerial = i.material " & _
                        "group by lote,cveproveedor, proveedor, cveMaterial, d.Material, unidad, i.existencia " & _
                        "order by proveedor, material,lote "
                    
                    .PageSettings.Orientation = ddOLandscape
                    
                    .PageSettings.TopMargin = 500
                    .PageSettings.RightMargin = 20
                    .PageSettings.LeftMargin = 100
                    .PageSettings.BottomMargin = 300
                    
                    .lblFecImp = FechaYHoraNormalServidor
                    
                    If optPorPrograma Then .lblParam1 = "Del  programa   " & Trim(txtDel) & "    al    " & Trim(txtAl)
                    If optPorRangoLote Then .lblParam1 = "Del  lote   " & Trim(txtDel) & "    al    " & Trim(txtAl)
                    If optInicioProd Then .lblParam1 = "Pares con ingreso a producción del  " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
                    If optPorSemana Then .lblParam1 = "Año   :   " & Val(txtAño) & ",   semana  de  la   " & Val(txtDel) & "   a  la   " & Val(txtAl)
                    If optSeleccionLotes Then .txtParam1 = varDescLotes
                    
                    '.lblParam2 = "Almacén para tomar existencia :  " & txtAlmacen & "  " & lblAlmacen
                    .lblParam2 = "Solo algunos materiales de la explosión."
                    .Show
                    End With
            
            
            End If
        End If
        
    Else    '***************     ' si es una preexplosión        ***************************************************
        
        If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén del que desea tomar la existencia.", vbCritical, "Mensaje": txtAlmacen.SetFocus:  Exit Sub
        If optUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        
        If Trim(txtPedidoI) = "" Then MsgBox "Indique el pedido inicial.", vbCritical, "Mensaje": txtPedidoI.SetFocus: Exit Sub
        If Trim(txtPedidoF) = "" Then MsgBox "Indique el pedido final.", vbCritical, "Mensaje": txtPedidoF.SetFocus: Exit Sub
        
        varFiltro = " where e.Estatus = 'A' and dp.Estatus = 'A' " 'and dp.lotificado = 'NO' "
        If optUnCte Then varFiltro = varFiltro & " and e.cliente = " & Val(txtCliente)
        varFiltro = varFiltro & " and (dp.pedido between " & Val(txtPedidoI) & " and " & Val(txtPedidoF) & ")"
        
        If optUnProv Then
            If Trim(txtProv) = "" Then
                MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
                varFiltro = varFiltro & " and p.cveproveedor = " & Val(txtProv)
            End If
        End If
        
        If optExplosionMPPorProv Then
            With arExplosionMPPorProv
                .adoDatos.ConnectionString = de.cn.ConnectionString
                    
                .adoDatos.Source = "select cveMaterial, Proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs, isnull(i.existencia, 0) AS existencia " & _
                    "from ( " & _
                        "select dp.producto, p.cveproveedor, p.Proveedor, m.cvematerial, m.material, ump.unidad, c.consumo " & _
                        ", dp.TotPrsRen as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * dp.TotPrsRen) as TotalConsumo " & _
                        "from  DetPedidos dp " & _
                        "inner join encpedidos e on dp.Pedido = e.Pedido " & _
                        "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                        "inner join Materiales m on c.material = m.cvematerial " & _
                        "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                        "inner join proveedores p on m.Proveedor = p.cveProveedor " & _
                        varFiltro & _
                    ") d " & _
                    "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                    "group by cveMaterial, Proveedor, cveMaterial, d.Material, i.existencia, unidad " & _
                    "order by proveedor, material"
                       
                .PageSettings.TopMargin = 800
                .PageSettings.LeftMargin = 400
                .PageSettings.RightMargin = 50
                .PageSettings.BottomMargin = 300
                    
                .lblFecImp = FechaYHoraNormalServidor
                
                If optUnCte Then .lblParam1 = "Cliente :  " & Trim(lblCliente) Else .lblParam1 = "Todos los clientes."
                .lblParam2 = "Pedidos del  " & Val(txtPedidoI) & "   al   " & Val(txtPedidoF)
                
                .lblTitulo = "PRE-EXPLOSIÓN"
                .Show
            End With
        End If
        
    
    
        If optExplosionSuela Then
            
            With arExplosionMPSuela
                .adoDatos.ConnectionString = de.cn.ConnectionString
                If optSuelaConcentrado Then
                    .adoDatos.Source = "select 0 as lote, cveProveedor, proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs " & _
                        ", sum(p10) + sum(p105) as p10, sum(p11) + sum(p115) as p11, sum(p12) + sum(p125) as p12, sum(p13) + sum(p135) as p13, sum(p14) + sum(p145) as p14, sum(p15) + sum(p155) as p15, sum(p16) + sum(p165) as p16, sum(p17) + sum(p175) as p17, sum(p18) + sum(p185) as p18, sum(p19) + sum(p195) as p19, sum(p20) + sum(p205) as p20, sum(p21) + sum(p215) as p21, sum(P22) + sum(p225) as p22, sum(p23) + sum(p235) as p23, sum(p24) + sum(p245) as p24, sum(p25) + sum(p255) as p25, sum(p26) + sum(p265) as p26, sum(p27) + sum(p275) as p27, sum(p28) + sum(p285) as p28, sum(p29) + sum(p295) as p29, sum(p30) + sum(p305) as p30, sum(p31) + sum(p315) as p31 " & _
                        " , (sum(p10) + sum(p105) + sum(p11) + sum(p115) + sum(p12) + sum(p125) + sum(p13) + sum(p135) + sum(p14) + sum(p145) + sum(p15) + sum(p155) + sum(p16) + sum(p165) + sum(p17) + sum(p175) + sum(p18) + sum(p185) + sum(p19) + sum(p195) + " & _
                        "sum(p20) + sum(p205) + sum(p21) + sum(p215) + sum(P22) + sum(p225) + sum(p23) + sum(p235) + sum(p24) + sum(p245) + sum(p25) + sum(p255) + sum(p26) + sum(p265) + sum(p27) + sum(p275) + sum(p28) + sum(p285) + sum(p29) + sum(p295) + sum(p30) + sum(p305) + sum(p31) + sum(p315)) as TotalPrs, isnull(i.existencia, 0) AS existencia " & _
                        "from ( " & _
                            "select dp.producto, p.cveproveedor, p.proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, dp.totprsren as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * dp.TotPrsRen) as TotalConsumo " & _
                            ", isnull(dp.p10, 0) as P10, isnull(dp.p105, 0) as p105, isnull(dp.p11, 0) as p11, isnull(dp.p115, 0) as p115, isnull(dp.p12, 0) as P12, isnull(dp.p125, 0) as P125, isnull(dp.p13, 0) as P13, isnull(dp.p135, 0) as P135, isnull(dp.p14, 0) as P14, isnull(dp.p145, 0) as P145, isnull(dp.p15, 0) as P15, isnull(dp.p155, 0) as P155, isnull(dp.p16, 0) as P16, isnull(dp.p165, 0) as P165, isnull(dp.p17, 0) as P17, isnull(dp.p175, 0) as P175, isnull(dp.p18, 0) as P18, isnull(dp.p185, 0) as P185, isnull(dp.p19, 0) as P19, isnull(dp.p195, 0) as P195 " & _
                            ", isnull(dp.p20, 0) as P20, isnull(dp.p205, 0) as P205, isnull(dp.p21, 0) as P21, isnull(dp.p215, 0) as P215, isnull(dp.P22, 0) as P22, isnull(dp.p225, 0) as P225, isnull(dp.P23, 0) as P23, isnull(dp.p235, 0) as P235, isnull(dp.p24, 0) as P24, isnull(dp.p245, 0) as P245, isnull(dp.p25, 0) as P25, isnull(dp.p255, 0) as P255, isnull(dp.p26, 0) as P26, isnull(dp.p265, 0) as P265, isnull(dp.p27, 0) as P27, isnull(dp.p275, 0) as P275, isnull(dp.p28, 0) as P28, isnull(dp.p285, 0) as P285, isnull(dp.p29, 0) as P29, isnull(dp.p295, 0) as P295, isnull(dp.p30, 0) as P30, isnull(dp.p305, 0) as P305, isnull(dp.p31, 0) as P31, isnull(dp.p315, 0) as P315 " & _
                            "from DetPedidos dp " & _
                            "inner join encpedidos e on dp.pedido = e.pedido " & _
                            "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                            "inner join (select * from Materiales where suela = 1) m on c.material = m.cvematerial " & _
                            "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                            "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
                            varFiltro & _
                        ") d " & _
                        "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                        "group by cveproveedor, proveedor, cveMaterial, d.Material, unidad, i.existencia " & _
                        "order by proveedor, d.material"
                        
                Else
''                    .adoDatos.Source = "select lote, cveProveedor, proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs " & _
''                        ", sum(p10) + sum(p105) as p10, sum(p11) + sum(p115) as p11, sum(p12) + sum(p125) as p12, sum(p13) + sum(p135) as p13, sum(p14) + sum(p145) as p14, sum(p15) + sum(p155) as p15, sum(p16) + sum(p165) as p16, sum(p17) + sum(p175) as p17, sum(p18) + sum(p185) as p18, sum(p19) + sum(p195) as p19, sum(p20) + sum(p205) as p20, sum(p21) + sum(p215) as p21, sum(P22) + sum(p225) as p22, sum(p23) + sum(p235) as p23, sum(p24) + sum(p245) as p24, sum(p25) + sum(p255) as p25, sum(p26) + sum(p265) as p26, sum(p27) + sum(p275) as p27, sum(p28) + sum(p285) as p28, sum(p29) + sum(p295) as p29, sum(p30) + sum(p305) as p30, sum(p31) + sum(p315) as p31 " & _
''                        " , (sum(p10) + sum(p105) + sum(p11) + sum(p115) + sum(p12) + sum(p125) + sum(p13) + sum(p135) + sum(p14) + sum(p145) + sum(p15) + sum(p155) + sum(p16) + sum(p165) + sum(p17) + sum(p175) + sum(p18) + sum(p185) + sum(p19) + sum(p195) + " & _
''                        "sum(p20) + sum(p205) + sum(p21) + sum(p215) + sum(P22) + sum(p225) + sum(p23) + sum(p235) + sum(p24) + sum(p245) + sum(p25) + sum(p255) + sum(p26) + sum(p265) + sum(p27) + sum(p275) + sum(p28) + sum(p285) + sum(p29) + sum(p295) + sum(p30) + sum(p305) + sum(p31) + sum(p315)) as TotalPrs, isnull(i.existencia, 0) AS existencia " & _
''                        "from ( " & _
''                            "select l.lote, dp.producto, p.cveproveedor, p.proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, l.totprsprogramados as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * l.totprsprogramados) as TotalConsumo " & _
''                            ", isnull(l.p10, 0) as P10, isnull(l.p105, 0) as p105, isnull(l.p11, 0) as p11, isnull(l.p115, 0) as p115, isnull(l.p12, 0) as P12, isnull(l.p125, 0) as P125, isnull(l.p13, 0) as P13, isnull(l.p135, 0) as P135, isnull(l.p14, 0) as P14, isnull(l.p145, 0) as P145, isnull(l.p15, 0) as P15, isnull(l.p155, 0) as P155, isnull(l.p16, 0) as P16, isnull(l.p165, 0) as P165, isnull(l.p17, 0) as P17, isnull(l.p175, 0) as P175, isnull(l.p18, 0) as P18, isnull(l.p185, 0) as P185, isnull(l.p19, 0) as P19, isnull(l.p195, 0) as P195 " & _
''                            ", isnull(l.p20, 0) as P20, isnull(l.p205, 0) as P205, isnull(l.p21, 0) as P21, isnull(l.p215, 0) as P215, isnull(l.P22, 0) as P22, isnull(l.p225, 0) as P225, isnull(l.P23, 0) as P23, isnull(l.p235, 0) as P235, isnull(l.p24, 0) as P24, isnull(l.p245, 0) as P245, isnull(l.p25, 0) as P25, isnull(l.p255, 0) as P255, isnull(l.p26, 0) as P26, isnull(l.p265, 0) as P265, isnull(l.p27, 0) as P27, isnull(l.p275, 0) as P275, isnull(l.p28, 0) as P28, isnull(l.p285, 0) as P285, isnull(l.p29, 0) as P29, isnull(l.p295, 0) as P295, isnull(l.p30, 0) as P30, isnull(l.p305, 0) as P305, isnull(l.p31, 0) as P31, isnull(l.p315, 0) as P315 " & _
''                            "from Lotes l " & _
''                            "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
''                            "inner join ConsumosXPieza c on dp.producto = c.producto " & _
''                            "inner join (select * from Materiales where suela = 1) m on c.material = m.cvematerial " & _
''                            "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
''                            "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
''                            varFiltro & _
''                        ") d " & _
''                        "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
''                        "group by lote, cveproveedor, proveedor, cveMaterial, d.Material, unidad, i.existencia " & _
''                        "order by proveedor, material "

                    .adoDatos.Source = "select 0 as lote, cveProveedor, proveedor, cveMaterial, d.Material, unidad, sum(TotalConsumo) as TotalConsumo, sum(TotPares) as TotalPtrs " & _
                        ", sum(p10) + sum(p105) as p10, sum(p11) + sum(p115) as p11, sum(p12) + sum(p125) as p12, sum(p13) + sum(p135) as p13, sum(p14) + sum(p145) as p14, sum(p15) + sum(p155) as p15, sum(p16) + sum(p165) as p16, sum(p17) + sum(p175) as p17, sum(p18) + sum(p185) as p18, sum(p19) + sum(p195) as p19, sum(p20) + sum(p205) as p20, sum(p21) + sum(p215) as p21, sum(P22) + sum(p225) as p22, sum(p23) + sum(p235) as p23, sum(p24) + sum(p245) as p24, sum(p25) + sum(p255) as p25, sum(p26) + sum(p265) as p26, sum(p27) + sum(p275) as p27, sum(p28) + sum(p285) as p28, sum(p29) + sum(p295) as p29, sum(p30) + sum(p305) as p30, sum(p31) + sum(p315) as p31 " & _
                        " , (sum(p10) + sum(p105) + sum(p11) + sum(p115) + sum(p12) + sum(p125) + sum(p13) + sum(p135) + sum(p14) + sum(p145) + sum(p15) + sum(p155) + sum(p16) + sum(p165) + sum(p17) + sum(p175) + sum(p18) + sum(p185) + sum(p19) + sum(p195) + " & _
                        "sum(p20) + sum(p205) + sum(p21) + sum(p215) + sum(P22) + sum(p225) + sum(p23) + sum(p235) + sum(p24) + sum(p245) + sum(p25) + sum(p255) + sum(p26) + sum(p265) + sum(p27) + sum(p275) + sum(p28) + sum(p285) + sum(p29) + sum(p295) + sum(p30) + sum(p305) + sum(p31) + sum(p315)) as TotalPrs, isnull(i.existencia, 0) AS existencia " & _
                        "from ( " & _
                            "select 0 as lote, dp.producto, p.cveproveedor, p.proveedor, m.cvematerial, m.material, ump.unidad, c.consumo, dp.TotPrsRen as TotPares, (((c.consumo * m.EquivalenciaUCpa) / m.EquivalenciaUCosteo) * dp.TotPrsRen) as TotalConsumo " & _
                            ", isnull(dp.p10, 0) as P10, isnull(dp.p105, 0) as p105, isnull(dp.p11, 0) as p11, isnull(dp.p115, 0) as p115, isnull(dp.p12, 0) as P12, isnull(dp.p125, 0) as P125, isnull(dp.p13, 0) as P13, isnull(dp.p135, 0) as P135, isnull(dp.p14, 0) as P14, isnull(dp.p145, 0) as P145, isnull(dp.p15, 0) as P15, isnull(dp.p155, 0) as P155, isnull(dp.p16, 0) as P16, isnull(dp.p165, 0) as P165, isnull(dp.p17, 0) as P17, isnull(dp.p175, 0) as P175, isnull(dp.p18, 0) as P18, isnull(dp.p185, 0) as P185, isnull(dp.p19, 0) as P19, isnull(dp.p195, 0) as P195 " & _
                            ", isnull(dp.p20, 0) as P20, isnull(dp.p205, 0) as P205, isnull(dp.p21, 0) as P21, isnull(dp.p215, 0) as P215, isnull(dp.P22, 0) as P22, isnull(dp.p225, 0) as P225, isnull(dp.P23, 0) as P23, isnull(dp.p235, 0) as P235, isnull(dp.p24, 0) as P24, isnull(dp.p245, 0) as P245, isnull(dp.p25, 0) as P25, isnull(dp.p255, 0) as P255, isnull(dp.p26, 0) as P26, isnull(dp.p265, 0) as P265, isnull(dp.p27, 0) as P27, isnull(dp.p275, 0) as P275, isnull(dp.p28, 0) as P28, isnull(dp.p285, 0) as P285, isnull(dp.p29, 0) as P29, isnull(dp.p295, 0) as P295, isnull(dp.p30, 0) as P30, isnull(dp.p305, 0) as P305, isnull(dp.p31, 0) as P31, isnull(dp.p315, 0) as P315 " & _
                            "from DetPedidos dp " & _
                            "inner join encpedidos e on dp.pedido = e.pedido " & _
                            "inner join ConsumosXPieza c on dp.producto = c.producto " & _
                            "inner join (select * from Materiales where suela = 1) m on c.material = m.cvematerial " & _
                            "inner join UnidadesMP uMP on m.UnidadCpa = ump.cveUnidad " & _
                            "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
                            varFiltro & _
                            ") d " & _
                        "left join (select * from inventariomp where almacen = " & Val(txtAlmacen) & ") i on d.cvematerial = i.material " & _
                        "group by  cveproveedor, proveedor, cveMaterial, d.Material, unidad, i.existencia " & _
                        "order by proveedor, material"
                End If
                
                .PageSettings.Orientation = ddOLandscape
                
                .PageSettings.TopMargin = 500
                .PageSettings.RightMargin = 20
                .PageSettings.LeftMargin = 200
                .PageSettings.BottomMargin = 300
                
                .lblFecImp = FechaYHoraNormalServidor
                
                If optUnCte Then .lblParam1 = "Cliente  :  " & lblCliente Else .lblParam1 = "Todos los clientes."
                .lblParam2 = "Pedidos del   " & Val(txtPedidoI) & "  al  " & Val(txtPedidoF)
                
                .lblTitulo = "PRE - EXPLOSIÓN"
                
                .Show
            End With
        End If
    End If
    If optPreExplosion = True And optConPP = True Then
        Dim rsPreexplosion As ADODB.Recordset
        Set rsPreexplosion = New ADODB.Recordset
        rsPreexplosion.Open "Select * from encpedidos where pedido between " & Val(txtPedidoI.Text) & " and " & Val(txtPedidoF.Text) & " and preexplosionado = 1", de.cn, adOpenStatic, adLockReadOnly
        If rsPreexplosion.RecordCount > 0 Then
            If MsgBox("Existen pedidos en el rango ingresado que ya han sido preexplosionados anteriormente ¿Desea continuar?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then MsgBox "No se preexplosionó ningun pedido", vbInformation: Exit Sub
        End If
        de.cn.Execute "Update encpedidos set preexplosionado = 1 where pedido between " & Val(txtPedidoI.Text) & " and " & Val(txtPedidoF.Text) & ""
        MsgBox "El estatus de los pedidos " & txtPedidoI.Text & " al " & txtPedidoF.Text & " ha cambiado a PREEXPLOSIONADO", vbExclamation
    End If
        txtPedidoF.Text = ""
        txtPedidoI.Text = ""
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnLlenaMP_Click()
    On Error GoTo error
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNingunLote_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprLotes
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: .Value = 0
            Next
        End If
    End With
    sprMateriales.MaxRows = 0
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub btnNingunMat_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprMateriales
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 5: .Value = 0
            Next
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTodosLotes_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprLotes
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: .Value = 1
            Next
        End If
    End With
    
    sprMateriales.MaxRows = 0
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub btnTodosMat_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprMateriales
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 5: .Value = 1
            Next
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub Command1_Click()
    If MsgBox("¿Desea desmarcar la preexplosión los pedidos del rango " & Text1.Text & "al " & Text2.Text & " ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then MsgBox "No se preexplosionó ningun pedido", vbInformation: Exit Sub
    de.cn.Execute "Update encpedidos set preexplosionado = 0 where pedido between " & Val(Text1.Text) & " and " & Val(Text2.Text) & ""
    MsgBox "Pedidos desmarcados exitosamente", vbExclamation
    Text1.Text = ""
    Text2.Text = ""
End Sub

Private Sub Form_Load()
Dim RSbusCPre As ADODB.Recordset
Set RSbusCPre = New ADODB.Recordset
'busca el concepto de entrada predeterminado
'If txtAlmacen <> "" Then Exit Sub
RSbusCPre.Open "Select * from almacenes where predeterminado=1 and tipo='MP'", de.cn, adOpenKeyset, adLockReadOnly
If RSbusCPre.RecordCount > 0 Then
    txtAlmacen = RSbusCPre!cvealmacen
    lblAlmacen = RSbusCPre!almacen
End If
RSbusCPre.Close


frDesmarcar.Visible = False
llenaDepto
cboDepto.Visible = False
    dtpFechaI.Value = Date
    dtpFechaF.Value = Date
    Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select  max(programa)as programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
txtDel.Text = rs!Programa
txtAl.Text = rs!Programa
If Trim(txtAl) <> "" Then
        If optSeleccionLotes Then LlenaLotes
        If optExplosion Then LlenaExplosiones
        If optPorPrograma Then LlenaProgramas
        If optPorRangoLote Then LlenaLotes2
        'If Trim(txtAl) <> "" Then txtAlmacen.SetFocus
    End If
'txtAl_KeyPress 13
End Sub



Private Sub Frame2_DragDrop(Source As Control, x As Single, Y As Single)

End Sub

Private Sub optCosteado_Click()
 On Error Resume Next
    cboDepto.Visible = False
    fraPorMaterial.Visible = False
    fraFormaSuela.Visible = False
    fraProveedor.Visible = True
    FrameCosto.Visible = True
    fraReportes.Height = 1900
    Me.Height = 7700
End Sub

Private Sub optExplosion_Click()
lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = True
    lblAl.Visible = True
    txtDel.Visible = True
    txtAl.Visible = True
    
    txtDel = ""
    txtAl = ""
    txtDel.Top = 450
    txtAl.Top = 450
    lblDel.Top = 480
    lblAl.Top = 480
    
    btnTodosLotes.Visible = True
    btnNingunLote.Visible = True
    
    sprLotes.Visible = True
    
    txtDel.SetFocus
End Sub

Private Sub optExplosionDeProgramacion_Click()
    fraPedidos.Visible = False
    fraCliente.Visible = False
    frDesmarcar.Visible = False
    fraFiltros.Visible = True
    optPorMaterial.Visible = True
    optExplosionMPPorDepto.Visible = True
    fraFormaSuela.Visible = True
    sprLotes.Visible = True
    optCosteado.Visible = True
    optCosteado.Value = True
    
End Sub

Private Sub optExplosionMPPorDepto_Click()
    On Error Resume Next
    If optExplosionMPPorDepto.Value = True Then
        cboDepto.Visible = True
    Else
        cboDepto.Visible = False
    End If
    fraPorMaterial.Visible = False
    fraFormaSuela.Visible = False
    fraProveedor.Visible = False
    FrameCosto.Visible = False
    fraReportes.Height = 1900
    Me.Height = 7700
End Sub

Private Sub optExplosionMPPorProv_Click()
    On Error Resume Next
    cboDepto.Visible = False
    fraPorMaterial.Visible = False
    fraFormaSuela.Visible = False
    fraProveedor.Visible = True
    FrameCosto.Visible = False
    fraReportes.Height = 1900
    Me.Height = 7700
End Sub

Private Sub optExplosionSuela_Click()
    cboDepto.Visible = False
    On Error Resume Next
    fraPorMaterial.Visible = False
    fraFormaSuela.Visible = True
    fraProveedor.Visible = True
    FrameCosto.Visible = False
    fraReportes.Height = 1900
    Me.Height = 7700
End Sub

Private Sub optInicioProd_Click()
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = False
    lblAl.Visible = False
    txtDel.Visible = False
    txtAl.Visible = False
    
    lblFechaI.Visible = True
    lblFechaF.Visible = True
    dtpFechaI.Visible = True
    dtpFechaF.Visible = True
    
    sprLotes.Visible = False
    btnTodosLotes.Visible = False
    btnNingunLote.Visible = False
    
    dtpFechaI.SetFocus
End Sub




Private Sub Option1_Click()

End Sub

Private Sub optPorRangoLote_Click()
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = True
    lblAl.Visible = True
    txtDel.Visible = True
    txtAl.Visible = True
    
    txtDel = ""
    txtAl = ""
    
    txtDel.Top = 450
    txtAl.Top = 450
    lblDel.Top = 480
    lblAl.Top = 480
    
    btnTodosLotes.Visible = True
    btnNingunLote.Visible = True
    
    sprLotes.Visible = True
    
    txtDel.SetFocus
End Sub

Private Sub optPorMaterial_Click()
    cboDepto.Visible = False
    On Error Resume Next
    fraPorMaterial.Visible = True
    fraFormaSuela.Visible = False
    fraProveedor.Visible = False
    FrameCosto.Visible = False
    fraReportes.Height = 5350
    fraFormaSuela.Visible = True
    Me.Height = 12100
    
    LlenaGrid
End Sub
Public Sub llenaDepto()
    Dim rsProc As ADODB.Recordset
    Set rsProc = New ADODB.Recordset

    Dim i

    rsProc.Open "select cvedepartamento, departamento from DeptosProd order by cveDepartamento", de.cn, adOpenKeyset, adLockReadOnly
    cboDepto.Clear

    With cboDepto
        .AddItem "TODOS"
        .ItemData(.NewIndex) = 0
        cboDepto.ListIndex = 0
        If rsProc.RecordCount > 0 Then
            rsProc.MoveFirst
            Do While Not rsProc.EOF
                .AddItem rsProc!Departamento
                .ItemData(.NewIndex) = rsProc!cvedepartamento
                rsProc.MoveNext
            Loop
        End If
    End With
End Sub

Private Sub optPorPrograma_Click()
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = True
    lblAl.Visible = True
    txtDel.Visible = True
    txtAl.Visible = True
    
    txtDel = ""
    txtAl = ""
    txtDel.Top = 450
    txtAl.Top = 450
    lblDel.Top = 480
    lblAl.Top = 480
    
    btnTodosLotes.Visible = True
    btnNingunLote.Visible = True
    
    sprLotes.Visible = True
    
    txtDel.SetFocus
End Sub

Private Sub optPorSemana_Click()
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = True
    txtAño.Visible = True
    
    lblDel.Visible = False
    lblAl.Visible = False
    
    txtDel.Visible = True
    txtAl.Visible = True
    lblSemanaI.Visible = True
    lblSemanaF.Visible = True
    
    txtDel = ""
    txtAl = ""
    txtDel.Top = 2550
    txtAl.Top = 2550
    btnTodosLotes.Visible = False
    btnNingunLote.Visible = False
    
    sprLotes.Visible = False
    
    txtAño.SetFocus
End Sub

Private Sub optPreExplosion_Click()
    fraPedidos.Visible = True
    fraCliente.Visible = True
    'frDesmarcar.Visible = True
    fraFiltros.Visible = False
    optPorMaterial.Visible = False
    optExplosionMPPorDepto.Visible = False
    fraFormaSuela.Visible = False
    sprLotes.Visible = False
    optCosteado.Visible = False
    optExplosionMPPorProv.Value = True
End Sub

Private Sub optSeleccionLotes_Click()
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = True
    lblAl.Visible = True
    txtDel.Visible = True
    txtAl.Visible = True
    
    txtDel = ""
    txtAl = ""
    
    txtDel.Top = 930
    txtAl.Top = 930
    lblDel.Top = 960
    lblAl.Top = 960
    
    btnTodosLotes.Visible = True
    btnNingunLote.Visible = True
    
    sprLotes.Visible = True
    
    txtDel.SetFocus
End Sub

Private Sub optTipoMat_Click()
    If optTipoMat = True Then txtTipoMat.Visible = True
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodosMat_Click()
    If optTodosMat.Value = True Then txtTipoMat.Visible = False: lblTipoMat.Caption = "": txtTipoMat.Text = ""
End Sub

Private Sub optTodosProv_Click()
    txtProv.Visible = False
    lblProv.Visible = False
End Sub

Private Sub optUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    txtCliente = ""
    txtCliente.SetFocus
End Sub

Private Sub optUnProv_Click()
    txtProv.Visible = True
    lblProv.Visible = True
    txtProv = ""
    txtProv.SetFocus
End Sub

Private Sub sprLotes_Click(ByVal Col As Long, ByVal Row As Long)
    If Col = 3 Then sprMateriales.MaxRows = 0
End Sub

Private Sub sprLotes_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtAl_Change()
    sprLotes.MaxRows = 0
    sprMateriales.MaxRows = 0
End Sub

Private Sub txtAl_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        'txtAl_Validate True
        If Trim(txtAl) <> "" Then
            txtAl_Validate True
        Else
            MsgBox "Indique valor!", vbCritical, "CCalzado"
        End If
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtAl_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAl) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If optPorPrograma Or optSeleccionLotes Then
        rs.Open "Select * from lotes where programa = " & Val(txtAl), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe programa con el número indicado", vbCritical, "Mensaje": txtAl = "": Exit Sub
    Else
        If optPorRangoLote Then
            rs.Open "Select * from lotes where lote = " & Val(txtAl), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount <= 0 Then MsgBox "No existe lote con el número indicado", vbCritical, "Mensaje": txtAl = "": Exit Sub
        Else
            If optExplosion Then
                rs.Open "Select * from lotes where explosion = " & Val(txtDel), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount <= 0 Then MsgBox "No existen lotes con la explosion indicado", vbCritical, "Mensaje": txtDel = "": Exit Sub
            Else
            
                

            End If
        End If
    End If
    
    If optPorMaterial And optSeleccionLotes = False Then LlenaGrid
    If Trim(txtAl) <> "" Then
        If optSeleccionLotes Then LlenaLotes
        If optExplosion Then LlenaExplosiones
        If optPorPrograma Then LlenaProgramas
        If optPorRangoLote Then LlenaLotes2
        If Trim(txtAl) <> "" Then txtAlmacen.SetFocus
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
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            frmAyudaCatalogos.Show 1
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then btnImprimir.SetFocus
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
    
    rs.Open "Select * from almacenes where cvealmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!tipo <> "MP" Then
            MsgBox "Almacén no pertenece a almacenes de MP.", vbCritical, "Mensaje"
            txtAlmacen = "": Exit Sub
        End If
        
        lblAlmacen = rs!almacen
    Else
        MsgBox "No existe almacén con la clave indicada.", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtDel.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        If Trim(txtCliente) <> "" Then txtPedidoI.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada.", vbCritical, "Error"
        txtCliente = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub txtDel_Change()
    txtAl = ""
    sprLotes.MaxRows = 0
    sprMateriales.MaxRows = 0
End Sub

Private Sub txtDel_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtDel) <> "" Then
            txtDel_Validate True
            If Trim(txtDel) <> "" Then
                If optSeleccionLotes Then LlenaLotes
                txtAl.SetFocus
            End If
            Exit Sub
        End If
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDel_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtDel) = "" Then Exit Sub
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    

    If optPorPrograma Or optSeleccionLotes Then
        rs.Open "Select * from lotes where programa = " & Val(txtDel), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe programa con el número indicado", vbCritical, "Mensaje": txtDel = "": Exit Sub
    Else
        If optPorRangoLote Then
            rs.Open "Select * from lotes where lote = " & Val(txtDel), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount <= 0 Then MsgBox "No existe lote con el número indicado", vbCritical, "Mensaje": txtDel = "": Exit Sub
        Else
            If optExplosion Then
                rs.Open "Select * from lotes where explosion = " & Val(txtDel), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount <= 0 Then MsgBox "No existen lotes con la explosion indicado", vbCritical, "Mensaje": txtDel = "": Exit Sub

            End If
        
        End If
    
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPedidoF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnImprimir.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtPedidoI_Change()
    txtPedidoF = ""
End Sub

Private Sub txtPedidoI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPedidoF.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtProv_Change()
    lblProv = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtprov_Validate True
        If Trim(txtProv) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtprov_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtProv) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "Select * from proveedores where cveproveedor = " & Val(txtProv), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cveProveedor
        lblProv = rs!Proveedor
    Else
        MsgBox "No existe proveedor con la clave indicada", vbCritical, "Mensaje"
        txtProv = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTipoMat_Change()
    lblTipoMat.Caption = ""
End Sub

Private Sub txtTipoMat_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtTipoMat.Text) = "" Then
        varAyudaCatalogo = "TipoMateriales"
        frmAyudaCatalogos.Show 1
        txtTipoMat.Text = varcveAyuda
        lblTipoMat.Caption = varDescAyuda
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtTipoMat.Text) <> "" Then
        btnLlenaMP.SetFocus
        txtTipoMat_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    
End Sub

Private Sub txtTipoMat_Validate(Cancel As Boolean)
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If Trim(txtTipoMat.Text) <> "" Then
        rs.Open "select cveTipoMat as clave, TipoMat as descripcion from tipoMateriales where cveTipoMat = " & txtTipoMat & "", de.cn, adOpenKeyset, adLockReadOnly
        lblTipoMat.Caption = rs!Descripcion
    End If
End Sub
