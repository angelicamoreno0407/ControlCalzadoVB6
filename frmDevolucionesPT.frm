VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmDevolucionesPT 
   BackColor       =   &H00BF6624&
   Caption         =   "Devoluciones"
   ClientHeight    =   9345
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   17415
   LinkTopic       =   "Form1"
   ScaleHeight     =   9345
   ScaleWidth      =   17415
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton optPorLote 
      BackColor       =   &H8000000D&
      Caption         =   "Por Lote"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   1725
      TabIndex        =   74
      Top             =   1950
      Width           =   1065
   End
   Begin VB.OptionButton optPorPares 
      BackColor       =   &H8000000D&
      Caption         =   "Por pares"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   300
      TabIndex        =   73
      Top             =   1950
      Value           =   -1  'True
      Width           =   1215
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Lotes"
      Enabled         =   0   'False
      ForeColor       =   &H8000000E&
      Height          =   1860
      Left            =   75
      TabIndex        =   68
      Top             =   3375
      Width           =   15090
      Begin VB.TextBox txtLote 
         Height          =   315
         Left            =   975
         MaxLength       =   15
         TabIndex        =   70
         Top             =   240
         Visible         =   0   'False
         Width           =   1155
      End
      Begin FPSpreadADO.fpSpread sprNotas 
         Height          =   1365
         Left            =   2250
         TabIndex        =   69
         Top             =   375
         Width           =   10365
         _Version        =   524288
         _ExtentX        =   18283
         _ExtentY        =   2408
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
         MaxCols         =   11
         MaxRows         =   1
         SpreadDesigner  =   "frmDevolucionesPT.frx":0000
      End
      Begin VB.Label Label22 
         Alignment       =   2  'Center
         Caption         =   "DOCUMENTOS DE VENTA"
         Height          =   240
         Left            =   2250
         TabIndex        =   72
         Top             =   90
         Width           =   10290
      End
      Begin VB.Label lblLote 
         BackStyle       =   0  'Transparent
         Caption         =   "Lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   495
         TabIndex        =   71
         Top             =   300
         Visible         =   0   'False
         Width           =   435
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5235
      Picture         =   "frmDevolucionesPT.frx":0734
      Style           =   1  'Graphical
      TabIndex        =   64
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2595
      MaskColor       =   &H80000013&
      Picture         =   "frmDevolucionesPT.frx":0D1F
      Style           =   1  'Graphical
      TabIndex        =   63
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   300
      Picture         =   "frmDevolucionesPT.frx":15E9
      Style           =   1  'Graphical
      TabIndex        =   62
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1065
      Picture         =   "frmDevolucionesPT.frx":1EB3
      Style           =   1  'Graphical
      TabIndex        =   61
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1830
      MaskColor       =   &H80000013&
      Picture         =   "frmDevolucionesPT.frx":277D
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4470
      Picture         =   "frmDevolucionesPT.frx":3047
      Style           =   1  'Graphical
      TabIndex        =   59
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   6750
      Picture         =   "frmDevolucionesPT.frx":34A4
      Style           =   1  'Graphical
      TabIndex        =   58
      Top             =   8520
      Width           =   760
   End
   Begin VB.TextBox txtRazonSocial 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1350
      TabIndex        =   39
      Top             =   1050
      Width           =   720
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   11640
      TabIndex        =   37
      Top             =   885
      Width           =   1875
   End
   Begin VB.ComboBox cboAlmacen 
      Height          =   315
      Left            =   11640
      TabIndex        =   34
      Top             =   510
      Width           =   2955
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Pares"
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
      Height          =   1110
      Left            =   75
      TabIndex        =   21
      Top             =   2250
      Width           =   15090
      Begin VB.TextBox txtProducto 
         Height          =   315
         Left            =   1125
         MaxLength       =   15
         TabIndex        =   47
         Top             =   345
         Width           =   1155
      End
      Begin VB.CommandButton btnAgregaRen 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   885
         Left            =   13950
         Picture         =   "frmDevolucionesPT.frx":392D
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   150
         Width           =   900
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
         Left            =   9645
         MaxLength       =   10
         TabIndex        =   23
         Top             =   345
         Width           =   855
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
         Left            =   10965
         MaxLength       =   6
         TabIndex        =   22
         Top             =   345
         Width           =   735
      End
      Begin VB.Label lblClienteProd 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   6450
         TabIndex        =   53
         Top             =   690
         Width           =   5250
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   5850
         TabIndex        =   52
         Top             =   675
         Width           =   570
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   3000
         TabIndex        =   51
         Top             =   690
         Width           =   2700
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2400
         TabIndex        =   50
         Top             =   675
         Width           =   495
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   2400
         TabIndex        =   49
         Top             =   375
         Width           =   525
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   375
         TabIndex        =   48
         Top             =   390
         Width           =   735
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   3000
         TabIndex        =   33
         Top             =   375
         Width           =   1410
      End
      Begin VB.Label lblDescCorrida 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   4470
         TabIndex        =   32
         Top             =   390
         Width           =   615
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   5025
         TabIndex        =   31
         Top             =   375
         Width           =   675
      End
      Begin VB.Label lblDescComb 
         BackStyle       =   0  'Transparent
         Caption         =   "Comb.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   5850
         TabIndex        =   30
         Top             =   375
         Width           =   495
      End
      Begin VB.Label lblComb 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   6375
         TabIndex        =   29
         Top             =   390
         Width           =   2775
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "PU"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   9345
         TabIndex        =   28
         Top             =   390
         Width           =   255
      End
      Begin VB.Label lblImporte 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   12180
         TabIndex        =   27
         Top             =   450
         Width           =   975
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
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
         Left            =   12180
         TabIndex        =   26
         Top             =   150
         Width           =   975
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Cant."
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   10575
         TabIndex        =   25
         Top             =   375
         Width           =   375
      End
   End
   Begin VB.TextBox txtReferencia 
      Height          =   315
      Left            =   1260
      TabIndex        =   19
      Top             =   1455
      Width           =   1095
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmDevolucionesPT.frx":413D
      DownPicture     =   "frmDevolucionesPT.frx":4A07
      DragIcon        =   "frmDevolucionesPT.frx":52D1
      Height          =   735
      Left            =   6000
      MouseIcon       =   "frmDevolucionesPT.frx":5B9B
      Picture         =   "frmDevolucionesPT.frx":6465
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Imprimir"
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7785
      Picture         =   "frmDevolucionesPT.frx":6D2F
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   8520
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   3705
      Picture         =   "frmDevolucionesPT.frx":724A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   8520
      Width           =   760
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   315
      Left            =   3675
      TabIndex        =   2
      Top             =   1425
      Width           =   7335
   End
   Begin VB.TextBox txtCliente 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   900
      TabIndex        =   0
      Top             =   660
      Width           =   1095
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
      Height          =   315
      Left            =   1050
      TabIndex        =   1
      Top             =   150
      Width           =   1365
   End
   Begin VB.Frame fraTasaIVA 
      BackColor       =   &H8000000D&
      Caption         =   "Tipo de documento"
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
      Height          =   615
      Left            =   2925
      TabIndex        =   42
      Top             =   0
      Width           =   3195
      Begin VB.TextBox txtTasaIVA 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2100
         MaxLength       =   5
         TabIndex        =   56
         Top             =   225
         Visible         =   0   'False
         Width           =   870
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H8000000D&
         Caption         =   "A"
         ForeColor       =   &H8000000E&
         Height          =   200
         Left            =   825
         MaskColor       =   &H8000000D&
         TabIndex        =   55
         Top             =   300
         Width           =   555
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H8000000D&
         Caption         =   "B"
         ForeColor       =   &H8000000E&
         Height          =   200
         Left            =   150
         TabIndex        =   54
         Top             =   300
         Value           =   -1  'True
         Width           =   555
      End
      Begin VB.Label lblTasaIVA 
         BackStyle       =   0  'Transparent
         Caption         =   "% IVA:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1425
         TabIndex        =   57
         Top             =   300
         Visible         =   0   'False
         Width           =   555
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3105
      Left            =   225
      TabIndex        =   6
      Top             =   5325
      Width           =   16935
      _Version        =   524288
      _ExtentX        =   29871
      _ExtentY        =   5477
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
      MaxCols         =   18
      MaxRows         =   1
      SpreadDesigner  =   "frmDevolucionesPT.frx":7B14
   End
   Begin VB.Label lblestatus2 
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
      Left            =   8025
      TabIndex        =   67
      Top             =   375
      Width           =   1815
   End
   Begin VB.Label lblFolioKardexPT 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12375
      TabIndex        =   66
      Top             =   1425
      Width           =   1290
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio de Kardex:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   11175
      TabIndex        =   65
      Top             =   1425
      Width           =   1230
   End
   Begin VB.Label Label17 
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
      Left            =   11700
      TabIndex        =   46
      Top             =   9000
      Width           =   510
   End
   Begin VB.Label lblTotalImporte 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12780
      TabIndex        =   45
      Top             =   9000
      Width           =   1800
   End
   Begin VB.Label lblIVA 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12780
      TabIndex        =   44
      Top             =   8730
      Width           =   1800
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "IVA"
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
      Left            =   11700
      TabIndex        =   43
      Top             =   8730
      Width           =   315
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Razón social:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   300
      TabIndex        =   41
      Top             =   1125
      Width           =   1005
   End
   Begin VB.Label lblRazonSocial 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2175
      TabIndex        =   40
      Top             =   1110
      Width           =   6285
   End
   Begin VB.Label Label18 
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
      Height          =   255
      Left            =   10800
      TabIndex        =   38
      Top             =   960
      Width           =   750
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Sub total:"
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
      Left            =   11700
      TabIndex        =   36
      Top             =   8460
      Width           =   840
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
      Left            =   10800
      TabIndex        =   35
      Top             =   600
      Width           =   825
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Referencia:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   300
      TabIndex        =   20
      Top             =   1515
      Width           =   915
   End
   Begin VB.Label lblSubTotal 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12780
      TabIndex        =   18
      Top             =   8460
      Width           =   1800
   End
   Begin VB.Label lblTotalCant 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10500
      TabIndex        =   17
      Top             =   8460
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
      Left            =   9660
      TabIndex        =   16
      Top             =   8460
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2475
      TabIndex        =   15
      Top             =   1485
      Width           =   1155
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   7275
      TabIndex        =   14
      Top             =   75
      Width           =   555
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
      Left            =   7875
      TabIndex        =   13
      Top             =   75
      Width           =   1815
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
      Left            =   12450
      TabIndex        =   12
      Top             =   0
      Width           =   1875
   End
   Begin VB.Label lblFecha 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10530
      TabIndex        =   11
      Top             =   60
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9930
      TabIndex        =   10
      Top             =   60
      Width           =   555
   End
   Begin VB.Label lblCliente 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2040
      TabIndex        =   9
      Top             =   720
      Width           =   6435
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   300
      TabIndex        =   8
      Top             =   720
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
      TabIndex        =   7
      Top             =   180
      Width           =   735
   End
End
Attribute VB_Name = "frmDevolucionesPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset


Private Sub LlenaMonedas()
    Dim rsMoneda As ADODB.Recordset
    Set rsMoneda = New ADODB.Recordset


    rsMoneda.Open "select * from monedas", de.cn, adOpenKeyset, adLockReadOnly
    cboMonedas.Clear

    With cboMonedas
    Dim i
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

Private Sub MuestraDatos()

    Dim i As Integer
    If Trim(txtFolio) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Dim rsDet As ADODB.Recordset
    Dim r As Integer
    Set rs = New ADODB.Recordset
    Set rsDet = New ADODB.Recordset
    Dim rsEmp As ADODB.Recordset
    Set rsEmp = New ADODB.Recordset
    
    ' Identifico la forma como fué generado el folio para saber que consulta usar
    rs.Open "select * from encNCCtes where folionc = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then MsgBox "No existe registros con el folio inidcado.", vbCritical, "Mensaje": Exit Sub
    
    If rs!formae = "POR LOTE" Then optPorLote = True Else optPorPares = True
    rs.Close
    
    If optPorLote Then
        rs.Open "select e.monto,e.saldo,e.folionc, e.fecha, e.referencia, e.observaciones, ek.FolioKardexPT, c.cvecliente, c.cliente, ek.almacen, e.estatus, e.formae, rz.cverazonsocial, rz.razonsocial, e.tipodoc, e.tasaiva, e.moneda " & _
            "from encNCCtes e " & _
            "inner join clientes c on e.cliente = c.cvecliente " & _
            "inner join EncKardexPTPorLotes ek on e.FolioKardexPT = ek.FolioKardexPT " & _
            "inner join razonessociales rz on e.cliente = rz.cliente and e.razonsocial = rz.cverazonsocial " & _
            "Where e.Folionc = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    Else
        rs.Open "select e.monto,e.saldo,e.folionc, e.fecha, e.referencia, e.observaciones, ek.FolioKardexPT, c.cvecliente, c.cliente, ek.almacen, e.estatus, e.formae, rz.cverazonsocial, rz.razonsocial, e.tipodoc, e.tasaiva, e.moneda " & _
            "from encNCCtes e " & _
            "inner join clientes c on e.cliente = c.cvecliente " & _
            "inner join EncKardexPT ek on e.FolioKardexPT = ek.FolioKardexPT " & _
            "inner join razonessociales rz on e.cliente = rz.cliente and e.razonsocial = rz.cverazonsocial " & _
            "Where e.Folionc = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    End If
    
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
        lblFolioKardexPT = rs!Foliokardexpt
        If rs!monto <> rs!saldo Then
            lblestatus2 = "Aplicada"
        Else
            lblestatus2 = ""
        End If
        If rs!tipodoc = "A" Then
            optA.Value = True
            txtTasaIVA.Visible = True
            lblTasaIVA.Visible = True
            txtTasaIVA = rs!tasaiva
        Else
            optB.Value = True
        End If
        
        optA.Enabled = False
        optB.Enabled = False
        
        With cboAlmacen
            For i = 0 To .ListCount - 1
                If .ItemData(i) = rs!almacen Then
                   .ListIndex = i
                   Exit For
                End If
            Next i
        End With
        
        With cboMonedas
            For i = 0 To .ListCount - 1
                If .ItemData(i) = rs!Moneda Then
                   .ListIndex = i
                   Exit For
                End If
            Next i
        End With
        
        txtReferencia = rs!referencia
        txtObservaciones = rs!OBServaciones

        If rs!Estatus = "A" Then lblEstatus = "ACTIVA": lblEstatus.ForeColor = vbWhite
        If rs!Estatus = "X" Then lblEstatus = "CANCELADA": lblEstatus.ForeColor = vbYellow

        If rs!formae = "POR LOTE" Then optPorLote.Value = True Else optPorPares.Value = True

        lblFecha = rs!Fecha
        btnAgregaRen.Enabled = False
        'SumaTotales


        optPorPares.Enabled = False
        optPorLote.Enabled = False
        cboAlmacen.Enabled = False
        cboMonedas.Enabled = False
        
'        txtCliente.Enabled = False
'        txtRazonSocial.Enabled = False
'        txtReferencia.Enabled = False
'        txtObservaciones.Enabled = False
'        cboAlmacen.Enabled = False
'        cboMonedas.Enabled = False

        lblIndica = "CONSULTA"

'        rsDet.Open "select d.folionc, d.renglon, d.lote, d.estilo, co.Cla_Corr, co.Des_Corr, d.descripcion, d.cantidad, d.precio, d.importe, d.iva, c.cla_comb, c.descComb as combinacion " & _
'            "from detNCCtes d " & _
'            "inner join vwcombinaciones c on d.Combinacion = c.Cla_Comb " & _
'            "inner join corridas co on d.Corrida = co.Cla_Corr " & _
'            "Where D.folionc = " & Val(txtFolio) & _
'            " order by d.folionc, d.renglon ", de.cn, adOpenKeyset, adLockReadOnly
        txtLote = ""
        sprNotas.MaxRows = 0
        rsDet.Open "select d.folionc, d.renglon, d.lote, p.cveproducto, p.estilo, p.cvecorrida, p.corrida, p.combinacion, p.marca, p.cliente, d.cantidad, d.precio, d.importe, d.iva,d.tipofac,d.seriefac,d.numfac,d.renglonfac,d.pedidofac  " & _
            "from detNCCtes d " & _
            "inner join vwProductos p on d.producto = p.cveproducto " & _
            "Where D.folionc = " & Val(txtFolio) & _
            " order by d.folionc, d.renglon ", de.cn, adOpenKeyset, adLockReadOnly

        If rsDet.RecordCount > 0 Then
            rsDet.MoveFirst
            With sprDet
                .MaxRows = rsDet.RecordCount
                r = 1
                Do While Not rsDet.EOF
                    .Row = r
                    .Col = 1: .Text = rsDet!renglon
                    .Col = 2: .Text = rsDet!LOTE
                    .Col = 3: .Text = rsDet!Cveproducto
                    .Col = 4: .Text = rsDet!Estilo
                    .Col = 5: .Text = rsDet!Corrida
                    .Col = 6: .Text = rsDet!Combinacion

                    .Col = 7: .Text = rsDet!marca
                    .Col = 8: .Text = rsDet!cliente

                    .Col = 9: .Text = Format(rsDet!Precio, "#,##0.00")
                    .Col = 10: .Text = Format(rsDet!Cantidad, "#,##0")
                    .Col = 11: .Text = Format(rsDet!iva, "#,##0.00")
                    .Col = 12: .Text = Format(rsDet!Importe, "#,##0.00")
                    .Col = 14: If IsNull(rsDet!tipofac) Then .Text = "" Else .Text = rsDet!tipofac
                    .Col = 15: If IsNull(rsDet!seriefac) Then .Text = "" Else .Text = rsDet!seriefac
                    .Col = 16: If IsNull(rsDet!numfac) Then .Text = "" Else .Text = rsDet!numfac
                    .Col = 17: If IsNull(rsDet!renglonfac) Then .Text = "" Else .Text = rsDet!renglonfac
                    .Col = 18: If IsNull(rsDet!pedidofac) Then .Text = "" Else .Text = rsDet!pedidofac
                    rsDet.MoveNext
                    r = r + 1
                Loop
            End With
            'rsEmp.Open " select * from empresa ", de.cn, adOpenKeyset, adLockReadOnly
            'lblParametroIva = rsEmp!Iva
            SumaTotales
        End If
    Else
        limpiaObjetos
    End If
End Sub

Private Sub LlenaAlmacenes()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

    rs.Open "select * from almacenes WHERE TIPO='PT'", de.cn, adOpenKeyset, adLockReadOnly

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

Private Sub SumaTotales()
    Dim varTotPrs As Double
    Dim varTotImp As Double
    Dim varIVA As Double
    Dim r As Integer
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    lblSubTotal = ""
    lblTotalCant = ""
    lblIVA = ""

    With sprDet
        If .MaxRows <= 0 Then
            lblTotalImporte = ""
            Exit Sub
        End If

        For r = 1 To .MaxRows
            .Row = r
            .Col = 10: varTotPrs = varTotPrs + Val(Format(.Text, "#0"))
            .Col = 11: varIVA = varIVA + Val(Format(.Text, "#0.00"))
            .Col = 12: varTotImp = varTotImp + Val(Format(.Text, "#0.00"))
        Next

        lblSubTotal = Format(varTotImp, "#,##0.00")
        lblTotalCant = Format(varTotPrs, "#,##0")
        lblIVA = Format(varIVA, "#,##0.00")
        lblTotalImporte = Format(varIVA + varTotImp, "#,##0.00")

    End With
End Sub

Private Sub limpiaObjetos()
    txtCliente = ""
    txtProducto = ""
    txtPU = ""
    txtCant = ""
    txtReferencia = ""
    txtObservaciones = ""
    lblImporte = ""
    sprDet.MaxRows = 0
    lblTotalCant = ""
    lblTotalImporte = ""
    lblSubTotal = ""
    lblFecha = ""
    txtLote = ""
    lblFolioKardexPT = ""
    txtRazonSocial = ""
    btnAgregaRen.Enabled = True

    optPorPares.Enabled = True
    optPorLote.Enabled = True
'    txtCliente.Enabled = True
'    txtRazonSocial.Enabled = True
'    txtReferencia.Enabled = True
'    txtObservaciones.Enabled = True
'    cboAlmacen.Enabled = True
'    cboMonedas.Enabled = True

    lblIndica = "NUEVO"
End Sub

Private Sub CalculaImporteRen()
    lblImporte = ""
    If Trim(txtPU) = "" Then Exit Sub
    If Trim(txtCant) = "" Then Exit Sub

    lblImporte = Format(Val(Format(txtPU, "#0.00")) * Val(Format(txtCant, "#0")), "#,##0.00")
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varTasaIVA As Double
    Dim varImporte As Double
    Dim r As Double
    
    If optPorLote Then If Val(txtLote) = 0 Then MsgBox "Indique un lote válido", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
    If Trim(txtProducto) = "" Then MsgBox "Indique el producto", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    If Trim(txtCant) = "" Or Val(Format(txtCant, "#0")) = 0 Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCant.SetFocus: Exit Sub

    CalculaImporteRen
    
    If optA Then varTasaIVA = Val(Format(txtTasaIVA, "#0.00")) / 100 Else varTasaIVA = 0
    
    If optPorLote Then
        With sprDet
            If .MaxRows > 0 Then
                .Col = 2
                For r = 1 To .MaxRows
                    .Row = r
                    If Val(.Text) = Val(txtLote) Then MsgBox "Lote ya agregado con anterioridad a la devolución", vbCritical, "Mensaje": txtLote = "": Exit Sub
                Next
            End If
        End With
        
        rs.Open "select l.Lote, isnull(i.existencia, 0)  as Existencia, isnull(sum(l.totprsprogramados), 0) as PrsProgramados " & _
            "from lotes l " & _
            "left join InventarioPTPorLotes i on l.lote = i.lote " & _
            "Where l.Lote = " & Val(txtLote) & _
            "group by l.Lote,i.existencia", de.cn, adOpenKeyset, adLockReadOnly
            
        If rs.RecordCount > 0 Then
            If rs!Existencia + Val(Format(txtCant, "#0")) > rs!PrsProgramados Then
                MsgBox "La existencia del lote mas la cantidad a devolver, sobrepasa la cantidad de pares programada en el lote", vbCritical, "Mensaje"
                Exit Sub
            End If
        Else
            MsgBox "No se localiza lote con este número", vbCritical, "Mensaje"
            Exit Sub
        End If
    End If

    With sprDet
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows

        .Col = 2
        If optPorLote Then .Text = Trim(txtLote) Else .Text = "0"
        .Col = 3: .Text = txtProducto
        .Col = 4: .Text = Trim(lblEstilo)
        .Col = 5: .Text = Trim(lblCorrida)
        .Col = 6: .Text = Trim(lblComb)
        .Col = 7: .Text = Trim(lblMarca)
        .Col = 8: .Text = Trim(lblCliente)
        .Col = 9: .Text = Trim(txtPU)
        .Col = 10: .Text = Trim(txtCant)
        .Col = 11: .Text = Format(Val(Format(lblImporte, "#0.00")) * varTasaIVA, "#,##0.00")
        .Col = 12: .Text = Trim(lblImporte)

    End With

    SumaTotales

    If optPorLote Then
        txtLote = ""
        txtProducto = ""
        txtPU = ""
        txtCant = ""
    Else
        txtProducto = ""
        txtPU = ""
        txtCant = ""
    End If

    optA.Enabled = False
    optB.Enabled = False
    txtTasaIVA.Enabled = False
    
    txtCant = ""
    If optPorLote Then txtLote.SetFocus Else txtProducto.SetFocus
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error

    With rsNavega
        If .RecordCount > 0 Then
            .MovePrevious

            If .BOF Then .MoveFirst
            txtFolio = !FolioNC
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
    Dim varTrans As Boolean
    varTrans = False

    Dim rs As ADODB.Recordset
    Dim r As Double
    Dim varLote As Double
    Dim varProducto As Double
    Dim varPares As Double
    Dim varFolioKardex As Double
    Dim varFormaES As String
    Dim varRen As Integer
    Dim varPU As Double
    Dim varImporte As Double
    Dim varAlmacen As Integer
    Dim VarForma
    Dim varPedidoFac
    Dim varClientePed
    
    If lblIndica <> "CONSULTA" Then MsgBox "No se encuentra en modo de CONSULTA", vbCritical, "Mensaje": Exit Sub
    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": Exit Sub
    If sprDet.MaxRows <= 0 Then MsgBox "No exite detalle de la devolución. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Trim(cboAlmacen) = "" Then MsgBox "Indique el almacén", vbCritical, "Mensaje": Exit Sub

    varAlmacen = cboAlmacen.ItemData(cboAlmacen.ListIndex)

    Set rs = New ADODB.Recordset
    de.cn.BeginTrans
    varTrans = True

    ' VALIDACIONES
    rs.Open "select * from encNCCtes where folioNC = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!Estatus <> "A" Then MsgBox "Estatus diferente a activo. Cancelación no permitida", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        If rs!monto <> rs!saldo Then MsgBox "Nota de crédito con movimientos. Cancelación no permitida", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    Else
        MsgBox "No existe folio con el número indicado", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If

    ' Afecto el encabezado de NC
    de.cn.Execute "Update encNCCtes set estatus = 'X', usuariocancel = '" & varUsuario & "', fecCancel = '" & FechaYHoraServidor & "' where folioNC = " & Val(txtFolio)

    If optPorPares Then varFormaES = "POR PARES" Else varFormaES = "POR LOTE"


    ' recupero el folio siguiente del kardex de PT
    If rs.State = 1 Then rs.Close
    If varFormaES = "POR PARES" Then
        rs.Open "select isnull(max(folioKardexPT), 0) + 1 as FolioKardex from encKardexPT", de.cn, adOpenKeyset, adLockReadOnly
        varFolioKardex = rs!foliokardex
    
        ' isert encabezado de kardex
        de.cn.Execute "insert encKArdexPT values(" & varFolioKardex & ", 7, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & Trim(txtReferencia) & "',  'CANCELACION DE DEVOLUCION', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
    Else
        rs.Open "select isnull(max(folioKardexPT), 0) + 1 as FolioKardex from encKardexPTPORLOTES", de.cn, adOpenKeyset, adLockReadOnly
        varFolioKardex = rs!foliokardex
    
        ' isert encabezado de kardex
        de.cn.Execute "insert encKArdexPTPORLOTES values(" & varFolioKardex & ", 7, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & Trim(txtReferencia) & "',  'CANCELACION DE DEVOLUCION', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"

    
    
    End If
    With sprDet
        For r = 1 To .MaxRows
            .Row = r

            .Col = 1: varRen = Val(.Text)
            .Col = 2: varLote = Val(.Text)
            .Col = 3: varProducto = Val(.Text)
            .Col = 8: varPU = Val(Format(.Text, "#0.00"))
            .Col = 10: varPares = Val(Format(.Text, "#0"))
            .Col = 12: varImporte = Val(Format(.Text, "#0"))

            ' ACTUALIZAR INVENTARIO
            If optPorPares Then
                If rs.State = 1 Then rs.Close
                rs.Open "select * from inventariopt where almacen = " & varAlmacen & " and producto = " & varProducto, de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    If (rs!Existencia - varPares) < 0 Then
                        de.cn.RollbackTrans
                        MsgBox "La existencia actual menos los pares a cancelar generaría negativos. Proceso cancelado." & vbCr & "Almacén :  " & cboAlmacen.Text & vbCr & "Producto :  " & varProducto, vbCritical, "Mensaje"
                        Exit Sub
                    Else
                        de.cn.Execute "update inventariopt set existencia = existencia - " & varPares & " where almacen = " & varAlmacen & " and producto = " & varProducto
                    End If
                Else
                    de.cn.RollbackTrans
                    MsgBox "No se localiza el producto para descontar los pares. " & vbCr & "Almacén :  " & cboAlmacen.Text & vbCr & "Producto :  " & varProducto, vbCritical, " Proceso canceldo"
                    Exit Sub
                End If

            ElseIf optPorLote Then
                If rs.State = 1 Then rs.Close
                sprDet.Col = 18
                varPedidoFac = Val(sprDet.Text)
                
                'aqui voy a cambiar para buscar la existencia del lote segun pedido del cliente
                'aqui tengo que buscar de que cliente es ese lote a traves del pedido para saber de donde descontar
                Dim rsBusCliPed As ADODB.Recordset
                Set rsBusCliPed = New ADODB.Recordset
                rsBusCliPed.Open "Select cliente from vwLotesxPedido where lote= " & varLote & " and pedido = " & varPedidoFac & " ", de.cn, adOpenKeyset, adLockReadOnly
                If rsBusCliPed.RecordCount = 0 Then
                    MsgBox "No se localiza el cliente del pedido indicado. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    
                Else
                    varClientePed = rsBusCliPed!cliente
                End If
                rsBusCliPed.Close
                If varClientePed = 0 Then MsgBox "El Cliente del pedido " & varPedidoFac & " no es valido ", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub

                
                
                
                rs.Open "select * from inventarioptporlotes where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and lote = " & varLote & " and cvecliente= " & varClientePed & "", de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    If rs!Existencia - varPares < 0 Then
                        de.cn.RollbackTrans
                        MsgBox "La existencia actual del lote   " & varLote & "   menos los pares a cancelar, generaría negativos en la existencia. Procecso cancelado", vbCritical, "Mensaje"
                        Exit Sub
                    Else
                        de.cn.Execute "update INVENTARIOPTPORLOTES set existencia = existencia - " & varPares & " where almacen = " & varAlmacen & " AND LOTE = " & varLote & " and cvecliente= " & varClientePed & ""
                    End If
                Else
                    de.cn.RollbackTrans
                    MsgBox "No se localiza lote   " & varLote & "   para afectar su existencia. Proceso cancelado", vbCritical, "Mensaje"
                    Exit Sub
                End If
            Else
                de.cn.RollbackTrans
                MsgBox "No se indicó si la devolución es por pares o por lotes. Proceso cancelado", vbCritical, "Mensaje"
                Exit Sub
            End If

            ' AGREGO DETALLE DE KARDEX
            If varFormaES = "POR PARES" Then
                de.cn.Execute "insert DetKardexPT values(" & varFolioKardex & ", " & varRen & " ,  " & varProducto & ", " & varPares & "," & varLote & ")"
            Else
                de.cn.Execute "insert DetKardexPTPORLOTES values(" & varFolioKardex & ", " & varRen & " ," & varLote & ",  " & varPares & " )"
            End If

        Next
    End With

    de.cn.CommitTrans
    varTrans = False
    MuestraDatos

    MsgBox "Nota de crédito cancelada correctamente", vbInformation, "Mensaje"
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
'    On Error GoTo error
'    Dim varTrans As Boolean
'    varTrans = False
'
'    Dim rs As ADODB.Recordset
'    Dim r As Double
'    Dim VarLote As Double
'    Dim varEstilo As String
'    Dim varCorrida As Integer
'    Dim varComb As Double
'    Dim varPares As Double
'    Dim varFolioKardex As Double
'    Dim varFormaES As String
'    Dim varRen As Integer
'    Dim varPU As Double
'    Dim varImporte As Double
'    Dim varAlmacen As Integer
'
'    If lblIndica <> "CONSULTA" Then MsgBox "No se encuentra en modo de CONSULTA", vbCritical, "Mensaje": Exit Sub
'    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": Exit Sub
'    If sprDet.MaxRows <= 0 Then MsgBox "No exite detalle de la devolución. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
'
'    Set rs = New ADODB.Recordset
'    De.cn.BeginTrans
'    varTrans = True
'
'    ' VALIDACIONES
'    rs.Open "select * from encNCCtes where folioNC = " & val(txtFolio), De.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        If rs!Estatus <> "A" Then MsgBox "Estatus diferente a activo. Cancelación no permitida", vbCritical, "Mensaje": De.cn.RollbackTrans: Exit Sub
'        If rs!monto <> rs!saldo Then MsgBox "Nota de crédito con movimientos. Cancelación no permitida", vbCritical, "Mensaje": De.cn.RollbackTrans: Exit Sub
'    Else
'        MsgBox "No existe folio con el número indicado", vbCritical, "Mensaje"
'        De.cn.RollbackTrans
'        Exit Sub
'    End If
'
'    ' Afecto el encabezado de NC
'    De.cn.Execute "Update encNCCtes set estatus = 'X', usuariocancel = '" & strUser & "', fecCancel = '" & FechaYHoraServidor & "' where folioNC = " & val(txtFolio)
'
'    If optPorPares Then varFormaES = "POR PARES" Else varFormaES = "POR LOTE"
'
'
'    ' recupero el folio siguiente del kardex de PT
'    If rs.State = 1 Then rs.Close
'    rs.Open "select isnull(max(folioKardexPT), 0) + 1 as FolioKardex from encKardexPT", De.cn, adOpenKeyset, adLockReadOnly
'    varFolioKardex = rs!foliokardex
'
'    ' isert encabezado de kardex
'    De.cn.Execute "insert encKArdexPT values(" & varFolioKardex & ", 52, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & Trim(txtReferencia) & "', '" & varFormaES & "', 'CANCELACION DE DEVOLUCION', '" & FechaServidor & "', '" & strUser & "', '" & FechaYHoraServidor & "')"
'
'    With sprDet
'        For r = 1 To .MaxRows
'            .Row = r
'
'            .Col = 1: varRen = val(.Text)
'            .Col = 2: VarLote = val(.Text)
'            .Col = 3: varEstilo = Trim(.Text)
'            .Col = 4: varCorrida = val(.Text)
'            .Col = 6: varComb = val(.Text)
'            .Col = 8: varPU = val(Format(.Text, "#0.00"))
'            .Col = 9: varPares = val(Format(.Text, "#0"))
'            .Col = 10: varImporte = val(Format(.Text, "#0"))
'
'            ' ACTUALIZAR INVENTARIO
'            If rs.State = 1 Then rs.Close
'            rs.Open "select * from inventariopt where almacen = " & varAlmacen & " and estilo = '" & varEstilo & "' and corrida = " & varCorrida & " and combinacion = " & varComb, De.cn, adOpenKeyset, adLockReadOnly
'            If rs.RecordCount > 0 Then
'                De.cn.Execute "update inventariopt set existencia = existencia + " & varPares & " where almacen = " & varAlmacen & " and estilo = '" & varEstilo & "' and corrida = " & varCorrida & " and combinacion = " & varComb
'            Else
'                De.cn.Execute "insert inventariopt values(" & varAlmacen & ", " & varEstilo & ", " & varCorrida & ", " & varComb & ", " & varPares & ")"
'            End If
'
'            ' AGREGO DETALLE DE KARDEX
'            De.cn.Execute "insert DetKardexPT values(" & varFolioKardex & ", " & varRen & " , " & VarLote & ", " & varEstilo & ", " & varCorrida & ", " & varComb & " , " & varPU & ", " & varPares & " , " & varImporte & ")"
'
'        Next
'    End With
'
'    De.cn.CommitTrans
'    varTrans = False
'
'    MsgBox "Nota de crédito cancelada correctamente", vbInformation, "Mensaje"
'    Exit Sub
'
'error:
'    If varTrans Then De.cn.RollbackTrans
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error

    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar devoluciones", vbCritical, "Mensaje": Exit Sub

    If MsgBox(" ¿  Desea generar una entrada al almacén  :  " & UCase(Trim(cboAlmacen.Text)) & "   ?", vbQuestion + vbYesNo + vbDefaultButton2, " ¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub

    If Val(Format(lblTotalCant)) <= 0 Then MsgBox "No hay pares capturados para la devolución", vbCritical, "Mensaje": Exit Sub
    If sprDet.MaxRows <= 0 Then MsgBox "No hay detalle para almacenar en la devolución", vbCritical, "Mensaje": Exit Sub
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub

    Dim rs As ADODB.Recordset
    Dim rsInvt As ADODB.Recordset
    Dim rsPrsProducidos As ADODB.Recordset

    Set rs = New ADODB.Recordset
    Set rsInvt = New ADODB.Recordset
    Set rsPrsProducidos = New ADODB.Recordset

    Dim varFolioNC As Double
    Dim varFolioKardexPT As Double
    Dim varCadenaNC As String
    Dim varCadenaK As String
    Dim varTrans As Boolean
    Dim varAlmacen As Integer
    Dim varProducto As Double
    'Dim varEstilo As String
    'Dim varCorrida As Integer
    'Dim varComb As Integer
    Dim varCantPrs As Integer
    Dim rsInv As ADODB.Recordset
    Dim varLote As Double
    Dim varFormaES As String
    Dim varTipoDoc As String
    Dim varPedidoFac
    Dim varClientePed
    Dim r As Integer

    Set rsInv = New ADODB.Recordset

    If optPorPares Then varFormaES = "POR PARES"
    If optPorLote Then varFormaES = "POR LOTE"
    If optA Then varTipoDoc = "A"
    If optB Then varTipoDoc = "B"



    de.cn.BeginTrans
    varTrans = True

    ' busco el folio siquiente de las NC
    rs.Open "select isnull(max(folioNC), 0) + 1 as folioNC from encNCCtes", de.cn, adOpenKeyset, adLockReadOnly
    varFolioNC = rs!FolioNC
    rs.Close
    
    
    
    ' busco el folio del kardex e inserto encabezados
    If optPorPares Then
        rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardexPT from enckardexpt", de.cn, adOpenKeyset, adLockReadOnly
        varFolioKardexPT = rs!Foliokardexpt
        de.cn.Execute "insert enckardexpt values(" & varFolioKardexPT & ", 2, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & Trim(txtReferencia) & "', '" & Trim(txtObservaciones) & "', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
    Else
        rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardexPT from enckardexptporlotes", de.cn, adOpenKeyset, adLockReadOnly
        varFolioKardexPT = rs!Foliokardexpt
        de.cn.Execute "insert enckardexptporlotes values(" & varFolioKardexPT & ", 3, " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", '" & Trim(txtReferencia) & "', '" & Trim(txtObservaciones) & "', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "',0,0,0,0)"
    End If
    
    de.cn.Execute "insert encNCctes values(" & varFolioNC & ", " & Val(txtCliente) & ", " & Val(txtRazonSocial) & ",  '" & FechaServidor & "', " & Val(Format(lblSubTotal, "#0.00")) & ", " & Val(Format(txtTasaIVA, "#0.00")) & ", " & Val(Format(lblIVA, "#0.00")) & ", " & Val(Format(lblTotalImporte, "#0.00")) & ", " & Val(Format(lblTotalImporte, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", 'A', '" & varTipoDoc & "', '" & varFormaES & "', '" & Trim(txtReferencia) & "', " & varFolioKardexPT & ", 0, '" & Trim(txtObservaciones) & "', 'Devolución de cliente', 'DEVOLUCION', '" & varUsuario & "', '" & FechaYHoraServidor & "', 0, '20010101')"


    ' inserto detalles
    With sprDet
        For r = 1 To .MaxRows
            .Row = r

            varCadenaNC = varFolioNC & ", " & r & ", ''"     ' folio y número de renglón
            varCadenaK = varFolioKardexPT & ", " & r

            .Col = 2:   ' lote
                varLote = Val(.Text)
                If optPorLote Then varCadenaK = varCadenaK & ", " & Val(.Text)
                varCadenaNC = varCadenaNC & ", " & Val(.Text)
            .Col = 3:   ' Producto
                varCadenaNC = varCadenaNC & ", " & Val(.Text)
                If optPorPares Then varCadenaK = varCadenaK & ", " & Val(.Text)
                varProducto = Trim(.Text)
'            .Col = 4:   ' corrida
'                varCadenaNC = varCadenaNC & ", " & Val(.Text)
'                varCadenaK = varCadenaK & ", " & Val(.Text)
'                varCorrida = Val(.Text)
'            .Col = 6:   ' combinación
'                varCadenaNC = varCadenaNC & ", " & Val(.Text)
'                varCadenaK = varCadenaK & ", " & Val(.Text)
'                varComb = Val(.Text)
'            .Col = 8:   ' PU
'                varCadenaNC = varCadenaNC & ", '', " & Val(Format(.Text, "#0.00"))
'                varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0.00"))
            .Col = 9:   ' PU
                varCadenaNC = varCadenaNC & ", " & Val(Format(.Text, "#0.00"))
                'varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0"))

            .Col = 10:  ' Cantidad
                varCadenaNC = varCadenaNC & ", " & Val(Format(.Text, "#0.00"))
                varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0.00"))
                varCantPrs = Val(Format(.Text, "#0"))
            .Col = 11:  ' IVA
                varCadenaNC = varCadenaNC & ", " & Val(Format(.Text, "#0.00"))
                
            .Col = 12:  ' Importe
                varCadenaNC = varCadenaNC & ", " & Val(Format(.Text, "#0.00"))
'                varCadenaK = varCadenaK & ", " & val(Format(.Text, "#0.00"))
            .Col = 14:  ' tipo factura
                varCadenaNC = varCadenaNC & ", '" & Trim(.Text) & "'"
            .Col = 15:  ' serie
                varCadenaNC = varCadenaNC & ", '" & Trim(.Text) & "'"
            .Col = 16:  ' NumFactura
                varCadenaNC = varCadenaNC & ", " & Val(.Text)
            .Col = 17:  ' RenFAc
                varCadenaNC = varCadenaNC & ", " & Val(.Text)
            .Col = 18:  ' PedidoFAc
                varCadenaNC = varCadenaNC & ", " & Val(.Text)
                varPedidoFac = 0
                varPedidoFac = Val(.Text)
                If varPedidoFac = 0 And optPorLote Then MsgBox "El pedido de la factura  no es valido", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            de.cn.Execute "insert detncctes values(" & varCadenaNC & ")"

            ' REGRESO LA EXISTENCIA AL LOTE O AL ALMACÈN DE PARES SUELTOS, SEGÙN SEA EL CASO
            If optPorLote Then
                de.cn.Execute "insert detkardexptporlotes values(" & varCadenaK & ")"
                
                ' recupero la existencia del lote en el inventario. No considero  los almacenes pq tengo que contar la existencia en todos los almacenes en los que exista el lote
                If rsInvt.State = 1 Then rsInvt.Close
                
                'aqui voy a cambiar para buscar la existencia del lote segun pedido del cliente
                'aqui tengo que buscar de que cliente es ese lote a traves del pedido para saber de donde descontar
                Dim rsBusCliPed As ADODB.Recordset
                Set rsBusCliPed = New ADODB.Recordset
                rsBusCliPed.Open "Select cliente from vwLotesxPedido where lote= " & varLote & " and pedido = " & varPedidoFac & " ", de.cn, adOpenKeyset, adLockReadOnly
                If rsBusCliPed.RecordCount = 0 Then
                    MsgBox "No se localiza el cliente del pedido indicado. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    
                Else
                    varClientePed = rsBusCliPed!cliente
                End If
                rsBusCliPed.Close
                If varClientePed = 0 Then MsgBox "El Cliente del pedido " & varPedidoFac & " no es valido ", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub

                
                
                
                rsInvt.Open "select sum(existencia) as existencia from InventarioPTPorLotes where  lote = " & varLote & " and cvecliente = " & varClientePed, de.cn, adOpenKeyset, adLockReadOnly

                ' busco el lote en el detalle del pedido para ver de cuantos pares era originalmente
                If rsPrsProducidos.State = 1 Then rsPrsProducidos.Close
                rsPrsProducidos.Open "select isnull(sum(TotPrsProgramados), 0) as ParesProgramados from lotes where lote = " & varLote & " and pedido =" & varPedidoFac, de.cn, adOpenKeyset, adLockReadOnly
                If rsPrsProducidos.RecordCount <= 0 Then
                    MsgBox "error al localiza el lote  :   " & varLote & "   en los pedido para validar sus pares. Proceso cancelado.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                
                '   valido que no se de ingreso a mas pares que con los que se creó el lote
                If rsInvt.RecordCount > 0 Then
                    If varCantPrs + rsInvt!Existencia > rsPrsProducidos!ParesProgramados Then
                        MsgBox "La existencia del lote   :   " & varLote & "    mas la cantidad a devolver, sobrepasa la cantidad original del lote. Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                Else
                    MsgBox "No se localiza lote  :    " & varLote & "    en el inventario para validar existencias. Proceso cancelado", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                
                If rsInvt.State = 1 Then rsInvt.Close
                rsInvt.Open "Select * from InventarioPTPorLotes where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and lote = " & varLote & " and cveCliente= " & varClientePed, de.cn, adOpenKeyset, adLockReadOnly
                If rsInvt.RecordCount > 0 Then
                    de.cn.Execute "update inventarioptporlotes set existencia = existencia + " & varCantPrs & " where lote  = " & varLote & " and almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & "  and cveCliente= " & varClientePed
                Else
                    de.cn.Execute "insert inventarioptporlotes values(" & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", " & varLote & ", " & varCantPrs & ", " & varClientePed & ")"
                End If
            Else    ' cuando es devolución por pares
                varCadenaK = varCadenaK + ",0"
                de.cn.Execute "insert detkardexpt values(" & varCadenaK & ")"
                
                ' inserto o actualizo el inventario
                If rsInv.State = 1 Then rsInv.Close
                rsInv.Open "select * from inventarioPT where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and producto = " & varProducto, de.cn, adOpenKeyset, adLockReadOnly
                If rsInv.RecordCount > 0 Then   ' si ya existe el producto en el inventario
                    de.cn.Execute "update inventariopt set existencia = existencia + " & varCantPrs & " where almacen = " & cboAlmacen.ItemData(cboAlmacen.ListIndex) & " and producto = " & varProducto
                Else    ' si no existe el producto en el inventario
                    de.cn.Execute "Insert into inventariopt values (" & cboAlmacen.ItemData(cboAlmacen.ListIndex) & ", " & varProducto & ", " & varCantPrs & ")"
                End If
            End If
        Next
    End With

    de.cn.CommitTrans
    varTrans = False
    txtFolio = varFolioNC
    MuestraDatos
    rsNavega.Requery
    rsNavega.MoveLast
    btnImprimir_Click
    MsgBox "Datos almacenados correctamente", vbInformation, "Mensaje": Exit Sub
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    If Trim(txtFolio) = "" Then MsgBox "Induque el folio", vbCritical, "Mensaje"

    With arNotaCreditoCte
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select e.TipoDoc, e.FolioNC, c.cveCliente, c.Cliente, rz.cverazonsocial, rz.razonsocial, CONVERT ( VARCHAR (10), e.fecha, 103 ) as fecha, e.subtotal, e.tasaiva, e.monto, e.estatus, e.referencia, e.observaciones, e.OrigenNC, d.renglon, d.lote, p.estilo, p.cvecorrida, p.Corrida, p.cveCombinacion, 'L. ' + convert(varchar(12), d.lote) + ' - ' + p.estilo + '    ' + p.corrida + '    '   + p.Combinacion  as Concepto, d.precio, d.cantidad, d.importe, d.iva, e.Iva as TotIVA  " & _
            "from encNCCtes e " & _
            "inner join detNCCtes d on e.FolioNC = d.FolioNC " & _
            "inner join clientes c on e.cliente = c.cveCliente " & _
            "inner join razonessociales rz on e.cliente = rz.cliente and e.razonsocial = rz.cverazonsocial " & _
            "inner join vwProductos P on d.Producto = P.cveProducto " & _
            "where e.FolioNC = " & Val(txtFolio)

'        rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
'        .lblPorcentajeIva = rs!iva
'        rs.Close
        'rs.Open " select TipoDoc, iva, totaliva from encNCCtes where FolioNC = " & val(txtFolio), De.cn, adOpenKeyset, adLockReadOnly

        'rs.Open "select * from encNCCtes where where FolioNC = " & val(txtFolio), De.cn, adOpenKeyset, adLockReadOnly
'        rs.Open "select  (sum(importe) + isnull(sum(iva),0)) as totaliva, sum(iva) as sumaiva From detNCCtes " & _
'        "where FolioNC = " & Val(txtFolio) & "" & _
'        "group by FolioNC ", de.cn, adOpenKeyset, adLockReadOnly

        '.lblTotalImporte = Format(rs!totaliva, "#,##0.00")
        '.lblIVA = Format(rs!sumaiva, "#,##0.00")

        .lblFecImpresa = FechaYHoraNormalServidor
        .PageSettings.LeftMargin = 700
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 600
        .PageSettings.BottomMargin = 200
        .PageSettings.PaperSize = 1
        '.lblImpConLetra = UCase(EnLetras(val(Format(.adoDatos.Recordset!monto, "#0.00")), "PESOS"))
        '.lblImpConLetra = EnLetras(.adoDatos.Recordset!monto, "PESOS")
        'MsgBox .adoDatos.Recordset!monto
'
'        If rs!TipoDoc = "A" Then
'            .lblImpConLetra = UCase(EnLetras(.adoDatos.Recordset!totaliva, "PESOS"))
'        Else
'            .lblImpConLetra = UCase(EnLetras(.adoDatos.Recordset!monto, "PESOS"))
'        End If
        .lblImpConLetra = UCase(EnLetras(.adoDatos.Recordset!monto, "PESOS"))
        .Show

    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtFolio = ""
    sprNotas.MaxRows = 0
    sprDet.MaxRows = 0
    txtLote = ""
    limpiaObjetos
    lblIndica = "NUEVO"
    lblEstatus = "ACTIVA"
    txtCliente.SetFocus
    optB.Enabled = True
    optA.Enabled = True
    optB.Value = True
    txtTasaIVA.Enabled = True
    cboAlmacen.Enabled = True
    cboMonedas.Enabled = True
    lblestatus2 = ""
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .RecordCount > 0 Then
            .MoveFirst
            txtFolio = !FolioNC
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
            txtFolio = !FolioNC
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

            txtFolio = !FolioNC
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
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
End Sub

Private Sub cboMonedas_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
End Sub

Private Sub Form_Load()
    On Error GoTo error
    sprDet.MaxRows = 0
    lblIndica = "NUEVO"
    lblEstatus = "ACTIVA"
    LlenaAlmacenes
    LlenaMonedas

    Set rsNavega = New ADODB.Recordset
    rsNavega.Open "select folionc from encNCCtes order by folionc", de.cn, adOpenKeyset, adLockReadOnly
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub Form_Resize()
    sprDet.Width = Me.Width - 800
End Sub

Private Sub optA_Click()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    fraTasaIVA.Width = 3195
    lblTasaIVA.Visible = True
    txtTasaIVA.Visible = True
    txtTasaIVA = ""
    
    rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        'varIVA = rs!Iva / 100
        'lblParametroIva = rs!Iva
        txtTasaIVA = rs!iva
    Else
        MsgBox "No existen datos de la empresa para recuperar el IVA. Verifíquelo", vbCritical, "Mensaje"
        txtTasaIVA = "0"
        Exit Sub
    End If
End Sub

Private Sub optB_Click()
    txtTasaIVA.Visible = False
    lblTasaIVA.Visible = False
    fraTasaIVA.Width = 2145
End Sub

Private Sub optPorLote_Click()
    txtProducto = ""
    txtPU = ""
    txtCant = ""
    lblLote.Visible = True
    txtLote.Visible = True
    txtLote = ""
    sprNotas.MaxRows = 0
    Frame2.Enabled = True
    Frame1.Enabled = False
    sprDet.MaxRows = 0
    
    txtLote.SetFocus
End Sub

Private Sub optPorPares_Click()
    lblLote.Visible = False
    txtLote.Visible = False
    txtLote = ""
    txtProducto = ""
    txtPU = ""
    txtCant = ""
    sprNotas.MaxRows = 0
    Frame1.Enabled = True
    Frame2.Enabled = False
    sprDet.MaxRows = 0
    txtProducto.SetFocus
End Sub

Private Sub sprDet_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
If Col = 13 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub

        sprDet.DeleteRows Row, 1
        sprDet.MaxRows = sprDet.MaxRows - 1

        SumaTotales
        txtProducto.SetFocus
    End If
End Sub

Private Sub sprNotas_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
If Col = 11 Then
 On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varTasaIVA As Double
    Dim varImporte As Double
    Dim r As Double
    
    If optPorLote Then If Val(txtLote) = 0 Then MsgBox "Indique un lote válido", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
    If Trim(txtProducto) = "" Then MsgBox "Indique el producto", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    'If Trim(txtCant) = "" Or Val(Format(txtCant, "#0")) = 0 Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCant.SetFocus: Exit Sub

    'CalculaImporteRen
    
    If optA Then varTasaIVA = Val(Format(txtTasaIVA, "#0.00")) / 100 Else varTasaIVA = 0
    
    If optPorLote Then
        Dim varLote, varTipo, varSerie, VarNumFac, VarRenFac, varPedidoFac, VarPrsDisp, VarCantDev, VarPrecioV
        sprNotas.Row = Row
        sprNotas.Col = 1
        varLote = sprNotas.Text
        sprNotas.Col = 2
        varTipo = sprNotas.Text
        sprNotas.Col = 3
        varSerie = sprNotas.Text
        sprNotas.Col = 4
        VarNumFac = sprNotas.Text
        sprNotas.Col = 6
        VarRenFac = sprNotas.Text
        sprNotas.Col = 7
        varPedidoFac = sprNotas.Text
        sprNotas.Col = 8
        VarPrsDisp = sprNotas.Text
        sprNotas.Col = 9
        VarCantDev = sprNotas.Text
        sprNotas.Col = 10
        VarPrecioV = sprNotas.Text
        If VarPrecioV = 0 Or Trim(VarPrecioV) = "" Then MsgBox "Debe agregar un precio.", vbCritical, "Mensaje": Exit Sub
        If VarCantDev = 0 Or Trim(VarCantDev) = "" Then MsgBox "Debe agregar una cantidad.", vbCritical, "Mensaje": Exit Sub
        'voy a checar que ya no este en el grid
        With sprDet
             Dim varDLote, varDTipo, varDSerie, varDNumFac, varDRenFac, varDPedidoFAc
            If .MaxRows > 0 Then
                
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 2
                    varDLote = .Text
                    .Col = 14
                    varDTipo = .Text
                    .Col = 15
                    varDSerie = .Text
                    .Col = 16
                    varDNumFac = .Text
                    .Col = 17
                    varDRenFac = .Text
                    .Col = 18
                    varDPedidoFAc = .Text
                    
                    If varLote = varDLote And varTipo = varDTipo And varSerie = varDSerie And VarNumFac = varDNumFac And VarRenFac = varDRenFac And varPedidoFac = varDPedidoFAc Then MsgBox "Lote ya agregado con anterioridad a la devolución", vbCritical, "Mensaje":  Exit Sub
                    
                Next
            End If
        End With
        If CDbl(VarCantDev) > CDbl(VarPrsDisp) Then MsgBox "Los pares de la devolucion es mayor a la cantidad disponible. ", vbCritical, "Mensaje":  Exit Sub
        
        
        rs.Open "select l.Lote, isnull(i.existencia, 0)  as Existencia, isnull(sum(l.totprsprogramados), 0) as PrsProgramados " & _
            "from lotes l " & _
            "left join InventarioPTPorLotes i on l.lote = i.lote " & _
            "Where l.Lote = " & Val(txtLote) & _
            "group by l.Lote,i.existencia", de.cn, adOpenKeyset, adLockReadOnly
          'esta validacion la dejare por si las dudas
          
        If rs.RecordCount > 0 Then
            If rs!Existencia + CInt(VarCantDev) > rs!PrsProgramados Then
                MsgBox "La existencia del lote mas la cantidad a devolver, sobrepasa la cantidad de pares programada en el lote", vbCritical, "Mensaje"
                Exit Sub
            End If
        Else
            MsgBox "No se localiza lote con este número", vbCritical, "Mensaje"
            Exit Sub
        End If
    End If

    With sprDet
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows

        .Col = 2
        .Text = Trim(varLote)
        .Col = 3: .Text = txtProducto
        .Col = 4: .Text = Trim(lblEstilo)
        .Col = 5: .Text = Trim(lblCorrida)
        .Col = 6: .Text = Trim(lblComb)
        .Col = 7: .Text = Trim(lblMarca)
        .Col = 8: .Text = Trim(lblCliente)
        .Col = 9: .Text = Str(VarPrecioV)
        .Col = 10: .Text = Trim(VarCantDev)
        .Col = 11: .Text = Format(Val(Format(VarPrecioV * VarCantDev, "#0.00")) * varTasaIVA, "#,##0.00")
        .Col = 12: .Text = Trim(VarPrecioV * VarCantDev)
        .Col = 14: .Text = varTipo
        .Col = 15: .Text = varSerie
        .Col = 16: .Text = VarNumFac
        .Col = 17: .Text = VarRenFac
        .Col = 18: .Text = varPedidoFac

    End With

    SumaTotales

    'txtLote = ""
    'sprNotas.MaxRows = 0

    optA.Enabled = False
    optB.Enabled = False
    txtTasaIVA.Enabled = False
    
    txtCant = ""
    sprNotas.SetFocus
    sprNotas.Col = 13
    sprNotas.SetActiveCell 13, Row
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"


End If

End Sub

Private Sub txtCant_Change()
    CalculaImporteRen
End Sub

Private Sub txtCant_GotFocus()
    SeleccionaTexto txtCant
End Sub

Private Sub txtCant_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then Exit Sub
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    sprNotas.MaxRows = 0
    sprDet.MaxRows = 0
    txtLote = ""
    txtProducto = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error

    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub

    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
            lblCliente = varDescAyuda
            txtRazonSocial.SetFocus
            Exit Sub
        End If
        txtCliente_Validate True

        Exit Sub
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from clientes where cvecliente = '" & Trim(txtCliente) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
        txtRazonSocial.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
    'If Trim(txtFolio) = "" Then txtCliente.SetFocus: Exit Sub

    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtFolio) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find "Folionc = " & Val(txtFolio)
            End If
            txtFolio_Validate True
        Else
        limpiaObjetos
        txtCliente.SetFocus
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
    If Trim(txtFolio) = "" Then
        limpiaObjetos
        Exit Sub
    End If

    MuestraDatos
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtLote_Change()
    txtProducto = ""
    txtPU = ""
    txtCant = ""
    sprNotas.MaxRows = 0
End Sub

Private Sub txtLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLote_Validate True

    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtLote_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim VarBloqueo As Boolean
    sprNotas.MaxRows = 0
    If Trim(txtLote) = "" Then Exit Sub
    If txtCliente = "" Then
        MsgBox "Necesita capturar un cliente", vbInformation, "Error"
        Exit Sub
    End If
    
    Dim rsUs As ADODB.Recordset
    Set rsUs = New ADODB.Recordset
    rsUs.Open "Select modificaprecio from usuarios where cveusuario= " & varUsuario & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rsUs!modificaprecio <> 1 Then
        VarBloqueo = True
    Else
         VarBloqueo = False
    End If
    rsUs.Close
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    ' verifico que el lote tenga pares vendido, de no ser asi, no se debe permitir una devoluciòn a ese lote, ya que no es lógico que se le haga una devolución cuan aún no se vende
    rs.Open "select e.tipo, e.serie,e.numfactura,d.renglon,d.pedido, e.cliente as clifac, p.cveproducto, p.estilo, p.corrida,d.precio, p.combinacion,p.marca, p.cliente, d.lote, d.cantidad as PrsVendidos, " & _
        " (select isnull(sum(cantidad),0) as cantNC from DetNCCtes dnc  " & _
        "inner join EncNCCtes enc on dnc.FolioNC =enc.FolioNC " & _
        "where enc.Estatus<>'X' and dnc.Lote=" & txtLote & " and dnc.TipoFac=e.tipo and dnc.SerieFac=e.serie and dnc.NumFac=e.numfactura  and dnc.renglonFAc=d.renglon and dnc.pedidofac=d.pedido ) as CNc " & _
        "from detfacturas d " & _
        "inner join vwProductos p on d.Producto = p.cveProducto " & _
        "inner join encfacturas e on d.tipo = e.tipo and d.serie = e.serie and d.numfactura = e.numfactura " & _
        "where e.estatus = 'A' and d.lote = " & Val(txtLote) & " AND e.cliente=" & Trim(txtCliente) & " " & _
        " order  by e.tipo, e.serie,e.numfactura", de.cn, adOpenKeyset, adLockReadOnly
      
    If rs.RecordCount <= 0 Then MsgBox "Lote no tiene pares vendidos del cliente seleccionado, por lo que no se permite su devolución. ", vbCritical, "Mensaje": txtLote = "": Exit Sub
    
'    rs.Open "select p.cveproducto, p.estilo, p.corrida, p.Combinacion, p.marca, p.cliente " & _
'        "from lotes l " & _
'        "inner join detpedidos d on  l.pedido = d.pedido and l.renpedido = d.renglon " & _
'        "inner join vwProductos p on d.Producto = p.cveProducto " & _
'        "where l.Lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        'si si lo encuetra checa el cliente
        'If CInt(txtCliente) <> rs!clifac Then
            'MsgBox "El lote se vendio al cliente con clave:  " & rs!clifac & ", por lo que no se permite su devolución. ", vbCritical, "Mensaje": txtLote = "": Exit Sub
        'End If
        
        txtProducto = rs!Cveproducto
        lblEstilo = rs!Estilo
        lblCorrida = rs!Corrida
        lblComb = rs!Combinacion
        lblMarca = rs!marca
        lblCliente = rs!cliente
        'llena grid con las notas
        
        sprNotas.MaxRows = rs.RecordCount
        Dim r
        For r = 1 To rs.RecordCount
            sprNotas.Row = r
            sprNotas.Col = 1
            sprNotas.Text = Trim(txtLote)
            sprNotas.Col = 2
            sprNotas.Text = rs!tipo
            sprNotas.Col = 3
            sprNotas.Text = rs!serie
            sprNotas.Col = 4
            sprNotas.Text = rs!numfactura
            sprNotas.Col = 5
            sprNotas.Text = rs!prsvendidos
            sprNotas.Col = 6
            sprNotas.Text = rs!renglon
            sprNotas.Col = 7
            sprNotas.Text = rs!pedido
            sprNotas.Col = 8
            sprNotas.Text = Str(rs!prsvendidos - rs!cnc)
            sprNotas.Col = 10
            sprNotas.Text = CDbl(rs!Precio)
            sprNotas.Lock = VarBloqueo
            rs.MoveNext
        
        Next r
    Else
        MsgBox "No existen registros con este número de lote", vbCritical, "Mensae": Exit Sub
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then If optPorPares Then txtProducto.SetFocus
End Sub

Private Sub txtProducto_Change()
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar devoluciones", vbCritical, "Mensaje": Exit Sub
    If optPorLote Then MsgBox "Eligió el ingreso por lotes. No se permite ingresar productos", vbCritical, "Mensaje": KeyAscii = 0: txtLote.SetFocus: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            frmAyudaProductos.Show 1
            txtProducto = varProductoAyuda
        End If

        txtProducto_Validate True
        txtPU.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii

End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    If Trim(txtProducto) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from vwproductos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProducto = rs!Cveproducto
        lblEstilo = rs!Estilo
        lblCorrida = rs!Corrida
        lblComb = rs!Combinacion
        lblMarca = rs!marca
        lblClienteProd = rs!cliente
    Else
        MsgBox "No existe producto con la clave indicada", vbCritical, "Mensaje"
        txtProducto = ""
    End If
End Sub

Private Sub txtPU_Change()
    CalculaImporteRen
End Sub

Private Sub txtPU_GotFocus()
    SeleccionaTexto txtPU
End Sub

Private Sub txtPU_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then Exit Sub
    If KeyAscii = 13 Then txtCant.SetFocus: Exit Sub

    ValidaSoloNumero KeyAscii
    ValidaDoblePunto Trim(txtPU), KeyAscii
End Sub

Private Sub txtRazonSocial_Change()
    lblRazonSocial = ""
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub

    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
            varAyudaCatalogo = "RazonSocial"
            varAyudaFiltro = txtCliente
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If

        txtRazonSocial_Validate True
        txtReferencia.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtRazonSocial_Validate(Cancel As Boolean)
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from razonessociales where cliente = " & Val(txtCliente) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        lblRazonSocial = rs!RazonSocial
        txtReferencia.SetFocus
    Else
        MsgBox "No existe razón social con la clave indicada", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
End Sub


Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtObservaciones.SetFocus: Exit Sub
End Sub

Private Sub txtTasaIVA_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtCliente.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtTasaIVA, KeyAscii
End Sub
