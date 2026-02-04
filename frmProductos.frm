VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmProductos 
   BackColor       =   &H00BF6624&
   Caption         =   "Catálogo de productos"
   ClientHeight    =   10590
   ClientLeft      =   60
   ClientTop       =   420
   ClientWidth     =   15990
   LinkTopic       =   "Form1"
   ScaleHeight     =   10590
   ScaleWidth      =   15990
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnMuestraFicha 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ficha"
      Height          =   735
      Left            =   5120
      Picture         =   "frmProductos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   77
      Top             =   10
      Width           =   735
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Etiqueta NOM"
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
      Height          =   2040
      Left            =   8700
      TabIndex        =   68
      Top             =   8250
      Width           =   6765
      Begin VB.TextBox TxtCiceg 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   20
         TabIndex        =   84
         Top             =   1125
         Width           =   2265
      End
      Begin VB.TextBox txtRS 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   100
         TabIndex        =   82
         Top             =   1575
         Width           =   5715
      End
      Begin VB.TextBox txtNOMRFC 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   3900
         MaxLength       =   20
         TabIndex        =   76
         Top             =   675
         Width           =   2265
      End
      Begin VB.TextBox txtNOMSuela 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   20
         TabIndex        =   74
         Top             =   675
         Width           =   2265
      End
      Begin VB.TextBox txtNOMForro 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   3900
         MaxLength       =   20
         TabIndex        =   73
         Top             =   225
         Width           =   2265
      End
      Begin VB.TextBox txtNOMCorte 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   20
         TabIndex        =   72
         Top             =   225
         Width           =   2265
      End
      Begin VB.Label Label25 
         BackStyle       =   0  'Transparent
         Caption         =   "CICEG:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   225
         TabIndex        =   85
         Top             =   1200
         Width           =   585
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "R.S."
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   225
         TabIndex        =   83
         Top             =   1650
         Width           =   660
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "RFC:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   3300
         TabIndex        =   75
         Top             =   750
         Width           =   660
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Corte:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   225
         TabIndex        =   71
         Top             =   300
         Width           =   585
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Suela:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   225
         TabIndex        =   70
         Top             =   750
         Width           =   660
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Forro:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   3300
         TabIndex        =   69
         Top             =   300
         Width           =   585
      End
   End
   Begin VB.CommandButton btnFichaTecnicaxx 
      BackColor       =   &H00FFFFFF&
      Height          =   465
      Left            =   12450
      Picture         =   "frmProductos.frx":0650
      Style           =   1  'Graphical
      TabIndex        =   65
      Top             =   75
      Visible         =   0   'False
      Width           =   555
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Estatus"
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
      Left            =   4050
      TabIndex        =   59
      Top             =   8250
      Width           =   4365
      Begin VB.CheckBox chkDescontinuado 
         BackColor       =   &H00BF6624&
         Caption         =   "Descontinuado"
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
         Height          =   315
         Left            =   225
         TabIndex        =   60
         Top             =   300
         Width           =   1815
      End
      Begin VB.Label lblConsRevisados 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   2025
         TabIndex        =   64
         Top             =   750
         Width           =   2250
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Consumos revisados:"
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
         Height          =   225
         Left            =   225
         TabIndex        =   63
         Top             =   750
         Width           =   1860
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Consumos liberados:"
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
         Height          =   225
         Left            =   225
         TabIndex        =   62
         Top             =   1050
         Width           =   1785
      End
      Begin VB.Label lblConsLiberados 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   2025
         TabIndex        =   61
         Top             =   1050
         Width           =   2300
      End
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2445
      MaskColor       =   &H80000013&
      Picture         =   "frmProductos.frx":0F1A
      Style           =   1  'Graphical
      TabIndex        =   58
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   150
      Picture         =   "frmProductos.frx":17E4
      Style           =   1  'Graphical
      TabIndex        =   57
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   915
      Picture         =   "frmProductos.frx":20AE
      Style           =   1  'Graphical
      TabIndex        =   56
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
      Picture         =   "frmProductos.frx":2978
      Style           =   1  'Graphical
      TabIndex        =   55
      Top             =   8550
      Width           =   760
   End
   Begin VB.CommandButton btnComplementos 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Complementos"
      CausesValidation=   0   'False
      DragIcon        =   "frmProductos.frx":3242
      Height          =   735
      Left            =   9750
      MaskColor       =   &H8000000D&
      Picture         =   "frmProductos.frx":3B0C
      Style           =   1  'Graphical
      TabIndex        =   54
      ToolTipText     =   "Imprimir"
      Top             =   0
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Foto"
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
      Height          =   3840
      Left            =   7350
      TabIndex        =   46
      Top             =   4275
      Width           =   7740
      Begin VB.TextBox txtRutaBoceto 
         Height          =   320
         Left            =   750
         MaxLength       =   1000
         TabIndex        =   79
         Top             =   1350
         Width           =   6090
      End
      Begin VB.CommandButton btnBoceto 
         BackColor       =   &H00FFFFFF&
         Height          =   540
         Left            =   6975
         Picture         =   "frmProductos.frx":43D6
         Style           =   1  'Graphical
         TabIndex        =   78
         Top             =   1200
         Width           =   555
      End
      Begin VB.CommandButton btnFichaTecnica 
         BackColor       =   &H00FFFFFF&
         Height          =   540
         Left            =   6975
         Picture         =   "frmProductos.frx":4CA0
         Style           =   1  'Graphical
         TabIndex        =   66
         Top             =   150
         Width           =   555
      End
      Begin VB.TextBox txtRutaFicha 
         Height          =   320
         Left            =   600
         MaxLength       =   1000
         TabIndex        =   52
         Top             =   300
         Width           =   6240
      End
      Begin VB.CommandButton btnFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   540
         Left            =   6975
         Picture         =   "frmProductos.frx":52F0
         Style           =   1  'Graphical
         TabIndex        =   51
         Top             =   675
         Width           =   555
      End
      Begin VB.TextBox txtRutaFoto 
         Height          =   320
         Left            =   525
         MaxLength       =   1000
         TabIndex        =   47
         Top             =   825
         Width           =   6315
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "Boceto:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   80
         Top             =   1425
         Width           =   630
      End
      Begin VB.Image imgBoceto 
         BorderStyle     =   1  'Fixed Single
         Height          =   1995
         Left            =   3900
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   3705
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Ficha:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   53
         Top             =   375
         Width           =   510
      End
      Begin VB.Image imgFoto 
         BorderStyle     =   1  'Fixed Single
         Height          =   1995
         Left            =   150
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   3705
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1425
         TabIndex        =   50
         Top             =   600
         Width           =   5160
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Foto:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   49
         Top             =   900
         Width           =   510
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1500
         TabIndex        =   48
         Top             =   1200
         Width           =   4785
      End
   End
   Begin VB.CommandButton btnCopiar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Copiar"
      Height          =   735
      Left            =   740
      Picture         =   "frmProductos.frx":5BBA
      Style           =   1  'Graphical
      TabIndex        =   45
      Top             =   10
      Width           =   735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Datos Adicionales"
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
      TabIndex        =   41
      Top             =   4125
      Width           =   6990
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   900
         MaxLength       =   8
         TabIndex        =   5
         Top             =   225
         Width           =   1140
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   690
         Left            =   1500
         MultiLine       =   -1  'True
         TabIndex        =   6
         Top             =   600
         Width           =   4740
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Cliente:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   44
         Top             =   270
         Width           =   735
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   43
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lblCliente 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   2100
         TabIndex        =   42
         Top             =   300
         Width           =   4635
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Componentes principales"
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
      Height          =   2640
      Left            =   150
      TabIndex        =   28
      Top             =   1425
      Width           =   7065
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   8
         TabIndex        =   0
         Top             =   300
         Width           =   990
      End
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   900
         MaxLength       =   4
         TabIndex        =   1
         Top             =   675
         Width           =   690
      End
      Begin VB.TextBox txtCombinacion 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1275
         TabIndex        =   2
         Top             =   1050
         Width           =   990
      End
      Begin VB.TextBox txtMarca 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   4
         TabIndex        =   3
         Top             =   1425
         Width           =   690
      End
      Begin VB.TextBox txtHorma 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   825
         MaxLength       =   4
         TabIndex        =   4
         Top             =   1800
         Width           =   765
      End
      Begin VB.Label lblcveSuela 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   825
         TabIndex        =   67
         Top             =   2250
         Width           =   735
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   40
         Top             =   345
         Width           =   585
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   39
         Top             =   720
         Width           =   810
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Combinación:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   38
         Top             =   1095
         Width           =   1185
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   37
         Top             =   1470
         Width           =   660
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Horma:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   36
         Top             =   1845
         Width           =   660
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1950
         TabIndex        =   35
         Top             =   375
         Width           =   2085
      End
      Begin VB.Label lblCorrida 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1800
         TabIndex        =   34
         Top             =   750
         Width           =   1260
      End
      Begin VB.Label lblCombinacion 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   2325
         TabIndex        =   33
         Top             =   1125
         Width           =   4485
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1650
         TabIndex        =   32
         Top             =   1500
         Width           =   2910
      End
      Begin VB.Label lblHorma 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1650
         TabIndex        =   31
         Top             =   1875
         Width           =   2985
      End
      Begin VB.Label lblSuela 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1650
         TabIndex        =   30
         Top             =   2250
         Width           =   3960
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Suela:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   29
         Top             =   2220
         Width           =   660
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Datos SAT"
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
      Height          =   2190
      Left            =   150
      TabIndex        =   21
      Top             =   5625
      Width           =   6990
      Begin VB.CommandButton Command1 
         Caption         =   "Establecer como predeterminadas"
         Height          =   465
         Left            =   4800
         TabIndex        =   81
         Top             =   825
         Width           =   1440
      End
      Begin VB.TextBox txtUnidadSAT 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   150
         MaxLength       =   20
         TabIndex        =   9
         Top             =   1725
         Width           =   1215
      End
      Begin VB.TextBox txtProdSATEspecifica 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   150
         MaxLength       =   20
         TabIndex        =   8
         Top             =   1125
         Width           =   1290
      End
      Begin VB.TextBox txtProdSATGeneral 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   150
         MaxLength       =   20
         TabIndex        =   7
         Top             =   525
         Width           =   1290
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Unidad  SAT:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   27
         Top             =   1500
         Width           =   735
      End
      Begin VB.Label lblUnidadSAT 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1425
         TabIndex        =   26
         Top             =   1800
         Width           =   2460
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Clave producto SAT específica:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   25
         Top             =   900
         Width           =   2835
      End
      Begin VB.Label lblProdSATEspecifica 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1500
         TabIndex        =   24
         Top             =   1200
         Width           =   4785
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Clave producto SAT General:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   23
         Top             =   300
         Width           =   2610
      End
      Begin VB.Label lblProdSATGeneral 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1425
         TabIndex        =   22
         Top             =   600
         Width           =   5160
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3165
      Left            =   7350
      TabIndex        =   20
      Top             =   1050
      Width           =   7815
      _Version        =   524288
      _ExtentX        =   13785
      _ExtentY        =   5583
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
      MaxCols         =   13
      MaxRows         =   1
      SpreadDesigner  =   "frmProductos.frx":6484
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3650
      MaskColor       =   &H8000000D&
      Picture         =   "frmProductos.frx":6B83
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Imprimir"
      Top             =   10
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmProductos.frx":744D
      Height          =   735
      Left            =   4380
      MaskColor       =   &H8000000D&
      Picture         =   "frmProductos.frx":7D17
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Imprimir"
      Top             =   10
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmProductos.frx":85E1
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   10
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1470
      Picture         =   "frmProductos.frx":8EAB
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   10
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2190
      Picture         =   "frmProductos.frx":9308
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   10
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   6225
      Picture         =   "frmProductos.frx":98F3
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   10
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2910
      Picture         =   "frmProductos.frx":9E0E
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   10
      Width           =   735
   End
   Begin VB.TextBox txtClave 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   825
      TabIndex        =   17
      Top             =   975
      Width           =   1140
   End
   Begin MSComDlg.CommonDialog CommonDialog 
      Left            =   7350
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   3075
      TabIndex        =   19
      Top             =   975
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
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
      Height          =   225
      Left            =   165
      TabIndex        =   18
      Top             =   1020
      Width           =   510
   End
End
Attribute VB_Name = "frmProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" _
    (ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
    Const SND_ASYNC = &H1
    
Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean
Dim varCopiar As Boolean

'''------------------------------
''' funciones para abrir cuado de dialogo y seleccionar la ruta de los archivos de la foto y el pdf
''Private Type BrowseInfo
''    hwndOwner As Long
''    pIDLRoot As Long
''    pszDisplayName As Long
''    lpszTitle As Long
''    ulFlags As Long
''    lpfnCallback As Long
''    lParam As Long
''    iImage As Long
''End Type
''
''' Constantes
''Const BIF_RETURNONLYFSDIRS = 1
''Const MAX_PATH = 260 ' Para Buffer de caracteres del path
''
''' Funcion Api CoTaskMemFree
''Private Declare Sub CoTaskMemFree Lib "ole32.dll" (ByVal hMem As Long)
''
''' Funcion Api CoTaskMemFree lstrcat
''Private Declare Function lstrcat Lib "kernel32" Alias "lstrcatA" ( _
''    ByVal lpString1 As String, _
''    ByVal lpString2 As String) As Long
''
''' Funcion Api SHBrowseForFolder
''Private Declare Function SHBrowseForFolder Lib "shell32" (lpbi As BrowseInfo) As Long
''
''' Funcion Api SHGetPathFromIDList
''Private Declare Function SHGetPathFromIDList Lib "shell32" (ByVal pidList _
''As Long, ByVal lpBuffer As String) As Long
'''------------------------------


Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    If varFiltraGrid Then
        If Trim(txtEstilo) <> "" Then varFiltro = " where p.estilo = " & Val(txtEstilo)
        If Trim(txtCorrida) <> "" Then If Trim(varFiltro) = "" Then varFiltro = " where p.corrida = " & Val(txtCorrida) Else varFiltro = varFiltro & " and p.corrida = " & Val(txtCorrida)
        If Trim(txtCombinacion) <> "" Then If Trim(varFiltro) = "" Then varFiltro = " where p.combinacion = " & Val(txtCombinacion) Else varFiltro = varFiltro & " and p.combinacion = " & Val(txtCombinacion)
        If Trim(txtMarca) <> "" Then If Trim(varFiltro) = "" Then varFiltro = " where p.marca = " & Val(txtMarca) Else varFiltro = varFiltro & " and p.marca = " & Val(txtMarca)
        If Trim(txtHorma) <> "" Then If Trim(varFiltro) = "" Then varFiltro = " where p.horma = " & Val(txtHorma) Else varFiltro = varFiltro & " and p.horma = " & Val(txtHorma)
    End If
    
'    rs.Open "select p.cveProducto as clave, e.estilo + ' ' + c.corrida + ' ' + cm.combinacion + ' ' + m.marca + ' ' + h.horma + ' ' + isnull(suela.material, '*** Sin suela ***') + ' ' + cte.cliente as descripcion " & _
'        "from productos p " & _
'        "inner join estilos e on p.estilo = e.cveEstilo " & _
'        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
'        "inner join Combinaciones cm on p.Combinacion = cm.cveCombinacion " & _
'        "inner join marcas m on p.marca = m.cvemarca " & _
'        "inner join hormas h on p.horma = h.cvehorma " & _
'        "inner join clientes cte on p.cliente = cte.cvecliente " & _
'        "left join consumosxpieza co on p.cveproducto = co.producto " & _
'        "left join (select * from materiales where suela = 1) suela on co.material = suela.cvematerial " & _
'        varFiltro & _
'        "order by e.Estilo, c.Corrida, cm.Combinacion, m.Marca, h.Horma, cte.cliente", de.cn, adOpenKeyset, adLockReadOnly
    
'    rs.Open "select p.cveProducto as clave, e.estilo, c.cvecorrida, c.corrida, cm.cvecombinacion, cm.combinacion, m.marca, h.horma, isnull(suela.suela, '** Sin suela **') as Suela, cte.cliente " & _
'            "from productos p " & _
'            "inner join estilos e on p.estilo = e.cveEstilo " & _
'            "inner join Corridas c on p.Corrida = c.cveCorrida " & _
'            "inner join Combinaciones cm on p.Combinacion = cm.cveCombinacion " & _
'            "inner join marcas m on p.marca = m.cvemarca " & _
'            "inner join hormas h on p.horma = h.cvehorma " & _
'            "inner join clientes cte on p.cliente = cte.cvecliente " & _
'            "left join (select producto, m.material as suela " & _
'                        "from ConsumosXPieza cp " & _
'                        "inner join materiales m on cp.material = m.cvematerial " & _
'                        "where m.suela = 1) suela on p.cveproducto = suela.producto" & _
'            " order by e.Estilo, c.Corrida, cm.Combinacion, m.Marca, h.Horma, cte.cliente", de.cn, adOpenKeyset, adLockReadOnly
    
    rs.Open "select p.cveProducto as clave, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca, vwp.cvehorma, vwp.horma, vwp.cvecliente, vwp.cliente " & _
            "from productos p " & _
            "inner join vwproductos vwp on p.cveproducto = vwp.cveproducto " & _
            varFiltro & _
            " order by vwp.Estilo, vwp.Corrida, vwp.Combinacion, vwp.Marca, vwp.Horma, vwp.cliente", de.cn, adOpenKeyset, adLockReadOnly
            
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Clave
                .Col = 2: .Text = rs!cveestilo
                .Col = 3: .Text = rs!Estilo
                .Col = 4: .Text = rs!cvecorrida
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!cvecombinacion
                .Col = 7: .Text = rs!Combinacion
                .Col = 8: .Text = rs!cvemarca
                .Col = 9: .Text = rs!marca
                .Col = 10: .Text = rs!cvehorma
                .Col = 11: .Text = rs!horma
                .Col = 12: .Text = rs!cvecliente
                .Col = 13: .Text = rs!cliente
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub limpiaObjetos()
    txtEstilo.Text = ""
    txtCorrida = ""
    txtCombinacion = ""
    txtMarca = ""
    txtHorma = ""
    lblcveSuela = ""
    txtCliente = ""
    txtObservaciones = ""
    BuscarPredeterminadas
    txtProdSATGeneral = ""
    txtProdSATEspecifica = ""
    txtUnidadSAT = ""
    BuscarPredeterminadas
    'chkLiberado = 0
    chkDescontinuado = 0
    'chkConsumosRevisados.Value = 0
    lblConsRevisados = ""
    lblConsLiberados = ""
    
    txtRutaFicha = ""
    txtRutaFoto = ""
    txtRutaBoceto = ""
    
    TXTNOMCORTE = ""
    TXTNOMFORRO = ""
    TXTNOMSUELA = ""
    TXTNOMRFC = ""
    txtRS = ""
    TxtCiceg = ""
    
    LlenaGrid
    lblIndica.Caption = "NUEVO"
End Sub

Private Sub btnBoceto_Click()
    On Error Resume Next
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaBoceto = CommonDialog.FileName
    txtRutaBoceto_Validate False
    
End Sub

Private Sub btnCopiar_Click()
    varCopiar = True
    txtClave = ""
    lblIndica = "NUEVO"
    varCopiar = False
End Sub

Private Sub btnFichaTecnica_Click()
    On Error Resume Next
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaFicha = CommonDialog.FileName
    
'    flbFichas.Visible = True
'    flbFotos.Visible = False
'    flbFichas.Path = ""
'
'    Dim ret As Long
'    Dim sPath As String
'    Dim tBI As BrowseInfo
'
'    With tBI
'        .hwndOwner = Me.hWnd
'        .lpszTitle = lstrcat("", "")
'        .ulFlags = BIF_RETURNONLYFSDIRS Or 64
'    End With
'
'    'Mostrar el cuadro de dialogo Buscar carpeta
'    ret = SHBrowseForFolder(tBI)
'
'    If ret Then
'        sPath = String$(MAX_PATH, 0)
'        Call SHGetPathFromIDList(ret, sPath)
'        Call CoTaskMemFree(ret)
'
'        Dim pos As Long
'        pos = InStr(sPath, vbNullChar)
'
'        If pos Then
'            sPath = Left$(sPath, pos - 1)
'        End If
'    End If
'
'    'Mostramos el Path elegido
'    'MsgBox " El directorio seleccionado es: " & sPath, vbInformation
'    flbFichas.Path = sPath
End Sub

Private Sub btnFoto_Click()
    On Error Resume Next
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaFoto = CommonDialog.FileName
    txtRutaFoto_Validate False
    
'    flbFichas.Visible = False
'    flbFotos.Visible = True
'    flbFotos.Path = ""
'
'
'    Dim ret As Long
'    Dim sPath As String
'    Dim tBI As BrowseInfo
'
'    With tBI
'        .hwndOwner = Me.hWnd
'        .lpszTitle = lstrcat("C:\", "")
'        .ulFlags = BIF_RETURNONLYFSDIRS Or 64
'    End With
'
'    'Mostrar el cuadro de dialogo Buscar carpeta
'    ret = SHBrowseForFolder(tBI)
'
'    If ret Then
'        sPath = String$(MAX_PATH, 0)
'        Call SHGetPathFromIDList(ret, sPath)
'        Call CoTaskMemFree(ret)
'
'        Dim pos As Long
'        pos = InStr(sPath, vbNullChar)
'
'        If pos Then
'            sPath = Left$(sPath, pos - 1)
'        End If
'    End If
'
'    'Mostramos el Path elegido
'    'MsgBox " El directorio seleccionado es: " & sPath, vbInformation
'    flbFotos.Path = sPath
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select p.cveProducto as clave, e.estilo + '  ' + c.corrida + '  ' + cm.combinacion + '  ' + m.marca + '  ' + h.horma + '  ' + isnull(suela.material, '') + '  ' + cte.cliente as descripcion " & _
            "from productos p " & _
            "inner join estilos e on p.estilo = e.cveEstilo " & _
            "inner join Corridas c on p.Corrida = c.cveCorrida " & _
            "inner join Combinaciones cm on p.Combinacion = cm.cveCombinacion " & _
            "inner join marcas m on p.marca = m.cvemarca " & _
            "inner join hormas h on p.horma = h.cvehorma " & _
            "inner join clientes cte on p.cliente = cte.cvecliente " & _
            "left join consumosxpieza co on p.cveproducto = co.producto " & _
            "left join (select * from materiales where suela = 1) suela on co.material = suela.cvematerial " & _
            "order by e.Estilo, c.Corrida, cm.Combinacion, m.Marca, h.Horma, cte.cliente"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de productos"
        .lblFecImp = Date + Time
        .Show
    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MovePrevious
        If rsNavega.BOF Then rsNavega.MoveFirst
        
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error
    
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtClave) = 0 Then MsgBox "La clave cero es reservada para el sistema, no se permite eliminarla. Proceso cancelado": Exit Sub
    
    Dim varResp As Integer
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    rsBuscar.Open "Select * from productos where cveproducto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from consumosxpieza where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en consumos por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from detpedidos where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en pedidos por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    rsBuscar.Open "select * from MOBRA where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro TIENE REGISTRO DE MANO DE OBRA por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from detfacturas where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en facturas por lo que no se puede eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    
    de.cn.Execute "delete productos where cveproducto = " & Val(Trim(txtClave))
    
    rsNavega.Requery
    
    LlenaGrid
    btnNuevo_Click
    
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error

    varAyudaCatalogo = "Productos"

    frmAyudaProductos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varProductoAyuda = 0 Then Exit Sub
    txtClave = varProductoAyuda
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    varFiltraGrid = False
    LlenaGrid
End Sub

Private Sub btnMuestraFicha_Click()
    On Error GoTo error
    ShellExecute Me.hwnd, "open", Trim(txtRutaFicha), "", "", 4
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error
    
    txtClave = ""
    limpiaObjetos
    txtEstilo.Enabled = True
    txtCorrida = ""
    txtCombinacion = ""
    txtMarca = ""
    txtHorma = ""
    lblcveSuela = ""
    txtCliente = ""
    txtObservaciones = ""
    imgFoto.Picture = Nothing
    imgBoceto.Picture = Nothing
    'chkLiberado.Value = 0
    chkDescontinuado.Value = 0
    'chkConsumosRevisados.Value = 0
    BuscarPredeterminadas
    txtEstilo.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub BuscarPredeterminadas()
    Dim rspred As ADODB.Recordset
    Set rspred = New ADODB.Recordset
    rspred.Open "select * from unidadessat where predeterminada=1", de.cn, adOpenKeyset, adLockReadOnly
    If rspred.RecordCount > 0 Then
        txtUnidadSAT = rspred!cveunidadsat
        txtUnidadSAT_Validate 0
    End If
    Set rspred = New ADODB.Recordset
    rspred.Open "select * from productossat where predeterminado1=1", de.cn, adOpenKeyset, adLockReadOnly
    If rspred.RecordCount > 0 Then
        txtProdSATGeneral = rspred!cveproductosat
        txtProdSATGeneral_Validate 0
    End If
    Set rspred = New ADODB.Recordset
    rspred.Open "select * from productossat where predeterminado2=1", de.cn, adOpenKeyset, adLockReadOnly
    If rspred.RecordCount > 0 Then
        txtProdSATEspecifica = rspred!cveproductosat
        txtProdSATEspecifica_Validate 0
    End If
End Sub
Private Sub btnGuardar_Click()
    On Error GoTo error
    Dim varTrans As Boolean
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    Dim rsEmp As ADODB.Recordset
    Set rsEmp = New ADODB.Recordset
    Dim rsCon As ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    varTrans = False
    
    If Trim(txtEstilo.Text) = "" Then MsgBox "Debe capturar la estilo", vbExclamation, "Mensaje": txtEstilo.SetFocus: Exit Sub
    If Trim(txtCorrida.Text) = "" Then MsgBox "Debe capturar la corrida", vbExclamation, "Mensaje": txtCorrida.SetFocus: Exit Sub
    If Trim(txtCombinacion.Text) = "" Then MsgBox "Debe capturar la combinacion", vbExclamation, "Mensaje": txtCombinacion.SetFocus: Exit Sub
    If Trim(txtMarca.Text) = "" Then MsgBox "Debe capturar la marca", vbExclamation, "Mensaje": txtMarca.SetFocus: Exit Sub
    If Trim(txtHorma.Text) = "" Then MsgBox "Debe capturar la horma", vbExclamation, "Mensaje": txtHorma.SetFocus: Exit Sub
    If Trim(txtCliente.Text) = "" Then MsgBox "Debe capturar el cliente ", vbExclamation, "Mensaje": txtCliente.SetFocus: Exit Sub
    
    If Trim(txtProdSATGeneral) = "" Then MsgBox "Indique la clave SAT general del producto", vbCritical, "Mensaje": txtProdSATGeneral.SetFocus: Exit Sub
    If Trim(txtProdSATEspecifica) = "" Then MsgBox "Indique la clave SAT específica del producto", vbCritical, "Mensaje": txtProdSATGeneral.SetFocus: Exit Sub
    If Trim(txtUnidadSAT) = "" Then MsgBox "Indique la unidad SAT del producto", vbCritical, "Mensaje": txtUnidadSAT.SetFocus: Exit Sub
    
        
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select * from productos where estilo = " & Val(txtEstilo) & " and corrida = " & Val(txtCorrida) & " and combinacion = " & Val(txtCombinacion) & " and marca = " & Val(txtMarca) & " and cliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un producto con los mismos componentes. Proceso cancelado", vbExclamation, "Mensaje"
            txtEstilo.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cveproducto), 0) + 1 as claveNueva from productos", de.cn, adOpenKeyset, adLockReadOnly
        rsCon.Open "select rfc from conexion", de.cn, adOpenKeyset, adLockReadOnly
        If txtCliente = 0 And Trim(txtRS) = "" Then
            If MsgBox("No se especificó la Razón Social para la Etiqueta de calidad, Quiere Incluir la Razón Social de la empresa??", vbYesNo, "Control Calzado") = vbYes Then
                rsEmp.Open "Select nombre from empresa", de.cn, adOpenKeyset, adLockReadOnly
                If rsEmp.RecordCount > 0 Then
                    If Not IsNull(rsEmp!Nombre) Then
                        txtRS = rsEmp!Nombre
                        
                    Else
                        txtRS = ""
                    End If
                End If
                If rsCon.RecordCount > 0 Then
                    If Not IsNull(rsCon!rfc) Then
                        TXTNOMRFC = rsCon!rfc
                        
                        Else
                        TXTNOMRFC = ""
                    End If
                End If
                rsCon.Close
                rsEmp.Close
            
            End If
        End If
        de.cn.Execute "insert productos values (" & rsBuscar!clavenueva & ", " & Val(txtEstilo) & ", " & Val(txtCorrida) & ", " & Val(txtCombinacion) & ", " & Val(txtMarca) & ", " & Val(txtHorma) & ", " & Val(txtCliente) & ", '" & Trim(txtObservaciones) & "', 0, 0, 0, " & Val(txtProdSATGeneral) & ", " & Val(txtProdSATEspecifica) & ", '" & Trim(txtUnidadSAT) & "', '" & Trim(txtRutaFoto) & "', '" & Trim(txtRutaFicha) & "', '" & Trim(txtRutaBoceto) & "', '" & Trim(TXTNOMCORTE) & "', '" & Trim(TXTNOMFORRO) & "', '" & Trim(TXTNOMSUELA) & "', '" & Trim(TXTNOMRFC) & "', " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101', 0, '20010101', 0, '20010101', '20010101','" & Trim(txtRS) & "','" & Trim(TxtCiceg) & "')"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "No se permite modificar el producto con clave cero por ser reservado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
        Dim VARLIBERADO As Boolean
        Dim varEnUso As Boolean
        
        VARLIBERADO = False
        varEnUso = False
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select * from productos where cveproducto <> " & Val(txtClave) & " and estilo = " & Val(txtEstilo) & " and corrida = " & Val(txtCorrida) & " and combinacion = " & Val(txtCombinacion) & " and marca = " & Val(txtMarca) & " and cliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción. Proceso cancelado", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE consumos
'        rsBuscar.Open "Select * from consumosxpieza where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
'        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
'            MsgBox "Este registro esta siendo usado actualmente en consumos por lo que no se modificaran todos los datos", vbExclamation, "Mensaje"
'            varEnUso = True
'        End If
'        rsBuscar.Close
        
        ' 2019/06/18, la validación anterior se cambia por la siguiente
        rsBuscar.Open "select * from productos where cveproducto = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            If rsBuscar!consumosliberados = 1 Then MsgBox "Producto con consumos liberados, por lo que no se modificarán todos los datos.", vbExclamation, "Mensaje": VARLIBERADO = True
            If rsBuscar!consumosrevisados = 1 Then MsgBox "Producto con consumos revisados, por lo que no se modificarán todos los datos.", vbExclamation, "Mensaje": VARLIBERADO = True
        Else
            MsgBox "No se localiza el producto para validar su estatus. Proceso cancelado", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE detpedidos
        rsBuscar.Open "Select * from detpedidos where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Este registro esta siendo usado actualmente en pedidos por lo que no se modificaran todos los datos", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE detfacturas
        rsBuscar.Open "Select * from detfacturas where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Este registro esta siendo usado actualmente en facturas por lo que no se modificaran todos los datos", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE detkardexpt
        rsBuscar.Open "Select * from detkardexpt where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en el kardex de PT por lo que no se modificaran todos los datos", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE inventariopt
        rsBuscar.Open "Select * from InventarioPT where producto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Este registro esta siendo usado actualmente en el inventario de PT por lo que no se modificaran todos los datos", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        If txtCliente = 0 And Trim(txtRS) = "" Then
            If MsgBox("No se especificó la Razón Social para la Etiqueta de calidad, Quiere Incluir la Razón Social de la empresa??", vbYesNo, "Control Calzado") = vbYes Then
                rsEmp.Open "Select nombre from empresa", de.cn, adOpenKeyset, adLockReadOnly
                rsCon.Open "Select rfc from conexion", de.cn, adOpenKeyset, adLockReadOnly
                If rsEmp.RecordCount > 0 Then
                    If Not IsNull(rsEmp!Nombre) Then
                        txtRS = rsEmp!Nombre
                        
                        Else
                        txtRS = ""
                    End If
                End If
                If rsCon.RecordCount > 0 Then
                    If Not IsNull(rsCon!rfc) Then
                        TXTNOMRFC = rsCon!rfc
                        
                        Else
                        TXTNOMRFC = ""
                    End If
                End If
                rsEmp.Close
                rsCon.Close
            
            End If
        End If
        If varEnUso Or VARLIBERADO Then
            'checa si cambio el cliente
            Dim rsbusCliente As ADODB.Recordset
            Set rsbusCliente = New ADODB.Recordset
            rsbusCliente.Open "Select cliente from productos where cveproducto = " & Trim(txtClave) & "", de.cn, adOpenKeyset, adLockPessimistic
            If rsbusCliente!cliente = Trim(txtCliente) Then
                de.cn.Execute "update productos set horma = " & Val(txtHorma) & ",  observaciones = '" & Trim(txtObservaciones) & "', ProdSATGeneral = " & Val(txtProdSATGeneral) & ", ProdSATEspecifica = " & Val(txtProdSATEspecifica) & ", UnidadSAT = '" & Trim(txtUnidadSAT) & "', descontinuado = " & chkDescontinuado.Value & ", rutafoto = '" & Trim(txtRutaFoto) & "', rutafichatecnica = '" & Trim(txtRutaFicha) & "', rutaboceto = '" & Trim(txtRutaBoceto) & "', NOMCorte = '" & Trim(TXTNOMCORTE) & "', NOMForro = '" & Trim(TXTNOMFORRO) & "', NOMSuela = '" & Trim(TXTNOMSUELA) & "', NOMRFC = '" & Trim(TXTNOMRFC) & "', usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',NOMRS='" & txtRS & "',ciceg='" & TxtCiceg & "' where cveproducto = " & Trim(txtClave)
            Else
                'si el cliente es diferente ahora busco si el usuario tiene permiso
                Dim busPerm As ADODB.Recordset
                Set busPerm = New ADODB.Recordset
                busPerm.Open "select isnull(modcliente,0) as modcliente from usuarios where cveusuario=" & varUsuario & "", de.cn, adOpenKeyset, adLockReadOnly
                If busPerm!modcliente = 1 Then
                    de.cn.Execute "update productos set horma = " & Val(txtHorma) & ", cliente = " & Val(txtCliente) & ",  observaciones = '" & Trim(txtObservaciones) & "', ProdSATGeneral = " & Val(txtProdSATGeneral) & ", ProdSATEspecifica = " & Val(txtProdSATEspecifica) & ", UnidadSAT = '" & Trim(txtUnidadSAT) & "', descontinuado = " & chkDescontinuado.Value & ", rutafoto = '" & Trim(txtRutaFoto) & "', rutafichatecnica = '" & Trim(txtRutaFicha) & "', rutaboceto = '" & Trim(txtRutaBoceto) & "', NOMCorte = '" & Trim(TXTNOMCORTE) & "', NOMForro = '" & Trim(TXTNOMFORRO) & "', NOMSuela = '" & Trim(TXTNOMSUELA) & "', NOMRFC = '" & Trim(TXTNOMRFC) & "', usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',NOMRS='" & txtRS & "',ciceg='" & TxtCiceg & "' where cveproducto = " & Trim(txtClave)
                Else
                    MsgBox "usuario sin permiso para modificar Cliente al producto. Cliente no se modificara", vbCritical, "Permiso"
                    de.cn.Execute "update productos set horma = " & Val(txtHorma) & ",  observaciones = '" & Trim(txtObservaciones) & "', ProdSATGeneral = " & Val(txtProdSATGeneral) & ", ProdSATEspecifica = " & Val(txtProdSATEspecifica) & ", UnidadSAT = '" & Trim(txtUnidadSAT) & "', descontinuado = " & chkDescontinuado.Value & ", rutafoto = '" & Trim(txtRutaFoto) & "', rutafichatecnica = '" & Trim(txtRutaFicha) & "', rutaboceto = '" & Trim(txtRutaBoceto) & "', NOMCorte = '" & Trim(TXTNOMCORTE) & "', NOMForro = '" & Trim(TXTNOMFORRO) & "', NOMSuela = '" & Trim(TXTNOMSUELA) & "', NOMRFC = '" & Trim(TXTNOMRFC) & "', usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',NOMRS='" & txtRS & "',ciceg='" & TxtCiceg & "' where cveproducto = " & Trim(txtClave)
                End If
            End If
            busPerm.Close
            rsbusCliente.Close
        Else
            de.cn.Execute "update productos set estilo = " & Val(txtEstilo) & ", corrida = " & Val(txtCorrida) & ", combinacion = " & Val(txtCombinacion) & ", marca = " & Val(txtMarca) & ", horma = " & Val(txtHorma) & ", cliente = " & Val(txtCliente) & ", observaciones = '" & Trim(txtObservaciones) & "', ProdSATGeneral = " & Val(txtProdSATGeneral) & ", ProdSATEspecifica = " & Val(txtProdSATEspecifica) & ", UnidadSAT = '" & Trim(txtUnidadSAT) & "', descontinuado = " & chkDescontinuado.Value & ", rutafoto = '" & Trim(txtRutaFoto) & "', rutafichatecnica = '" & Trim(txtRutaFicha) & "', rutaboceto = '" & Trim(txtRutaBoceto) & "', NOMCorte = '" & Trim(TXTNOMCORTE) & "', NOMForro = '" & Trim(TXTNOMFORRO) & "', NOMSuela = '" & Trim(TXTNOMSUELA) & "', NOMRFC = '" & Trim(TXTNOMRFC) & "', usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',NOMRS='" & txtRS & "',ciceg='" & TxtCiceg & "' where cveproducto = " & Trim(txtClave)
        End If
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro MODIFICADO con éxito", vbInformation, "Mensaje"
    End If
    
    rsNavega.Requery
    rsNavega.MoveLast
    LlenaGrid
    
    btnNuevo_Click
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveFirst
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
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
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveLast
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub from_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveproducto as clave from productos order by clave", de.cn, adOpenKeyset, adLockReadOnly
    
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Dim rsSuela As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsSuela = New ADODB.Recordset
    imgFoto.Picture = Nothing
    imgBoceto = Nothing
    
'    "left join consumosxpieza co on p.cveproducto = co.producto " & _
'        "left join (select * from materiales where suela = 1) suela on co.material = suela.cvematerial " & _

    rs.Open "select p.cveProducto, e.cveEstilo, e.estilo, c.cvecorrida, c.corrida, cm.cvecombinacion, cm.combinacion, m.cvemarca, m.marca, h.cvehorma, h.horma, cte.cvecliente, cte.cliente, p.observaciones, p.descontinuado, p.consumosliberados, isnull(pSATG.cveproductosat, '') as cveProdSATGeneral, isnull(pSATG.productosat, '') as ProdSATGeneral, isnull(pSATE.cveproductoSAT, '') as cveProdSATEsp, isnull(pSATE.productoSAT, '') as ProdSATEsp, isnull(usat.cveunidadsat, '') as cveUnidadSAT, isnull(usat.unidadsat, '') as UnidadSAT, p.rutafoto, p.rutaboceto, p.rutafichatecnica, p.ConsumosRevisados, p.fecconsrevisado, p.fecconsliberado, p.nomCorte, p.nomForro, p.nomSuela, p.nomRFC,p.NOMRS,p.ciceg  " & _
        "from productos p " & _
        "inner join estilos e on p.estilo = e.cveEstilo " & _
        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
        "inner join Combinaciones cm on p.Combinacion = cm.cveCombinacion " & _
        "inner join marcas m on p.marca = m.cvemarca " & _
        "inner join hormas h on p.horma = h.cvehorma " & _
        "inner join clientes cte on p.cliente = cte.cvecliente " & _
        "left join productossat pSATG on p.prodsatgeneral = psatG.cveProductoSAT " & _
        "left join productossat pSATE on p.prodsatespecifica = psatE.cveProductoSAT " & _
        "left join unidadesSAT uSAT on p.unidadSAT = uSAT.cveunidadSAT " & _
        "where p.cveproducto = " & Val(txtClave) & _
        " order by e.Estilo, c.Corrida, cm.Combinacion, m.Marca, h.Horma ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtClave.Text = rs!Cveproducto
        txtEstilo.Text = rs!cveestilo
        lblEstilo = rs!Estilo
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        txtCombinacion = rs!cvecombinacion
        lblCombinacion = rs!Combinacion
        txtMarca = rs!cvemarca
        lblMarca = rs!marca
        txtHorma = rs!cvehorma
        lblHorma = rs!horma
        
        rsSuela.Open "select s.cvematerial, s.material " & _
            "from consumosxpieza c " & _
            "inner join (select * from materiales where suela = 1) s on c.Material = s.cveMaterial " & _
            "Where c.Producto = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        
        If rsSuela.RecordCount > 0 Then
            lblcveSuela = rsSuela!cvematerial
            lblSuela = rsSuela!Material
        Else
            lblcveSuela = ""
            lblSuela = ""
        End If
        
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
        txtObservaciones = rs!observaciones
        
        txtProdSATGeneral = rs!cveProdSATGeneral
        lblProdSATGeneral = rs!prodsatgeneral
        txtProdSATEspecifica = rs!cveProdSATEsp
        lblProdSATEspecifica = rs!ProdSATesp
        
        txtUnidadSAT = rs!cveunidadsat
        lblUnidadSAT = rs!unidadsat
        
        chkDescontinuado.Value = rs!descontinuado
        'chkLiberado.Value = rs!liberado
        'chkConsumosRevisados.Value = rs!consumosrevisados
        If rs!consumosrevisados = 1 Then lblConsRevisados = "Revidados    " & rs!fecconsrevisado Else lblConsRevisados = "NO"
        If rs!consumosliberados = 1 Then lblConsLiberados = "Liberado    " & rs!fecconsliberado Else lblConsLiberados = "NO"
        
        txtRutaFoto = rs!rutafoto
        txtRutaFoto_Validate False
        txtRutaFicha = rs!rutafichatecnica
        txtRutaBoceto = rs!rutaboceto
        txtRutaBoceto_Validate False
        
        TXTNOMCORTE = rs!NOMCORTE
        TXTNOMFORRO = rs!NOMFORRO
        TXTNOMSUELA = rs!NOMSUELA
        TXTNOMRFC = rs!NOMRFC
        If IsNull(rs!NOMRS) Then txtRS = "" Else txtRS = rs!NOMRS
        If IsNull(rs!ciceg) Then TxtCiceg = "" Else TxtCiceg = rs!ciceg
        
        rsNavega.Requery
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        'btnNuevo_Click
        limpiaObjetos
    End If
End Sub

Private Sub Command1_Click()
If txtProdSATGeneral = "" Or txtProdSATEspecifica.Text = "" Or txtUnidadSAT = "" Then
MsgBox "FALTA INFORMACION PARA PREDETERMINAR CATALOGO"
Exit Sub
End If
de.cn.Execute "UPDATE PRODUCTOSSAT SET PREDETERMINADO1=0 WHERE PREDETERMINADO1=1"
de.cn.Execute "UPDATE PRODUCTOSSAT SET PREDETERMINADO2=0 WHERE PREDETERMINADO2=1"
de.cn.Execute "UPDATE UNIDAdESSAT SET PREDETERMINADA=0 WHERE PREDETERMINADA=1"

de.cn.Execute "UPDATE PRODUCTOSSAT SET PREDETERMINADO1=1 WHERE CVEPRODUCTOSAT='" & txtProdSATGeneral & "'"
de.cn.Execute "UPDATE PRODUCTOSSAT SET PREDETERMINADO2=1 WHERE CVEPRODUCTOSAT='" & txtProdSATEspecifica & "'"
de.cn.Execute "UPDATE UNIDAdESSAT SET PREDETERMINADA=1 WHERE CVEUNIDADSAT='" & txtUnidadSAT & "'"
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveproducto as clave from productos order by cveproducto", de.cn, adOpenKeyset, adLockReadOnly
    
    If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst
    varCopiar = False
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    BuscarPredeterminadas
   
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub Form_Resize()
    On Error Resume Next
    
    'sprDet.Height = Me.Height - 5500
    sprDet.Width = Me.Width - 8000
End Sub


Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    With sprDet
        If .MaxRows > 0 Then
            .Row = Row
            .Col = 1
            txtClave = Val(.Text)
            rsNavega.Requery
            rsNavega.MoveFirst
            rsNavega.Find "clave = " & Val(.Text)
            txtClave_Validate True
            
            varLlenaGrid = False
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Change()
    If varCopiar = False Then limpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
'            varAyudaCatalogo = "Productos"
'            varcveAyuda = ""
'            frmAyudaCatalogos.Show 1
'            txtClave = varcveAyuda
            varProductoAyuda = 0
            frmAyudaProductos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
            If varProductoAyuda > 0 Then txtClave = varProductoAyuda
        End If
    
        txtClave_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtClave) = "" Then Exit Sub
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClaveSAT_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
End Sub

Private Sub txtCliente_Change()
    On Error GoTo error
    lblCliente = ""
    If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
        txtObservaciones.SetFocus
        Exit Sub
    End If
    
    varFiltraGrid = True
    varLlenaGrid = True
    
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
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_Change()
    On Error GoTo error
    lblCombinacion = ""
    'If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCombinacion) = "" Then
            varAyudaCatalogo = "Combinaciones"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCombinacion = varcveAyuda
        End If
        txtCombinacion_Validate True
        txtMarca.SetFocus
        Exit Sub
    End If
    
'    varFiltraGrid = True
'    varLlenaGrid = True
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCombinacion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from combinaciones where cvecombinacion = " & Val(txtCombinacion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCombinacion = rs!cvecombinacion
        lblCombinacion = rs!Combinacion
        
        varFiltraGrid = True
        varLlenaGrid = True
        If varLlenaGrid Then LlenaGrid
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCombinacion = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Change()
    On Error GoTo error
    lblCorrida = ""
    'If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If
        txtCorrida_Validate True
        txtCombinacion.SetFocus
        Exit Sub
    End If
    
'    varFiltraGrid = True
'    varLlenaGrid = True
    If varLlenaGrid Then LlenaGrid
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCorrida) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from corridas where cvecorrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        varFiltraGrid = True
        varLlenaGrid = True
        If varLlenaGrid Then LlenaGrid
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRutaBoceto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtRutaBoceto_Validate False
End If
End Sub

Private Sub txtRutaBoceto_Validate(Cancel As Boolean)
 On Error GoTo error
    
    imgBoceto.Picture = LoadPicture(Trim(txtRutaBoceto))
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProdSATEspecifica_Change()
    lblProdSATEspecifica = ""
End Sub

Private Sub txtProdSATEspecifica_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProdSATEspecifica) = "" Then
            varAyudaCatalogo = "ProductosSAT"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtProdSATEspecifica = varcveAyuda
        End If
        
        txtProdSATEspecifica_Validate True
        txtUnidadSAT.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtProdSATEspecifica_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProdSATEspecifica) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productossat where cveproductosat = " & Val(txtProdSATEspecifica), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProdSATEspecifica = rs!cveproductosat
        lblProdSATEspecifica = rs!productosat
    Else
        MsgBox "No existe producto con la clave indicada", vbCritical, "Mensaje"
        txtProdSATGeneral = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtProdSATGeneral_Change()
    lblProdSATGeneral = ""
End Sub

Private Sub txtProdSATGeneral_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProdSATGeneral) = "" Then
            varAyudaCatalogo = "ProductosSAT"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtProdSATGeneral = varcveAyuda
        End If
        
        txtProdSATGeneral_Validate True
        txtProdSATEspecifica.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtProdSATGeneral_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProdSATGeneral) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productossat where cveproductosat = " & Val(txtProdSATGeneral), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProdSATGeneral = rs!cveproductosat
        lblProdSATGeneral = rs!productosat
    Else
        MsgBox "No existe producto con la clave indicada", vbCritical, "Mensaje"
        txtProdSATGeneral = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtEstilo_Change()
    On Error GoTo error
    lblEstilo = ""
    'If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If
        txtEstilo_Validate True
        txtCorrida.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        
        varFiltraGrid = True
        varLlenaGrid = True
        If varLlenaGrid Then LlenaGrid
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtHorma_Change()
    On Error GoTo error
    lblHorma = ""
    'If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtHorma_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtHorma) = "" Then
            varAyudaCatalogo = "Hormas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtHorma = varcveAyuda
        End If
        txtHorma_Validate True
        txtCliente.SetFocus
        Exit Sub
    End If
    
'    varFiltraGrid = True
'    varLlenaGrid = True
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtHorma_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtHorma) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from hormas where cvehorma = " & Val(txtHorma), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtHorma = rs!cvehorma
        lblHorma = rs!horma
        
        varFiltraGrid = True
        varLlenaGrid = True
        If varLlenaGrid Then LlenaGrid
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtHorma = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Change()
    On Error GoTo error
    lblMarca = ""
    'If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMarca) = "" Then
            varAyudaCatalogo = "Marcas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtMarca = varcveAyuda
        End If
        txtMarca_Validate True
        txtHorma.SetFocus
        Exit Sub
    End If
    
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMarca) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from marcas where cvemarca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMarca = rs!cvemarca
        lblMarca = rs!marca
        
        varFiltraGrid = True
        varLlenaGrid = True
        If varLlenaGrid Then LlenaGrid
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtMarca = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtProdSATGeneral.SetFocus
End Sub


Private Sub txtRutaFoto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
txtRutaFoto_Validate False
End If
End Sub

Private Sub txtRutaFoto_Validate(Cancel As Boolean)
 On Error GoTo error
    
    imgFoto.Picture = LoadPicture(Trim(txtRutaFoto))
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtUnidadSAT_Change()
    lblUnidadSAT = ""
End Sub

Private Sub txtUnidadSAT_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtUnidadSAT) = "" Then
            varAyudaCatalogo = "UnidadesSAT"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtUnidadSAT = varcveAyuda
        End If
        
        txtUnidadSAT_Validate True
        chkDescontinuado.SetFocus
        Exit Sub
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtUnidadSAT_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtUnidadSAT) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from unidadessat where cveunidadsat = '" & Trim(txtUnidadSAT) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtUnidadSAT = rs!cveunidadsat
        lblUnidadSAT = rs!unidadsat
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtUnidadSAT = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub
