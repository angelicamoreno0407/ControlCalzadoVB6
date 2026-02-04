VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmOrdenesDECompras 
   BackColor       =   &H00BF6624&
   Caption         =   "Orden de compra"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   18135
   Icon            =   "frmOrdenesDECompras.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   18135
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo Materiales en Orden de compra"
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
      Left            =   9975
      TabIndex        =   52
      Top             =   150
      Width           =   4230
      Begin VB.OptionButton optInd 
         BackColor       =   &H00BF6624&
         Caption         =   "Materiales que no están en Consumos (Indirectos)"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   55
         Top             =   450
         Width           =   4035
      End
      Begin VB.OptionButton optDir 
         BackColor       =   &H00BF6624&
         Caption         =   "Materiales en Consumos (Directos)"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   150
         TabIndex        =   54
         Top             =   225
         Width           =   3375
      End
      Begin VB.OptionButton optdiryind 
         BackColor       =   &H00BF6624&
         Caption         =   "Materiales que están y no están en consumos"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   53
         Top             =   675
         Width           =   4035
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Height          =   570
      Left            =   5925
      TabIndex        =   49
      Top             =   75
      Width           =   1380
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   51
         Top             =   230
         Width           =   495
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   750
         TabIndex        =   50
         Top             =   230
         Width           =   495
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Material"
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
      Height          =   1065
      Left            =   225
      TabIndex        =   39
      Top             =   1725
      Width           =   8715
      Begin VB.TextBox txtPU 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   3465
         TabIndex        =   42
         Top             =   585
         Width           =   1665
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6075
         TabIndex        =   41
         Top             =   600
         Width           =   1740
      End
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   675
         TabIndex        =   40
         Top             =   225
         Width           =   1440
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "PU:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   3075
         TabIndex        =   48
         Top             =   675
         Width           =   390
      End
      Begin VB.Label lblUnidad 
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
         Left            =   675
         TabIndex        =   47
         Top             =   675
         Width           =   1815
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Unidad:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   75
         TabIndex        =   46
         Top             =   675
         Width           =   690
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Cantidad:"
         ForeColor       =   &H00FFFFFF&
         Height          =   210
         Left            =   5325
         TabIndex        =   45
         Top             =   675
         Width           =   765
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Clave:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   44
         Top             =   300
         Width           =   615
      End
      Begin VB.Label lblMaterial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   2175
         TabIndex        =   43
         Top             =   300
         Width           =   6165
      End
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Agregar Renglón"
      Height          =   980
      Left            =   9000
      Picture         =   "frmOrdenesDECompras.frx":000C
      Style           =   1  'Graphical
      TabIndex        =   38
      Top             =   1800
      Width           =   1275
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   8475
      Picture         =   "frmOrdenesDECompras.frx":081C
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   8640
      Width           =   735
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1830
      MaskColor       =   &H80000013&
      Picture         =   "frmOrdenesDECompras.frx":0D37
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1065
      Picture         =   "frmOrdenesDECompras.frx":1601
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   300
      Picture         =   "frmOrdenesDECompras.frx":1ECB
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   2595
      MaskColor       =   &H80000013&
      Picture         =   "frmOrdenesDECompras.frx":2795
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   8625
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   4575
      Picture         =   "frmOrdenesDECompras.frx":305F
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8640
      Width           =   735
   End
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
      Height          =   1020
      Left            =   9300
      TabIndex        =   29
      Top             =   8325
      Width           =   2280
      Begin VB.CheckBox cbPrecios 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin precios"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   480
         Value           =   1  'Checked
         Width           =   1125
      End
      Begin VB.CommandButton btnImprimir 
         BackColor       =   &H00FFFFFF&
         Caption         =   "&Imprimir"
         CausesValidation=   0   'False
         Height          =   735
         Left            =   1425
         Picture         =   "frmOrdenesDECompras.frx":3929
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Imprimir"
         Top             =   225
         Width           =   735
      End
   End
   Begin VB.CommandButton btnPDF 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   750
      Left            =   7560
      Picture         =   "frmOrdenesDECompras.frx":3DA7
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Imprimir"
      Top             =   8640
      Width           =   855
   End
   Begin VB.TextBox txtProv 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1200
      TabIndex        =   7
      Top             =   795
      Width           =   1080
   End
   Begin VB.TextBox txtExplosion 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1575
      TabIndex        =   6
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   6045
      Picture         =   "frmOrdenesDECompras.frx":45A5
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   8640
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   5295
      Picture         =   "frmOrdenesDECompras.frx":4B90
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   8640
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
      Height          =   600
      Left            =   1875
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   7950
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
      Left            =   825
      TabIndex        =   1
      Top             =   150
      Width           =   1890
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   750
      Left            =   6795
      Picture         =   "frmOrdenesDECompras.frx":4FED
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8640
      Width           =   735
   End
   Begin MSComCtl2.DTPicker dtpFEntrega 
      Height          =   360
      Left            =   16050
      TabIndex        =   3
      Top             =   1200
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   635
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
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
      Format          =   66977793
      CurrentDate     =   43489
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5040
      Left            =   225
      TabIndex        =   8
      Top             =   2850
      Width           =   15120
      _Version        =   524288
      _ExtentX        =   26670
      _ExtentY        =   8890
      _StockProps     =   64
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
      SpreadDesigner  =   "frmOrdenesDECompras.frx":5476
   End
   Begin VB.Label lblTipo 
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
      Height          =   360
      Left            =   15825
      TabIndex        =   28
      Top             =   75
      Width           =   2070
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo:"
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
      Height          =   285
      Left            =   14775
      TabIndex        =   27
      Top             =   165
      Width           =   615
   End
   Begin VB.Label Label15 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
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
      Left            =   12525
      TabIndex        =   25
      Top             =   8550
      Width           =   705
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Proveedor:"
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
      Height          =   300
      Left            =   195
      TabIndex        =   24
      Top             =   870
      Width           =   1200
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "# de Explosión:"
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
      Height          =   285
      Left            =   195
      TabIndex        =   23
      Top             =   1275
      Width           =   1395
   End
   Begin VB.Label lblProveedor 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   300
      Left            =   2325
      TabIndex        =   22
      Top             =   825
      Width           =   6375
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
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
      Height          =   285
      Left            =   14775
      TabIndex        =   21
      Top             =   525
      Width           =   915
   End
   Begin VB.Label lblEstatus 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "ACTIVA"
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
      Left            =   15825
      TabIndex        =   20
      Top             =   450
      Width           =   2070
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
      Left            =   2850
      TabIndex        =   19
      Top             =   150
      Width           =   2340
   End
   Begin VB.Label lblFCancelada 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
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
      Height          =   285
      Left            =   225
      TabIndex        =   18
      Top             =   7950
      Width           =   1710
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Generada:"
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
      Height          =   285
      Left            =   14775
      TabIndex        =   17
      Top             =   900
      Width           =   1140
   End
   Begin VB.Label lblFGenerada 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   360
      Left            =   15900
      TabIndex        =   16
      Top             =   825
      Width           =   1980
   End
   Begin VB.Label Label11 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Entrega:"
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
      Height          =   285
      Left            =   14775
      TabIndex        =   15
      Top             =   1275
      Width           =   975
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "Subtotal:"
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
      Height          =   250
      Left            =   12225
      TabIndex        =   14
      Top             =   7950
      Width           =   1005
   End
   Begin VB.Label lblSubTotal 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "1000"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   280
      Left            =   13275
      TabIndex        =   13
      Top             =   7950
      Width           =   1995
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "IVA:"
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
      Height          =   250
      Left            =   12750
      TabIndex        =   12
      Top             =   8250
      Width           =   480
   End
   Begin VB.Label lblIVA 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "20000"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   280
      Left            =   13275
      TabIndex        =   11
      Top             =   8250
      Width           =   1995
   End
   Begin VB.Label lblTotal 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "30000"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFC0C0&
      Height          =   285
      Left            =   13275
      TabIndex        =   10
      Top             =   8550
      Width           =   1995
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio"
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
      Height          =   285
      Left            =   150
      TabIndex        =   9
      Top             =   225
      Width           =   630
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
    
    rs.Open "select e.*, p.cveproveedor, p.proveedor " & _
        "from EncODCProv e " & _
        "inner join proveedores p on e.proveedor = p.cveproveedor " & _
        " where e.FolioODC = " & Val(txtNumOC), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtProv = rs!cveProveedor
        lblProveedor = rs!Proveedor
        
        txtExplosion = rs!Explosion
        txtObservaciones = rs!observaciones
        dtpFEntrega.Value = rs!FechaEntrega
        lblFGenerada = rs!fechacaptura
        
        If rs!tipo = "A" Then
            lblTipo = "AUTOMATICA"
        Else
            lblTipo = "MANUAL"
        End If
        
        If rs!tipodoc = "A" Then optA.Value = True Else optB.Value = True
        
        If rs!Estatus = "A" Then lblEstatus = "Activa"
        If rs!Estatus = "X" Then lblEstatus = "Cancelada"
        If rs!Estatus = "C" Then lblEstatus = "Concluida"
        rsD.Open "select d.*, m.material as des_mate, ump.unidad " & _
            "from DetODCProv d " & _
            "inner join materiales m on d.Material = m.cvematerial " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            " where d.FolioODC = " & Val(txtNumOC) & " order by d.renglon ", de.cn, adOpenKeyset, adLockReadOnly
        
        If rsD.RecordCount > 0 Then
            With sprDet
                .MaxRows = rsD.RecordCount
                rsD.MoveFirst
                r = 1
                Do While Not rsD.EOF
                    .Row = r
                    
                    .Col = 1: .Text = rsD!Material
                    .Col = 2: .Text = rsD!des_mate
                    .Col = 3: .Text = Format(rsD!Cantidad, "###,###,##0.0000")
                    
                    .Col = 4: .Text = rsD!unidad
                    .Col = 5: .Text = Format(rsD!PU, "#,##0.0000")
                    .Col = 6: .Text = Format(rsD!Cantidad * rsD!PU, "#,##0.0000")
                    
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
    Dim varTasaIVA As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If optB Then
        varTasaIVA = 0
    Else
        rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then varTasaIVA = rs!iva / 100 Else varTasaIVA = 0
    End If
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: varCantidad = Val(Format(.Text, "#0.0000"))
                .Col = 5: varPU = Val(Format(.Text, "#0.0000"))
                .Col = .MaxCols - 1
                .Text = Format(varCantidad * varPU, "#,##0.0000")
                varSuma = varSuma + (varCantidad * varPU)
            Next
            
            lblSubTotal = Format(varSuma, "#,##0.00")
        End If
    End With
    
    lblIVA = Format(varSuma * varTasaIVA, "#,##0.00")
    lblTotal = Format(varSuma + Val(Format(lblIVA, "#0.00")), "#,##0.00")
End Sub

Public Sub GeneraExplosionPorProgyProv()

    On Error GoTo error:
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de explosión.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    rs.Open "select  m.cveMaterial, m.material, p.cveproveedor as cveProv, p.proveedor as proveedor , " & _
        "sum(a.ExistenciaEnProd) as pares, sum( c.consumo * a.ExistenciaEnProd) as cantidad, ump.unidad, M.COSTOA " & _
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
                .Col = 2: .Text = rs!Material
                .Col = 3: .Text = Format(rs!Cantidad, "#,##0.00")
                .Col = 4: .Text = rs!unidad
                .Col = 5: .Text = Format(rs!costoA, "#,##0.00")
                .Col = 6: .Text = Format((rs!costoA * rs!Cantidad), "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existe información para mostrar del programa, o para el programa indicado no se requieren materiales del proveedor seleccionado", vbCritical, "Mensaje": txtExplosion = "": Exit Sub
    End If
    CalculaTotales
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub limpiaObjetos()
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
    optA.Enabled = True
    optB.Enabled = True
    
    optA.Value = False
    optB.Value = False
    If Frame6.Visible Then
        optInd.Enabled = True
        optInd.Value = 0
        'optdiryind.Enabled = True
        'optdiryind.Value = 0
        optDir.Enabled = True
        optDir.Value = 0
    End If
    lblIndica = "NUEVO"
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error:
    If lblIndica <> "NUEVO" Then Exit Sub
    
    If Trim(txtCantidad) = "" Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCantidad.SetFocus: Exit Sub
    If Trim(txtPU) = "" Then MsgBox "Indique el PU", vbCritical, "Mensaje": txtPU.SetFocus: Exit Sub
    If Trim(txtProv) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
    If Trim(txtMaterial) = "" Then MsgBox "Indique el material", vbCritical, "Mensaje:": Me.txtMaterial.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from materiales where cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!Proveedor <> Val(txtProv) Then
        
            If MsgBox("El material seleccionado no pertenece al proveedor indicado. ¿Desea agregarlo?", vbQuestion + vbYesNo + vbDefaultButton2, "Confirmación") = vbNo Then txtMaterial.SetFocus: Exit Sub
            
        End If
    Else
        MsgBox "Error al validar los datos del material.", vbCritical, "Menaje"
        txtMaterial = ""
        Exit Sub
    End If
    'antes de insertar debe revisar si ya esta en el grid
    
    Dim rx
    
    For rx = 1 To sprDet.MaxRows
        sprDet.Row = rx
        sprDet.Col = 1
        If Trim(sprDet.Text) = Trim(txtMaterial) Then
            MsgBox "Este Material ya fue capturado. Verifique!!", vbInformation, "REVISE"
            Exit Sub
        End If
    Next rx
    With sprDet
        .MaxRows = .MaxRows + 1
        .Row = .MaxRows
        
        
        .Col = 1: .Text = Val(txtMaterial)
        .Col = 2: .Text = lblMaterial
        .Col = 3: .Text = Val(Format(txtCantidad, "#0.00"))
        .Col = 4: .Text = lblUnidad
        .Col = 5: .Text = Format(txtPU, "#,##0.0000")
        .Col = 6: .Text = Format(Val(Format(txtPU, "#0.0000")) * Val(Format(txtCantidad, "#0.00")), "#,##0.0000")
    End With

    txtMaterial = ""
    txtPU = ""
    txtCantidad = ""
    
    CalculaTotales
    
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
        If .RecordCount > 0 Then
            .MovePrevious
            
            If .BOF Then .MoveFirst

            txtNumOC = !folioodc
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
    
    Dim varTipoDoc As String
    Dim varTipoMat As String
    
    varTrans = False
    
    ' validaciones
    If Trim(txtProv) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": Exit Sub
    If MsgBox("Confirme que la fecha de entrega es   :   " & dtpFEntrega.Value & ".  ¿Desea continual ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    If Val(txtExplosion) <= 0 Then If MsgBox("No ha indicado el número de explosón, ¿desea continuar generando la OC ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !") = vbNo Then Exit Sub
    
    ' CONFIRMO SI YA SE GENERÓ UNA OC DEL MISMO PROGRAMA Y PROVEEDOR
    If Val(txtExplosion) > 0 Then
        rs.Open "select * from EncODCprov where proveedor = " & Val(txtProv) & " and Explosion = " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then If MsgBox("Previamente ya se generó una OC para el proveedor y el programa indicados. ¿ Desea genera una mas ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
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
    
    If optA Then varTipoDoc = "A" Else varTipoDoc = "B"
    If Frame6.Visible Then
        If optDir Then varTipoMat = "D"
        If optInd Then varTipoMat = "I"
    Else
         varTipoMat = "A"
    End If
    
    If lblIndica = "NUEVO" Then
        de.cn.BeginTrans
        varTrans = True
    
        rs.Open "select isnull(max(folioodc), 0) + 1 as Folio from encODCProv", de.cn, adOpenKeyset, adLockReadOnly
        ' encabezado
        de.cn.Execute "insert EncODCProv values(" & rs!folio & ", " & Val(txtExplosion) & ", '" & Trim(txtProv) & "', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFEntrega.Value) & "', 'A', " & Val(Format(lblSubTotal, "#0.00")) & ", " & Val(Format(lblIVA, "#0.00")) & ", " & Val(Format(lblTotal, "#0.00")) & ", '" & Trim(txtObservaciones) & "', 'M', '" & varTipoDoc & "', " & varUsuario & ", '" & FechaYHoraServidor & "', '', '20010101', '', '20010101', ' ','" & varTipoMat & "')"

        ' detalle
        With sprDet
            For r = 1 To .MaxRows
                .Row = r
                
                varCadena = rs!folio & ", " & r
                
                .Col = 1: varCadena = varCadena & ", " & Val(.Text) ' material
                .Col = 3: varCadena = varCadena & ", " & Val(Format(.Text, "#0.00"))    ' cantidad
                .Col = 5: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))  ' PU
                
                de.cn.Execute "insert DetODCProv values(" & varCadena & ")"
            Next
        End With
        
        de.cn.Execute "insert OCGeneradasXProgProv values (" & Val(txtExplosion) & ", " & Val(txtProv) & ", " & rs!folio & ")"
        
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
        If Me.cbPrecios.Value = 0 Then
        .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cvematerial, m.material, ump.unidad as unidadcpa, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
            "from EncODCProv e " & _
            "inner join proveedores p on e.proveedor = p.cveproveedor " & _
            "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
            "inner join materiales m on d.material = m.cvematerial " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            "Where e.FolioODC = " & Val(txtNumOC) & " order by d.renglon "
        Else
            .lblHImporte = ""
            .lblHPU = ""
            .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, '' as subtotal, '' as iva, '' as total, e.Observaciones, d.renglon, m.cvematerial, m.material, ump.unidad as unidadcpa, d.cantidad, '' as pu , '' as importe " & _
                "from EncODCProv e " & _
                "inner join proveedores p on e.proveedor = p.cveproveedor " & _
                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                "inner join materiales m on d.material = m.cvematerial " & _
                "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                "Where e.FolioODC = " & Val(txtNumOC) & " order by d.renglon "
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
    limpiaObjetos
    lblIndica = "NUEVO"
    txtProv.SetFocus
End Sub

Private Sub btnPDF_Click()
    On Error GoTo error
    Dim rsEmp As ADODB.Recordset
    Set rsEmp = New ADODB.Recordset
    
    Dim oPDF As ActiveReportsPDFExport.ARExportPDF
    'Dim rs As ADODB.Recordset
    'Set rs = New ADODB.Recordset
    
    If Trim(txtNumOC) = "" Then MsgBox "Indique una orden de compra", vbCritical, "Mensaje": Exit Sub
  
    Dim ret As String
    ' Le pasa la leyenda del cuadro de iálogo y el path inicial
    ret = Buscar_Carpeta(" ... Seleccione una carpeta ")
  

   
    With arRepODC
        'rs.Open "select * from EncODCProv ", de.cn, adOpenKeyset, adLockReadOnly
        
        .adoDatos.ConnectionString = de.cn.ConnectionString
        
        If cbPrecios.Value = 0 Then
            .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cvematerial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe, ump.unidad as unidadcpa " & _
                "from EncODCProv e " & _
                "inner join proveedores p on e.proveedor = p.cveproveedor " & _
                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                "inner join materiales m on d.material = m.cvematerial " & _
                "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                "Where e.FolioODC = " & Val(txtNumOC) & " order by d.renglon "
        Else
            .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, '' as Subtotal, '' as IVA, '' as Total, e.Observaciones, d.renglon, m.cvematerial, m.material, d.cantidad, '' as pu, '' as importe, ump.unidad as unidadcpa " & _
                "from EncODCProv e " & _
                "inner join proveedores p on e.proveedor = p.cveproveedor " & _
                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                "inner join materiales m on d.material = m.cvematerial " & _
                "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                "Where e.FolioODC = " & Val(txtNumOC) & " order by d.renglon "
        End If
        '.lblFecImp = FechaYHoraNormalServidor
        
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1200
        .PageSettings.BottomMargin = 300
        
        rsEmp.Open "select e.*, c.Ciudad as DescCd, edo.Estado as desEdo, p.Pais as DescPais " & _
            "from empresa e " & _
            "inner join ciudades c on e.ciudad = c.cveCiudad " & _
            "inner join Estados edo on c.Estado = edo.cveEstado " & _
            "inner join Paises p on edo.Pais = p.cvePais", de.cn, adOpenKeyset, adLockReadOnly
            
        If rsEmp.RecordCount > 0 Then
            .lblDireccion = rsEmp!calle & ",  Ext. " & rsEmp!numext & ",  Int. " & rsEmp!numint
            .lblColonia = rsEmp!colonia
            .lblCiudad = rsEmp!desccd
            .lbltelefonos = rsEmp!telefono
            .lblMail = rsEmp!email
        End If
        
        
        
        arRepODC.Run
        
        Set oPDF = New ActiveReportsPDFExport.ARExportPDF
        oPDF.FileName = ret & "\ODC " & Val(txtNumOC) & " Exp " & Val(txtExplosion) & " Prov " & Val(txtProv) & ".PDF"
        oPDF.Export .Pages
        
        
'        rsproveedores.MoveNext
'        arOrdenCompra.Restart

        .Show
    End With

    MsgBox "Orden generada correctamente", vbInformation, "Orden Compra"
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
    On Error GoTo error
    
    With rsNavega
        If .RecordCount > 0 Then
            .MoveLast
            txtNumOC = !folioodc
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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

Private Sub txtExplosion_Validate(Cancel As Boolean)
   
    
    If Trim(txtExplosion) = "" Or Trim(txtExplosion) = "0" Then
        If Frame6.Visible Then
            If optDir = False And optInd = False Then
                MsgBox "La Orden de compra no viene de una explosion. Seleccione primero el tipo de materiales de la entrada", vbCritical, "Informacion"

                Exit Sub
            End If


        End If
        Exit Sub
    End If
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from explosionDeMP where explosion = " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then
        MsgBox "No existe explosión de MP generada con el número indicado. ", vbCritical, "Mensaje"
        txtExplosion = ""
    Else
        If Frame6.Visible Then
            optDir.Value = True
        End If
    End If
End Sub

Private Sub txtNumOC_Change()
    limpiaObjetos
End Sub

Private Sub txtNumOC_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtNumOC) <> "" Then
            txtNumOC_Validate True
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtNumOC_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtNumOC) = "" Then Exit Sub
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProv_Change()
    lblProveedor = ""
    txtExplosion = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtprov_Validate True
        If Trim(txtProv) <> "" Then txtExplosion.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtprov_Validate(Cancel As Boolean)
    On Error GoTo error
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
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub txtExplosion_Change()
    On Error GoTo error
    sprDet.MaxRows = 0
    CalculaTotales
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtExplosion) <> "" Then
            ' 2020/07/29  Isra.  No genero ninguna explosión para control calzado, ya que este proceso genera el cálculo por lote y no por número de explosión, lo que es confuso
            ' pues en la tabla de EncODCProv el campo donde se guarda el dato del txtExplosión se llama "Explosion" y no programa, lo que confundiría para hacer reportes con estos datos
            'GeneraExplosionPorProgyProv
            
            ' mejor valido que el número de explosión exista, de lo contrario que se genere una orden de compra con número de explosión cero, por ejemplo para todos las compras de materiales que no está en los consumos, que son los indirectos
            txtExplosion_Validate True
        End If
        If Trim(txtExplosion) <> "" Then
            txtMaterial.SetFocus
        Else
            If MsgBox("¿ Desea continuar sin un número de explosión ?", vbQuestion + vbYesNo + vbDefaultButton2, "Mensaje") = vbYes Then txtMaterial.SetFocus
        End If
        
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub Form_Load()
    Set rsNavega = New ADODB.Recordset
    rsNavega.Open "select FolioODC from encodcprov", de.cn, adOpenKeyset, adLockReadOnly
    
    dtpFEntrega.Value = Date
    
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
    rsTipoMat.Close
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    With rsNavega
        If .RecordCount > 0 Then
            .MoveFirst
            txtNumOC = !folioodc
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

            txtNumOC = !folioodc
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
    If lblEstatus = "Cancelada" Or lblEstatus = "Concluida" Then
        MsgBox "La orden de compra no puede ser cancelada"
        Exit Sub
    End If
    'cjeca si no tiene entradas
    Dim rschk As ADODB.Recordset
    Set rschk = New ADODB.Recordset
    rschk.Open "SELECT doc.*,m.material as desmat,ump.unidad, m.costoa, m.costob, (doc.cantidad - ISNULL((SELECT SUM(dk.cantidad) FROM DetKardexMP dk INNER JOIN EncKardexMP ek on dk.FolioKardexMP = ek.FolioKardexMP WHERE dk.Material = doc.material and ek.Estatus <>'C' and ek.Concepto=6  and ek.OC = " & Val(txtNumOC) & " ),0)) as faltante " & _
            "FROM detodcprov doc " & _
            "INNER JOIN materiales m ON doc.material = m.cvematerial " & _
            "INNER JOIN unidadesmp ump ON m.unidadcpa = ump.cveunidad " & _
            "WHERE folioodc = " & Val(txtNumOC) & "  AND (doc.cantidad - ISNULL((SELECT SUM(dk.cantidad) FROM DetKardexMP dk INNER JOIN EncKardexMP ek on dk.FolioKardexMP = ek.FolioKardexMP WHERE dk.Material = doc.material  and ek.Estatus <>'C' and ek.Concepto=6 and ek.OC = " & Val(txtNumOC) & " ),0)) <> cantidad", de.cn, adOpenKeyset, adLockReadOnly
            
        If rschk.RecordCount > 0 Then
            MsgBox "La orden de compra no puede ser cancelada ya que tiene movimientos de entrada."
            Exit Sub
        
        End If
    rschk.Close
    
    
    If MsgBox("Confirme que desea cancelar la OC", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    de.cn.BeginTrans
    de.cn.Execute "update EncODCProv set estatus = 'X' where FolioODC = " & Val(txtNumOC)
    de.cn.Execute "delete OCGeneradasXProgProv where Explosion = " & Val(txtExplosion) & " and proveedor = '" & Trim(txtProv) & "' and numOC = " & Val(txtNumOC)
    'agregue para regresar el estatus a  S para poder a volver a generar
    de.cn.Execute "update ExplosionDeMP set estatus='S' where explosion=" & Val(txtExplosion) & " and proveedor = '" & Trim(txtProv) & "' and material in (select material from detodcprov where FolioODC=" & Val(txtNumOC) & ") "
    de.cn.CommitTrans
    MsgBox "OC Cancelada correctamente", vbInformation, "Mensaje"
    btnNuevo_Click
    Exit Sub
    
error:
    de.cn.RollbackTrans
     MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Change()
    lblMaterial = ""
    txtPU = ""
    lblUnidad = ""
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
    
    If optA.Value = False And optB = False Then MsgBox "Indique el tipo de documento.", vbCritical, "Mesaje": txtMaterial = "": Exit Sub
    
    If optDir = False And optInd = False And optdiryind = False Then
        MsgBox "Seleccione primero el tipo de materiales de la entrada (Directos o Indirectos)", vbCritical, "Informacion"
        txtMaterial = ""
        txtMaterial.SetFocus
        Exit Sub
        
    End If
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    If optDir Then
        rsBus.Open "select m.*,ump.unidad from materiales m INNER join unidadesmp ump ON m.unidadcpa = ump.cveunidad  where M.cvematerial = " & Val(txtMaterial) & " and M.cveMaterial  in (Select distinct Material from consumosXpieza) ", de.cn, adOpenKeyset, adLockReadOnly
    Else
        If optInd Then
            rsBus.Open "select m.*,ump.unidad from materiales m INNER join unidadesmp ump ON m.unidadcpa = ump.cveunidad  where M.cvematerial = " & Val(txtMaterial) & " and M.cveMaterial NOT   in (Select distinct Material from consumosXpieza) ", de.cn, adOpenKeyset, adLockReadOnly
        
        Else
            If optdiryind Then
                rsBus.Open "select m.*,ump.unidad from materiales m INNER join unidadesmp ump ON m.unidadcpa = ump.cveunidad  where M.cvematerial = " & Val(txtMaterial) & "  ", de.cn, adOpenKeyset, adLockReadOnly
            End If
        
        End If
        
    End If
    
    
    If rsBus.RecordCount > 0 Then
        lblMaterial = rsBus!Material
        lblUnidad = rsBus!unidad
        If optA Then txtPU = rsBus!costoA Else txtPU = rsBus!costoB
        txtCantidad.SetFocus
        
    Else
        MsgBox "No existe material con esta clave o bien no es del tipo indicado (Directo, Indirecto)", vbCritical, "Mensaje"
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


