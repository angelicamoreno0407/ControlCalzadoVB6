VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmMObra 
   BackColor       =   &H00BF6624&
   Caption         =   "Mano de Obra"
   ClientHeight    =   8940
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   8940
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Copia"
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
      Height          =   4050
      Left            =   225
      TabIndex        =   9
      Top             =   4425
      Width           =   19770
      Begin VB.CommandButton Command5 
         Caption         =   "Quitar Todo"
         Height          =   240
         Left            =   16425
         TabIndex        =   65
         Top             =   525
         Width           =   1740
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Seleccionar Todo"
         Height          =   240
         Left            =   14550
         TabIndex        =   64
         Top             =   525
         Width           =   1440
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Filtrar x Corrida"
         Height          =   240
         Left            =   11025
         TabIndex        =   60
         Top             =   450
         Width           =   1515
      End
      Begin VB.TextBox txtcorr 
         Height          =   285
         Left            =   9225
         TabIndex        =   59
         Top             =   450
         Width           =   690
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Mostrar Todos"
         Height          =   240
         Left            =   6675
         TabIndex        =   58
         Top             =   450
         Width           =   1440
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Copia Masiva"
         Height          =   1035
         Left            =   18525
         Picture         =   "frmMObra.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   57
         Top             =   2775
         Width           =   735
      End
      Begin FPSpreadADO.fpSpread dgDestino 
         Height          =   3090
         Left            =   5025
         TabIndex        =   56
         Top             =   750
         Width           =   13365
         _Version        =   524288
         _ExtentX        =   23574
         _ExtentY        =   5450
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
         MaxCols         =   12
         MaxRows         =   1
         SpreadDesigner  =   "frmMObra.frx":08CA
      End
      Begin VB.CommandButton btnCopiar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Copiar"
         Height          =   810
         Left            =   3600
         Picture         =   "frmMObra.frx":0F22
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   2925
         Width           =   735
      End
      Begin VB.TextBox txtProductoDestino 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1665
         TabIndex        =   26
         Top             =   2055
         Width           =   800
      End
      Begin VB.CommandButton btnBusProductoDestino 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   2505
         Picture         =   "frmMObra.frx":17EC
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   2055
         Width           =   495
      End
      Begin VB.TextBox txtProductoOrigen 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1740
         TabIndex        =   23
         Top             =   300
         Width           =   800
      End
      Begin VB.CommandButton btnBusProductoOrigen 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   2580
         Picture         =   "frmMObra.frx":1ABC
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   300
         Width           =   495
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000004&
         X1              =   4650
         X2              =   4650
         Y1              =   150
         Y2              =   4050
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Destino Masivo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   195
         Left            =   5100
         TabIndex        =   63
         Top             =   450
         Width           =   1515
      End
      Begin VB.Label lblcorr 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   10125
         TabIndex        =   62
         Top             =   450
         Width           =   1215
      End
      Begin VB.Label Label9 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   8400
         TabIndex        =   61
         Top             =   450
         Width           =   690
      End
      Begin VB.Label Label21 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   375
         TabIndex        =   46
         Top             =   1400
         Width           =   615
      End
      Begin VB.Label lblMarcaOrigen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1575
         TabIndex        =   45
         Top             =   1425
         Width           =   3015
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Combinación:"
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
         Left            =   375
         TabIndex        =   44
         Top             =   1150
         Width           =   1140
      End
      Begin VB.Label lblCombinacionOrigen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1580
         TabIndex        =   43
         Top             =   1150
         Width           =   3000
      End
      Begin VB.Label Label17 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   375
         TabIndex        =   42
         Top             =   920
         Width           =   690
      End
      Begin VB.Label lblCorridaOrigen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1580
         TabIndex        =   41
         Top             =   915
         Width           =   3000
      End
      Begin VB.Label Label15 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   375
         TabIndex        =   40
         Top             =   675
         Width           =   615
      End
      Begin VB.Label lblEstiloOrigen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1580
         TabIndex        =   39
         Top             =   675
         Width           =   3000
      End
      Begin VB.Label Label13 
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
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   375
         TabIndex        =   38
         Top             =   3225
         Width           =   615
      End
      Begin VB.Label lblMarcaDestino 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   1575
         TabIndex        =   37
         Top             =   3225
         Width           =   3000
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Combinación:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   375
         TabIndex        =   36
         Top             =   2970
         Width           =   1140
      End
      Begin VB.Label lblCombinacionDestino 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   1575
         TabIndex        =   35
         Top             =   2970
         Width           =   3000
      End
      Begin VB.Label Label8 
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
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   375
         TabIndex        =   34
         Top             =   2715
         Width           =   690
      End
      Begin VB.Label lblCorridaDestino 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   1575
         TabIndex        =   33
         Top             =   2715
         Width           =   3000
      End
      Begin VB.Label Label2 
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
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   375
         TabIndex        =   32
         Top             =   2475
         Width           =   615
      End
      Begin VB.Label lblEstilolDestino 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H0000FFFF&
         Height          =   225
         Left            =   1575
         TabIndex        =   31
         Top             =   2475
         Width           =   3000
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto destino:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   195
         Left            =   105
         TabIndex        =   27
         Top             =   2130
         Width           =   1515
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto origen:"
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
         Height          =   195
         Left            =   105
         TabIndex        =   24
         Top             =   375
         Width           =   1590
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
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
      Height          =   3495
      Left            =   225
      TabIndex        =   8
      Top             =   825
      Width           =   5970
      Begin VB.CheckBox chkImprimir 
         BackColor       =   &H00BF6624&
         Caption         =   "Imprimir"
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
         Height          =   240
         Left            =   150
         TabIndex        =   55
         Top             =   3150
         Width           =   2415
      End
      Begin VB.TextBox txtCosto 
         Height          =   300
         Left            =   825
         TabIndex        =   28
         Top             =   2775
         Width           =   1395
      End
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   1155
         TabIndex        =   19
         Top             =   270
         Width           =   800
      End
      Begin VB.CommandButton btnBusProducto 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1995
         Picture         =   "frmMObra.frx":1D8C
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   270
         Width           =   495
      End
      Begin VB.TextBox txtFraccion 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   1080
         TabIndex        =   15
         Top             =   2430
         Width           =   800
      End
      Begin VB.CommandButton btnBusFraccion 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1920
         Picture         =   "frmMObra.frx":205C
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   2430
         Width           =   495
      End
      Begin VB.TextBox txtDepartamento 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   930
         TabIndex        =   11
         Top             =   2100
         Width           =   800
      End
      Begin VB.CommandButton btnBusDepartamento 
         BackColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   1770
         Picture         =   "frmMObra.frx":232C
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   2100
         Width           =   495
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1575
         TabIndex        =   54
         Top             =   825
         Width           =   3495
      End
      Begin VB.Label Label20 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   300
         TabIndex        =   53
         Top             =   825
         Width           =   615
      End
      Begin VB.Label lblCorrida 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1575
         TabIndex        =   52
         Top             =   1065
         Width           =   3495
      End
      Begin VB.Label Label16 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   300
         TabIndex        =   51
         Top             =   1065
         Width           =   690
      End
      Begin VB.Label lblCombinacion 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1575
         TabIndex        =   50
         Top             =   1305
         Width           =   3495
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Combinación:"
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
         Left            =   300
         TabIndex        =   49
         Top             =   1305
         Width           =   1140
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1575
         TabIndex        =   48
         Top             =   1545
         Width           =   3495
      End
      Begin VB.Label Label4 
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
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   300
         TabIndex        =   47
         Top             =   1545
         Width           =   615
      End
      Begin VB.Label lblProducto 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   780
         Left            =   150
         TabIndex        =   29
         Top             =   600
         Width           =   5685
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Costo:"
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
         Height          =   195
         Left            =   135
         TabIndex        =   21
         Top             =   2850
         Width           =   675
      End
      Begin VB.Label Label3 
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
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   130
         TabIndex        =   20
         Top             =   345
         Width           =   915
      End
      Begin VB.Label lblFraccion 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2460
         TabIndex        =   17
         Top             =   2475
         Width           =   3435
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Fracción:"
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
         Height          =   195
         Left            =   135
         TabIndex        =   16
         Top             =   2490
         Width           =   915
      End
      Begin VB.Label lblDepartamento 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2325
         TabIndex        =   13
         Top             =   2100
         Width           =   3285
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Depto.:"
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
         Height          =   195
         Left            =   135
         TabIndex        =   12
         Top             =   2130
         Width           =   720
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2900
      MaskColor       =   &H8000000D&
      Picture         =   "frmMObra.frx":25FC
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmMObra.frx":2EC6
      Height          =   735
      Left            =   3600
      MaskColor       =   &H8000000D&
      Picture         =   "frmMObra.frx":3790
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmMObra.frx":405A
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmMObra.frx":4924
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1425
      Picture         =   "frmMObra.frx":4D81
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4800
      Picture         =   "frmMObra.frx":536C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmMObra.frx":5887
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3450
      Left            =   6525
      TabIndex        =   7
      Top             =   900
      Width           =   12135
      _Version        =   524288
      _ExtentX        =   21405
      _ExtentY        =   6085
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
      MaxCols         =   7
      MaxRows         =   1
      SpreadDesigner  =   "frmMObra.frx":5D10
   End
End
Attribute VB_Name = "frmMObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    'If varFiltraGrid Then If Trim(txtProducto) <> "" Then varFiltro = "where Fraccion like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select m.producto , d.cvedepartamento, d.Departamento, f.CveFraccion, f.Fraccion, m.costo  " & _
        "from MObra m " & _
        "inner join deptosprod d on m.departamento = d.cveDepartamento " & _
        "inner join fracciones f on m.fraccion = f.cvefraccion " & _
        " where m.producto = " & Val(txtProducto) & _
        "order by departamento", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!producto
                .Col = 2: .Text = rs!cvedepartamento
                .Col = 3: .Text = rs!departamento
                .Col = 4: .Text = rs!cveFraccion
                .Col = 5: .Text = rs!fraccion
                .Col = 6: .Text = Format(rs!Costo, "#,##0.0000")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub limpiaObjetos()
    txtProducto.Text = ""
    txtDepartamento.Text = ""
    lblDepartamento = ""
    txtFraccion.Text = ""
    lblFraccion = ""
    txtCosto.Text = ""
    chkImprimir.Value = 1
    dgDestino.MaxRows = 0
    chkImprimir = 1
    LlenaGrid
    
End Sub


Private Sub btnBuscaFraccion_Click()
    On Error GoTo error
    varAyudaCatalogo = "Fracciones"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtFraccion = varcveAyuda
    txtFraccion_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBusFraccion_Click()
    On Error GoTo error
    
    varAyudaCatalogo = "Fracciones"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtFraccion = varcveAyuda
    txtFraccion_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBusProducto_Click()
    On Error GoTo error
    varProductoAyuda = 0
    frmAyudaProductos.Show 1
    If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
    txtProducto_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBusProductoDestino_Click()
    On Error GoTo error
    varProductoAyuda = 0
    frmAyudaProductos.Show 1
    If varProductoAyuda > 0 Then txtProductoDestino = varProductoAyuda Else txtProductoDestino = ""
    txtProductoDestino_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBusProductoOrigen_Click()
    On Error GoTo error
    varProductoAyuda = 0
    frmAyudaProductos.Show 1
    If varProductoAyuda > 0 Then txtProductoOrigen = varProductoAyuda Else txtProductoOrigen = ""
    txtProductoOrigen_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnCopiar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    Dim varEnUso As Boolean
    Dim r As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsProducto As ADODB.Recordset
    Set rsProducto = New ADODB.Recordset
  
    varTrans = False
    
    If Trim(txtProductoDestino.Text) = "" Then MsgBox "Debe capturar el producto destino", vbCritical, "Mensaje": txtProductoDestino.SetFocus: Exit Sub
    If Trim(txtProductoOrigen.Text) = "" Then MsgBox "Debe capturar el producto origen", vbCritical, "Mensaje": txtProductoOrigen.SetFocus: Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    rsProducto.Open "select * from productos where cveproducto =" & Val(txtProductoDestino), de.cn, adOpenKeyset, adLockReadOnly
    
    If rsProducto.RecordCount > 0 Then
        If rs.State = 1 Then rs.Close
        rs.Open "select * from mobra where producto  = " & txtProductoDestino, de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            MsgBox "El producto destino ya tiene mano de obra, PROCESO CANCELADO", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            txtProductoDestino = ""
            Exit Sub
        Else
        de.cn.Execute " insert into mobra (producto, departamento, fraccion, costo, imprimir, UsuarioAlta,FechaAlta,Usuariomod,Fechamod) " & _
        "select " & txtProductoDestino & ", departamento, fraccion, costo, imprimir, " & varUsuario & ", '" & FechaYHoraServidor & "',0 ,'20010101' from mobra  Where producto = " & txtProductoOrigen
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro COPIADO con éxito", vbInformation, "Mensaje"
        txtProductoOrigen.Text = ""
        txtProductoDestino.Text = ""
    
        End If
    Else
        MsgBox "El producto destino no existe", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        txtProductoDestino.SetFocus
        Exit Sub
    End If
        
    LlenaGrid
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    Dim varTrans As Boolean
    'Dim varClaveCap As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    varTrans = False

    If Trim(txtProducto.Text) = "" Then MsgBox "Debe capturar el producto", vbExclamation, "Mensaje": txtProducto.SetFocus: Exit Sub
    If Trim(txtDepartamento) = "" Then MsgBox "Indique el departamento", vbCritical, "Mensaje": txtDepartamento.SetFocus: Exit Sub
    If Trim(txtFraccion) = "" Then MsgBox "Indique la fracción", vbCritical, "Mensaje": txtFraccion.SetFocus: Exit Sub
    If Trim(txtCosto) = "" Then MsgBox "Indique el costo", vbCritical, "Mensaje": txtCosto.SetFocus: Exit Sub
    'aqui primero checa que no se capture doble la fraccion
    
    
    de.cn.BeginTrans
    varTrans = True
    
    ' busco el producto para ver si ya está liberado o revisado, si es asi, ya no se permite modificar la mano de obra para que no se modifique el costo del producto hasta que autoricen este tipo de cambio
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        '  2020/07/09  Isra. a petición de Mayela de Apoort por el momento no validar este dato, reanudar la validación cuando me diga, aprox en 22 días.
        
        'If rs!consumosliberados = 1 Then MsgBox "Consumos ya liberados. No se permite la modificación de este producto. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        'If rs!consumosrevisados = 1 Then MsgBox "Consumos ya revisados. No se permite la modificación de este producto. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
        If rs!consumosliberados = 1 Then If MsgBox("Consumos ya liberados. ¿Desea continuar con la modificación de la mano de obra?.", vbQuestion + vbYesNo + vbDefaultButton1, "Confirmación") = vbNo Then de.cn.RollbackTrans: Exit Sub
        
    Else
        MsgBox "No se localiza el producto para verificar su estatus. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    End If
    
    If rs.State = 1 Then rs.Close
    rs.Open "select * from mobra where producto = " & Val(txtProducto) & " and departamento = " & Val(txtDepartamento) & " and fraccion = " & Val(txtFraccion), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
         If MsgBox("¿Deseo modificar el costo de la mano de obra para este producto?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡C O N F I R M A C I Ó N") = vbNo Then de.cn.RollbackTrans: Exit Sub
         de.cn.Execute "update MObra  set costo = " & Val(Format(txtCosto, "#0.0000")) & ", imprimir = " & chkImprimir.Value & ", usuariomod = '" & varUsuario & "', fechaMod = '" & FechaYHoraServidor & "' where producto = " & Val(txtProducto) & " and departamento = " & Val(txtDepartamento) & " and fraccion = " & Val(txtFraccion)
         MsgBox "Registro modificado con éxito", vbInformation, "Mensaje"
    Else
        Dim xr
        For xr = 1 To sprDet.MaxRows
            sprDet.Row = xr
            sprDet.Col = 4
            If txtFraccion = sprDet.Text Then
                MsgBox "La fraccion ya ha sido capturada. No se permiten duplicados"
                de.cn.RollbackTrans
                Exit Sub
            End If
        Next xr
        de.cn.Execute "insert mobra values (" & Val(txtProducto) & ", " & Val(txtDepartamento) & " , " & Val(txtFraccion) & ", " & Val(Format(txtCosto, "#0.0000")) & ", " & chkImprimir.Value & ", '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101')"
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    End If
    
    de.cn.CommitTrans
    varTrans = False
    
    'btnNuevo_Click
    txtFraccion = ""
    chkImprimir = 1
    txtFraccion.SetFocus
    
    LlenaGrid
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
    
End Sub

Private Sub btnImprimir_Click()
    frmImprimeReportedeManodeObra.Show
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    'lblIndica.Caption = ""
    If rsNavega.RecordCount > 0 Then
        rsNavega.MovePrevious
        If rsNavega.BOF Then rsNavega.MoveFirst
        
        txtProducto = rsNavega!Clave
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
    
    If Trim(txtProducto.Text) = "" Then MsgBox "Debe capturar el producto", vbExclamation, "Mensaje": txtProducto.SetFocus: Exit Sub

    Dim varResp As Integer
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    rsBuscar.Open "Select * from mobra where producto = " & Val(Trim(txtProducto)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtProducto), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    de.cn.Execute "delete mobra where producto = " & Val(Trim(txtProducto))
    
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
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = "" Then Exit Sub
    txtProducto = varcveAyuda
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    varFiltraGrid = False
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error

    limpiaObjetos
    txtProducto.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveFirst
        txtProducto = rsNavega!Clave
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
        txtProducto = rsNavega!Clave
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
        txtProducto = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Command1_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    Dim varEnUso As Boolean
    Dim r As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsProducto As ADODB.Recordset
    Set rsProducto = New ADODB.Recordset
  
    varTrans = False
    
    Dim resp
    resp = MsgBox("Este proceso es irreversible. ESTA SEGURO?", vbYesNo, "Cuidado")
    If resp = vbNo Then
        Exit Sub
    End If
    If Trim(txtProductoOrigen.Text) = "" Then MsgBox "Debe capturar el producto origen", vbCritical, "Mensaje": txtProductoOrigen.SetFocus: Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
 '''' cliclo
 Dim x
 For x = 1 To dgDestino.MaxRows
    dgDestino.Row = x
    dgDestino.Col = 1
    If dgDestino.Value = 1 Then
        dgDestino.Col = 2
        Set rsProducto = New ADODB.Recordset
        rsProducto.Open "select * from productos where cveproducto =" & Val(dgDestino.Text), de.cn, adOpenKeyset, adLockReadOnly
        
        If rsProducto.RecordCount > 0 Then
            If rs.State = 1 Then rs.Close
            rs.Open "select * from mobra where producto  = " & dgDestino.Text, de.cn, adOpenKeyset, adLockReadOnly
            
            If rs.RecordCount > 0 Then
                'borra la mano de obra
                de.cn.Execute "delete from mobra where  producto  = " & dgDestino.Text
            End If
            de.cn.Execute " insert into mobra (producto, departamento, fraccion, costo, imprimir, UsuarioAlta,FechaAlta,Usuariomod,Fechamod) " & _
            "select " & dgDestino.Text & ", departamento, fraccion, costo, imprimir, " & varUsuario & ", '" & FechaYHoraServidor & "',0 ,'20010101' from mobra  Where producto = " & txtProductoOrigen
            
            
   
        Else
            MsgBox "El producto destino no existe", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            txtProductoOrigen.SetFocus
            Exit Sub
        End If
    End If
Next x
 'fin ciclo
    de.cn.CommitTrans
    varTrans = False
    MsgBox "Registros COPIADOS con éxito", vbInformation, "Mensaje"
        txtProductoOrigen.Text = ""
        txtProductoDestino.Text = ""
        dgDestino.MaxRows = 0
        LlenaGrid
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"

End Sub

Private Sub Command2_Click()
If Trim(txtProductoOrigen) = "" Then
    MsgBox "Seleccione un porducto de Origen", vbInformation, "Error"
    Exit Sub
End If

Dim rsPO As ADODB.Recordset
Set rsPO = New ADODB.Recordset
rsPO.Open "select * from vwproductos where cveproducto = " & txtProductoOrigen & "", de.cn, adOpenKeyset, adLockReadOnly
If rsPO.RecordCount = 0 Then
    MsgBox "Seleccione un porducto de Origen Valido", vbInformation, "Error"
    Exit Sub
End If

Dim rsPD As ADODB.Recordset
Set rsPD = New ADODB.Recordset
rsPD.Open "Select * from vwproductos where cveestilo= " & rsPO!cveestilo & " and cveproducto<> " & txtProductoOrigen & "", de.cn, adOpenKeyset, adLockReadOnly
dgDestino.MaxRows = 0
dgDestino.MaxRows = rsPD.RecordCount
Dim x
For x = 1 To rsPD.RecordCount
dgDestino.Row = x
dgDestino.Col = 2
dgDestino.Text = rsPD!Cveproducto
dgDestino.Col = 3
dgDestino.Text = rsPD!cveestilo
dgDestino.Col = 4
dgDestino.Text = rsPD!Estilo
dgDestino.Col = 5
dgDestino.Text = rsPD!cvecorrida
dgDestino.Col = 6
dgDestino.Text = rsPD!Corrida
dgDestino.Col = 7
dgDestino.Text = rsPD!cvecombinacion
dgDestino.Col = 8
dgDestino.Text = rsPD!Combinacion
dgDestino.Col = 9
dgDestino.Text = rsPD!cvemarca
dgDestino.Col = 10
dgDestino.Text = rsPD!marca
dgDestino.Col = 11
dgDestino.Text = rsPD!cvecliente
dgDestino.Col = 12
dgDestino.Text = rsPD!cliente
rsPD.MoveNext
Next x

End Sub

Private Sub Command3_Click()
If Trim(txtProductoOrigen) = "" Then
    MsgBox "Seleccione un porducto de Origen", vbInformation, "Error"
    Exit Sub
End If

Dim rsPO As ADODB.Recordset
Set rsPO = New ADODB.Recordset
rsPO.Open "select * from vwproductos where cveproducto = " & txtProductoOrigen & "", de.cn, adOpenKeyset, adLockReadOnly
If rsPO.RecordCount = 0 Then
    MsgBox "Seleccione un porducto de Origen Valido", vbInformation, "Error"
    Exit Sub
End If

Dim rsPD As ADODB.Recordset
Set rsPD = New ADODB.Recordset
rsPD.Open "Select * from vwproductos where cveestilo= " & rsPO!cveestilo & " and cveproducto<> " & txtProductoOrigen & " and cvecorrida=" & txtcorr & " ", de.cn, adOpenKeyset, adLockReadOnly
dgDestino.MaxRows = 0
dgDestino.MaxRows = rsPD.RecordCount
Dim x
For x = 1 To rsPD.RecordCount
dgDestino.Row = x
dgDestino.Col = 2
dgDestino.Text = rsPD!Cveproducto
dgDestino.Col = 3
dgDestino.Text = rsPD!cveestilo
dgDestino.Col = 4
dgDestino.Text = rsPD!Estilo
dgDestino.Col = 5
dgDestino.Text = rsPD!cvecorrida
dgDestino.Col = 6
dgDestino.Text = rsPD!Corrida
dgDestino.Col = 7
dgDestino.Text = rsPD!cvecombinacion
dgDestino.Col = 8
dgDestino.Text = rsPD!Combinacion
dgDestino.Col = 9
dgDestino.Text = rsPD!cvemarca
dgDestino.Col = 10
dgDestino.Text = rsPD!marca
dgDestino.Col = 11
dgDestino.Text = rsPD!cvecliente
dgDestino.Col = 12
dgDestino.Text = rsPD!cliente
rsPD.MoveNext
Next x


End Sub

Private Sub Command4_Click()
Dim x
For x = 1 To dgDestino.MaxRows
    dgDestino.Row = x
    dgDestino.Col = 1
    dgDestino.Value = 1
    
Next x
End Sub

Private Sub Command5_Click()
Dim x
For x = 1 To dgDestino.MaxRows
    dgDestino.Row = x
    dgDestino.Col = 1
    dgDestino.Value = 0
    
Next x
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select producto as clave from mobra order by departamento", de.cn, adOpenKeyset, adLockReadOnly

    LlenaGrid

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select m.producto, d.cvedepartamento, d.departamento, f.cvefraccion, f.fraccion, costo from MObra m " & _
    "inner join deptosProd d on  m.departamento = d.cveDepartamento " & _
    "inner join fracciones f on m.fraccion = f.cvefraccion where producto = " & Val(txtProducto.Text), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        
        txtProducto.Text = rs!producto
        txtDepartamento.Text = rs!cvedepartamento
        lblDepartamento = rs!departamento
        txtFraccion.Text = rs!cveFraccion
        lblFraccion = rs!fraccion
        txtCosto.Text = rs!Costo
        
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtProducto)
    Else
        btnNuevo_Click
    End If
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Height = Me.Height - 2000
    'sprDet.Width = Me.Width - 7100
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    With sprDet
        If Col = .MaxCols Then
            Dim varProducto As Double
            Dim rs As ADODB.Recordset
            Dim varFraccion As Double
            Dim varDescFrac As String
            
            Set rs = New ADODB.Recordset
            
            .Row = Row
            .Col = 1: varProducto = Val(.Text)
            .Col = 4: varFraccion = Val(.Text)
            .Col = 5: varDescFrac = Trim(.Text)
            
            '' Checar en destajos
            ''If rs.RecordCount > 0 Then MsgBox "Pieza utilizada actualmente en los destajos. No se permite eliminarla de los consumos. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
            If MsgBox("Desea eliminar la fracción   :   " & varDescFrac & ",      del  producto   :  " & varProducto, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡C O N F I R M A C I Ó N") = vbNo Then Exit Sub
            'If MsgBox("Desea eliminar la mano de obra del producto :  " & varProducto, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
            
            de.cn.Execute "Delete mobra  where  producto = " & Val(varProducto) & " and fraccion = " & varFraccion
            
            .DeleteRows Row, 1
            .MaxRows = .MaxRows - 1
            'LimpiaObjetos
            txtProducto.SetFocus
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    With sprDet
        If .MaxRows > 0 Then
            .Row = Row
            .Col = 1
            txtProducto = Val(.Text)
            'rsNavega.Requery
            'rsNavega.MoveFirst
            'rsNavega.Find "clave = " & Val(.Text)
            txtProducto_Validate True
            .Row = Row
            .Col = 2: txtDepartamento = Val(.Text)
            txtDepartamento_Validate True
            
            .Col = 4: txtFraccion = Val(.Text)
            txtFraccion_Validate True
            
            .Col = 6: txtCosto = .Text
            chkImprimir = 0
             Dim busImp As ADODB.Recordset
             Set busImp = New ADODB.Recordset
                 busImp.Open "select m.producto , d.cvedepartamento, d.Departamento, f.CveFraccion, f.Fraccion, m.costo, m.Imprimir  " & _
            "from MObra m " & _
            "inner join deptosprod d on m.departamento = d.cveDepartamento " & _
            "inner join fracciones f on m.fraccion = f.cvefraccion " & _
            " where m.producto = " & Val(txtProducto) & _
            " and d.cvedepartamento = " & txtDepartamento & " and f.cvefraccion= " & txtFraccion & " order by departamento", de.cn, adOpenKeyset, adLockReadOnly
            If busImp.RecordCount > 0 Then
                chkImprimir = busImp!imprimir
            Else
                chkImprimir = 0
            End If
            busImp.Close
            varLlenaGrid = False
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_GotFocus()
    limpiaObjetos
End Sub


Private Sub txtCorr_Change()
dgDestino.MaxRows = 0
End Sub

Private Sub txtCorr_KeyPress(KeyAscii As Integer)
On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtcorr) = "" Then
            varAyudaCatalogo = "Corridas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtcorr = varcveAyuda
        End If
        txtcorr_Validate True
        Command3.SetFocus
        Exit Sub
    End If
    
'    varFiltraGrid = True
'    varLlenaGrid = True
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtcorr_Validate(Cancel As Boolean)
On Error GoTo error
    If Trim(txtcorr) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from corridas where cvecorrida = " & Val(txtcorr), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        
        lblcorr = rs!Corrida
        
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtcorr = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCosto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtCosto, KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDepartamento_Change()
    lblDepartamento = ""
End Sub

Private Sub txtDepartamento_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtDepartamento) = "" Then
            varAyudaCatalogo = "DeptosProd"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtDepartamento = varcveAyuda
        End If
        
        txtDepartamento_Validate True
        txtFraccion.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDepartamento_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtDepartamento) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvedepartamento as clave, departamento as descripcion from DeptosProd  where cvedepartamento = " & Val(txtDepartamento), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtDepartamento = rs!Clave
        lblDepartamento = rs!Descripcion
    Else
        MsgBox "No existe departamento con esta clave", vbCritical, "Mensaje"
        txtDepartamento = ""
        txtDepartamento.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBusDepartamento_Click()
    On Error GoTo error
    
    varAyudaCatalogo = "DeptosProd"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtDepartamento = varcveAyuda
    txtDepartamento_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub txtDescripcion_Change()
    On Error GoTo error
    If varLlenaGrid Then LlenaGrid
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
End Sub

Private Sub txtFraccion_Change()
    lblFraccion = ""
    txtCosto = ""
End Sub

Private Sub txtFraccion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtFraccion) = "" Then
            varAyudaCatalogo = "Fracciones"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtFraccion = varcveAyuda
        End If
        
        txtFraccion_Validate True
        txtCosto.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFraccion_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtFraccion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvefraccion as clave, fraccion as descripcion from fracciones where cvefraccion = " & Val(txtFraccion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtFraccion = rs!Clave
        lblFraccion = rs!Descripcion
    Else
        MsgBox "No existe fracción con esta clave", vbCritical, "Mensaje"
        txtFraccion = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Change()
    lblEstilo = ""
    lblCorrida = ""
    lblCombinacion = ""
    lblMarca = ""
    
    sprDet.MaxRows = 0
    txtDepartamento.Text = ""
    lblDepartamento = ""
    txtFraccion.Text = ""
    lblFraccion = ""
    txtCosto.Text = ""
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            varProductoAyuda = 0
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
        End If
    
        txtProducto_Validate True
        txtDepartamento.SetFocus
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
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsProducto As ADODB.Recordset
    Set rsProducto = New ADODB.Recordset
    
    If rsProducto.State = 1 Then rsProducto.Close
    rsProducto.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
    If rsProducto.RecordCount > 0 Then
        If rs.State = 1 Then rs.Close
'        rs.Open "select m.producto, d.cvedepartamento, d.departamento, f.cvefraccion, f.fraccion, costo from MObra m " & _
'        "inner join deptosProd d on  m.departamento = d.cveDepartamento " & _
'        "inner join fracciones f on m.fraccion = f.cvefraccion where producto = " & Val(txtProducto.Text), de.cn, adOpenKeyset, adLockReadOnly
        
        rs.Open "select cveproducto, estilo, corrida, combinacion, marca, horma, isnull(suela.suela, '** Sin suela **, ')  + ' ' + cliente as descripcion " & _
            "from vwProductos vwp " & _
            "left join (select producto, m.material as suela " & _
                            "from ConsumosXPieza cp " & _
                            "inner join materiales m on cp.material = m.cvematerial " & _
                            "where m.suela = 1) suela on vwp.cveproducto = suela.producto " & _
            "where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            txtProducto.Text = rs!Cveproducto
            lblEstilo = rs!Estilo
            lblCorrida = rs!Corrida
            lblCombinacion = rs!Combinacion
            lblMarca = rs!marca
'            txtDepartamento.Text = rs!cvedepartamento
'            lblDepartamento = rs!departamento
'            txtFraccion.Text = rs!cveFraccion
'            lblFraccion = rs!Fraccion
'            txtCosto.Text = rs!costo
            LlenaGrid
        Else
            txtProducto.Text = rsProducto!Cveproducto
        End If
       
    Else
        MsgBox "No existe el producto con esta clave", vbCritical, "Mensaje"
        txtProducto = ""
        txtProducto.SetFocus
        
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub txtProductoDestino_Change()
    lblEstilolDestino = ""
    lblCorridaDestino = ""
    lblCombinacionDestino = ""
    lblMarcaDestino = ""
End Sub

Private Sub txtProductoDestino_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProductoDestino) = "" Then
            varProductoAyuda = 0
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProductoDestino = varProductoAyuda Else txtProductoDestino = ""
        End If
    
        txtProductoDestino_Validate True
        If Trim(txtProductoDestino) <> "" Then btnCopiar.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtProductoDestino_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtProductoDestino) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
     
    
    rs.Open "select * from mobra where producto = " & Val(txtProductoDestino), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then MsgBox "El producto destino ya tiene registro en mano de obra, PROCESO CANCELADO", vbExclamation, "Mensaje": txtProductoDestino = "": Exit Sub
    rs.Close
    
    rs.Open "select cveproducto, estilo, corrida, combinacion, marca, horma, isnull(suela.suela, '** Sin suela **, ')  + ' ' + cliente as descripcion " & _
            "from vwProductos vwp " & _
            "left join (select producto, m.material as suela " & _
                            "from ConsumosXPieza cp " & _
                            "inner join materiales m on cp.material = m.cvematerial " & _
                            "where m.suela = 1) suela on vwp.cveproducto = suela.producto " & _
            "where cveproducto = " & Val(txtProductoDestino), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtProductoDestino.Text = rs!Cveproducto
        lblEstilolDestino = rs!Estilo
        lblCorridaDestino = rs!Corrida
        lblCombinacionDestino = rs!Combinacion
        lblMarcaDestino = rs!marca
    Else
        MsgBox "El producto indicado no existe, PROCESO CANCELADO", vbExclamation, "Mensaje"
        txtProductoDestino.Text = ""
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProductoOrigen_Change()
    lblEstiloOrigen = ""
    lblCorridaOrigen = ""
    lblCombinacionOrigen = ""
    lblMarcaOrigen = ""
    dgDestino.MaxRows = 0
End Sub

Private Sub txtProductoOrigen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProductoOrigen) = "" Then
            varProductoAyuda = 0
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProductoOrigen = varProductoAyuda Else txtProductoOrigen = ""
        End If
    
        txtProductoOrigen_Validate True
        If Trim(txtProductoOrigen) <> "" Then txtProductoDestino.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProductoOrigen_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtProductoOrigen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from mobra where producto = " & Val(txtProductoOrigen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then MsgBox "El producto origen no tiene registro en mano de obra, PROCESO CANCELADO", vbExclamation, "Mensaje": txtProductoOrigen = "": Exit Sub
    rs.Close
    
    rs.Open "select cveproducto, estilo, corrida, combinacion, marca, horma, isnull(suela.suela, '** Sin suela **, ')  + ' ' + cliente as descripcion " & _
            "from vwProductos vwp " & _
            "left join (select producto, m.material as suela " & _
                            "from ConsumosXPieza cp " & _
                            "inner join materiales m on cp.material = m.cvematerial " & _
                            "where m.suela = 1) suela on vwp.cveproducto = suela.producto " & _
            "where cveproducto = " & Val(txtProductoOrigen), de.cn, adOpenKeyset, adLockReadOnly
            

    If rs.RecordCount > 0 Then
        txtProductoOrigen = rs!Cveproducto
        lblEstiloOrigen = rs!Estilo
        lblCorridaOrigen = rs!Corrida
        lblCombinacionOrigen = rs!Combinacion
        lblMarcaOrigen = rs!marca
    Else
        MsgBox "El producto indicado no existe, PROCESO CANCELADO", vbExclamation, "Mensaje"
        txtProductoOrigen.Text = ""
        txtProductoOrigen.SetFocus
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
