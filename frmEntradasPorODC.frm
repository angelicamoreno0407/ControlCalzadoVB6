VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEntradasXPrograma 
   BackColor       =   &H00BF6624&
   ClientHeight    =   9450
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15885
   LinkTopic       =   "Form1"
   ScaleHeight     =   9450
   ScaleWidth      =   15885
   StartUpPosition =   3  'Windows Default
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
      TabIndex        =   56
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
      TabIndex        =   53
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
      TabIndex        =   48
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
      TabIndex        =   47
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
      Left            =   12840
      TabIndex        =   46
      Top             =   5760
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
      TabIndex        =   45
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
      Left            =   13725
      TabIndex        =   42
      Top             =   4920
      Width           =   1215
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
      Left            =   12600
      TabIndex        =   41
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
      TabIndex        =   39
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
      TabIndex        =   37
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
      TabIndex        =   30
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
      TabIndex        =   29
      Top             =   720
      Width           =   615
   End
   Begin VB.CommandButton btnTraer 
      Height          =   495
      Left            =   3360
      Picture         =   "frmEntradasXPrograma.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   1320
      Width           =   1815
   End
   Begin VB.TextBox txtObs 
      Height          =   405
      Left            =   1560
      TabIndex        =   25
      Top             =   7920
      Width           =   7305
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
      TabIndex        =   23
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
      TabIndex        =   20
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
      TabIndex        =   12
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
      TabIndex        =   11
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
      TabIndex        =   10
      Top             =   135
      Width           =   1335
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   850
      Left            =   5760
      Picture         =   "frmEntradasXPrograma.frx":07E9
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Imprimir"
      Top             =   8520
      Width           =   750
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      CausesValidation=   0   'False
      Height          =   850
      Left            =   4920
      Picture         =   "frmEntradasXPrograma.frx":0CD1
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   8520
      Width           =   750
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   850
      Left            =   4080
      Picture         =   "frmEntradasXPrograma.frx":11DA
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8520
      Width           =   750
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   850
      Left            =   7560
      Picture         =   "frmEntradasXPrograma.frx":17C5
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   8520
      Visible         =   0   'False
      Width           =   750
   End
   Begin VB.CommandButton btnImprime 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   850
      Left            =   6720
      Picture         =   "frmEntradasXPrograma.frx":1C4E
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir"
      Top             =   8520
      Visible         =   0   'False
      Width           =   750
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
      Picture         =   "frmEntradasXPrograma.frx":20CC
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3720
      Width           =   1935
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Siguiente"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1620
      Picture         =   "frmEntradasXPrograma.frx":2B57
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   8490
      Width           =   735
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Anterior"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   880
      Picture         =   "frmEntradasXPrograma.frx":2F44
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   8490
      Width           =   735
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Primero"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   135
      Picture         =   "frmEntradasXPrograma.frx":3308
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8490
      Width           =   735
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Último"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2350
      Picture         =   "frmEntradasXPrograma.frx":36F2
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8490
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3525
      Left            =   120
      TabIndex        =   13
      Top             =   4320
      Width           =   11745
      _Version        =   524288
      _ExtentX        =   20717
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
      SpreadDesigner  =   "frmEntradasXPrograma.frx":3ACA
   End
   Begin MSComCtl2.DTPicker dtpFEcha 
      Height          =   435
      Left            =   12600
      TabIndex        =   34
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
      Format          =   68616193
      CurrentDate     =   43489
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
      TabIndex        =   57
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
      TabIndex        =   55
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
      TabIndex        =   54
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
      TabIndex        =   52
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
      TabIndex        =   51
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
      TabIndex        =   50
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
      TabIndex        =   49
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
      TabIndex        =   44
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
      Left            =   13440
      TabIndex        =   43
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
      TabIndex        =   40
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
      TabIndex        =   38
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
      TabIndex        =   36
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
      TabIndex        =   35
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
      Left            =   12960
      TabIndex        =   33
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
      TabIndex        =   32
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
      TabIndex        =   31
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
      TabIndex        =   28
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
      TabIndex        =   26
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
      TabIndex        =   24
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
      TabIndex        =   22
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
      TabIndex        =   21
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
      TabIndex        =   19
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
      TabIndex        =   18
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
      TabIndex        =   17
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
      TabIndex        =   16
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
      Left            =   6120
      TabIndex        =   15
      Top             =   120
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
      TabIndex        =   14
      Top             =   840
      Width           =   2130
   End
End
Attribute VB_Name = "frmEntradasXPrograma"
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

Private Sub Traer()
    
    If Trim(txtODC) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Dim rsD As ADODB.Recordset
    Dim rsE As ADODB.Recordset
    Set rsE = New ADODB.Recordset
    Dim r As Integer

    Set rs = New ADODB.Recordset
    Set rsD = New ADODB.Recordset

    sprDet.MaxRows = 0

    rs.Open "select *, p.cveproveedor, p.proveedor " & _
        "from EncODCProv e " & _
        "inner join proveedores p on e.proveedor = p.cveproveedor " & _
        " where e.FolioODC = " & Val(txtODC), de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        If rs!Estatus = "G" Then
        MsgBox "Este numero de orden ya fue aplicada, ya no se pueden dar mas entradas para esta orden.!PROCESO CANCELADO¡", vbExclamation: txtODC.SetFocus: Exit Sub
    Else
        txtProv = rs!cveproveedor
        lblProveedor = rs!Proveedor

        txtExplosion = rs!Explosion
        'txtObservaciones = rs!Observaciones
        'dtpFEntrega.Value = rs!FechaEntrega
        'lblFGenerada = rs!fechacaptura

        If rs!Estatus = "A" Then lblEstatus = "Activa"
        If rs!Estatus = "X" Then lblEstatus = "Cancelada"

        rsD.Open "select d.*, m.material as des_mate, ump.unidad, m.CostoA " & _
            "from DetODCProv d " & _
            "inner join materiales m on d.Material = m.cvematerial " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad" & _
            " where d.FolioODC = " & Val(txtODC), de.cn, adOpenKeyset, adLockReadOnly

        If rsD.RecordCount > 0 Then
            With sprDet
                rsD.MoveFirst
                r = 1

                        Do While Not rsD.EOF
                            If rsE.State = 1 Then rsE.Close
                            rsE.Open "select det.material,sum(det.cantidad) as dcan_entr from enckardexmp enc " & _
                            "inner join detkardexmp det on enc.folioKardexMp = det.folioKardexMp " & _
                            "inner join conceptosmovmp c on  enc.concepto = c.cveconcepto " & _
                            "Where c.efecto = 'E' AND enc.OC = " & Val(txtODC) & " And det.material = " & rsD!material & " group by det.material", de.cn, adOpenKeyset, adLockReadOnly

                            
                            
                            
                            With sprDet
                           
                            If rsE.RecordCount > 0 Then
                                If Format(rsE!dcan_entr, "#,##0.00") + Format(rsD!cantidad, "#,##0.00") < Format(rsD!cantidad, "#,##0.00") Then
                                    .MaxRows = .MaxRows + 1
                                    .Row = .MaxRows
                                    .Col = 1: .Text = rsD!material
                                    .Col = 2: .Text = rsD!des_mate
                                    .Col = 3: .Text = rsD!unidad
                                    '.Col = 4: .Text = Format(rsD!Cantidad, "#,##0.00")
                                    .Col = 4: .Text = Format(rsD!cantidad - rsE!dcan_entr, "###,###,##0.0000")
                                    .Col = 5: .Text = (Format((rsD!costoa), "#,##0.0000"))
                                    '.Col = 5: .Text = Int(rsD!costoa * 10 ^ Int(rsD!costoa) - rsD!costoa + 1 / 2) / 10 ^ Int(rsD!costoa) - rsD!costoa
                                    .Col = 6: .Text = Format((rsD!cantidad - rsE!dcan_entr) * rsD!pu, "#,##0.00")
                        
                                End If

                            Else
                                .MaxRows = .MaxRows + 1
                                .Row = .MaxRows

                                .Col = 1: .Text = rsD!material
                                .Col = 2: .Text = rsD!des_mate
                                .Col = 3: .Text = rsD!unidad
                                .Col = 4: .Text = Format(rsD!cantidad, "###,###,##0.0000")
                               ' .Col = 5: .Text = (Format(Round(rsD!pu, 1), "#,##0.00"))
                                .Col = 5: .Text = Format(CDbl(Int(rsD!pu * 10 ^ 0.501) / 10 ^ 2) + rsD!pu, "###,###,##0.0000")
                                .Col = 6: .Text = Format(rsD!cantidad * rsD!pu, "#,##0.00")
                            End If
                            End With
                r = r + 1
                rsD.MoveNext
            Loop
            End With

            CalculaTotales
            'LimpiaVacios
            txtExplosion.Enabled = False

        Else
            MsgBox "No se localiza detalle de la orden de compra", vbCritical, "Mensaje"
        End If
        End If
    Else
        MsgBox "No existen datos con el folio indicado", vbCritical, "Mensaje"
        txtODC = ""
    End If
    Me.txtFactura.SetFocus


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
    
    Dim rs As ADODB.Recordset
    Dim rsD As ADODB.Recordset
    Dim r As Integer
    
    Set rs = New ADODB.Recordset
    Set rsD = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    If rs.State = 1 Then rs.Close
    
    rs.Open "select ee.foliokardexmp,ee.fechamov, ee.tipo, ee.referencia, ee.proveedor as cveprov, p.proveedor as nomprov, ee.subtotal, ee.descuento, ee.iva, ee.total, ee.OC,de.material as cvemat, m.material as desmat,ump.unidad, de.cantidad, de.pu,de.importe, ee.Explosion   " & _
    "from enckardexmp ee " & _
    "inner join detkardexmp de on ee.foliokardexmp = de.foliokardexmp " & _
    "inner join conceptosmovmp con on ee.concepto = con.cveconcepto AND con.efecto = 'E' " & _
    "inner join proveedores p on ee.proveedor = p.cveproveedor " & _
    "inner join materiales m on de.material = m.cvematerial " & _
    "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
    "left join EncODCProv eo on ee.OC = eo.FolioODC   " & _
    "Where ee.foliokardexmp = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtODC = rs!oc
        txtProv = rs!cveProv
        txtExplosion = rs!Explosion
        lblProveedor = rs!nomprov
        txtFactura = rs!referencia
        txtPorcentajeDesc = rs!descuento
        
        
'        txtDescto = rs!des_entr
'        txtIva = rs!iva_entr
'        txtSubTotal = rs!sub_entr
'        txtTotal = rs!tot_entr
        
       
        
        'txtObs = rs!Observaciones
        dtpFEcha.Value = rs!fechamov
        
        
        If rs!TIPO = "A" Then optA = True
        If rs!TIPO = "B" Then optB = True
    
        With sprDet
            .MaxRows = rs.RecordCount
            rs.MoveFirst
            r = 1
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvemat
                .Col = 2: .Text = rs!desmat
                .Col = 3: .Text = rs!unidad
                .Col = 4: .Text = Format(rs!cantidad, "###,###,##0.0000")
                .Col = 5: .Text = Format(rs!pu, "#,##0.00")
                .Col = 6: .Text = Format(rs!pu * rs!cantidad, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
        
            lblIndica = "CONSULTA"
            CalculaTotales
    Else
        MsgBox "No existen datos con el folio indicado o no es una entrada por orden de compra", vbCritical, "Mensaje"
        txtFolio = ""
    End If
    CalculaTotales
End Sub



Private Sub LimpiaObjetos()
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
    Dim varSuma As Double
    Dim r As Integer
    Dim varCantidad As Double
    Dim varPU As Double
    Dim varPorcentajeDesc As Double
    Dim varDesctoPesos As Double
    
    
    varIVA = 0
    Descto = 0
    subTotal = 0
    Total = 0
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
'
'                .Col = 4: varCantidad = val((.Text))
'                .Col = 5: varPU = val(Format(.Text, "#,##0.00"))
'
'                .Col = .MaxCols - 1
'                .Text = Format(varCantidad * varPU, "#,##0.00")
                    
'


                .Col = 6: varPU = Val(Format(.Text))
                 varSuma = varSuma + (varPU)
                
            Next
            subTotal = Format(varSuma, "#,##0.00")
            txtSubTotal = Format(varSuma, "#,##0.00")
        End If
    End With

   
    varPorcentajeDesc = Val(txtPorcentajeDesc) / 100
   
    varDesctoPesos = Val(varSuma * varPorcentajeDesc)
    Descto = varDesctoPesos
    txtDescto = Format(varDesctoPesos, "#,##0.00")
    
    If optA = True Then
        varIVA = Format((varSuma - Format(varDesctoPesos, "#,##0.00")) * 0.16, "#,##0.00")
        txtIva = Format(varIVA, "#,##0.00")
    End If
    Total = Format(varSuma + Val(Format(varIVA, "#0.00")), "#,##0.00")
    txtTotal = Format(Total, "#,##0.00")
    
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
    Dim x As Double
    Dim varTipo As String
    Dim Campos As String
    Dim RefPag As String
    Dim ObsPag  As String
    Dim i As Double
    Dim r, varMes As Integer
    Dim varCampo As String
    Dim varDescPor As Double
    Dim varPrograma As Double
    Dim varDescto As Double
    
    Dim VarFolioSal As Integer
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    varPrograma = Val(txtExplosion)
    
    If Not (optA Or optB) Then MsgBox "Indica el tipo", vbCritical, "Error": Exit Sub
    If Me.txtAlmacen = "" Then MsgBox "Indica el almacen", vbCritical, "Error": Exit Sub
    
    If optA Then
        varTipo = "A"
    Else
        varTipo = "B"
    End If
    
    Set rs = New ADODB.Recordset
    
    If txtPorcentajeDesc = "" Then
        varDescPor = 0
        varDescto = 0
    Else
        varDescPor = txtPorcentajeDesc
        varDescto = Me.txtDescto
    End If
    
    If Trim(Me.txtRazonSocial) = "" Then MsgBox "Debe indicar una razon social", vbCritical, "Error": Exit Sub
    
    
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar devoluciones", vbCritical, "Mensaje": Exit Sub
    If MsgBox(" ¿  Desea generar una entrada al almacén ?", vbQuestion + vbYesNo + vbDefaultButton2, " ¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
    'If txtODC = "" Then MsgBox "Indica la ODC", vbCritical, "Mensaje": Exit Sub
    If txtFactura = "" Then MsgBox "Indica el numero de factura", vbCritical, "Mensaje": Exit Sub
    
    If txtExplosion <> "" Then
        rs.Open "select * from ExplosionPorODC  where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If rs!estatusexp = "D" Then
            MsgBox "La explosión " & Val(txtExplosion) & " ya esta cerrada", vbExclamation, "MENSAJE": rs.Close: Exit Sub
            End If
        End If
        rs.Close
    End If
    
    
    varTrans = False
    
    de.cn.BeginTrans
    varTrans = True
    
    ''genero primero los encabezados de las tablas encentradas y encsalidas
    
    ' 1. recupero el folio de encentradas
        If rs.State = 1 Then rs.Close
        rs.Open "select isnull(max(foliokardexmp) + 1,0) as folioEnc from enckardexmp ", de.cn, adOpenKeyset, adLockReadOnly
        VarFolEnt = rs!folioenc
    ' 2. recupero el folio para pagos
        If rs.State = 1 Then rs.Close
        rs.Open "select isnull(max(foliocargo) + 1,0) as folioPag from cargosprov ", de.cn, adOpenKeyset, adLockReadOnly
        varFolPag = rs!foliopag
        
    ' 4. genero la entrada a encentradas
       
        If txtODC = "" And txtExplosion = "" Then
            Campos = "" & VarFolEnt & ",'" & varTipo & "',6,''," & Me.txtAlmacen & ",'" & Trim(txtProv) & "'," & Val(Me.txtRazonSocial) & ",0,0,0,0,0,'" & Me.txtFactura & "','" & FechaFormatoSQL(Str(dtpFEcha.Value)) & "'," & Format(subTotal, "#0.00") & "," & _
            Format(varDescPor, "#0.00") & "," & Format(varDescto, "#0.00") & "," & Format(varIVA, "#0.00") & ", " & ((Val(varIVA) / 100) * Val(subTotal)) & "," & Format(Total, "#0.00") & ",1,'','','','','',0,'A'," & varUsuario & ",'" & FechaServidor() & "'," & varFolPag & ", 0," & _
            "'20010101', 0, 'A',0,'20010101'"
            de.cn.Execute "Insert into enckardexmp Values (" & Campos & ")"
        Else
            Campos = "" & VarFolEnt & ",'" & varTipo & "',6,'" & Me.txtODC & "'," & Me.txtAlmacen & ",'" & Trim(txtProv) & "'," & Val(Me.txtRazonSocial) & ",0," & Val(Me.txtExplosion) & ",0,0,0,'" & Me.txtFactura & "','" & FechaFormatoSQL(Str(dtpFEcha.Value)) & "'," & Format(subTotal, "#0.00") & "," & _
            Format(varDescPor, "#0.00") & "," & Format(varDescto, "#0.00") & "," & Format(varIVA, "#0.00") & ", " & ((Val(varIVA) / 100) * Val(subTotal)) & "," & Format(Total, "#0.00") & ",1,'','','','','',0,'A'," & varUsuario & ",'" & FechaServidor() & "'," & varFolPag & ", 0," & _
            "'20010101', 0, 'A',0,'20010101'"
            de.cn.Execute "Insert into enckardexmp Values (" & Campos & ")"
        End If
        
    ' 5. genero registro en Pagos
        ' --------------   Graba en cuentas X Pagar
        If optA Then
           RefPag = "A." + txtFactura + " Entr." + Str(VarFolEnt)
        Else
           RefPag = "B." + txtFactura + " Entr." + Str(VarFolEnt)
        End If
        
        ObsPag = "Entrada en línea."
        Campos = "" & varFolPag & ",'" & txtProv & "', " & Val(Me.txtRazonSocial) & ",'" & FechaFormatoSQL(Str(dtpFEcha.Value)) & "',1,'" & RefPag & "'," & Format(Total, "#0.00") & "," & Format(Total, "#0.00") & ",1,'" & varTipo & "','" & Trim(ObsPag) & "'," & varUsuario & ",'" & FechaServidor & "'"
        de.cn.Execute "Insert into cargosprov Values (" & Campos & ")"
    '---------------------------
    
    ''
    
    '''' comienzo a generar los detalle
    
    ' 1. genero las entradas enla tabla encentradas
     For x = 1 To 20
        sprDet.Row = x
        sprDet.Col = 1
        If sprDet.Text <> "" Then
       
           Dim dato(1 To 6)
           For i = 1 To 6
               sprDet.Col = i
               dato(i) = sprDet.Text
               If i = 3 Then
                  If dato(i) = "" Then dato(i) = " "
               End If
               If i = 4 Then
                  If dato(i) = "" Then dato(i) = 0
               End If
               If i = 5 Then
                  If dato(i) = "" Then dato(i) = 0
               End If
               If i = 6 Then
                  If dato(i) = "" Then dato(i) = 0
               End If
            Next i
           Campos = "" & VarFolEnt & ",1," & dato(1) & "," & Val(Format(dato(5), "#0.00")) & "," & Val(Format(dato(4))) & "," & Val(Format(dato(6), "#0.00")) & ""
           de.cn.Execute "Insert into detkardexmp Values (" & Campos & ")"
           
           ''' afecto inventario
           
'            rsBus.Open "select * from inventario where num_inve = " & dato(1), De.cn, adOpenKeyset, adLockReadOnly
             varMes = Month(Date)
                
                Dim rsEx As ADODB.Recordset
                Set rsEx = New ADODB.Recordset
                
                rsEx.Open "SELECT existencia FROM inventariomp WHERE almacen = " & Me.txtAlmacen & " AND material = " & dato(1) & " ", de.cn, adOpenKeyset, adLockReadOnly
                
                If (rsEx.RecordCount > 0) Then
                    de.cn.Execute "update inventariomp set existencia = " & rsEx!Existencia & " WHERE almacen = " & Me.lblAlmacen & " AND material = " & dato(1) & " "
                Else
                    de.cn.Execute "update inventariomp set almacen = " & Me.txtAlmacen & ", material = " & dato(1) & ", existencia = " & Format(dato(6), "#0.00")
                End If
            End If
    Next x
    '''
    
    ''' adelanto el folio en la tabla folios
    
     VarFolioSal = VarFolEnt + 1
     'de.cn.Execute "Update folios set ent_fol  = " & VarFolioSal & " "
     
    ''
    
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
    LimpiaObjetos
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

    Traer
'    If Trim(txtODC) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Dim rsD As ADODB.Recordset
'    Dim rsE As ADODB.Recordset
'    Set rsE = New ADODB.Recordset
'    Dim r As Integer
'
'    Set rs = New ADODB.Recordset
'    Set rsD = New ADODB.Recordset
'
'    sprDet.MaxRows = 0
'
'    rs.Open "select *, p.num_prov, p.NOM_PROV " & _
'        "from EncODCProv e " & _
'        "inner join PROVEEDO p on e.proveedor = p.num_prov " & _
'        " where e.FolioODC = " & val(txtODC), De.cn, adOpenKeyset, adLockReadOnly
'
'    If rs.RecordCount > 0 Then
'        If rs!Estatus = "G" Then
'        MsgBox "Este numero de orden ya fue aplicada, ya no se pueden dar mas entradas para esta orden.!PROCESO CANCELADO¡", vbExclamation: txtODC.SetFocus: Exit Sub
'    Else
'        txtProv = rs!num_prov
'        lblProveedor = rs!nom_prov
'
'        txtProg = rs!Explosion
'        'txtObservaciones = rs!Observaciones
'        'dtpFEntrega.Value = rs!FechaEntrega
'        'lblFGenerada = rs!fechacaptura
'
'        If rs!Estatus = "A" Then lblEstatus = "Activa"
'        If rs!Estatus = "X" Then lblEstatus = "Cancelada"
'
'        rsD.Open "select d.*, m.DES_MATE, m.UNI_MATE, CostoA " & _
'            "from DetODCProv d " & _
'            "inner join MATERIAL m on d.Material = m.NUM_MATE " & _
'            " where d.FolioODC = " & val(txtODC), De.cn, adOpenKeyset, adLockReadOnly
'
'        If rsD.RecordCount > 0 Then
'            With sprDet
'                .MaxRows = rsD.RecordCount
'                rsD.MoveFirst
'                r = 1
'
'                        Do While Not rsD.EOF
'                            .Row = r
'                            If rsE.State = 1 Then rsE.Close
'                            rsE.Open "select dMat_Entr,sum(de.dCan_Entr) as dcan_entr from ENCENTRADAS " & _
'                            "ee inner join DETENTRADAS de on ee.Num_Entr = de.dNum_Entr " & _
'                            "Where ODC = " & val(txtODC) & " And dMat_Entr = " & rsD!material & " group by dMat_Entr", De.cn, adOpenKeyset, adLockReadOnly
'
'                            If rsE.RecordCount > 0 Then
'                                If Format(rsE!dcan_entr, "#,##0.00") + Format(rsD!Cantidad, "#,##0.00") < Format(rsD!Cantidad, "#,##0.00") Then
'                                    .Col = 1: .Text = rsD!material
'                                    .Col = 2: .Text = rsD!des_mate
'                                    .Col = 3: .Text = rsD!uni_mate
'                                    '.Col = 4: .Text = Format(rsD!Cantidad, "#,##0.00")
'                                    .Col = 4: .Text = Format(rsD!Cantidad - rsE!dcan_entr, "###,###,##0.0000")
'                                    .Col = 5: .Text = Format(rsD!costoa, "#,##0.0000")
'                                    .Col = 6: .Text = Format((rsD!Cantidad - rsE!dcan_entr) * rsD!pu, "#,##0.00")
'                                Else
'
'                                End If
'
'                            Else
'
'                                .Col = 1: .Text = rsD!material
'                                .Col = 2: .Text = rsD!des_mate
'                                .Col = 3: .Text = rsD!uni_mate
'                                .Col = 4: .Text = Format(rsD!Cantidad, "###,###,##0.0000")
'                                .Col = 5: .Text = Format(rsD!pu, "#,##0.00")
'                                .Col = 6: .Text = Format(rsD!Cantidad * rsD!pu, "#,##0.00")
'                            End If
'                            r = r + 1
'                            rsD.MoveNext
'                        Loop
'            End With
'
'            CalculaTotales
'            'LimpiaVacios
'
'        Else
'            MsgBox "No se localiza detalle de la orden de compra", vbCritical, "Mensaje"
'        End If
'        End If
'    Else
'        MsgBox "No existen datos con el folio indicado", vbCritical, "Mensaje"
'        txtODC = ""
'    End If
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
    rsNavega.Open "select e.foliokardexmp from enckardexmp E INNER JOIN detkardexmp D ON E.foliokardexmp = D.foliokardexmp  INNER JOIN conceptosmovmp c ON e.concepto = c.cveconcepto AND c.efecto = 'E'  where  d.material in (  SELECT consumo FROM consumosxpieza ) group by e.foliokardexmp  order by e.foliokardexmp ", de.cn, adOpenKeyset, adLockReadOnly
    
     sprDet.MaxRows = 0
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    dtpFEcha = Date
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


Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
        If KeyAscii <> 13 Then ValidaSoloEntero (KeyAscii): Exit Sub
        If Me.txtAlmacen = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            Me.txtAlmacen = varcveAyuda
            Me.lblAlmacen = varDescAyuda
            Me.txtODC.SetFocus
        End If
        txtAlmacen_Validate True
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where cvealmacen = '" & Trim(txtAlmacen) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        txtODC.SetFocus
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


Private Sub txtFactura_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Me.txtProv.SetFocus
End Sub

Private Sub txtFolio_Change()
     LimpiaObjetos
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
    If KeyAscii = 13 Then Me.btnTraer.SetFocus
End Sub

Private Sub txtPorcentajeDesc_Change()
    txtDescto = ""
End Sub

Private Sub txtPorcentajeDesc_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPorcentajeDesc_Validate True: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPorcentajeDesc, KeyAscii
End Sub

Private Sub txtPorcentajeDesc_Validate(Cancel As Boolean)
    CalculaTotales
End Sub

Private Sub txtExplosion_Change()
    sprDet.MaxRows = 0
    CalculaTotales
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtExplosion) <> "" Then
        txtObs.SetFocus
        End If
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub



Private Sub txtProv_Change()
    lblProveedor = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtProv_Validate True
        txtMaterial.SetFocus
    End If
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
    
    rsBus.Open "select  m.cvematerial as clave, m.material as descripcion, ump.unidad, CostoA from materiales  m inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
   "where cvematerial = " & Val(txtMaterial) & "   group by  m.cvematerial, m.material, ump.unidad, CostoA order by m.material ", de.cn, adOpenKeyset, adLockReadOnly
   
    If rsBus.RecordCount > 0 Then
        lblMaterial = rsBus!descripcion
        lblUnidad = rsBus!unidad
        txtPU = rsBus!costoa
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
        txtRazonSocial = rs!cverazonsocial
        lblRazonSocial = rs!razonsocial
    Else
        MsgBox "No existe la razpon social con la clave indicada o no pertenece al proveedor seleccionado", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

 


