VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmDevolucionesDeMp 
   BackColor       =   &H00BF6624&
   Caption         =   "Devolucciones de MP"
   ClientHeight    =   9795
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   14655
   LinkTopic       =   "Form1"
   ScaleHeight     =   9795
   ScaleWidth      =   14655
   StartUpPosition =   3  'Windows Default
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
      Height          =   300
      Left            =   12240
      TabIndex        =   28
      Top             =   8175
      Width           =   1500
   End
   Begin VB.TextBox txtNuevoSubTotal 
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
      Height          =   300
      Left            =   12240
      TabIndex        =   71
      Top             =   8490
      Width           =   1500
   End
   Begin VB.TextBox txtTasaDesc 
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
      Height          =   300
      Left            =   11610
      TabIndex        =   27
      Top             =   8175
      Width           =   600
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1830
      MaskColor       =   &H80000013&
      Picture         =   "frmDevolucionesDeMp.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1065
      Picture         =   "frmDevolucionesDeMp.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   300
      Picture         =   "frmDevolucionesDeMp.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2595
      MaskColor       =   &H80000013&
      Picture         =   "frmDevolucionesDeMp.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   8700
      Width           =   760
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   1275
      Left            =   285
      TabIndex        =   63
      Top             =   3180
      Width           =   13815
      Begin VB.CommandButton btnAgregaRen 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   960
         Left            =   12675
         Picture         =   "frmDevolucionesDeMp.frx":2328
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   225
         Width           =   1050
      End
      Begin VB.TextBox txtPrecio 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   11055
         TabIndex        =   14
         Top             =   900
         Width           =   1400
      End
      Begin VB.TextBox txtExistencia 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00404040&
         Height          =   285
         Left            =   11055
         TabIndex        =   12
         Top             =   180
         Width           =   1400
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   11055
         TabIndex        =   13
         Top             =   525
         Width           =   1400
      End
      Begin VB.TextBox txtMaterial 
         Height          =   285
         Left            =   900
         TabIndex        =   11
         Top             =   330
         Width           =   900
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Precio:"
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
         Left            =   9900
         TabIndex        =   68
         Top             =   975
         Width           =   825
      End
      Begin VB.Label lblMaterial 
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
         Height          =   270
         Left            =   1860
         TabIndex        =   67
         Top             =   300
         Width           =   5550
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Cantidad:"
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
         Left            =   9900
         TabIndex        =   66
         Top             =   600
         Width           =   825
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Material:"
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
         Left            =   120
         TabIndex        =   65
         Top             =   375
         Width           =   795
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Existencia:"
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
         Left            =   9900
         TabIndex        =   64
         Top             =   240
         Width           =   1005
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Height          =   930
      Left            =   10185
      TabIndex        =   61
      Top             =   2220
      Visible         =   0   'False
      Width           =   3915
      Begin VB.CommandButton btnTraer 
         BackColor       =   &H0080C0FF&
         Caption         =   "Traer"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2700
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   360
         Width           =   1110
      End
      Begin VB.TextBox txtEntrada 
         Height          =   315
         Left            =   1620
         TabIndex        =   9
         Top             =   360
         Width           =   795
      End
      Begin VB.Label Entrada 
         BackStyle       =   0  'Transparent
         Caption         =   "Entada"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   840
         TabIndex        =   62
         Top             =   420
         Width           =   675
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Referencias "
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
      Height          =   1455
      Left            =   10185
      TabIndex        =   46
      Top             =   720
      Width           =   3915
      Begin VB.TextBox txtAutorizo 
         Height          =   285
         Left            =   870
         TabIndex        =   8
         Top             =   1065
         Width           =   2625
      End
      Begin VB.TextBox txtRealizo 
         Height          =   285
         Left            =   870
         TabIndex        =   6
         Top             =   360
         Width           =   2625
      End
      Begin VB.TextBox txtRecibio 
         Height          =   285
         Left            =   870
         TabIndex        =   7
         Top             =   705
         Width           =   2625
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Autorizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   49
         Top             =   1080
         Width           =   795
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Realizó:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   48
         Top             =   390
         Width           =   795
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Recibió:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   60
         TabIndex        =   47
         Top             =   765
         Width           =   795
      End
   End
   Begin VB.TextBox txtFolio 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   2985
      MaxLength       =   8
      TabIndex        =   32
      Top             =   180
      Width           =   1275
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   3525
      Picture         =   "frmDevolucionesDeMp.frx":2B38
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7620
      Picture         =   "frmDevolucionesDeMp.frx":3402
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmDevolucionesDeMp.frx":391D
      DownPicture     =   "frmDevolucionesDeMp.frx":41E7
      DragIcon        =   "frmDevolucionesDeMp.frx":4AB1
      Height          =   735
      Left            =   5820
      MouseIcon       =   "frmDevolucionesDeMp.frx":537B
      Picture         =   "frmDevolucionesDeMp.frx":5C45
      Style           =   1  'Graphical
      TabIndex        =   24
      ToolTipText     =   "Imprimir"
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cancelar"
      Height          =   735
      Left            =   6600
      Picture         =   "frmDevolucionesDeMp.frx":650F
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4290
      Picture         =   "frmDevolucionesDeMp.frx":6998
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   8700
      Width           =   760
   End
   Begin VB.Frame Frame3 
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
      ForeColor       =   &H8000000E&
      Height          =   555
      Left            =   285
      TabIndex        =   45
      Top             =   0
      Width           =   1755
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   240
         TabIndex        =   30
         Top             =   240
         Width           =   555
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   " B"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   900
         TabIndex        =   31
         Top             =   240
         Width           =   735
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5055
      Picture         =   "frmDevolucionesDeMp.frx":6DF5
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   8700
      Width           =   760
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
      Height          =   300
      Left            =   11625
      TabIndex        =   29
      Top             =   8800
      Width           =   600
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
      Height          =   300
      Left            =   12240
      TabIndex        =   44
      Top             =   9140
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
      Height          =   300
      Left            =   12240
      TabIndex        =   43
      Top             =   8800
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
      Height          =   300
      Left            =   12240
      TabIndex        =   42
      Top             =   7860
      Width           =   1500
   End
   Begin VB.TextBox txtMotivoCancelacion 
      Height          =   315
      Left            =   1845
      TabIndex        =   16
      Top             =   7920
      Width           =   7695
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Height          =   2400
      Left            =   285
      TabIndex        =   33
      Top             =   720
      Width           =   9615
      Begin VB.TextBox txtRazonSocial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1275
         TabIndex        =   2
         Top             =   880
         Width           =   870
      End
      Begin VB.ComboBox cboMonedas 
         Height          =   315
         Left            =   1080
         TabIndex        =   4
         Top             =   1605
         Width           =   1875
      End
      Begin VB.TextBox txtReferencia 
         Height          =   315
         Left            =   1080
         TabIndex        =   0
         Top             =   180
         Width           =   1845
      End
      Begin VB.TextBox txtAlmacen 
         Height          =   315
         Left            =   1080
         TabIndex        =   3
         Top             =   1245
         Width           =   795
      End
      Begin VB.TextBox txtProveedor 
         Height          =   315
         Left            =   1080
         TabIndex        =   1
         Top             =   525
         Width           =   795
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   315
         Left            =   1440
         TabIndex        =   5
         Top             =   1965
         Width           =   7695
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Razón social:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   225
         TabIndex        =   70
         Top             =   930
         Width           =   1020
      End
      Begin VB.Label lblRazonSocial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2190
         TabIndex        =   69
         Top             =   930
         Width           =   6255
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Moneda:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   41
         Top             =   1665
         Width           =   675
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Referencia"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   40
         Top             =   240
         Width           =   795
      End
      Begin VB.Label lblConcepto 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1980
         TabIndex        =   39
         Top             =   1245
         Width           =   4455
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Almacen"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   38
         Top             =   1305
         Width           =   735
      End
      Begin VB.Label lblAlmacen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1980
         TabIndex        =   37
         Top             =   1440
         Width           =   4455
      End
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1980
         TabIndex        =   36
         Top             =   585
         Width           =   4455
      End
      Begin VB.Label Proveedor 
         BackStyle       =   0  'Transparent
         Caption         =   "Proveedor"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   35
         Top             =   585
         Width           =   795
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   240
         TabIndex        =   34
         Top             =   2025
         Width           =   1095
      End
   End
   Begin FPSpreadADO.fpSpread sprDevoluciones 
      Height          =   3345
      Left            =   225
      TabIndex        =   50
      Top             =   4500
      Width           =   13905
      _Version        =   524288
      _ExtentX        =   24527
      _ExtentY        =   5900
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
      SpreadDesigner  =   "frmDevolucionesDeMp.frx":73E0
   End
   Begin VB.Label Label21 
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
      Left            =   10350
      TabIndex        =   73
      Top             =   8235
      Width           =   1305
   End
   Begin VB.Label Label19 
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
      Left            =   10350
      TabIndex        =   72
      Top             =   8570
      Width           =   1455
   End
   Begin VB.Label Label7 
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
      Height          =   300
      Left            =   2205
      TabIndex        =   60
      Top             =   180
      Width           =   720
   End
   Begin VB.Label lblIndica 
      BackStyle       =   0  'Transparent
      Caption         =   "NUEVO"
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
      Height          =   270
      Left            =   11025
      TabIndex        =   59
      Top             =   60
      Width           =   1950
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
      Left            =   10350
      TabIndex        =   58
      Top             =   9240
      Width           =   555
   End
   Begin VB.Label Label3 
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
      Left            =   10350
      TabIndex        =   57
      Top             =   8900
      Width           =   555
   End
   Begin VB.Label Label10 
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
      Left            =   10350
      TabIndex        =   56
      Top             =   7920
      Width           =   855
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Motivo Cancelación"
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   345
      TabIndex        =   55
      Top             =   7980
      Width           =   1575
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4605
      TabIndex        =   54
      Top             =   0
      Width           =   555
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   4605
      TabIndex        =   53
      Top             =   300
      Width           =   555
   End
   Begin VB.Label lblFecha 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "d.MMMM yyyy"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   3
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   5265
      TabIndex        =   52
      Top             =   0
      Width           =   2730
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
      Left            =   5325
      TabIndex        =   51
      Top             =   300
      Width           =   2655
   End
End
Attribute VB_Name = "frmDevolucionesDeMp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim varSubTotal As Double
Dim varSubTotalDescuento As Double
Dim varIVA As Double
Dim varDescuento As Double
Dim varTotal As Double
Dim varValidarExistencia As Boolean
Dim varExistencia As Boolean
Dim rsNavega As ADODB.Recordset

Private Sub LlenaIVA()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtTasaIVA = rs!IVA
    Else
        MsgBox "No existe registro de la empresa por lo que se tomará el 16 % para el cálculo de IVA"
        txtTasaIVA = "16"
    End If
End Sub

Private Sub LlenaNavega()
    If rsNavega.State = 1 Then rsNavega.Close
    rsNavega.Open "select folionc from encNCProv nc ", de.cn, adOpenKeyset, adLockReadOnly
End Sub


Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim i As Double
    Dim r As Double
    
    If rs.State = 1 Then rs.Close
    rs.Open "select  ecp.FolioNC,  ecp.TipoDoc, ecp.Proveedor as cveProveedor, p.Proveedor, Fecha, ecp.SubTotal, ecp.tasaiva, ecp.iva, monto,  " & _
        "ecp.estatus, tipodoc, ecp.Referencia, ecp.Observaciones, ekmp.recibio, ekmp.autorizo, ekmp.realizo,  ekmp.Almacen as cveAlmacen, al.Almacen, ecp.Moneda, dnc.Renglon, dnc.Material as cvematerial, m.Material,  u.unidad, dnc.Cantidad, dnc.Precio as pu, dnc.Importe    " & _
        "from EncNCProv ecp " & _
        "inner join proveedores p on ecp.Proveedor = p.cveProveedor  " & _
        "inner join EncKardexMP ekmp on ecp.foliokardexmp = ekmp.foliokardexmp " & _
        "inner join almacenes al on ekmp.Almacen = al.cveAlmacen " & _
        "inner join DetNCProv dnc on  ecp.FolioNC = dnc.FolioNC  " & _
        "inner join materiales m on dnc.Material = m.cvematerial " & _
        "inner join UnidadesMP u on m.UnidadCpa = u.cveUnidad  " & _
        "where ecp.FolioNC = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
    
    lblIndica = "CONSULTA"

    If rs!tipodoc = "A" Then optA.Value = True
    If rs!tipodoc = "B" Then optB.Value = True
    

    'lblFecha = rsEnc!Fecalta

    If rs!estatus = "C" Then lblEstatus = "CANCELADA" Else lblEstatus = "ACTIVA"
    txtReferencia = rs!referencia
    txtProveedor = rs!cveproveedor
    lblProveedor = rs!Proveedor
    txtAlmacen = rs!cvealmacen
    lblAlmacen = rs!almacen
    txtRealizo = rs!realizo
    txtAutorizo = rs!autorizo
    txtRecibio = rs!recibio
    txtSubtotal = rs!subTotal
    txtIVA = rs!IVA
    txtTasaIVA = rs!tasaiva
    txtTotal = rs!MONTO
    lblFecha = rs!Fecha
        
    txtObservaciones = rs!Observaciones
    
    With cboMonedas
        For i = 0 To .ListCount - 1
            If .ItemData(i) = rs!Moneda Then
               .ListIndex = i
               Exit For
            End If
        Next i
    End With
        
    With sprDevoluciones
           .MaxRows = rs.RecordCount
           rs.MoveFirst
           r = 1
           Do While Not rs.EOF
               .Row = r
               .Col = 1: .Text = rs!renglon
               .Col = 2: .Text = rs!cvematerial
               .Col = 3: .Text = rs!material
               .Col = 4: .Text = rs!unidad
               .Col = 5: .Text = Format(rs!cantidad, "#,##0.00")
               .Col = 6: .Text = Format(rs!pu, "#,##0.00")
               .Col = 7: .Text = Format(rs!importe, "#,##0.00")

               rs.MoveNext
               r = r + 1
           Loop
       End With
       SumaCantidad
    End If
End Sub

Private Sub LimpiaSuma()
    txtTotal = ""
    txtSubtotal = ""
    txtIVA = ""
End Sub

Private Sub LimpiaCampos()
    txtAlmacen = ""
    txtReferencia = ""
    txtProveedor = ""
    lblProveedor = ""
    txtObservaciones = ""
    txtRealizo = ""
    txtRecibio = ""
    txtAutorizo = ""
    lblFecha = Date
    txtFolio = ""
    txtSubtotal = ""
    txtTasaDesc = ""
    txtDescuento = ""
    txtTotal = ""
    txtIVA = ""
    txtTasaIVA = ""
    txtNuevoSubTotal = ""
    sprDevoluciones.MaxRows = 0
    
    optA.Enabled = True
    optB.Enabled = True
    
    optA.Value = False
    optB.Value = False
    
    lblIndica = "NUEVO"
End Sub

Private Sub SumaCantidad()
    Dim varSubTotal As Double
    Dim r As Integer
    Dim varTasaIVA As Double
    Dim varNuevoSubtotal As Double
    Dim varIVA As Double
    
    varTasaIVA = Val(Format(txtTasaIVA))
    
    With sprDevoluciones
        If .MaxRows < 1 Then LimpiaSuma: Exit Sub
        For r = 1 To .MaxRows
            .Row = r
            .Col = 7
            varSubTotal = varSubTotal + Val(Format(.Text, "#0.00"))
        Next
    End With
    
    ' subtotal
    txtSubtotal = Format(varSubTotal, "#,##0.00")
    
    ' calculo el descuento
    If Val(Format(txtTasaDesc, "#0.00")) > 0 Then
        varDescuento = varSubTotal * (Val(Format(txtTasaDesc, "#0.00")) / 100)
    Else
        varDescuento = Val(Format(txtDescuento, "#0.00"))
    End If
    txtDescuento = Format(varDescuento, "#,##0.00")
    
    ' nuevo subtotal
    varNuevoSubtotal = varSubTotal - varDescuento
    txtNuevoSubTotal = Format(varNuevoSubtotal, "#,##0.00")
    
    ' calculo el iva
    If optA = True Then
        varIVA = (Val(Format(txtTasaIVA, "#0.00")) / 100) * varNuevoSubtotal
    Else
        varIVA = 0
        txtTasaIVA = ""
    End If
    txtIVA = Format(varTasaIVA, "#,##0.00")
    ''calculo el valor total
    txtTotal = Format((varIVA + varNuevoSubtotal), "#,##0.00")
    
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

Private Sub validoExistencia()
    On Error GoTo error
    
    Dim r As Double
    Dim rs As ADODB.Recordset
    Dim varMaterial As Integer
    Dim varCantidad As Double
    Dim varPrecio As Double
    
    Set rs = New ADODB.Recordset
    
    varExistencia = False
    With sprDevoluciones
        If .MaxRows < 1 Then Exit Sub
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2: varMaterial = Val(Format(.Text, "#0.00"))
                .Col = 5: varCantidad = txtCantidad + Val(Format(.Text, "#0.00"))
                .Col = 6: varPrecio = Val(Format(.Text, "#0.00"))
                If varMaterial = txtMaterial Then
                    If rs.State = 1 Then rs.Close
                    rs.Open "select * from inventariomp where material = " & varMaterial, de.cn, adOpenKeyset, adLockReadOnly
                    
                    If varCantidad > rs!Existencia Then
                        MsgBox "Se excede la cantidad en existencia", vbCritical: varExistencia = True: Exit Sub
                    Else
                        If txtPrecio = varPrecio Then
                            .Col = 5: .Text = varCantidad
                            .Col = 7: .Text = varCantidad * varPrecio
                             varExistencia = True
                        End If
                    End If
                End If
            Next
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub TraerEntrada()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim i As Double
    Dim r As Double
    
    rs.Open "select ek.fechamov, ek.estatus, referencia, ek.FolioKardexMP, ek.Tipo, ek.Concepto as cveConcepto, ump.Unidad, c.Concepto, ek.Almacen as cvealmacen, al.almacen, moneda,ek.Proveedor as cveproveedor, p.Proveedor,Programa, cortador, Realizo, recibio," & _
        "renglon, dk.material as cveMaterial, m.material, pu, cantidad, Importe, " & _
        "autorizo, Subtotal, Descuento,  TasaDescuento, TasaIva, IVA, total, observaciones  from enckardexmp  ek " & _
        "inner join DetKardexMP dk on ek.foliokardexmp = dk.FolioKardexMP " & _
        "inner join materiales m on  dk.Material = m.cveMaterial " & _
        "inner join Proveedores p on ek.Proveedor = p.cveProveedor " & _
        "inner join ConceptosMovMP c on  ek.Concepto = c.cveConcepto " & _
        "inner join almacenes al on  ek.Almacen = al.cvealmacen " & _
        "inner join UnidadesMP ump on m.UnidadCpa = ump.cveunidad " & _
        "where ek.foliokardexmp = " & Val(txtEntrada) & "  and c.efecto = 'E' and ek.concepto = 6 ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        With sprDevoluciones
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            rs.MoveFirst
'           r = 1
'           Do While Not rs.EOF
           
               '.Row = r
               .Col = 1: .Text = rs!renglon
               .Col = 2: .Text = rs!cvematerial
               .Col = 3: .Text = rs!material
               .Col = 4: .Text = rs!unidad
               .Col = 5: .Text = Format(rs!cantidad, "#,##0")
               .Col = 6: .Text = Format(rs!pu, "#,##0.00")
               .Col = 7: .Text = Format(rs!importe, "#,##0.00")

'               rs.MoveNext
'               r = r + 1
           'Loop
        End With
        'SumaCantidad
    End If
    
    
'     With sprSalidas
'        .MaxRows = .MaxRows + 1
'        .Row = .MaxRows
'        .Col = 2: .Text = rs!cvematerial
'        .Col = 3: .Text = rs!material
'        .Col = 4: .Text = rs!unidad
'        .Col = 5: .Text = txtCantidad
'    End With
End Sub


Private Sub btnAgregaRen_Click()
    On Error GoTo error
    
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": Exit Sub
    
    If optA.Value = False And optB.Value = False Then MsgBox "Indique el tipo de documento.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If txtCantidad = "" Then MsgBox "Favor de indicar la cantidad", vbCritical: txtCantidad.SetFocus: Exit Sub
    If txtExistencia <= "0" Then MsgBox "El material no tiene existencia  en almacen", vbCritical: txtCantidad.SetFocus: Exit Sub
    
    
    validoExistencia
    
    If varExistencia = False Then
        If rs.State = 1 Then rs.Close
            rs.Open "select cveMaterial, m.Material, unidadcpa as unidad, u.Unidad, i.existencia " & _
            "from materiales m " & _
            "inner join UnidadesMP u on m.unidadcpa = u.cveUnidad " & _
            "inner join inventariomp  i on i.Material = m.cveMaterial    where cvematerial = " & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
         
        If Val(txtCantidad) > rs!Existencia Then MsgBox "Se excede la cantidad en existencia", vbCritical: Exit Sub
     
        With sprDevoluciones
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            .Col = 2: .Text = rs!cvematerial
            .Col = 3: .Text = rs!material
            .Col = 4: .Text = rs!unidad
            .Col = 5: .Text = txtCantidad
            .Col = 6: .Text = txtPrecio
            .Col = 7: .Text = txtPrecio * txtCantidad
        End With
    End If

    txtCantidad = ""
    txtMaterial = ""
    lblMaterial = ""
    txtExistencia = ""
    txtPrecio = ""
    SumaCantidad
    optA.Enabled = False
    optB.Enabled = False
    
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
    
    Dim rs As ADODB.Recordset
    Dim rsNC As ADODB.Recordset
    Dim rsInventario As ADODB.Recordset
    Dim rsDetNC As ADODB.Recordset
    Dim rsDetKardexNC As ADODB.Recordset
    Dim rsFolio As ADODB.Recordset
    Dim varRenglon As Integer
    Dim varCampos As String
     
    Dim varCantidad As Double
    Dim varMaterial As Integer
    Dim varExistencia As Double
    Dim r As Double
    Dim varMotivo As String
     
    Set rs = New ADODB.Recordset
    Set rsNC = New ADODB.Recordset
    Set rsDetNC = New ADODB.Recordset
    Set rsInventario = New ADODB.Recordset
    Set rsDetKardexNC = New ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    
    If lblEstatus = "CANCELADA" Then Exit Sub
    
    varTrans = False
    
'    varProceso = "Cancela Entrada"
'    varUsuarioCancela = ""
'    varAutorizado = ""
'    frmContraseña.Show 1
'    If varAutorizado <> "AUTORIZADO" Then
'        MsgBox "Usuario no autorizado para este procecso", vbCritical, "Mensaje"
'        Exit Sub
'    End If
    
    
    
    de.cn.BeginTrans
    varTrans = True

    If rsNC.State = 1 Then rsNC.Close
    rsNC.Open "select * from encncprov where folionc = " & txtFolio, de.cn, adOpenKeyset, adLockReadOnly
    

    ''' verificar que la nota de credito no este aplicada
    
    If rsNC.RecordCount > 0 Then
       
        If rsNC!MONTO <> rsNC!saldo Then: MsgBox "Esta nota de credito ya esta aplicada, no se permite cancelar", vbCritical, "Mensaje":  de.cn.CommitTrans: varTrans = False: Exit Sub
            
            varMotivo = InputBox("Motivo de Cancelación:", "Mensaje")
            If Trim(varMotivo) = "" Then
                MsgBox "No indicó el motivo de cancelación. No se permite cancelar la NC", vbInformation, "Mensaje"
                de.cn.RollbackTrans
                Exit Sub
            End If

            '' cambio el estatus a cancelado de la tabla encncprov
            de.cn.Execute "update encncprov set estatus = 'C', motivocancelacion = '" & varMotivo & "', monto = 0, saldo = 0 where FolioNC = " & Val(txtFolio) & ""
            
            '' cambio el estatus a cancelado de la tabla encKardexMp y dejo en 0 su saldo y monto
            de.cn.Execute "update enckardexmp set estatus = 'C', motivocancelacion = '" & varMotivo & "' where FolioKardexMP = " & rsNC!foliokardexmp & " "
            
            '' genero un registro en enckardex por registro de recancelacion
            
            If rsFolio.State = 1 Then rsFolio.Close
            rsFolio.Open "select isnull(max(FolioKardexMP),0) + 1 as folio from EncKardexMP ", de.cn, adOpenKeyset, adLockReadOnly

            varCampos = " " & rsFolio!folio & ", ' ', 8,  " & _
                "  " & Val(txtAlmacen) & " , 1,  0 , '', '', '" & FechaYHoraServidor & "', " & _
                "  0 , 0, 0, 0, 0, 0,1, '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', '" & Trim(txtObservaciones) & "','Cancelacion de NC', " & rsNC!foliokardexmp & ",'A', " & varUsuario & ", '" & FechaYHoraServidor & "', 0  "
        
            de.cn.Execute "insert into enckardexmp values  (" & varCampos & ") "
            
            '' en el inventario voy a sumarle de lo que voy a cancelar
            If rsDetNC.State = 1 Then rsDetNC.Close
            rsDetNC.Open "select * from detNCProv where folionc = " & Val(txtFolio) & " ", de.cn, adOpenKeyset, adLockReadOnly
            
            If rsDetNC.RecordCount > 0 Then
                With sprDevoluciones
                    For r = 1 To .MaxRows
                    .Row = r
                    varRenglon = varRenglon + 1
                    .Col = 2: varMaterial = Val(Format(.Text, "#0.00"))
                    .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
                    
                    ''inserto la ancelacion en detkardexmp
                    de.cn.Execute "insert into detkardexmp values(" & rsFolio!folio & ", " & varRenglon & ", '" & varMaterial & "', 0, " & varCantidad & ", 0)"
            
                    
                    ' afecto inventario
                    
                    If rsInventario.State = 1 Then rsInventario.Close
                    rsInventario.Open "select * from inventarioMP where material = " & varMaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
                    If rsInventario.RecordCount > 0 Then
                        varExistencia = rsInventario!Existencia + varCantidad
                        de.cn.Execute "update inventariomp set  existencia = " & varExistencia & "  where material = " & varMaterial
                    Else
                        varExistencia = varCantidad
                        de.cn.Execute "insert into inventariomp values(" & Val(txtAlmacen) & ", " & varMaterial & ", " & varExistencia & " )"
                    End If
                    
                Next
            End With
            End If
        End If
    
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Documento Cancelado con éxito", vbInformation, "Mensaje"
    rsNavega.Requery
    txtFolio = rsNC!FolioNC
    MuestraDatos
    
    Exit Sub
    If varTrans Then
        de.cn.RollbackTrans
    End If
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    If optA.Value = False And optB.Value = False Then MsgBox "Indique el tipo de documento.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsFolioNC As ADODB.Recordset
    Dim varCampos As String
    Dim varCamposNC As String
    Dim rsFolio As ADODB.Recordset
   
    
    Dim varRenglon As Integer
    Dim varMaterial As Integer
    Dim varCantidad As Double
    Dim rsInventario As ADODB.Recordset
    Dim varExistencia As Double
    Dim varFolio As Double
    Dim varTrans As Boolean
    Dim varProveedor As Integer
    Dim r As Double
    Dim i As Double
    Dim varTipo As String
    Dim varPrecio As Double
    
    Set rs = New ADODB.Recordset
    Set rsFolioNC = New ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    Set rsInventario = New ADODB.Recordset
    Set rsInventario = New ADODB.Recordset
 
    If optA = True Then
       varTipo = "A"
    Else
        varTipo = "B"
    End If
    
    
    ''genero un registro de salida en las tablas de enckardexmp y detkardexmp por concepto de devolución
    
    If lblIndica = "CONSULTA" Then MsgBox "No se puede modificar este movimiento", vbExclamation, "Mensaje": Exit Sub
    
    If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social.", vbCritical, "Mensaje": txtRazonSocial.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén.", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    If Trim(cboMonedas.Text) = "" Then MsgBox "Indique la moneda.", vbCritical, "Mensaje": cboMonedas.SetFocus: Exit Sub
    If sprDevoluciones.MaxRows <= 0 Then MsgBox "No existe detalle para almacenar.", vbCritical, "Mensaje": Exit Sub
    
    varTrans = False
    
    
    'If Trim(txtConcepto) = "" Then MsgBox "Indique un concepto", vbCritical, "MENSAJE": txtConcepto.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacen", vbCritical, "MENSAJE": txtAlmacen.SetFocus: Exit Sub
    If sprDevoluciones.MaxRows = 0 Then MsgBox "No ha indicado ningun material", vbCritical, "MENSAJE": Exit Sub
    
 
    de.cn.BeginTrans
    varTrans = True
    
    ''recupero folio del encabezado del kardex
    If rsFolio.State = 1 Then rsFolio.Close
    rsFolio.Open "select isnull(max(FolioKardexMP),0) + 1 as folio from EncKardexMP ", de.cn, adOpenKeyset, adLockReadOnly
    
    varFolio = rsFolio!folio
    
    

    varCampos = rsFolio!folio & ", '" & varTipo & "', 1, " & _
         Val(txtAlmacen) & " , " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", 0, 0, 0, 0, 0, '" & Trim(txtReferencia) & "', '" & FechaServidor & "', " & _
         Val(Format(txtSubtotal, "#0.00")) & " , 0, 0, " & Val(Format(txtTasaIVA, "#0.00")) & ", " & Val(Format(txtIVA, "#0.00")) & ", " & Val(Format(txtTotal, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', '" & Trim(txtObservaciones) & "', '" & Trim(txtMotivoCancelacion) & "', " & Val(txtFolio) & ",'A', 0, " & varUsuario & ", '" & FechaYHoraServidor & "'"

    de.cn.Execute "insert into enckardexmp values  (" & varCampos & ") "


    rsFolioNC.Open "select isnull(max(FolioNC),0) + 1 as FOLIONC  from detncprov ", de.cn, adOpenKeyset, adLockReadOnly
    
    varCamposNC = " " & rsFolioNC!FolioNC & ", " & Val(txtProveedor) & ", " & Val(txtRazonSocial) & ", '" & FechaServidor & "', " & varSubTotal & ", " & Val(txtTasaIVA) & ", " & varIVA & ", " & varTotal & " , " & varTotal & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", 'A', '" & varTipo & "', " & _
                  " '" & Trim(txtReferencia) & "', " & rsFolio!folio & ", '" & Trim(txtObservaciones) & "', 'Devolución a proveedor','', 0," & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101'"
                  
    
    de.cn.Execute "insert into encncprov values  (" & varCamposNC & ") "

     ''inserto el detalle del kardex
    With sprDevoluciones
        For r = 1 To .MaxRows
            .Row = r
             varRenglon = varRenglon + 1
            .Col = 2: varMaterial = Val(.Text)
            .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
            .Col = 6: varPrecio = Val(Format(.Text, "#0.00"))

            de.cn.Execute "insert into detkardexmp values(" & varFolio & ", " & varRenglon & ", '" & varMaterial & "', 0, " & varCantidad & ", 0)"
            de.cn.Execute "insert into  DetNCProv  values( " & rsFolioNC!FolioNC & "," & varRenglon & ", ''," & varMaterial & ", " & varPrecio & ", " & varCantidad & ", 0, " & varPrecio * varCantidad & " ) "
            ' afecto inventario
            If rsInventario.State = 1 Then rsInventario.Close
            rsInventario.Open "select * from inventarioMP where material = " & varMaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
            If rsInventario.RecordCount > 0 Then
                varExistencia = rsInventario!Existencia - varCantidad
                de.cn.Execute "update inventariomp set  existencia = " & varExistencia & "  where material = " & varMaterial
            Else
                MsgBox "El material: " & varMaterial & ", no tiene existencia en inventario ", vbCritical: Exit Sub: de.cn.CommitTrans: varTrans = False
            End If
        Next
    End With

    ''genero las notas de credito
    
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Documento almacenado con éxito", vbInformation, "Mensaje"
    rsNavega.Requery
    txtFolio = rsFolioNC!FolioNC
    MuestraDatos
'    btnImprimir True

    Exit Sub
   If varTrans Then
        de.cn.RollbackTrans
    End If
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": txtFolio.SetFocus: Exit Sub
    
    
    With arNotaDeCreditoAProveedor
        .adoDatos.ConnectionString = de.cn.ConnectionString
                  .adoDatos.Source = "select  ecp.FolioNC,  ecp.TipoDoc, ecp.Proveedor as cveProveedor, p.Proveedor, Fecha, ecp.SubTotal, ecp.tasaiva, ecp.iva, monto,  " & _
        "ecp.estatus, tipodoc, ecp.Referencia, ecp.Observaciones, ekmp.recibio, ekmp.autorizo, ekmp.realizo,  ekmp.Almacen as cveAlmacen, al.Almacen, ecp.Moneda, dnc.Renglon, dnc.Material as cvematerial, m.Material,  u.unidad, dnc.Cantidad, dnc.Precio as pu, dnc.Importe, ecp.monto as total    " & _
        "from EncNCProv ecp " & _
        "inner join proveedores p on ecp.Proveedor = p.cveProveedor  " & _
        "inner join EncKardexMP ekmp on ecp.foliokardexmp = ekmp.foliokardexmp " & _
        "inner join almacenes al on ekmp.Almacen = al.cveAlmacen " & _
        "inner join DetNCProv dnc on  ecp.FolioNC = dnc.FolioNC  " & _
        "inner join materiales m on dnc.Material = m.cvematerial " & _
        "inner join UnidadesMP u on m.UnidadCpa = u.cveUnidad  " & _
        "where ecp.FolioNC = " & Val(txtFolio) & " "
        
        
    
        .PageSettings.LeftMargin = 500
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
         .lblFecImpresa = FechaYHoraNormalServidor
         .lblImpConLetra = UCase(EnLetras(Format(.adoDatos.Recordset!MONTO, "#0.00"), "PESOS"))
         If .adoDatos.Recordset!estatus = "C" Then
            .lblEstatus = "CANCELADA"
         End If
        
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    LimpiaCampos
    txtReferencia.SetFocus
End Sub

Private Sub btnTraer_Click()
    TraerEntrada
End Sub

Private Sub cboMonedas_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtObservaciones.SetFocus: Exit Sub
    
    KeyAscii = 0
End Sub

Private Sub Form_Load()
    sprDevoluciones.MaxRows = 0

    Set rsNavega = New ADODB.Recordset
    LlenaNavega
    LlenaMonedas
    'If optA = True Then txtTasaIVA = 16
    Exit Sub
End Sub

Private Sub optA_Click()
    LlenaIVA
End Sub

Private Sub optB_Click()
    txtTasaIVA = ""
End Sub

Private Sub sprDevoluciones_Click(ByVal Col As Long, ByVal Row As Long)
    If Col = 8 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite la modificación de la salidad", vbCritical, "Mensaje": Exit Sub
        
        With sprDevoluciones
            .DeleteRows Row, 1
            .MaxRows = .MaxRows - 1
        End With
        
        SumaCantidad
        txtMaterial.SetFocus
    End If
End Sub

Private Sub sprDevoluciones_KeyPress(KeyAscii As Integer)
'    If sprDevoluciones.ActiveCol = 5 Then
'        KeyAscii = 0
'    End If
End Sub

Private Sub Text2_Change()

End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then cboMonedas.SetFocus
        Exit Sub
    End If
    ValidaSoloNumero KeyAscii
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from Almacenes  where tipo = 'MP' and cveAlmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        cboMonedas.SetFocus
        
    Else
        MsgBox "No existe concepto con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAutorizo_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtMaterial.SetFocus: Exit Sub
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
     
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtDescuento_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If Val(Format(txtTasaDesc, "#0.00")) > 0 Then KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then SumaCantidad: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtDescuento, KeyAscii
End Sub

Private Sub txtEntrada_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    
    If KeyAscii = 13 Then
        If Trim(txtEntrada) = "" Then
            varAyudaCatalogo = "EntradasDeMp"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEntrada = varcveAyuda
        End If
        
        txtEntrada_Validate True
        btnTraer.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEntrada_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProveedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from enckardexmp  where FolioKardexMP = " & Val(txtEntrada) & " and concepto = 6  and ek.estatus = 'A' ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProveedor = rs!foliokardexmp
        btnAgregaRen.SetFocus
    Else
        MsgBox "No existe entrada con esta clave", vbCritical, "Mensaje"
        txtEntrada = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtIva_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtMaterial_Change()
    txtCantidad = ""
    txtExistencia = ""
    txtPrecio = ""
    'restoExistencia
End Sub


Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            varAyudaCatalogo = "Materiales"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtMaterial = varcveAyuda
        End If
        
        txtMaterial_Validate True
        If Trim(txtMaterial) <> "" Then txtCantidad.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtMaterial) = "" Then Exit Sub
    If optA.Value = False And optB.Value = False Then MsgBox "Indique el tipo de documento.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsExi As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Set rsExi = New ADODB.Recordset
    
    If txtAlmacen = "" Then MsgBox "Indique el almacen", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    rs.Open "select * from materiales  Where cveMaterial = " & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        ''checo existencia en almacen de materia prima
        rsExi.Open "select cveMaterial, m.Material,unidadcpa as unidad, u.Unidad, i.existencia " & _
        "from materiales m " & _
        "inner join UnidadesMP u on m.unidadcpa = u.cveUnidad " & _
        "inner join inventariomp  i on i.Material = m.cveMaterial  where cvematerial = " & Val(txtMaterial) & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
        
        If rsExi.RecordCount > 0 Then
            If rsExi!Existencia < 0 Then
                MsgBox "Material sin existencia en almacen", vbCritical, "Mensaje": txtMaterial = "": txtMaterial.SetFocus: Exit Sub
            End If
        Else
            MsgBox "Material sin existencia en almacen", vbCritical, "Mensaje": txtMaterial = "": txtMaterial.SetFocus: Exit Sub
        End If
        txtMaterial = rs!cvematerial
        lblMaterial = rs!material
        txtExistencia = rsExi!Existencia
        If optA = True Then
            txtPrecio = rs!costoa
        Else
            txtPrecio = rs!costob
        End If
        txtCantidad.SetFocus

    Else
        MsgBox "No existe material con esta clave", vbCritical, "Mensaje"
        'txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub txtMotivoCancelacion_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
End Sub

Private Sub txtNuevoSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtRecibio.SetFocus: Exit Sub
End Sub

Private Sub txtRazonSocial_Change()
    lblRazonSocial = ""
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
            varAyudaCatalogo = "RazonesSocialesProv"
            varAyudaFiltro = Val(txtProveedor)
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If
        
        txtRazonSocial_Validate True
        If Trim(txtRazonSocial) <> "" Then txtAlmacen.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Validate(Cancel As Boolean)
    If Trim(txtRazonSocial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from razonessocialesprov where proveedor = " & Val(txtProveedor) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtRazonSocial = rs!cveRazonSocial
        lblRazonSocial = rs!RazonSocial
    Else
        MsgBox "No existe la razpon social con la clave indicada o no pertenece al proveedor seleccionado", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    
End Sub


Private Sub txtRealizo_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then btnGuardar.Visible = True: txtRecibio.SetFocus: Exit Sub
End Sub

Private Sub txtRecibio_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtAutorizo.SetFocus: Exit Sub
End Sub


Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtProveedor.SetFocus: Exit Sub
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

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
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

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
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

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


'Private Sub txtConcepto_Change()
'    lblConcepto = ""
'End Sub
'
'Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
'     On Error GoTo error
'
'    If KeyAscii = 13 Then
'        If Trim(txtConcepto) = "" Then
'            varAyudaCatalogo = "ConceptosMovMPEntrada"
'            varcveAyuda = ""
'            varDescAyuda = ""
'            frmAyudaCatalogos.Show 1
'
'            txtConcepto = varcveAyuda
'        End If
'
'        txtConcepto_Validate True
'        txtAlmacen.SetFocus
'        Exit Sub
'    End If
'
'    ValidaSoloNumero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
'
'Private Sub txtConcepto_Validate(Cancel As Boolean)
'    On Error GoTo error
'    If Trim(txtConcepto) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from ConceptosMovMP  where efecto = 'Entrada' and cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount > 0 Then
'        txtConcepto = rs!cveconcepto
'        lblConcepto = rs!concepto
'        txtAlmacen.SetFocus
'
'    Else
'        MsgBox "No existe concepto con esta clave", vbCritical, "Mensaje"
'        txtConcepto = ""
'    End If
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub


Private Sub txtProveedor_Change()
     lblProveedor = ""
     txtRazonSocial = ""
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtProveedor = varcveAyuda
        End If
        
        txtProveedor_Validate True
        If Trim(txtProveedor) <> "" Then txtRazonSocial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_Validate(Cancel As Boolean)
     On Error GoTo error
    If Trim(txtProveedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from proveedores  where cveProveedor = " & Val(txtProveedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProveedor = rs!cveproveedor
        lblProveedor = rs!Proveedor
        txtAlmacen.SetFocus
    Else
        MsgBox "No existe proveedor con esta clave", vbCritical, "Mensaje"
        txtProveedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub txtSubTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtTasaDesc_Change()
    If lblIndica = "NUEVO" Then txtDescuento = "": SumaCantidad
End Sub

Private Sub txtTasaDesc_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then SumaCantidad: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtTasaDesc, KeyAscii
End Sub

Private Sub txtTasaIVA_Change()
    If lblIndica = "NUEVO" Then SumaCantidad
End Sub

Private Sub txtTasaIVA_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar registros.", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then SumaCantidad: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtTasaIVA, KeyAscii
End Sub

Private Sub txtTotal_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
