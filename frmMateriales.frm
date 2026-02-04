VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmMateriales 
   BackColor       =   &H00BF6624&
   Caption         =   "Catálogo de materiales"
   ClientHeight    =   11130
   ClientLeft      =   60
   ClientTop       =   420
   ClientWidth     =   21105
   LinkTopic       =   "Form1"
   ScaleHeight     =   11130
   ScaleWidth      =   21105
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3795
      MaskColor       =   &H80000013&
      Picture         =   "frmMateriales.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   64
      Top             =   9525
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1500
      Picture         =   "frmMateriales.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   63
      Top             =   9525
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2265
      Picture         =   "frmMateriales.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   62
      Top             =   9525
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3030
      MaskColor       =   &H80000013&
      Picture         =   "frmMateriales.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   61
      Top             =   9525
      Width           =   760
   End
   Begin VB.Frame Frame6 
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
      Height          =   3390
      Left            =   6600
      TabIndex        =   54
      Top             =   6600
      Width           =   8490
      Begin VB.TextBox txtRutaFoto 
         Height          =   320
         Left            =   975
         MaxLength       =   1000
         TabIndex        =   56
         Top             =   300
         Width           =   5940
      End
      Begin VB.CommandButton btnFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   465
         Left            =   6975
         Picture         =   "frmMateriales.frx":2328
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   225
         Width           =   555
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1425
         TabIndex        =   60
         Top             =   1800
         Width           =   2460
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1500
         TabIndex        =   59
         Top             =   1200
         Width           =   4785
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Ruta foto:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   58
         Top             =   375
         Width           =   810
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   1425
         TabIndex        =   57
         Top             =   600
         Width           =   5160
      End
      Begin VB.Image imgFoto 
         BorderStyle     =   1  'Fixed Single
         Height          =   2445
         Left            =   3750
         Stretch         =   -1  'True
         Top             =   750
         Width           =   3855
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Otros"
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
      Height          =   1515
      Left            =   150
      TabIndex        =   48
      Top             =   7740
      Width           =   5490
      Begin VB.CheckBox chkNumTarjeta 
         BackColor       =   &H00BF6624&
         Caption         =   "Mostrar con Numeración en tarjeta"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   67
         Top             =   1125
         Width           =   2940
      End
      Begin VB.CheckBox chkCompuesto 
         BackColor       =   &H00BF6624&
         Caption         =   "Compuesto"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3450
         TabIndex        =   65
         Top             =   675
         Visible         =   0   'False
         Width           =   1590
      End
      Begin VB.TextBox txtTipoMat 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   675
         TabIndex        =   51
         Top             =   225
         Width           =   915
      End
      Begin VB.CheckBox chkDescontinuado 
         BackColor       =   &H00BF6624&
         Caption         =   "Descontinuado"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   50
         Top             =   675
         Width           =   1440
      End
      Begin VB.CheckBox chkSuela 
         BackColor       =   &H00BF6624&
         Caption         =   "Suela"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2100
         TabIndex        =   49
         Top             =   675
         Width           =   915
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   53
         Top             =   270
         Width           =   510
      End
      Begin VB.Label lblTipoMat 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1650
         TabIndex        =   52
         Top             =   300
         Width           =   3735
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "General"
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
      Height          =   1515
      Left            =   150
      TabIndex        =   39
      Top             =   825
      Width           =   7065
      Begin VB.TextBox txtClase 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1200
         TabIndex        =   1
         Top             =   1050
         Width           =   840
      End
      Begin VB.TextBox txtClave 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   750
         TabIndex        =   21
         Top             =   300
         Width           =   1290
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   320
         Left            =   1200
         TabIndex        =   0
         Top             =   675
         Width           =   5550
      End
      Begin VB.Label lblClase 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   2325
         TabIndex        =   47
         Top             =   1095
         Width           =   4410
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Clasificación:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   150
         TabIndex        =   46
         Top             =   1095
         Width           =   960
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Clave:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   165
         TabIndex        =   45
         Top             =   345
         Width           =   510
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Descripción:"
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   165
         TabIndex        =   44
         Top             =   720
         Width           =   1020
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
         Left            =   2100
         TabIndex        =   43
         Top             =   300
         Width           =   1935
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Almacén"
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
      Height          =   1140
      Left            =   150
      TabIndex        =   38
      Top             =   6525
      Width           =   5490
      Begin VB.TextBox txtMaximo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   3375
         TabIndex        =   13
         Top             =   675
         Width           =   1440
      End
      Begin VB.TextBox txtMinimo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   750
         TabIndex        =   12
         Top             =   675
         Width           =   1365
      End
      Begin VB.TextBox txtUbicacion 
         Height          =   320
         Left            =   1725
         TabIndex        =   11
         Top             =   300
         Width           =   3465
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Máximo:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2625
         TabIndex        =   42
         Top             =   720
         Width           =   660
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Mínimo:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   41
         Top             =   720
         Width           =   660
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Ubicación almacén:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   40
         Top             =   345
         Width           =   1485
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   2565
      Left            =   150
      TabIndex        =   24
      Top             =   3825
      Width           =   8115
      Begin VB.CheckBox chkCosProt 
         BackColor       =   &H00BF6624&
         Caption         =   "Costo sin Protección en captura de compras"
         ForeColor       =   &H8000000E&
         Height          =   390
         Left            =   5925
         TabIndex        =   66
         Top             =   900
         Width           =   1965
      End
      Begin VB.TextBox txtCostoB 
         Alignment       =   1  'Right Justify
         Height          =   320
         Left            =   3000
         TabIndex        =   10
         Top             =   1425
         Width           =   1140
      End
      Begin VB.TextBox txtCostoA 
         Alignment       =   1  'Right Justify
         Height          =   320
         Left            =   900
         TabIndex        =   9
         Top             =   1425
         Width           =   1140
      End
      Begin VB.TextBox txtTiempoEnt 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1425
         TabIndex        =   8
         Top             =   1050
         Width           =   840
      End
      Begin VB.TextBox txtClaveProv 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2775
         TabIndex        =   7
         Top             =   675
         Width           =   2040
      End
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1140
         TabIndex        =   6
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblFCAnterior 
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
         ForeColor       =   &H0000FF00&
         Height          =   255
         Left            =   5100
         TabIndex        =   73
         Top             =   1950
         Width           =   2310
      End
      Begin VB.Label lblCAAnterior 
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
         ForeColor       =   &H0000FF00&
         Height          =   255
         Left            =   975
         TabIndex        =   72
         Top             =   1950
         Width           =   810
      End
      Begin VB.Label lblCBAnterior 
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
         ForeColor       =   &H0000FF00&
         Height          =   255
         Left            =   3075
         TabIndex        =   71
         Top             =   1950
         Width           =   810
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "C.Ant. A:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   70
         Top             =   1950
         Width           =   810
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "C.Ant. B:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2250
         TabIndex        =   69
         Top             =   1950
         Width           =   810
      End
      Begin VB.Label lbltu 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   480
         Left            =   4275
         TabIndex        =   68
         Top             =   1350
         Width           =   3735
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Costo B:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2250
         TabIndex        =   37
         Top             =   1470
         Width           =   810
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Costo A:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   36
         Top             =   1470
         Width           =   810
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "días"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2400
         TabIndex        =   35
         Top             =   1125
         Width           =   510
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Tiempo entrega:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   34
         Top             =   1095
         Width           =   1410
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Clave de material para el proveedor:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   33
         Top             =   720
         Width           =   2610
      End
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2175
         TabIndex        =   32
         Top             =   375
         Width           =   5910
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Proveedor:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   31
         Top             =   345
         Width           =   1035
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Unidades"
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
      Height          =   1140
      Left            =   150
      TabIndex        =   23
      Top             =   2550
      Width           =   8040
      Begin VB.TextBox txtEquivCosteo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   5700
         TabIndex        =   5
         Top             =   675
         Width           =   1440
      End
      Begin VB.TextBox txtEquivCompra 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1875
         TabIndex        =   4
         Top             =   675
         Width           =   1515
      End
      Begin VB.TextBox txtUCosteo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   4905
         TabIndex        =   3
         Top             =   300
         Width           =   750
      End
      Begin VB.TextBox txtUCompra 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   975
         TabIndex        =   2
         Top             =   300
         Width           =   765
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Equivalencia costeo:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   4050
         TabIndex        =   30
         Top             =   720
         Width           =   1635
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Equivalencia compra:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   29
         Top             =   720
         Width           =   1635
      End
      Begin VB.Label lblUCosteo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   5700
         TabIndex        =   28
         Top             =   345
         Width           =   2085
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "de costeo:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   4050
         TabIndex        =   27
         Top             =   345
         Width           =   780
      End
      Begin VB.Label lblUCompra 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1800
         TabIndex        =   26
         Top             =   345
         Width           =   2160
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "de compra:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   150
         TabIndex        =   25
         Top             =   345
         Width           =   885
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5490
      Left            =   8325
      TabIndex        =   22
      Top             =   975
      Width           =   12315
      _Version        =   524288
      _ExtentX        =   21722
      _ExtentY        =   9684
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
      MaxCols         =   6
      MaxRows         =   1
      SpreadDesigner  =   "frmMateriales.frx":2BF2
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2925
      MaskColor       =   &H8000000D&
      Picture         =   "frmMateriales.frx":3150
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmMateriales.frx":3A1A
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmMateriales.frx":42E4
      Style           =   1  'Graphical
      TabIndex        =   19
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmMateriales.frx":4BAE
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmMateriales.frx":5478
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmMateriales.frx":58D5
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmMateriales.frx":5EC0
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmMateriales.frx":63DB
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   0
      Width           =   735
   End
   Begin MSComDlg.CommonDialog CommonDialog 
      Left            =   6525
      Top             =   75
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmMateriales"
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
    
    If varFiltraGrid Then If Trim(txtDescripcion) <> "" Then varFiltro = "where material like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select cvematerial as clave, material as descripcion,costoA,costoB,p.Proveedor  from materiales inner join Proveedores P on Materiales.Proveedor= p.cveProveedor " & varFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Clave
                .Col = 2: .Text = rs!Descripcion
                .Col = 3: .Text = Format(rs!costoA, "###,###.0000")
                .Col = 4: .Text = Format(rs!costoB, "###,###.0000")
                .Col = 5: .Text = rs!Proveedor
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub limpiaObjetos()
    txtDescripcion = ""
    txtClase = ""
    txtClase.Locked = False
    chkCosProt.Value = False
    txtUCompra = ""
    txtUCosteo = ""
    txtEquivCompra = ""
    txtEquivCosteo = ""
    
    txtProveedor = ""
    txtClaveProv = ""
    txtTiempoEnt = ""
    txtCostoA = ""
    txtCostoB = ""
    
    txtUbicacion = ""
    txtMinimo = ""
    txtMaximo = ""
    txtTipoMat = ""
    chkDescontinuado = 0
    chkSuela = 0
    chkCompuesto.Value = 0
    chkNumTarjeta.Value = 0
    txtRutaFoto = ""
    lblCAAnterior = ""
    lblCBAnterior = ""
    lblFCAnterior = ""
    
    
    lblIndica = "NUEVO"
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
    
    If MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!") = vbNo Then Exit Sub
    
    If Val(txtClave) = 0 Then MsgBox "Clave de material reservada, no se permite eliminarla", vbCritical, "Mensaje": Exit Sub
    
    ' buscar en consumos
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from consumosxpieza where material = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then If rs.RecordCount > 0 Then MsgBox "Material  actualmente utilizado consumos. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    rs.Close
    
    rs.Open "select * from DetKardexMP where material = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then If rs.RecordCount > 0 Then MsgBox "Material  actualmente utilizado compras. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    rs.Close
    
    de.cn.Execute "delete materiales where cvematerial = " & Val(txtClave)
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    
    rsNavega.Requery
    LlenaGrid
    btnNuevo_Click
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error

    varAyudaCatalogo = "Materiales"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = "" Then Exit Sub
    txtClave = varcveAyuda
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnFoto_Click()
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaFoto = CommonDialog.FileName
   
End Sub

Private Sub btnImprimir_Click()
    frmReportedeMateriales.Show
'    With arMateriales
'        .adoDatos.ConnectionString = de.cn.ConnectionString
'
'        .PageSettings.LeftMargin = 200
'        .PageSettings.RightMargin = 50
'        .PageSettings.TopMargin = 800
'        .PageSettings.BottomMargin = 300
'
'        .lblFecImp = FechaYHoraNormalServidor
'
'        .Show
'    End With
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
    
    txtClave = ""
    limpiaObjetos
     '*******checar lo del costo
    Dim rschecausuario As ADODB.Recordset
    Set rschecausuario = New ADODB.Recordset
    rschecausuario.Open "select * from usuarios where cveusuario = " & varUsuario, de.cn, adOpenKeyset, adLockReadOnly
                If rschecausuario.RecordCount > 0 Then
                    If rschecausuario!modificacostosMP = 1 Then
                        
                        txtCostoA.Locked = False
                        txtCostoB.Locked = False
                    Else
                        
                        If rschecausuario!costoinicial = 1 And lblIndica = "NUEVO" Then
                            txtCostoA.Locked = False
                            txtCostoB.Locked = False
                        Else
                            txtCostoA = "0"
                            txtCostoB = "0"
                            txtCostoA.Locked = True
                            txtCostoB.Locked = True
                        End If
                    End If
                Else
                    MsgBox "No se localiza usuario para validar sus permisos. No se modificarán los costos", vbCritical, "Mensaje"
                    
                End If
    '********fin costo
    
    txtDescripcion.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    'Dim varClaveCap As Double
    Dim rsBuscar As ADODB.Recordset
    Dim rs As ADODB.Recordset
    
    Set rsBuscar = New ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "select * from usuarios where cveusuario = " & varUsuario, de.cn, adOpenKeyset, adLockReadOnly
    varTrans = False
    
    If Trim(txtClave) = "0" Then MsgBox "El material con la clave cero es reservado, no se permite su modificación.", vbCritical, "Mensaje": Exit Sub
    
    
    If Trim(txtDescripcion.Text) = "" Then
        MsgBox "Debe capturar la descripción", vbExclamation, "Mensaje"
        txtDescripcion.SetFocus
        Exit Sub
    End If
    
    
    'If Val(Format(txtCostoA, "#0.00")) <= 0 Then MsgBox "Indique el costo A del material", vbCritical, "Mensaje": txtCostoA.SetFocus: Exit Sub
    
    If Val(txtUCompra) = 0 Then MsgBox "Indique una unidad de compra válida. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtUCosteo) = 0 Then MsgBox "Indique una unidad de costeo válida. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    If Val(Format(txtEquivCompra, "0.00")) = 0 Then MsgBox "Indique la equivalencia de compra. Proceso cancelado", vbCritical, "Mensaje": txtEquivCompra.SetFocus: Exit Sub
    If Val(Format(txtEquivCosteo, "0.00")) = 0 Then MsgBox "Indique la equivalencia de costeo. Proceso cancelado", vbCritical, "Mensaje": txtEquivCosteo.SetFocus: Exit Sub
    
    If chkDescontinuado Then
        Dim rsDesco As ADODB.Recordset
        Set rsDesco = New ADODB.Recordset
        rsDesco.Open "Select cp.producto from consumosxpieza cp where cp.material=" & txtClave & " and cp.producto in (select cveproducto from productos where descontinuado=0) ", de.cn, adOpenKeyset, adLockReadOnly
        If rsDesco.RecordCount > 0 Then
            MsgBox "El Material no puede ser descontinuado ya que se encuentra en productos activos. Reemplace primero el material a descontinuar.", vbInformation, "Verifique!!"
            Dim respR
            respR = MsgBox("Desea Abrir pantalla de reemplazo de consumos", vbYesNo, "CCalzado")
            If respR = vbYes Then
                frmActualizaMaterialConsumos.txtMaterialOrigen = txtClave
                frmActualizaMaterialConsumos.txtMaterialOrigen_Validate False
                frmActualizaMaterialConsumos.Show 1
                
            End If
            Exit Sub
        End If
    End If
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cvematerial as clave, material as descripcion from materiales where upper(material) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtDescripcion.SetFocus
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cvematerial), 0) + 1 as claveNueva from materiales", de.cn, adOpenKeyset, adLockReadOnly
'--------PRUEBA
'        If rs!modificacostosMP <> 1 Then
'            'If txtClase = "1" Then quite esta validacion, aplica para directos e indirectos
'                'si es nuevo, directo y sin permiso guardar precio 0
'                txtCostoA = "0"
'                txtCostoB = "0"
'
'                MsgBox "Usuario sin permiso para agregar precio Inicial a Materiales directos e Indirectos. El precio no se Guardara. ", vbInformation, "CCalzado"
'            'End If
'
'
'        End If
''''''''FIN PRUEBA
        de.cn.Execute "insert materiales values (" & rsBuscar!clavenueva & ", '" & Trim(txtDescripcion) & "', " & Val(txtClase) & ", " & Val(txtUCompra) & ", " & Val(txtUCosteo) & ", " & Val(Format(txtEquivCompra, "#0.0000")) & ", " & Val(Format(txtEquivCosteo, "#0.0000")) & ", " & Val(txtProveedor) & ", '" & Trim(txtClaveProv) & "', " & Val(txtTiempoEnt) & ", " & Val(Format(txtCostoA, "#0.0000")) & ", " & Val(Format(txtCostoB, "#0.0000")) & ", '" & Trim(txtUbicacion) & "', " & Val(Format(txtMinimo, "#0.00")) & ", " & Val(Format(txtMaximo, "#0.00")) & ", " & Val(txtTipoMat) & ", 0, " & chkSuela.Value & ", " & chkCompuesto.Value & ", '" & Trim(txtRutaFoto) & "', " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101'," & chkCosProt.Value & "," & chkNumTarjeta.Value & ")"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        
        If Val(txtClave) = 0 Then MsgBox "Registro reservado del sistema, no se permite modificarlo", vbCritical, "Mensaje": Exit Sub
        
        Dim varEnUso As Boolean
        Dim varEnUsoConsumos As Boolean
        
        varEnUso = False
        varEnUsoConsumos = False
        
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select material from materiales where cvematerial <> " & Val(txtClave) & " and upper(material) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rsBuscar.Close
        
        ' VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE consumos
        rsBuscar.Open "Select * from consumosxpieza where material = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en consumos por lo que no se modificará su descripción si no tiene permiso.", vbExclamation, "Mensaje"
            varEnUsoConsumos = True
            varEnUso = True
        End If
        rsBuscar.Close
        
        rsBuscar.Open "Select * from detKardexMP where material = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este material esta siendo usado actualmente en el kardex de MP por lo que no es posible modificar todos los datos", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        If varEnUso Then    ' si está en uso no modificar descripción ni unidades
            ' ACTUALIZO LOS DATOS GENERALES
            MsgBox "Material ya cuenta con movimientos en el almacén de MP. No se modificarán todos los campos", vbExclamation, "Mensaje"
            'de.cn.Execute "update materiales set unidadcpa = " & Val(txtUCompra) & ", unidadcosteo = " & Val(txtUCosteo) & ", equivalenciaucpa = " & Val(Format(txtEquivCosteo, "#0.0000")) & ", equivalenciaucosteo = " & Val(Format(txtEquivCosteo, "#0.0000")) & ", clasemat = " & Val(txtClase) & ", proveedor = " & Val(txtProveedor) & ", claveprov = '" & Trim(txtClaveProv) & "', tiempoentrega = " & Val(Format(txtTiempoEnt, "#0")) & ", costoa = " & Val(Format(txtCostoA, "#0.00")) & ", costob = " & Val(Format(txtCostoB, "#0.00")) & ", ubicacionalmacen = '" & Trim(txtUbicacion) & "', minimo = " & Val(Format(txtMinimo, "#0.00")) & ", maximo = " & Val(Format(txtMaximo, "#0.00")) & ", tipomat = " & Val(txtTipoMat) & ", descontinuado = " & chkDescontinuado.Value & ", rutafoto = '" & Trim(txtRutaFoto) & "', usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "' where cveMaterial = " & Trim(txtClave)
            de.cn.Execute "update materiales set clasemat = " & Val(txtClase) & ", proveedor = " & Val(txtProveedor) & ", claveprov = '" & Trim(txtClaveProv) & "', tiempoentrega = " & Val(Format(txtTiempoEnt, "#0")) & ", ubicacionalmacen = '" & Trim(txtUbicacion) & "', minimo = " & Val(Format(txtMinimo, "#0.00")) & ", maximo = " & Val(Format(txtMaximo, "#0.00")) & ", tipomat = " & Val(txtTipoMat) & ", descontinuado = " & chkDescontinuado.Value & ", rutafoto = '" & Trim(txtRutaFoto) & "', usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',Numtarjeta= " & chkNumTarjeta.Value & " where cveMaterial = " & Trim(txtClave)
            
            ' si no se está usando en consumos si permitir modificar las undades
            'If varEnUsoConsumos = False Then de.cn.Execute "update materiales set suela = " & chkSuela.Value & ", unidadcpa = " & Val(txtUCompra) & ", unidadcosteo = " & Val(txtUCosteo) & ", equivalenciaucpa = " & Val(Format(txtEquivCompra, "#0.0000")) & ", equivalenciaucosteo = " & Val(Format(txtEquivCosteo, "#0.0000")) & ", usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where cveMaterial = " & Trim(txtClave)
        
            If varEnUsoConsumos Then    ' SI SE ESTÁ USANDO EN CONSUMOS
                ' PREGUNTAR SI EL USIARIO QUIERE ACTUALIZAR LAS UNIDADES Y EQUIVALENCIAS además de si es suela o no
                If MsgBox("¿ Desea actualizar las unidades de costos y de consumos y sus equivalencias, además de su clasificación de suela ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡   C O N F I R M A C I Ó N   !!") = vbYes Then
                    de.cn.Execute "update materiales set suela = " & chkSuela.Value & ", unidadcpa = " & Val(txtUCompra) & ", unidadcosteo = " & Val(txtUCosteo) & ", equivalenciaucpa = " & Val(Format(txtEquivCompra, "#0.0000")) & ", equivalenciaucosteo = " & Val(Format(txtEquivCosteo, "#0.0000")) & " where cveMaterial = " & Trim(txtClave)
                End If
            Else
                de.cn.Execute "update materiales set suela = " & chkSuela.Value & ", unidadcpa = " & Val(txtUCompra) & ", unidadcosteo = " & Val(txtUCosteo) & ", equivalenciaucpa = " & Val(Format(txtEquivCompra, "#0.0000")) & ", equivalenciaucosteo = " & Val(Format(txtEquivCosteo, "#0.0000")) & " where cveMaterial = " & Trim(txtClave)
            End If
        Else    ' si no esta en uso
            de.cn.Execute "update materiales set Material = '" & Trim(txtDescripcion) & "', clasemat = " & Val(txtClase) & ", unidadcpa = " & Val(txtUCompra) & ", unidadcosteo = " & Val(txtUCosteo) & ", equivalenciaucpa = " & Val(Format(txtEquivCompra, "#0.0000")) & ", equivalenciaucosteo = " & Val(Format(txtEquivCosteo, "#0.0000")) & ", proveedor = " & Val(txtProveedor) & ", claveprov = '" & Trim(txtClaveProv) & "', tiempoentrega = " & Val(Format(txtTiempoEnt, "#0")) & ", ubicacionalmacen = '" & Trim(txtUbicacion) & "', minimo = " & Val(Format(txtMinimo, "#0.00")) & ", maximo = " & Val(Format(txtMaximo, "#0.00")) & ", tipomat = " & Val(txtTipoMat) & ", suela = " & chkSuela.Value & ", descontinuado = " & chkDescontinuado.Value & ", rutafoto = '" & Trim(txtRutaFoto) & "', usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',Numtarjeta= " & chkNumTarjeta.Value & " where cveMaterial = " & Trim(txtClave)
        End If
        
        rsBuscar.Open "select * from materialescompuestos where cvematerialresultante = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "El material ya tiene asignado los materiales de los cuales se compone, no se actualizará el dato 'COMPUESTO'", vbExclamation, "Mensaje"
        Else
            de.cn.Execute "update materiales set compuesto = " & chkCompuesto.Value & " where cvematerial = " & Val(txtClave)
        End If
        rsBuscar.Close
        
        ' VALIDO SI EL USUARIO QUIERE CAMBIAR ALGÚN COSTO Y SI ES ASI PARA VALIDAR SUS PERMISOS
        If rsBuscar.State = 1 Then rsBuscar.Close
        rsBuscar.Open "select * from materiales where cvematerial = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            If rsBuscar!costoA <> Val(Format(txtCostoA, "#0.0000")) Or rsBuscar!costoB <> Val(Format(txtCostoB, "#0.0000")) Or rsBuscar!Material <> txtDescripcion Or rsBuscar!costosinproteccion <> chkCosProt.Value Then
                
                
                If rs.RecordCount > 0 Then
                    If rs!modificacostosMP = 1 Then
                        de.cn.Execute "update materiales set material='" & Trim(txtDescripcion) & "',costoa = " & Val(Format(txtCostoA, "#0.0000")) & ", costob = " & Val(Format(txtCostoB, "#0.0000")) & ",Costosinproteccion = " & chkCosProt.Value & " where cveMaterial = " & Trim(txtClave)
                        'aqui inserto en la bitacora
                        'primero checo que fue lo que cambio
                        Dim vcCostoA, vcCostoB, vcDescripcion, vcCostosinProteccion
                        vcCostoA = ""
                        vcCostoB = ""
                        vcDescripcion = ""
                        vcCostosinProteccion = ""
                        If rsBuscar!costoA <> Val(Format(txtCostoA, "#0.0000")) Then
                            vcCostoA = rsBuscar!costoA
                        End If
                        If rsBuscar!costoB <> Val(Format(txtCostoB, "#0.0000")) Then
                            vcCostoB = rsBuscar!costoB
                        End If
                        If rsBuscar!Material <> txtDescripcion Then
                            vcDescripcion = rsBuscar!Material
                        End If
                        If rsBuscar!costosinproteccion <> chkCosProt.Value Then
                            vcCostosinProteccion = rsBuscar!costosinproteccion
                        End If
                        de.cn.Execute "insert into bitacoramodmateriales values(" & Trim(txtClave) & ",'" & vcDescripcion & "','" & vcCostoA & "','" & vcCostoB & "','" & vcCostosinProteccion & "','" & FechaYHoraServidor & "'," & varUsuario & ")"
                        
                    Else
                        MsgBox "Usuario sin permisos para modificar el costo, descripcion y proteccion de costo de materiales", vbExclamation, "Mensaje"
                    End If
                Else
                    MsgBox "No se localiza usuario para validar sus permisos. No se modificarán los costos", vbCritical, "Mensaje"
                End If
            End If
        Else
            MsgBox "No se localiza el material para validar el costo.", vbCritical, "Mensaje"
        End If
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro MODIFICADO con éxito", vbInformation, "Mensaje"
    End If
    rs.Close
    rsNavega.Requery
    rsNavega.MoveLast
    LlenaGrid
    
    btnNuevo_Click
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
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




Private Sub Check1_Click()

End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveMaterial as clave from Materiales order by cveMaterial", de.cn, adOpenKeyset, adLockReadOnly
    
    '*******checar lo del costo protegido
    Dim rschecausuario As ADODB.Recordset
    Set rschecausuario = New ADODB.Recordset
    rschecausuario.Open "select * from usuarios where cveusuario = " & varUsuario, de.cn, adOpenKeyset, adLockReadOnly
                If rschecausuario.RecordCount > 0 Then
                    If rschecausuario!modificacostosMP = 1 Then
                        chkCosProt.Enabled = True
                        txtCostoA.Locked = False
                        txtCostoB.Locked = False
                    Else
                        chkCosProt.Enabled = False
                        chkCosProt.Enabled = False
                        If rschecausuario!costoinicial = 1 And lblIndica = "NUEVO" Then
                            txtCostoA.Locked = False
                            txtCostoB.Locked = False
                        Else
                            txtCostoA = "0"
                            txtCostoB = "0"
                            txtCostoA.Locked = True
                            txtCostoB.Locked = True
                        End If
                    End If
                Else
                    MsgBox "No se localiza usuario para validar sus permisos. No se modificarán los costos", vbCritical, "Mensaje"
                    
                End If
    '********fin costo protegido
    lbltu = ""
    If rschecausuario!modificacostosMP = 1 Then
        lbltu.Caption = rschecausuario!Usuario + ". Control Total Costo"
    Else
        If rschecausuario!costoinicial = 1 Then
            lbltu.Caption = rschecausuario!Usuario + ". Solo Costo Inicial"
        Else
            lbltu.Caption = rschecausuario!Usuario + ". Sin Acceso a Costos"
        End If
    End If
    rschecausuario.Close
    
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
    Set rs = New ADODB.Recordset
    
    Dim rsUs As ADODB.Recordset
    Set rsUs = New ADODB.Recordset
    rsUs.Open "select * from usuarios where cveusuario = " & varUsuario, de.cn, adOpenKeyset, adLockReadOnly
    

    
    rs.Open "select m.CostoSinProteccion,m.numtarjeta,m.cvematerial, m.material, cla.cveclase, cla.clase, ucpa.cveunidad as cveUCpa, ucpa.unidad as Ucpa, ucos.cveunidad as cveUcos, ucos.unidad as Ucos, m.equivalenciaucpa, m.equivalenciaucosteo, p.cveproveedor, p.proveedor, m.claveprov, m.tiempoentrega, m.costoa, m.costob, m.ubicacionalmacen, m.minimo, m.maximo, m.descontinuado, m.suela, tm.cvetipomat, tm.tipomat, m.rutafoto, m.compuesto,isnull(ca.CostoA,'') as CAA,isnull(ca.costoB,'') as CAB, isnull(ca.fechaModificacion,'') as FCA  " & _
        "from materiales m " & _
        "inner join clasesmp cla on m.claseMat = cla.cveclase " & _
        "inner join unidadesMP uCpa on m.unidadcpa = ucpa.cveunidad " & _
        "inner join unidadesMP uCos on m.unidadcosteo = ucos.cveunidad " & _
        "inner join proveedores p on m.proveedor = p.cveproveedor " & _
        "inner join tipomateriales tm on m.tipomat = tm.cvetipomat " & _
        "left join vwCostoanteriorMateriales CA on ca.cveMaterial=m.cvematerial " & _
        "where M.cvematerial = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        If IsNull(rs!costosinproteccion) Then chkCosProt.Value = 0 Else chkCosProt.Value = rs!costosinproteccion
        If IsNull(rs!Numtarjeta) Then chkNumTarjeta.Value = 0 Else chkNumTarjeta.Value = rs!Numtarjeta
        txtClave.Text = rs!cvematerial
        txtDescripcion.Text = rs!Material
        If rsUs!modificacostosMP = 1 Then
            txtClase.Locked = False
            txtCostoA.Locked = False
            txtCostoB.Locked = False
        Else
            txtClase.Locked = True
            txtCostoA.Locked = True
            txtCostoB.Locked = True
            
        End If
        
        txtClase = rs!cveclase
        lblClase = rs!clase
        
        txtUCompra = rs!cveucpa
        lblUCompra = rs!ucpa
        txtUCosteo = rs!cveucos
        lblUCosteo = rs!ucos
        txtEquivCompra = Format(rs!EquivalenciaUCpa, "#,##0.00")
        txtEquivCosteo = Format(rs!equivalenciaucosteo, "#,##0.00")
        
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
        txtClaveProv = rs!claveprov
        
        txtTiempoEnt = rs!tiempoentrega
        txtCostoA = Format(rs!costoA, "#,##0.0000")
        txtCostoB = Format(rs!costoB, "#,##0.0000")
        lblCAAnterior = Format(rs!caa, "#,##0.0000")
        lblCBAnterior = Format(rs!cab, "#,##0.0000")
        lblFCAnterior = rs!fca
        
        txtUbicacion = rs!ubicacionalmacen
        
        txtMinimo = Format(rs!minimo, "#,##0.00")
        txtMaximo = Format(rs!maximo, "#,##0.00")
        
        txtTipoMat = rs!cvetipomat
        lblTipoMat = rs!tipomat
        
        chkDescontinuado.Value = rs!descontinuado
        chkSuela.Value = rs!suela
        chkCompuesto.Value = rs!compuesto
        txtRutaFoto = rs!rutafoto

        rsNavega.Requery
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
    
End Sub
Private Sub MuestraDatos2(Valor As Integer)
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If lblIndica <> "NUEVO" Then
        MsgBox "Esta funcion solo aplica para un registro nuevo", vbInformation, "Error"
        Exit Sub
    End If
    rs.Open "select m.cvematerial, m.material, cla.cveclase, cla.clase, ucpa.cveunidad as cveUCpa, ucpa.unidad as Ucpa, ucos.cveunidad as cveUcos, ucos.unidad as Ucos, m.equivalenciaucpa, m.equivalenciaucosteo, p.cveproveedor, p.proveedor, m.claveprov, m.tiempoentrega, m.costoa, m.costob, m.ubicacionalmacen, m.minimo, m.maximo, m.descontinuado, m.suela, tm.cvetipomat, tm.tipomat, m.rutafoto, m.compuesto " & _
        "from materiales m " & _
        "inner join clasesmp cla on m.claseMat = cla.cveclase " & _
        "inner join unidadesMP uCpa on m.unidadcpa = ucpa.cveunidad " & _
        "inner join unidadesMP uCos on m.unidadcosteo = ucos.cveunidad " & _
        "inner join proveedores p on m.proveedor = p.cveproveedor " & _
        "inner join tipomateriales tm on m.tipomat = tm.cvetipomat " & _
        "where cvematerial = " & Val(Valor), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        'txtClave.Text = rs!cvematerial
        'txtDescripcion.Text = rs!Material
        txtClase = rs!cveclase
        lblClase = rs!clase
        
        txtUCompra = rs!cveucpa
        lblUCompra = rs!ucpa
        txtUCosteo = rs!cveucos
        lblUCosteo = rs!ucos
        txtEquivCompra = Format(rs!EquivalenciaUCpa, "#,##0.00")
        txtEquivCosteo = Format(rs!equivalenciaucosteo, "#,##0.00")
        
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
        txtClaveProv = rs!claveprov
        
        txtTiempoEnt = rs!tiempoentrega
        txtCostoA = Format(rs!costoA, "#,##0.00")
        txtCostoB = Format(rs!costoB, "#,##0.00")
        lblCAAnterior = ""
        lblCAAnterior = ""
        lblFCAnterior = ""
        
        txtUbicacion = rs!ubicacionalmacen
        
        txtMinimo = Format(rs!minimo, "#,##0.00")
        txtMaximo = Format(rs!maximo, "#,##0.00")
        
        txtTipoMat = rs!cvetipomat
        lblTipoMat = rs!tipomat
        
        chkDescontinuado.Value = rs!descontinuado
        chkSuela.Value = rs!suela
        chkCompuesto.Value = rs!compuesto
        'txtRutaFoto = rs!rutafoto

'        rsNavega.Requery
'        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
'
        'lblIndica.Caption = "EDITAR"
   
    End If
    
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    'sprDet.Height = Me.Height - 1900
    sprDet.Width = Me.Width - 9000
End Sub

Private Sub sprDet_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
Dim Clave As Integer
sprDet.Col = 1
sprDet.Row = Row
Clave = sprDet.Text


MuestraDatos2 Clave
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

Private Sub txtClase_Change()
    lblClase = ""
End Sub

Private Sub txtClase_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtClase) = "" Then
            varAyudaCatalogo = "ClasesMP"
            frmAyudaCatalogos.Show 1
            txtClase = varcveAyuda
        End If
        
        txtClase_Validate True
        txtUCompra.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtClase_Validate(Cancel As Boolean)
    If Trim(txtClase) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clasesMP where cveclase = " & Val(txtClase), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtClase = rs!cveclase
        lblClase = rs!clase
    Else
        MsgBox "No existe clase con la clave indicada", vbCritical, "Mensaje"
        txtClase = ""
    End If
End Sub

Private Sub txtClave_Change()
    limpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Materiales"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtClave = varcveAyuda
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
    If Trim(txtClave) = "" Then Exit Sub
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClaveProv_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTiempoEnt.SetFocus
End Sub

Private Sub txtCostoA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCostoB.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtCostoA, KeyAscii
End Sub

Private Sub txtCostoB_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtUbicacion.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtCostoB, KeyAscii
End Sub

Private Sub txtDescripcion_Change()
    On Error GoTo error
    
    If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtClase.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
End Sub

Private Sub txtEquivCompra_GotFocus()
    SeleccionaTexto txtEquivCompra
End Sub

Private Sub txtEquivCompra_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtEquivCosteo.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtEquivCompra, KeyAscii
End Sub

Private Sub txtEquivCosteo_GotFocus()
    SeleccionaTexto txtEquivCosteo
End Sub

Private Sub txtEquivCosteo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtProveedor.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtEquivCosteo, KeyAscii
End Sub

Private Sub txtMaximo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTipoMat.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtMaximo, KeyAscii
End Sub

Private Sub txtMinimo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtMaximo.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtMinimo, KeyAscii
End Sub

Private Sub txtProveedor_Change()
    lblProveedor = ""
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtProveedor = varcveAyuda
        End If
        
        txtProveedor_Validate True
        txtClaveProv.SetFocus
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
    
    rs.Open "Select * from proveedores where cveproveedor = " & Val(txtProveedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
    Else
        MsgBox "No existe proveedor con la clave indicada", vbCritical, "Mensaje"
        txtProveedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub txtRutaFoto_Change()
    On Error GoTo error
    imgFoto.Picture = LoadPicture(Trim(txtRutaFoto))
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTiempoEnt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCostoA.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtTipoMat_Change()
    lblTipoMat = ""
End Sub

Private Sub txtTipoMat_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtTipoMat) = "" Then
            varAyudaCatalogo = "TipoMateriales"
            frmAyudaCatalogos.Show 1
            txtTipoMat = varcveAyuda
        End If
        
        txtTipoMat_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTipoMat_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtTipoMat) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from tipomateriales where cvetipomat = " & Val(txtTipoMat), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        lblTipoMat = rs!tipomat
    Else
        MsgBox "No existe tipo de material con la clave indicada", vbCritical, "Mensaje"
        txtTipoMat = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtUbicacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtMinimo.SetFocus: Exit Sub
End Sub

Private Sub txtUCompra_Change()
    lblUCompra = ""
End Sub

Private Sub txtUCompra_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtUCompra) = "" Then
            varAyudaCatalogo = "UnidadesMP"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtUCompra = varcveAyuda
        End If
        
        txtUCompra_Validate True
        txtUCosteo.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtUCompra_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtUCompra) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from unidadesmp where cveunidad = " & Val(txtUCompra), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtUCompra = rs!cveunidad
        lblUCompra = rs!unidad
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtUCompra = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtUCosteo_Change()
    lblUCosteo = ""
End Sub

Private Sub txtUCosteo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtUCosteo) = "" Then
            varAyudaCatalogo = "UnidadesMP"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtUCosteo = varcveAyuda
        End If
        
        txtUCosteo_Validate True
        txtEquivCompra.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtUCosteo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtUCosteo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from unidadesmp where cveunidad = " & Val(txtUCosteo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtUCosteo = rs!cveunidad
        lblUCosteo = rs!unidad
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtUCosteo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
