VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmInventarioFsicoMP 
   BackColor       =   &H00BF6624&
   Caption         =   "Captura de inventario físico de MP"
   ClientHeight    =   8910
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12630
   LinkTopic       =   "Form1"
   ScaleHeight     =   8910
   ScaleWidth      =   12630
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtCantidad 
      Height          =   315
      Left            =   8850
      TabIndex        =   13
      Top             =   1350
      Width           =   1065
   End
   Begin FPSpreadADO.fpSpread fpSpread1 
      Height          =   6540
      Left            =   300
      TabIndex        =   11
      Top             =   1950
      Width           =   11865
      _Version        =   524288
      _ExtentX        =   20929
      _ExtentY        =   11536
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
      MaxCols         =   4
      MaxRows         =   1
      SpreadDesigner  =   "frmInventarioFsicoMP.frx":0000
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Agregar Renglón"
      Height          =   900
      Left            =   10500
      Picture         =   "frmInventarioFsicoMP.frx":0533
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   900
      Width           =   1380
   End
   Begin VB.TextBox Text2 
      Height          =   315
      Left            =   1275
      TabIndex        =   8
      Top             =   975
      Width           =   1065
   End
   Begin VB.TextBox Text1 
      Height          =   315
      Left            =   1275
      TabIndex        =   5
      Top             =   1350
      Width           =   1065
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2250
      Picture         =   "frmInventarioFsicoMP.frx":0D43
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
      Left            =   750
      Picture         =   "frmInventarioFsicoMP.frx":125E
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmInventarioFsicoMP.frx":1849
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmInventarioFsicoMP.frx":2113
      Height          =   735
      Left            =   1500
      MaskColor       =   &H8000000D&
      Picture         =   "frmInventarioFsicoMP.frx":29DD
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   8100
      TabIndex        =   12
      Top             =   1425
      Width           =   690
   End
   Begin VB.Label lblAlmacen 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2400
      TabIndex        =   9
      Top             =   1050
      Width           =   3915
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacén:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   525
      TabIndex        =   7
      Top             =   1050
      Width           =   690
   End
   Begin VB.Label lblMaterial 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2400
      TabIndex        =   6
      Top             =   1425
      Width           =   3915
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Material:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   525
      TabIndex        =   4
      Top             =   1425
      Width           =   690
   End
End
Attribute VB_Name = "frmInventarioFsicoMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
