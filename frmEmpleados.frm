VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEmpleados 
   BackColor       =   &H00BF6624&
   Caption         =   "Catálogo de empleados"
   ClientHeight    =   10170
   ClientLeft      =   60
   ClientTop       =   420
   ClientWidth     =   15060
   LinkTopic       =   "Form1"
   ScaleHeight     =   10170
   ScaleWidth      =   15060
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame5 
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
      Height          =   1065
      Left            =   225
      TabIndex        =   66
      Top             =   7800
      Width           =   5115
      Begin VB.TextBox txtEMail 
         Height          =   320
         Left            =   825
         TabIndex        =   68
         Top             =   600
         Width           =   4125
      End
      Begin VB.TextBox txtTelefono 
         Height          =   320
         Left            =   750
         TabIndex        =   67
         Top             =   225
         Width           =   4200
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Email:"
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
         Left            =   150
         TabIndex        =   70
         Top             =   675
         Width           =   675
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Tel.:"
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
         Left            =   165
         TabIndex        =   69
         Top             =   300
         Width           =   600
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
      Height          =   1590
      Left            =   225
      TabIndex        =   51
      Top             =   5400
      Width           =   8040
      Begin VB.CommandButton btnEstatus 
         Caption         =   "Dar baja"
         Height          =   240
         Left            =   1650
         TabIndex        =   55
         Top             =   1200
         Width           =   1290
      End
      Begin VB.TextBox txtIMSS 
         Height          =   320
         Left            =   4125
         TabIndex        =   53
         Top             =   300
         Width           =   2250
      End
      Begin VB.TextBox txtRFC 
         Height          =   320
         Left            =   750
         TabIndex        =   52
         Top             =   300
         Width           =   2325
      End
      Begin MSComCtl2.DTPicker dtpFNacimiento 
         Height          =   315
         Left            =   1425
         TabIndex        =   54
         Top             =   675
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   17104897
         CurrentDate     =   43798
      End
      Begin MSComCtl2.DTPicker dtpFIngreso 
         Height          =   315
         Left            =   3900
         TabIndex        =   56
         Top             =   675
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   17104897
         CurrentDate     =   43798
      End
      Begin MSComCtl2.DTPicker dtpFMovimiento 
         Height          =   315
         Left            =   150
         TabIndex        =   57
         Top             =   1155
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   17104897
         CurrentDate     =   43798
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Estatus:"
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
         Left            =   5850
         TabIndex        =   63
         Top             =   750
         Width           =   675
      End
      Begin VB.Label lblEstatus 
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
         Left            =   6600
         TabIndex        =   62
         Top             =   750
         Width           =   1275
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "F. Nacimiento:"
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
         Left            =   150
         TabIndex        =   61
         Top             =   750
         Width           =   1260
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "No. IMSS:"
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
         Left            =   3225
         TabIndex        =   60
         Top             =   375
         Width           =   900
      End
      Begin VB.Label Label18 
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
         Height          =   255
         Left            =   165
         TabIndex        =   59
         Top             =   375
         Width           =   600
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "F. Ingreso:"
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
         Left            =   2925
         TabIndex        =   58
         Top             =   750
         Width           =   1035
      End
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
      ForeColor       =   &H00FFFFFF&
      Height          =   1065
      Left            =   225
      TabIndex        =   18
      Top             =   4275
      Width           =   5115
      Begin VB.TextBox txtDpto 
         Height          =   320
         Left            =   750
         TabIndex        =   46
         Top             =   225
         Width           =   675
      End
      Begin VB.TextBox txtPuesto 
         Height          =   320
         Left            =   825
         TabIndex        =   45
         Top             =   600
         Width           =   675
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Dpto.:"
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
         Left            =   165
         TabIndex        =   50
         Top             =   300
         Width           =   600
      End
      Begin VB.Label lblDpto 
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
         Left            =   1500
         TabIndex        =   49
         Top             =   300
         Width           =   3150
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Puesto:"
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
         Left            =   150
         TabIndex        =   48
         Top             =   675
         Width           =   675
      End
      Begin VB.Label lblPuesto 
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
         Left            =   1575
         TabIndex        =   47
         Top             =   675
         Width           =   3000
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   3390
      Left            =   225
      TabIndex        =   17
      Top             =   825
      Width           =   8040
      Begin VB.TextBox txtClave 
         Height          =   320
         Left            =   840
         TabIndex        =   29
         Top             =   300
         Width           =   1290
      End
      Begin VB.TextBox txtDescripcion 
         Height          =   320
         Left            =   810
         TabIndex        =   28
         Top             =   675
         Width           =   5025
      End
      Begin VB.TextBox txtCalle 
         Height          =   320
         Left            =   795
         TabIndex        =   27
         Top             =   1050
         Width           =   5025
      End
      Begin VB.TextBox txtEstado 
         Height          =   320
         Left            =   4260
         TabIndex        =   26
         Top             =   2550
         Width           =   615
      End
      Begin VB.TextBox txtPais 
         Height          =   320
         Left            =   585
         TabIndex        =   25
         Top             =   2550
         Width           =   615
      End
      Begin VB.TextBox txtCP 
         Height          =   320
         Left            =   6510
         TabIndex        =   24
         Top             =   2925
         Width           =   1260
      End
      Begin VB.TextBox txtCiudad 
         Height          =   320
         Left            =   810
         TabIndex        =   23
         Top             =   2925
         Width           =   615
      End
      Begin VB.TextBox txtLocalidad 
         Height          =   320
         Left            =   1080
         TabIndex        =   22
         Top             =   2175
         Width           =   5070
      End
      Begin VB.TextBox txtColonia 
         Height          =   320
         Left            =   930
         TabIndex        =   21
         Top             =   1800
         Width           =   5220
      End
      Begin VB.TextBox txtNumInt 
         Height          =   320
         Left            =   3660
         TabIndex        =   20
         Top             =   1425
         Width           =   1785
      End
      Begin VB.TextBox txtNumExt 
         Height          =   320
         Left            =   960
         TabIndex        =   19
         Top             =   1425
         Width           =   1785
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
         Height          =   255
         Left            =   75
         TabIndex        =   44
         Top             =   345
         Width           =   735
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre:"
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
         Height          =   255
         Left            =   75
         TabIndex        =   43
         Top             =   720
         Width           =   870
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
         Left            =   2175
         TabIndex        =   42
         Top             =   300
         Width           =   1935
      End
      Begin VB.Label Label6 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   41
         Top             =   1125
         Width           =   600
      End
      Begin VB.Label lblEstado 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   4935
         TabIndex        =   40
         Top             =   2550
         Width           =   2745
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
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
         Left            =   3525
         TabIndex        =   39
         Top             =   2595
         Width           =   705
      End
      Begin VB.Label lblPais 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   1260
         TabIndex        =   38
         Top             =   2550
         Width           =   2220
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Pais:"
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
         Left            =   75
         TabIndex        =   37
         Top             =   2595
         Width           =   450
      End
      Begin VB.Label Label14 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   6075
         TabIndex        =   36
         Top             =   2985
         Width           =   465
      End
      Begin VB.Label lblCiudad 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   1485
         TabIndex        =   35
         Top             =   2925
         Width           =   4305
      End
      Begin VB.Label Label9 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   34
         Top             =   2955
         Width           =   690
      End
      Begin VB.Label Label10 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   33
         Top             =   2220
         Width           =   990
      End
      Begin VB.Label Label11 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   75
         TabIndex        =   32
         Top             =   1830
         Width           =   765
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Num Int:"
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
         Left            =   2835
         TabIndex        =   31
         Top             =   1500
         Width           =   765
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Num Ext:"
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
         Left            =   75
         TabIndex        =   30
         Top             =   1515
         Width           =   840
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Sueldo"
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
      Height          =   690
      Left            =   225
      TabIndex        =   12
      Top             =   7050
      Width           =   4815
      Begin VB.OptionButton optSueldoVariable 
         BackColor       =   &H00BF6624&
         Caption         =   "Variable"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   16
         Top             =   300
         Width           =   1065
      End
      Begin VB.OptionButton optSueldoFijo 
         BackColor       =   &H00BF6624&
         Caption         =   "Fijo"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1275
         TabIndex        =   15
         Top             =   300
         Width           =   690
      End
      Begin VB.TextBox txtSueldoFijo 
         Height          =   320
         Left            =   3000
         TabIndex        =   13
         Top             =   225
         Visible         =   0   'False
         Width           =   1500
      End
      Begin VB.Label lblSueldoFijo 
         BackStyle       =   0  'Transparent
         Caption         =   "Sueldo fijo:"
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
         Left            =   1950
         TabIndex        =   14
         Top             =   300
         Visible         =   0   'False
         Width           =   1035
      End
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2520
      MaskColor       =   &H80000013&
      Picture         =   "frmEmpleados.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   9000
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   225
      Picture         =   "frmEmpleados.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   9000
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   990
      Picture         =   "frmEmpleados.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   9000
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1755
      MaskColor       =   &H80000013&
      Picture         =   "frmEmpleados.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   9000
      Width           =   760
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4665
      Left            =   8400
      TabIndex        =   7
      Top             =   825
      Width           =   6165
      _Version        =   524288
      _ExtentX        =   10874
      _ExtentY        =   8229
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
      MaxCols         =   2
      MaxRows         =   1
      SpreadDesigner  =   "frmEmpleados.frx":2328
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2925
      MaskColor       =   &H8000000D&
      Picture         =   "frmEmpleados.frx":27AD
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmEmpleados.frx":3077
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmEmpleados.frx":3941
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
      Picture         =   "frmEmpleados.frx":420B
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmEmpleados.frx":4AD5
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmEmpleados.frx":4F32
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
      Left            =   4725
      Picture         =   "frmEmpleados.frx":551D
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmEmpleados.frx":5A38
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprHistorial 
      Height          =   3990
      Left            =   8400
      TabIndex        =   64
      Top             =   5775
      Width           =   6165
      _Version        =   524288
      _ExtentX        =   10874
      _ExtentY        =   7038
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
      SpreadDesigner  =   "frmEmpleados.frx":5EC1
   End
   Begin VB.Image Picture1 
      BorderStyle     =   1  'Fixed Single
      Height          =   2640
      Left            =   5850
      Stretch         =   -1  'True
      Top             =   7275
      Width           =   2265
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Historial del empleado"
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
      Height          =   255
      Left            =   8400
      TabIndex        =   65
      Top             =   5550
      Width           =   2235
   End
End
Attribute VB_Name = "frmEmpleados"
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
    
    If varFiltraGrid Then If Trim(txtDescripcion) <> "" Then varFiltro = "where empleado like'%" & Trim(txtDescripcion) & "%'"
    rs.Open "select cveEmpleado as clave, empleado as descripcion from Empleados " & varFiltro & " order by descripcion", de.cn, adOpenKeyset, adLockReadOnly
    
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
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub limpiaObjetos()
    txtDescripcion.Text = ""
    txtCalle = ""
    txtNumExt = ""
    txtNumInt = ""
    txtColonia = ""
    txtLocalidad = ""
    txtPais = ""
    txtCP = ""
    txtDpto = ""
    txtPuesto = ""
    txtRfc = ""
    txtIMSS = ""
    dtpFNacimiento = Date
    dtpFIngreso = Date
    dtpFMovimiento = Date
    txtTelefono = ""
    txtEMail = ""
    txtSueldoFijo = ""
    Picture1.Picture = Nothing
    LlenaGrid
    sprHistorial.MaxRows = 0
    lblIndica.Caption = "NUEVO"
End Sub

Private Sub btnEstatus_Click()
    On Error GoTo error
    
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta, proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    If Trim(txtClave) = "" Then MsgBox "Indique el empleado", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    varTrans = False
    Dim rs As ADODB.Recordset
    Dim rsP As ADODB.Recordset
    Dim varObs As String
    
    Set rs = New ADODB.Recordset
    Set rsP = New ADODB.Recordset
    
    rs.Open "select * from empleados where cveempleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        de.cn.BeginTrans
        varTrans = True
        
        If rs!Estatus = "B" Then    ' si es baja, se reingresa
            varObs = InputBox("Observaciones de reingreso:", "Mensaje")
            de.cn.Execute "update empleados set estatus = 'R' where cveempleado = " & Val(txtClave)
            de.cn.Execute "insert historialempleados values(" & Val(txtClave) & ", 'R', '" & FechaFormatoSQL(dtpFMovimiento.Value) & "', '" & HoraServidor & "', '" & varObs & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        ElseIf rs!Estatus = "I" Or rs!Estatus = "R" Then   ' si es I o R se da de baja
            ' validar que no tenga prèstamos
            If rsP.State = 1 Then rsP.Close
            rsP.Open "Select saldo from prestaciones where saldo>0 and empleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
            If rsP.RecordCount > 0 Then
                'If rsP!pendiente > 0 Then
                    MsgBox "Empleado cuenta con prestacion con saldo, no se permite la baja", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                'End If
            End If
            varObs = InputBox("Motivo de baja:", "Mensaje")
            If Trim(varObs) = "" Then MsgBox "Debe indicar el motivo de la baja. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            
            de.cn.Execute "update empleados set estatus = 'B' where cveempleado = " & Val(txtClave)
            de.cn.Execute "insert historialempleados values(" & Val(txtClave) & ", 'B', '" & FechaFormatoSQL(dtpFMovimiento.Value) & "', '" & HoraServidor & "', '" & varObs & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
            de.cn.Execute "delete from nomina where emp_nom=" & Val(txtClave)
        End If
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Empleado modificado con éxito", vbInformation, "Mensaje"
        MuestraDatos
    Else
        MsgBox "Error al localizar al empleado. Proceso cancelado", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cveEmpleado as clave, empleado as descripcion from empleados"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de empleados"
        .lblFecImp = Date + Time
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    'lblIndica.Caption = ""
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

    'Dim varResp As Integer

    If MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!") = vbNo Then Exit Sub
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    de.cn.BeginTrans
    varTrans = True
    
    rsBuscar.Open "Select * from empleados where cveEmpleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rsBuscar.Close

    rsBuscar.Open "select * from historialempleados where empleado = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "El empleado tiene movimientos en su historial por lo que no se puede eliminar", vbExclamation, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rsBuscar.Close
    
    rsBuscar.Open "select * from valesdestajospagados where empleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "Empleado tiene registros de destajos pagados, no se permite eliminar", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rsBuscar.Close
    
    ' 2019/11/29   Isra  validar contra las nominas cerradas
    rsBuscar.Open "select * from historiconominas where empleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "Empleado tiene registros en el historial de nominas, no se permite eliminar", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rsBuscar.Close
    ' ---
    
    '  Validar contra los préstamos
    rsBuscar.Open "select * from prestamosempleados where empleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 Then
        MsgBox "Empleado tiene registros de préstamos, no se permite eliminar", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rsBuscar.Close
    '   ----
    
    
    de.cn.Execute "delete empleados where cveEmpleado = " & Val(Trim(txtClave))
    de.cn.Execute "delete historialempleados where empleado = " & Val(txtClave)
    
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    
    rsNavega.Requery
    LlenaGrid

    btnNuevo_Click
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error

    varAyudaCatalogo = "empleados"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = "" Then Exit Sub
    txtClave = varcveAyuda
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
    
    txtClave = ""
    limpiaObjetos
    txtDescripcion.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    
    Dim varTrans As Boolean
    Dim varTipoSueldo As String
    Dim varSueldo As Double
    Dim varEnUso As Boolean
    
    Dim rsBuscar As ADODB.Recordset
    Dim rsHistorialEmp As ADODB.Recordset
    
    Set rsBuscar = New ADODB.Recordset
    Set rsHistorialEmp = New ADODB.Recordset
    
    varTrans = False
    
    If permEmpleados = 1 Then
        varAutorizado = "AUTORIZADO"
    Else
        varProceso = "MODIFICA EMPLEADOS"
        varAutorizado = ""
        frmContraseña.Show 1
    End If
    If varAutorizado <> "AUTORIZADO" Then
        MsgBox "Usuario no autorizado para AGREGAR O MODIFICAR EMPLEADOS.", vbCritical, "Mensaje"
        
        Exit Sub
    
    End If


    If Trim(txtDescripcion.Text) = "" Then MsgBox "Debe capturar la descripción", vbExclamation, "Mensaje": txtDescripcion.SetFocus: Exit Sub
    If Trim(txtDpto) = "" Then MsgBox "Indique el departamento.", vbCritical, "Mensaje": txtDpto.SetFocus: Exit Sub
    If Trim(txtPuesto) = "" Then MsgBox "Indique el puesto.", vbCritical, "Mensaje": txtPuesto.SetFocus: Exit Sub
    
    de.cn.BeginTrans
    varTrans = True

    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cveEmpleado as clave, empleado as descripcion from empleados where upper(empleado) = '" & UCase(Trim(txtDescripcion)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtDescripcion.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close

        rsBuscar.Open "select isnull(max(cveEmpleado), 0) + 1 as claveNueva from empleados", de.cn, adOpenKeyset, adLockReadOnly
        
        If optSueldoFijo Then
            varTipoSueldo = "Fijo"
            varSueldo = Val(Format(txtSueldoFijo, "#0.00"))
        Else
            varTipoSueldo = "Variable"
            varSueldo = 0
        End If
        
        de.cn.Execute "insert empleados values (" & rsBuscar!clavenueva & ", '" & Trim(txtDescripcion) & "', '" & Trim(txtCalle) & "', '" & Trim(txtNumExt) & "', '" & Trim(txtNumInt) & "', '" & Trim(txtColonia) & "', '" & Trim(txtLocalidad) & "', " & Val(txtCiudad) & ", '" & Trim(txtCP) & "', " & Val(txtDpto) & ", " & Val(txtPuesto) & ", '" & Trim(txtRfc) & "', '" & Trim(txtIMSS) & "', 'I', '" & FechaFormatoSQL(dtpFNacimiento.Value) & "', '" & FechaFormatoSQL(dtpFIngreso.Value) & "', '20010101', '20010101', '" & varTipoSueldo & "', " & varSueldo & ", '" & Trim(txtTelefono) & "', '" & Trim(txtEMail) & "', " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101')"
        de.cn.Execute "insert historialempleados values(" & rsBuscar!clavenueva & ", 'I', '" & FechaFormatoSQL(dtpFIngreso.Value) & "', '" & HoraServidor & "', 'Ingreso', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        
        de.cn.CommitTrans
        varTrans = False

        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
        
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "No se permite modificar la clave 0. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub

         'VALIDAR QUE NO SE ESTÉ UTILIZANDO EL REGISTRO EN LA TABLA DE ESTADOS
        rsBuscar.Open "Select * from prestaciones where empleado = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en préstamos, por lo que no es posible modificar todos los datos.", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        rsBuscar.Open "Select * from historico where emp_hist = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en nominasa previas, por lo que no es posible modificar todos los datos.", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        rsBuscar.Open "Select * from ValesDestajosPagados where empleado = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
            MsgBox "Este registro esta siendo usado actualmente en vales pagados, por lo que no es posible modificar todos los datos.", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rsBuscar.Close
        
        If optSueldoFijo Then
            varTipoSueldo = "Fijo"
            varSueldo = Val(Format(txtSueldoFijo, "#0.00"))
        Else
            varTipoSueldo = "Variable"
            varSueldo = 0
        End If
        
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        If varEnUso = False Then    ' si el empleado ya está en uso no modificar el nombre
            de.cn.Execute "update empleados set empleado = '" & Trim(txtDescripcion) & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where cveEmpleado = " & Trim(txtClave)
        End If
        
        ' en el siguiente update solo actualizo los campos que no son datos que afecten si el empleado ya se está usando
        de.cn.Execute "update empleados set calle = '" & Trim(txtCalle) & "', exterior = '" & Trim(txtNumExt) & "', interior = '" & Trim(txtNumInt) & "', colonia = '" & Trim(txtColonia) & "', localidad = '" & Trim(txtLocalidad) & "', ciudad = " & Val(txtCiudad) & ", cp = '" & Trim(txtCP) & "', departamento = " & Val(txtDpto) & ", puesto = " & Val(txtPuesto) & ", rfc = '" & Trim(txtRfc) & "', numimss = '" & Trim(txtIMSS) & "', fnacimiento = '" & FechaFormatoSQL(dtpFNacimiento.Value) & "', tiposueldo = '" & varTipoSueldo & "', sueldofijo = " & varSueldo & ", telefono = '" & Trim(txtTelefono) & "', email = '" & Trim(txtEMail) & "', usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where cveEmpleado = " & Trim(txtClave)

        rsBuscar.Open "select * from empleados where cveempleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            If rsBuscar!fingreso <> dtpFIngreso.Value Then
                rsHistorialEmp.Open "Select * from historialempleados where movimiento <> 'I' and empleado = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
                If rsHistorialEmp.RecordCount > 0 Then    ' SI SE ESTÁ USANDO ESTA CLAVE EN OTRA TABLA, NO DEJAR MODIFICAR
                    MsgBox "Este empleado ya tiene registros diferentes al de ingreso, no se actualizará la fecha de ingreso", vbExclamation, "Mensaje"
                Else
                    de.cn.Execute "update empleados set fingreso = '" & FechaFormatoSQL(dtpFIngreso.Value) & "' where cveempleado = " & Val(txtClave)
                End If
                rsHistorialEmp.Close
            End If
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

Private Sub dtpFIngreso_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dtpFMovimiento.SetFocus
End Sub

Private Sub dtpFMovimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnEstatus.SetFocus
End Sub

Private Sub dtpFNacimiento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dtpFIngreso.SetFocus
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveempleado as clave from empleados order by cveempleado", de.cn, adOpenKeyset, adLockReadOnly
    Dim rsPL As ADODB.Recordset
        Set rsPL = New ADODB.Recordset
        rsPL.Open "Select rutafotoemp from configuraciones ", de.cn, adOpenKeyset, adLockReadOnly
        If IsNull(rsPL!rutafotoEmp) Or rsPL!rutafotoEmp = "" Then rutafotoEmp = "" Else rutafotoEmp = rsPL!rutafotoEmp
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    
    dtpFNacimiento.Value = Date
    dtpFMovimiento.Value = Date
    dtpFIngreso.Value = Date
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select e.cveempleado, e.empleado, e.calle, e.exterior, e.interior, e.colonia, e.localidad, p.cvepais, p.pais, es.cveestado, es.estado, cd.cveciudad, cd.ciudad, e.cp, dn.cvedepartamento, dn.departamento,  pt.cvePuesto, pt.Puesto, e.rfc, e.NumIMSS, e.Estatus, e.FNacimiento, e.fingreso, e.fbaja, e.freingreso, e.tiposueldo, e.sueldofijo, e.telefono, e.email " & _
        "from empleados e " & _
        "inner join ciudades cd on e.ciudad = cd.cveciudad " & _
        "inner join estados es on cd.estado = es.cveestado " & _
        "inner join paises p on es.Pais = p.cvePais " & _
        "inner join deptosnom dn on e.departamento = dn.cvedepartamento " & _
        "inner join puestosempleados pt on e.puesto = pt.cvepuesto " & _
        "where e.cveempleado = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!cveempleado
        txtDescripcion.Text = rs!empleado
        txtCalle = rs!calle
        txtNumExt = rs!exterior
        txtNumInt = rs!Interior
        txtColonia = rs!Colonia
        txtLocalidad = rs!Localidad
        txtPais = rs!cvepais
        lblPais = rs!pais
        txtEstado = rs!cveestado
        lblEstado = rs!estado
        txtCiudad = rs!cveciudad
        lblCiudad = rs!ciudad
        txtCP = rs!cp
        txtDpto = rs!cvedepartamento
        lblDpto = rs!Departamento
        txtPuesto = rs!cvePuesto
        lblPuesto = rs!puesto
        txtRfc = rs!rfc
        txtIMSS = rs!numimss
        dtpFNacimiento.Value = rs!fnacimiento
        dtpFIngreso.Value = rs!fingreso
        
        If rs!Estatus = "I" Then
            lblEstatus = "Ingreso"
            btnEstatus.Caption = "Dar baja"
        ElseIf rs!Estatus = "B" Then
            lblEstatus = "Baja"
            btnEstatus.Caption = "Reingresar"
        ElseIf rs!Estatus = "R" Then
            lblEstatus = "Reingreso"
            btnEstatus.Caption = "Dar baja"
        End If
        
        If rs!tiposueldo = "Fijo" Then
            optSueldoFijo.Value = True
            txtSueldoFijo = rs!sueldofijo
        Else
            optSueldoVariable.Value = True
        End If
        
        txtTelefono = rs!telefono
        txtEMail = rs!email
        
        'foto
        
    On Error Resume Next
    Picture1.Picture = Nothing
    If rutafotoEmp = "" Then Picture1.Picture = Nothing Else Picture1.Picture = LoadPicture(Trim(rutafotoEmp) + "\" + txtClave + ".jpg")
    
    
        
        ' llena grid de historial
        
        sprHistorial.MaxRows = 0
        rs.Close
        rs.Open "select convert(char(10), fecha, 103) as Fecha, '---' as hora, movimiento, observaciones from historialempleados where empleado = " & Val(txtClave) & " order by fecha, hora ", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            With sprHistorial
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!Fecha
                    .Col = 2: .Text = rs!hora
                    .Col = 3
                    If rs!movimiento = "I" Then .Text = "Ingreso"
                    If rs!movimiento = "R" Then .Text = "Reingreso"
                    If rs!movimiento = "B" Then .Text = "Baja"
                    
                    .Col = 4#: .Text = rs!OBServaciones
                    rs.MoveNext
                Loop
            End With
        End If
        
        rsNavega.Requery
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprHistorial.Width = Me.Width - 9000
    sprDet.Width = Me.Width - 9000
End Sub

Private Sub optSueldoFijo_Click()
    lblSueldoFijo.Visible = True
    txtSueldoFijo.Visible = True
    txtSueldoFijo.SetFocus
End Sub

Private Sub optSueldoVariable_Click()
    lblSueldoFijo.Visible = False
    txtSueldoFijo = ""
    txtTelefono.SetFocus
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

Private Sub txtCalle_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumExt.SetFocus: Exit Sub
End Sub

Private Sub txtCiudad_Change()
    lblCiudad = ""
End Sub

Private Sub txtCiudad_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCiudad) = "" Then
            varAyudaCatalogo = "Ciudades"
            varcveAyuda = ""
            varAyudaFiltro = Val(txtEstado)
            frmAyudaCatalogos.Show 1
            txtCiudad = varcveAyuda
        End If
        
        txtCiudad_Validate True
        If Trim(txtCiudad) <> "" Then txtCP.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCiudad_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtCiudad) = "" Then Exit Sub
    If Trim(txtEstado) = "" Then txtCiudad = "": MsgBox "Indique el estado", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from ciudades where cveciudad = " & Val(txtCiudad) & " and estado = " & Val(txtEstado), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCiudad = rs!cveciudad
        lblCiudad = rs!ciudad
    Else
        txtCiudad = ""
        MsgBox "No existe ciudad con esta clave o no pertenece al estado seleccionado", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtClave_GotFocus()
    limpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Empleados"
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


Private Sub txtColonia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLocalidad.SetFocus: Exit Sub
End Sub

Private Sub txtCP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtDpto.SetFocus: Exit Sub
End Sub

Private Sub txtDescripcion_Change()
    On Error GoTo error
    If varLlenaGrid Then LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescripcion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then txtCalle.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDpto_Change()
    lblDpto = ""
End Sub

Private Sub txtDpto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtDpto) = "" Then
            varAyudaCatalogo = "DeptosNom"
            frmAyudaCatalogos.Show 1
            txtDpto = varcveAyuda
        End If
        
        txtDpto_Validate True
        If Trim(txtDpto) <> "" Then txtPuesto.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDpto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtDpto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from deptosnom where cveDepartamento = " & Val(txtDpto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtDpto = rs!cvedepartamento
        lblDpto = rs!Departamento
    Else
        MsgBox "No existe departamento con la clave incidaca", vbCritical, "Mensaje"
        txtDpto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEMail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
End Sub

Private Sub txtEstado_Change()
    lblEstado = ""
    txtCiudad = ""
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEstado) = "" Then
            varAyudaCatalogo = "Estados"
            varcveAyuda = ""
            varAyudaFiltro = Val(txtPais)
            frmAyudaCatalogos.Show 1
            txtEstado = varcveAyuda
        End If
        
        txtEstado_Validate True
        If Trim(txtEstado) <> "" Then txtCiudad.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstado_Validate(Cancel As Boolean)
    On Error GoTo error

    If Trim(txtEstado) = "" Then Exit Sub
    If Trim(txtPais) = "" Then txtEstado = "": MsgBox "Indique el pais", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estados where cveestado = " & Val(txtEstado) & " and pais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstado = rs!cveestado
        lblEstado = rs!estado
        txtCiudad.SetFocus
    Else
        txtEstado = ""
        MsgBox "No existe estado con esta clave o no pertenece al pais seleccionado", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtIMSS_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then dtpFNacimiento.SetFocus
End Sub

Private Sub txtLocalidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPais.SetFocus: Exit Sub
End Sub

Private Sub txtNumExt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumInt.SetFocus: Exit Sub
End Sub

Private Sub txtNumInt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtColonia.SetFocus: Exit Sub
End Sub

Private Sub txtPais_Change()
    lblPais = ""
    txtEstado = ""
End Sub

Private Sub txtPais_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtPais) = "" Then
            varAyudaCatalogo = "Paises"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtPais = varcveAyuda
        End If
        
        txtPais_Validate True
        If Trim(txtPais) <> "" Then txtEstado.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPais_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtPais) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvepais as clave, pais as descripcion from paises where cvepais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPais = rs!Clave
        lblPais = rs!Descripcion
        btnGuardar.SetFocus
    Else
        MsgBox "No existe pais con esta clave", vbCritical, "Mensaje"
        txtPais = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPuesto_Change()
    lblPuesto = ""
End Sub

Private Sub txtPuesto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtPuesto) = "" Then
            varAyudaCatalogo = "Puestos"
            frmAyudaCatalogos.Show 1
            txtPuesto = varcveAyuda
        End If
        
        txtPuesto_Validate True
        If Trim(txtPuesto) <> "" Then txtRfc.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtPuesto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtPuesto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from puestosempleados where cvepuesto = " & Val(txtPuesto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPuesto = rs!cvePuesto
        lblPuesto = rs!puesto
    Else
        MsgBox "No existe puesto con la clave indicada", vbCritical, "Mensaje"
        txtPuesto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRFC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtIMSS.SetFocus
End Sub

Private Sub txtSueldoFijo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTelefono.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtSueldoFijo, KeyAscii
End Sub

Private Sub txtTelefono_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtEMail.SetFocus: Exit Sub
End Sub
