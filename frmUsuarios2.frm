VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmUsuarios2 
   BackColor       =   &H8000000D&
   Caption         =   "USUARIOS"
   ClientHeight    =   13050
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   23295
   LinkTopic       =   "Form1"
   ScaleHeight     =   13050
   ScaleWidth      =   23295
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox ChkSuspendido 
      BackColor       =   &H8000000D&
      Caption         =   "Suspender Usuario"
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
      Height          =   315
      Left            =   14250
      TabIndex        =   60
      Top             =   2175
      Width           =   3540
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   10065
      Left            =   0
      TabIndex        =   15
      Top             =   2775
      Width           =   23040
      _ExtentX        =   40640
      _ExtentY        =   17754
      _Version        =   393216
      Tabs            =   11
      Tab             =   7
      TabHeight       =   520
      BackColor       =   -2147483635
      TabCaption(0)   =   "COSTOS"
      TabPicture(0)   =   "frmUsuarios2.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "chkOrdenHojaCostos"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "chkActualizaCostosconsumos"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "chkLiberaConsumos"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "chkRevisaConsumos"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "chkCostos"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "chkModCliente"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      TabCaption(1)   =   "PRODUCCIÓN"
      TabPicture(1)   =   "frmUsuarios2.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "chkReimVD"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "chkLotesSinAvances"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "chkCierreValesDestajo"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "chkCancelarLotes"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "chkProduccion"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "chkListaPreciosMaq"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "chkPagoMaquila"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).ControlCount=   7
      TabCaption(2)   =   "ALMACEN PRODUCTO TERMINADO"
      TabPicture(2)   =   "frmUsuarios2.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "chkParesSueltos"
      Tab(2).Control(0).Enabled=   0   'False
      Tab(2).Control(1)=   "chkAlmacenPt"
      Tab(2).Control(1).Enabled=   0   'False
      Tab(2).ControlCount=   2
      TabCaption(3)   =   "VENTAS"
      TabPicture(3)   =   "frmUsuarios2.frx":0054
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "chkAntigVentas"
      Tab(3).Control(0).Enabled=   0   'False
      Tab(3).Control(1)=   "ChkAuxVentas"
      Tab(3).Control(1).Enabled=   0   'False
      Tab(3).Control(2)=   "chkVentas"
      Tab(3).Control(2).Enabled=   0   'False
      Tab(3).Control(3)=   "chkCancelaVenta"
      Tab(3).Control(3).Enabled=   0   'False
      Tab(3).Control(4)=   "chkModificaPrecio"
      Tab(3).Control(4).Enabled=   0   'False
      Tab(3).ControlCount=   5
      TabCaption(4)   =   "COBRANZA"
      TabPicture(4)   =   "frmUsuarios2.frx":0070
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "chkCobranza"
      Tab(4).Control(0).Enabled=   0   'False
      Tab(4).ControlCount=   1
      TabCaption(5)   =   "COMPRAS"
      TabPicture(5)   =   "frmUsuarios2.frx":008C
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "ChkRecibepaquetesoc"
      Tab(5).Control(0).Enabled=   0   'False
      Tab(5).Control(1)=   "chkPaquetesOC"
      Tab(5).Control(1).Enabled=   0   'False
      Tab(5).Control(2)=   "chkModificaDatosProveedor"
      Tab(5).Control(2).Enabled=   0   'False
      Tab(5).Control(3)=   "chkCancelaCompra"
      Tab(5).Control(3).Enabled=   0   'False
      Tab(5).Control(4)=   "chkCompras"
      Tab(5).Control(4).Enabled=   0   'False
      Tab(5).Control(5)=   "chkAuxCompras"
      Tab(5).Control(5).Enabled=   0   'False
      Tab(5).Control(6)=   "chkAntigCompras"
      Tab(5).Control(6).Enabled=   0   'False
      Tab(5).Control(7)=   "ChkContraCompras"
      Tab(5).Control(7).Enabled=   0   'False
      Tab(5).Control(8)=   "chkCambiaProv"
      Tab(5).Control(8).Enabled=   0   'False
      Tab(5).Control(9)=   "ChkConcluirOC"
      Tab(5).Control(9).Enabled=   0   'False
      Tab(5).Control(10)=   "chkExplosionesOC"
      Tab(5).Control(10).Enabled=   0   'False
      Tab(5).Control(11)=   "ChkAbreCierraExp"
      Tab(5).Control(11).Enabled=   0   'False
      Tab(5).Control(12)=   "Frame2"
      Tab(5).Control(12).Enabled=   0   'False
      Tab(5).ControlCount=   13
      TabCaption(6)   =   "PAGOS"
      TabPicture(6)   =   "frmUsuarios2.frx":00A8
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "chkPagos"
      Tab(6).Control(0).Enabled=   0   'False
      Tab(6).Control(1)=   "ChkAplicaCR"
      Tab(6).Control(1).Enabled=   0   'False
      Tab(6).Control(2)=   "chkGenCR"
      Tab(6).Control(2).Enabled=   0   'False
      Tab(6).ControlCount=   3
      TabCaption(7)   =   "NOMINA"
      TabPicture(7)   =   "frmUsuarios2.frx":00C4
      Tab(7).ControlEnabled=   -1  'True
      Tab(7).Control(0)=   "chkNomina"
      Tab(7).Control(0).Enabled=   0   'False
      Tab(7).Control(1)=   "chkAltaConceptosNomina"
      Tab(7).Control(1).Enabled=   0   'False
      Tab(7).Control(2)=   "chkEmpleados"
      Tab(7).Control(2).Enabled=   0   'False
      Tab(7).Control(3)=   "chkPrestacionNegativa"
      Tab(7).Control(3).Enabled=   0   'False
      Tab(7).Control(4)=   "chkComisionesVen"
      Tab(7).Control(4).Enabled=   0   'False
      Tab(7).Control(5)=   "chkDestajosenProd"
      Tab(7).Control(5).Enabled=   0   'False
      Tab(7).ControlCount=   6
      TabCaption(8)   =   "CONFIGURACIONES GENERALES"
      TabPicture(8)   =   "frmUsuarios2.frx":00E0
      Tab(8).ControlEnabled=   0   'False
      Tab(8).Control(0)=   "chkModificaEmpresa"
      Tab(8).Control(0).Enabled=   0   'False
      Tab(8).Control(1)=   "ChkConfiguraciones"
      Tab(8).Control(1).Enabled=   0   'False
      Tab(8).Control(2)=   "chkSesiones"
      Tab(8).Control(2).Enabled=   0   'False
      Tab(8).Control(3)=   "chkUsuarios"
      Tab(8).Control(3).Enabled=   0   'False
      Tab(8).ControlCount=   4
      TabCaption(9)   =   "MODULO WEB"
      TabPicture(9)   =   "frmUsuarios2.frx":00FC
      Tab(9).ControlEnabled=   0   'False
      Tab(9).Control(0)=   "chkModuloWeb"
      Tab(9).Control(0).Enabled=   0   'False
      Tab(9).Control(1)=   "chkWAvances"
      Tab(9).Control(1).Enabled=   0   'False
      Tab(9).Control(2)=   "chkWInventario"
      Tab(9).Control(2).Enabled=   0   'False
      Tab(9).Control(3)=   "chkWEntradaAlmacenPT"
      Tab(9).Control(3).Enabled=   0   'False
      Tab(9).Control(4)=   "chkWRegistroAvances"
      Tab(9).Control(4).Enabled=   0   'False
      Tab(9).Control(5)=   "Frame1"
      Tab(9).Control(5).Enabled=   0   'False
      Tab(9).Control(6)=   "chkLimitarWeb"
      Tab(9).Control(6).Enabled=   0   'False
      Tab(9).Control(7)=   "chkWebHistoricoNomina"
      Tab(9).Control(7).Enabled=   0   'False
      Tab(9).ControlCount=   8
      TabCaption(10)  =   "AVANCES"
      TabPicture(10)  =   "frmUsuarios2.frx":0118
      Tab(10).ControlEnabled=   0   'False
      Tab(10).Control(0)=   "chkCambiaBanda"
      Tab(10).Control(1)=   "chkEliminaAvances"
      Tab(10).Control(2)=   "cmdEnvia"
      Tab(10).Control(3)=   "Command4"
      Tab(10).Control(4)=   "Command3"
      Tab(10).Control(5)=   "chkAvances"
      Tab(10).Control(6)=   "sprBandas"
      Tab(10).Control(7)=   "sprProcesos"
      Tab(10).Control(8)=   "sprProcesosBandas"
      Tab(10).ControlCount=   9
      Begin VB.CheckBox chkDestajosenProd 
         Caption         =   "Permitir captura de Destajos desde Producción"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   14250
         TabIndex        =   105
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2325
         Width           =   3765
      End
      Begin VB.Frame Frame2 
         Caption         =   "Costo de Materiales"
         Height          =   1365
         Left            =   -74625
         TabIndex        =   102
         Top             =   3825
         Width           =   8115
         Begin VB.CheckBox chkCostoInicial 
            Caption         =   "Agregar precio Inicial al dar de alta Material"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   750
            TabIndex        =   104
            ToolTipText     =   "Modificar colores base y combinaciones"
            Top             =   900
            Width           =   4965
         End
         Begin VB.CheckBox chkModificaCostos 
            Caption         =   "Modifica Precio y Descripción de Materiales en el Catálogo"
            ForeColor       =   &H00C00000&
            Height          =   195
            Left            =   150
            TabIndex        =   103
            ToolTipText     =   "Modificar colores base y combinaciones"
            Top             =   375
            Width           =   4965
         End
         Begin VB.Line Line8 
            X1              =   300
            X2              =   750
            Y1              =   975
            Y2              =   975
         End
         Begin VB.Line Line7 
            X1              =   300
            X2              =   300
            Y1              =   600
            Y2              =   975
         End
      End
      Begin VB.CheckBox chkWebHistoricoNomina 
         Caption         =   "Imprimir Reportes de Nomina"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -64575
         TabIndex        =   101
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2490
      End
      Begin VB.CheckBox chkComisionesVen 
         Caption         =   "Capturar comisiones de vendedores"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   11175
         TabIndex        =   100
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2325
         Width           =   3240
      End
      Begin VB.CheckBox chkCambiaBanda 
         Caption         =   "Cambiar Banda en Avances"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -70725
         TabIndex        =   99
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1725
         Width           =   2565
      End
      Begin VB.CheckBox chkEliminaAvances 
         Caption         =   "Eliminar Avances"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -72450
         TabIndex        =   98
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1725
         Width           =   1890
      End
      Begin VB.CommandButton cmdEnvia 
         Caption         =   "Asignar Selección"
         Height          =   990
         Left            =   -65925
         TabIndex        =   97
         Top             =   3150
         Width           =   2565
      End
      Begin VB.CommandButton Command4 
         Caption         =   "QuitarTodos"
         Height          =   240
         Left            =   -66300
         TabIndex        =   95
         Top             =   5325
         Width           =   2115
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Seleccionar Todos"
         Height          =   240
         Left            =   -66300
         TabIndex        =   94
         Top             =   4950
         Width           =   2115
      End
      Begin VB.CheckBox chkAvances 
         Caption         =   "Registro de Avances"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74625
         TabIndex        =   91
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1725
         Width           =   1890
      End
      Begin VB.CheckBox chkPrestacionNegativa 
         Caption         =   "Capturar prestaciones negativas"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8175
         TabIndex        =   90
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2325
         Width           =   3240
      End
      Begin VB.CheckBox ChkAbreCierraExp 
         Caption         =   "Abrir o Cerrar Explosiones"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -69975
         TabIndex        =   89
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   3375
         Width           =   2640
      End
      Begin VB.CheckBox chkExplosionesOC 
         Caption         =   "Generar Explosiones y Ordenes de compra"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74475
         TabIndex        =   88
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   3375
         Width           =   3690
      End
      Begin VB.CheckBox chkEmpleados 
         Caption         =   "Agregar y Modificar datos de empleado"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4425
         TabIndex        =   87
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2325
         Width           =   3240
      End
      Begin VB.CheckBox chkAltaConceptosNomina 
         Caption         =   "Capturar y bloquear Conceptos de Nomina"
         ForeColor       =   &H00FF0000&
         Height          =   345
         Left            =   1050
         TabIndex        =   86
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2325
         Width           =   3240
      End
      Begin VB.CheckBox chkLimitarWeb 
         Caption         =   "Limitar Acceso por día a sistema WEB"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74550
         TabIndex        =   85
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2700
         Width           =   3540
      End
      Begin VB.Frame Frame1 
         Caption         =   "Dia y hora permitidas para accesar al sistema  WEB"
         ForeColor       =   &H8000000D&
         Height          =   4140
         Left            =   -74550
         TabIndex        =   61
         Top             =   3075
         Visible         =   0   'False
         Width           =   7965
         Begin MSComCtl2.DTPicker dtpHILunes 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "HH:mm"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   2775
            TabIndex        =   69
            Top             =   450
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin VB.CheckBox chkMartes 
            Caption         =   "Martes"
            Height          =   315
            Left            =   600
            TabIndex        =   68
            Top             =   1050
            Width           =   1965
         End
         Begin VB.CheckBox chkMiercoles 
            Caption         =   "Miercoles"
            Height          =   315
            Left            =   600
            TabIndex        =   67
            Top             =   1575
            Width           =   1965
         End
         Begin VB.CheckBox chkJueves 
            Caption         =   "Jueves"
            Height          =   315
            Left            =   600
            TabIndex        =   66
            Top             =   2100
            Width           =   1965
         End
         Begin VB.CheckBox chkViernes 
            Caption         =   "Viernes"
            Height          =   315
            Left            =   600
            TabIndex        =   65
            Top             =   2625
            Width           =   1965
         End
         Begin VB.CheckBox chkDomingo 
            Caption         =   "Domingo"
            Height          =   315
            Left            =   600
            TabIndex        =   64
            Top             =   3675
            Width           =   1965
         End
         Begin VB.CheckBox chkLunes 
            Caption         =   "Lunes"
            Height          =   315
            Left            =   600
            TabIndex        =   63
            Top             =   450
            Width           =   1965
         End
         Begin VB.CheckBox chkSabado 
            Caption         =   "Sabado"
            Height          =   315
            Left            =   600
            TabIndex        =   62
            Top             =   3150
            Width           =   1965
         End
         Begin MSComCtl2.DTPicker dtpHFLunes 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   4725
            TabIndex        =   70
            Top             =   450
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHIMartes 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   2775
            TabIndex        =   73
            Top             =   975
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHFMartes 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   4725
            TabIndex        =   74
            Top             =   975
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHIMiercoles 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   2775
            TabIndex        =   75
            Top             =   1500
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHFMiercoles 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   4725
            TabIndex        =   76
            Top             =   1500
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHIJueves 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   2775
            TabIndex        =   77
            Top             =   2100
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHFJueves 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   4725
            TabIndex        =   78
            Top             =   2100
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHIViernes 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   2775
            TabIndex        =   79
            Top             =   2625
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHFViernes 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   4725
            TabIndex        =   80
            Top             =   2625
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHISabado 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   2775
            TabIndex        =   81
            Top             =   3150
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHFSabado 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   4725
            TabIndex        =   82
            Top             =   3150
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHIDomingo 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   2775
            TabIndex        =   83
            Top             =   3675
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin MSComCtl2.DTPicker dtpHFDomingo 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "hh:mm:ss AMPM"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   4
            EndProperty
            Height          =   315
            Left            =   4725
            TabIndex        =   84
            Top             =   3675
            Width           =   1665
            _ExtentX        =   2937
            _ExtentY        =   556
            _Version        =   393216
            Enabled         =   0   'False
            Format          =   67436546
            CurrentDate     =   45513
         End
         Begin VB.Line Line6 
            BorderColor     =   &H00808080&
            X1              =   0
            X2              =   7950
            Y1              =   3525
            Y2              =   3525
         End
         Begin VB.Line Line5 
            BorderColor     =   &H00808080&
            X1              =   0
            X2              =   7950
            Y1              =   3000
            Y2              =   3000
         End
         Begin VB.Line Line4 
            BorderColor     =   &H00808080&
            X1              =   0
            X2              =   7950
            Y1              =   2475
            Y2              =   2475
         End
         Begin VB.Line Line3 
            BorderColor     =   &H00808080&
            X1              =   0
            X2              =   7950
            Y1              =   1950
            Y2              =   1950
         End
         Begin VB.Line Line2 
            BorderColor     =   &H00808080&
            X1              =   0
            X2              =   7950
            Y1              =   1425
            Y2              =   1425
         End
         Begin VB.Line Line1 
            BorderColor     =   &H00808080&
            X1              =   0
            X2              =   7950
            Y1              =   900
            Y2              =   900
         End
         Begin VB.Label Label7 
            Caption         =   "hora termino"
            Height          =   165
            Left            =   4725
            TabIndex        =   72
            Top             =   225
            Width           =   1365
         End
         Begin VB.Label Label6 
            Caption         =   "hora Inicio"
            Height          =   165
            Left            =   2850
            TabIndex        =   71
            Top             =   225
            Width           =   1365
         End
      End
      Begin VB.CheckBox chkPagoMaquila 
         Caption         =   "Cierre Pago Maquilas"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -72075
         TabIndex        =   59
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2700
         Width           =   2040
      End
      Begin VB.CheckBox chkListaPreciosMaq 
         Caption         =   "Lista de Precios Maquilas"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74550
         TabIndex        =   58
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2700
         Width           =   2115
      End
      Begin VB.CheckBox ChkConcluirOC 
         Caption         =   "Concluir Orden Compra"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -65850
         TabIndex        =   57
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   3375
         Width           =   2640
      End
      Begin VB.CheckBox chkWRegistroAvances 
         Caption         =   "Registro Avances Prod"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -69750
         TabIndex        =   56
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2190
      End
      Begin VB.CheckBox chkWEntradaAlmacenPT 
         Caption         =   "Entrada al Almacen PT"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -66975
         TabIndex        =   55
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2265
      End
      Begin VB.CheckBox chkWInventario 
         Caption         =   "Consulta Inventario Prod"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -72225
         TabIndex        =   54
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2340
      End
      Begin VB.CheckBox chkWAvances 
         Caption         =   "Consulta Avances"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74550
         TabIndex        =   53
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2340
      End
      Begin VB.CheckBox chkModuloWeb 
         Caption         =   "MODULO WEB"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74700
         TabIndex        =   52
         Top             =   1350
         Width           =   1890
      End
      Begin VB.CheckBox chkModCliente 
         Caption         =   "Modificar Cliente de Productos"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74550
         TabIndex        =   51
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2775
         Width           =   2790
      End
      Begin VB.CheckBox chkCambiaProv 
         Caption         =   "Cambiar Proveedor en la compra"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -69975
         TabIndex        =   50
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2850
         Width           =   2865
      End
      Begin VB.CheckBox ChkContraCompras 
         Caption         =   "Mostrar Contrarecibos en compras"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74475
         TabIndex        =   49
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2925
         Width           =   3615
      End
      Begin VB.CheckBox chkAntigCompras 
         Caption         =   "Mostrar Antigüedad de saldos de Proveedores"
         ForeColor       =   &H00C00000&
         Height          =   315
         Left            =   -74475
         TabIndex        =   48
         Top             =   2400
         Width           =   3840
      End
      Begin VB.CheckBox chkAuxCompras 
         Caption         =   "MostrarAuxiliar de Movimientos de Proveedores"
         ForeColor       =   &H00C00000&
         Height          =   315
         Left            =   -69975
         TabIndex        =   47
         Top             =   2400
         Width           =   3840
      End
      Begin VB.CheckBox chkAntigVentas 
         Caption         =   "Mostrar Antigüedad de saldos de Clientes"
         ForeColor       =   &H00C00000&
         Height          =   315
         Left            =   -74400
         TabIndex        =   46
         Top             =   2625
         Width           =   3390
      End
      Begin VB.CheckBox ChkAuxVentas 
         Caption         =   "MostrarAuxiliar de Movimientos de Clientes"
         ForeColor       =   &H00C00000&
         Height          =   315
         Left            =   -70950
         TabIndex        =   45
         Top             =   2625
         Width           =   3465
      End
      Begin VB.CheckBox chkUsuarios 
         Caption         =   "Usuarios"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   -70500
         TabIndex        =   44
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2175
         Width           =   1065
      End
      Begin VB.CheckBox chkSesiones 
         Caption         =   "Cerrar Sesiones de Sistema"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   -68475
         TabIndex        =   43
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2175
         Width           =   2490
      End
      Begin VB.CheckBox chkNomina 
         Caption         =   "NOMINA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   315
         Left            =   600
         TabIndex        =   42
         Top             =   1725
         Width           =   1890
      End
      Begin VB.CheckBox ChkConfiguraciones 
         Caption         =   "CONFIGURACIONES"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74625
         TabIndex        =   41
         Top             =   1500
         Width           =   2790
      End
      Begin VB.CheckBox chkGenCR 
         Caption         =   "Genera Contrarecibos"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74175
         TabIndex        =   40
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2175
         Width           =   1965
      End
      Begin VB.CheckBox ChkAplicaCR 
         Caption         =   "Aplica y cancela Contrarecibos"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -71775
         TabIndex        =   39
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2175
         Width           =   2490
      End
      Begin VB.CheckBox chkPagos 
         Caption         =   "PAGOS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74550
         TabIndex        =   38
         Top             =   1575
         Width           =   1890
      End
      Begin VB.CheckBox chkCompras 
         Caption         =   "COMPRAS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74850
         TabIndex        =   37
         Top             =   1500
         Width           =   1890
      End
      Begin VB.CheckBox chkCancelaCompra 
         Caption         =   "Cancela Compra"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74475
         TabIndex        =   36
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1950
         Width           =   1665
      End
      Begin VB.CheckBox chkModificaDatosProveedor 
         Caption         =   "Modifica Datos proveedor"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -72675
         TabIndex        =   35
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1950
         Width           =   2190
      End
      Begin VB.CheckBox chkPaquetesOC 
         Caption         =   "Gen. Paquetes de documentos "
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -69975
         TabIndex        =   34
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1950
         Width           =   3165
      End
      Begin VB.CheckBox ChkRecibepaquetesoc 
         Caption         =   "Recibe Paquete OC"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -65850
         TabIndex        =   33
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   1950
         Width           =   2115
      End
      Begin VB.CheckBox chkCobranza 
         Caption         =   "COBRANZA"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74700
         TabIndex        =   32
         Top             =   1500
         Width           =   1890
      End
      Begin VB.CheckBox chkModificaEmpresa 
         Caption         =   "Modifica Datos y Configuraciones de Empresa"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74625
         TabIndex        =   31
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2175
         Width           =   4065
      End
      Begin VB.CheckBox chkVentas 
         Caption         =   "VENTAS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74250
         TabIndex        =   30
         Top             =   1500
         Width           =   1890
      End
      Begin VB.CheckBox chkCancelaVenta 
         Caption         =   "Cancelar Venta"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74400
         TabIndex        =   29
         Top             =   2325
         Width           =   2190
      End
      Begin VB.CheckBox chkModificaPrecio 
         Caption         =   "Listas de Precios"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -70950
         TabIndex        =   28
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2325
         Width           =   2940
      End
      Begin VB.CheckBox chkAlmacenPt 
         Caption         =   "ALMACEN PRODUCTO TERMINADO"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74775
         TabIndex        =   27
         Top             =   1575
         Width           =   4365
      End
      Begin VB.CheckBox chkParesSueltos 
         Caption         =   "Entrada x Pares"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74475
         TabIndex        =   26
         Top             =   2100
         Width           =   2190
      End
      Begin VB.CheckBox chkProduccion 
         Caption         =   "PRODUCCIÓN"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74775
         TabIndex        =   25
         Top             =   1575
         Width           =   1890
      End
      Begin VB.CheckBox chkCancelarLotes 
         Caption         =   "Cancelar Lotes"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74550
         TabIndex        =   24
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2250
         Width           =   1515
      End
      Begin VB.CheckBox chkCierreValesDestajo 
         Caption         =   "Cierre Vales Destajo"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -72675
         TabIndex        =   23
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2250
         Width           =   2040
      End
      Begin VB.CheckBox chkLotesSinAvances 
         Caption         =   "Lotes sin Avances"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -70500
         TabIndex        =   22
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2250
         Width           =   1890
      End
      Begin VB.CheckBox chkReimVD 
         Caption         =   "Reimprime Vales Destajo"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -68475
         TabIndex        =   21
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2250
         Width           =   2265
      End
      Begin VB.CheckBox chkCostos 
         Caption         =   "COSTOS"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C00000&
         Height          =   465
         Left            =   -74700
         TabIndex        =   20
         Top             =   1350
         Width           =   1890
      End
      Begin VB.CheckBox chkRevisaConsumos 
         Caption         =   "Revisa Consumos"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -74550
         TabIndex        =   19
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2340
      End
      Begin VB.CheckBox chkLiberaConsumos 
         Caption         =   "Libera Consumos"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -72225
         TabIndex        =   18
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2340
      End
      Begin VB.CheckBox chkActualizaCostosconsumos 
         Caption         =   "Actualiza Costos de Consumos"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -69750
         TabIndex        =   17
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2790
      End
      Begin VB.CheckBox chkOrdenHojaCostos 
         Caption         =   "Modificar Orden de Hoja de Costos"
         ForeColor       =   &H00C00000&
         Height          =   195
         Left            =   -66975
         TabIndex        =   16
         ToolTipText     =   "Modificar colores base y combinaciones"
         Top             =   2100
         Width           =   2790
      End
      Begin FPSpreadADO.fpSpread sprBandas 
         Height          =   3690
         Left            =   -74550
         TabIndex        =   92
         Top             =   5775
         Width           =   11865
         _Version        =   524288
         _ExtentX        =   20929
         _ExtentY        =   6509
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
         SpreadDesigner  =   "frmUsuarios2.frx":0134
      End
      Begin FPSpreadADO.fpSpread sprProcesos 
         Height          =   3165
         Left            =   -74550
         TabIndex        =   93
         Top             =   2400
         Width           =   7515
         _Version        =   524288
         _ExtentX        =   13256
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
         MaxCols         =   3
         MaxRows         =   1
         OperationMode   =   2
         SpreadDesigner  =   "frmUsuarios2.frx":06A5
      End
      Begin FPSpreadADO.fpSpread sprProcesosBandas 
         Height          =   8340
         Left            =   -62550
         TabIndex        =   96
         Top             =   1500
         Width           =   10140
         _Version        =   524288
         _ExtentX        =   17886
         _ExtentY        =   14711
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
         SpreadDesigner  =   "frmUsuarios2.frx":0B8D
      End
   End
   Begin VB.TextBox txtNombre 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   2850
      TabIndex        =   12
      Top             =   975
      Width           =   6840
   End
   Begin VB.TextBox txtCveUsuario 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   540
      Left            =   8925
      Locked          =   -1  'True
      TabIndex        =   11
      Top             =   300
      Width           =   2265
   End
   Begin VB.TextBox txtConfirmar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      IMEMode         =   3  'DISABLE
      Left            =   2775
      PasswordChar    =   "*"
      TabIndex        =   8
      Top             =   1950
      Width           =   2265
   End
   Begin VB.TextBox txtContraseña 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      IMEMode         =   3  'DISABLE
      Left            =   375
      PasswordChar    =   "*"
      TabIndex        =   6
      Top             =   1950
      Width           =   2265
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   8625
      Picture         =   "frmUsuarios2.frx":115C
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1950
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Nuevo"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   7875
      Picture         =   "frmUsuarios2.frx":1747
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1950
      Width           =   735
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Anterior"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   9525
      Picture         =   "frmUsuarios2.frx":1C50
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1950
      Width           =   735
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Siguiente"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   10245
      Picture         =   "frmUsuarios2.frx":2014
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1950
      Width           =   735
   End
   Begin VB.TextBox txtUsuario 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   375
      TabIndex        =   0
      Top             =   975
      Width           =   2265
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Cve Usuario:"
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
      Height          =   240
      Left            =   8925
      TabIndex        =   14
      Top             =   0
      Width           =   1365
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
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
      Height          =   240
      Left            =   2925
      TabIndex        =   13
      Top             =   675
      Width           =   2190
   End
   Begin VB.Label lblModifica 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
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
      Left            =   450
      TabIndex        =   10
      Top             =   75
      Width           =   2265
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Confirma contraseña:"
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
      Height          =   240
      Left            =   2775
      TabIndex        =   9
      Top             =   1650
      Width           =   2265
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Contraseña:"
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
      Height          =   240
      Left            =   375
      TabIndex        =   7
      Top             =   1650
      Width           =   2190
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario:"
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
      Height          =   240
      Left            =   375
      TabIndex        =   5
      Top             =   675
      Width           =   2190
   End
End
Attribute VB_Name = "frmUsuarios2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rsUsuarios As ADODB.Recordset
Dim rsProcesos As ADODB.Recordset
Dim rsBandas As ADODB.Recordset
Dim Datos

Private Sub btnAnterior_Click()
    On Error GoTo error
    If Me.lblModifica = "MODIFICA" Then rsUsuarios.MovePrevious Else rsUsuarios.MoveLast
    Me.txtUsuario = rsUsuarios!Usuario
    txtUsuario_Validate True
    Exit Sub
error:
    If rsUsuarios.BOF Or rsUsuarios.EOF Then
    MsgBox "No hay mas usuarios", vbInformation
     If rsUsuarios.RecordCount > 0 Then
        rsUsuarios.MoveNext
     End If
     Else
     MsgBox Err.Description, vbCritical, "Error"
     End If
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo errores
    Dim rs As New ADODB.Recordset
    If Me.txtUsuario = "" Then MsgBox "El usuario no puede ir vacio": Exit Sub
    If Me.txtContraseña = "" Then MsgBox "La contraseña no puede ir vacia": Exit Sub
    If Me.txtContraseña <> Me.txtConfirmar Then MsgBox "Debe asegurarse de que las contraseñas coincidan", vbExclamation, "Denegado": Exit Sub
    If UCase(Me.txtCveUsuario) = "0" Then MsgBox "Usuario no permitido para su modificacion", vbCritical, "Denegado": Exit Sub
    If UCase(Me.txtCveUsuario) = "1" Then MsgBox "Usuario no permitido para su modificacion", vbCritical, "Denegado": Exit Sub
    If UCase(txtUsuario) = "ADMIN" Or UCase(txtUsuario) = "ADMIN2" Or UCase(txtUsuario) = "INICIAL" Then
        MsgBox "USUARIO NO ADMINISTRABLE"
        btnNuevo_Click
        Exit Sub
    End If
    
    de.cn.BeginTrans
    If Me.lblModifica = "MODIFICA" Then
        rs.Open "SELECT * FROM usuarios WHERE usuario = '" & Me.txtUsuario & "'", de.cn, adOpenDynamic, adLockOptimistic
        If rs.RecordCount = 0 Then
            MsgBox "usuario no encontrado"
            Exit Sub
        End If
        
        de.cn.Execute "update usuarios set contraseÑa = '" & Me.txtContraseña & " ',Nombre = '" & txtNombre & "',costos = " & chkCostos.Value & ",Produccion = " & chkProduccion & ",ventas = " & chkVentas & ",cobranza = " & chkCobranza & ", " & _
        "compras = " & chkCompras & ",Almacenpt =" & chkAlmacenPt & ",nominas =" & chkNomina & ",pagosprov =" & chkPagos & ",cancelavta =" & chkCancelaVenta & ",ModificaDatosEmpresa = " & chkModificaEmpresa & ",consumosrevisados =" & chkRevisaConsumos & ", " & _
        "consumosliberados =" & chkLiberaConsumos & ",ActualizaCostosconsumos =" & chkActualizaCostosconsumos & ",cancelarentradamp =" & chkCancelaCompra & ",modificacostosmp =" & chkModificaCostos & ",cierrevalesdestajos =" & chkCierreValesDestajo & ", " & _
        "cancelalote =" & chkCancelarLotes & ",modificaprov =" & chkModificaDatosProveedor & ",ModificUSUARIO =" & chkUsuarios & ",sinavances =" & chkLotesSinAvances & ",paquetesoc =" & chkPaquetesOC & ",recibepaquete =" & ChkRecibepaquetesoc & ",modificaprecio = " & chkModificaPrecio & "," & _
        "ReimprimeDestajos =" & chkReimVD & ",paressueltos =" & chkParesSueltos & ",ordenHojaCostos =" & chkOrdenHojaCostos & ",SESIONES =" & chkSesiones & ",regavan =" & chkAvances & ",gencontrarecibo =" & chkGenCR & ",aplicacontrarecibo =" & ChkAplicaCR & ", " & _
         "configuraciones =" & ChkConfiguraciones & ",Auxcompras =" & chkAuxCompras & ",Auxventas =" & ChkAuxVentas & ",Antigcompras =" & chkAntigCompras & ",Antigventas =" & chkAntigVentas & ",ContraCompras = " & ChkContraCompras & ",Cambiaprovcompra = " & chkCambiaProv & ", " & _
         "modcliente = " & chkModCliente & ",webavancesprod = " & chkWAvances & ",webinventarioprod = " & chkWInventario & ",webregistroavancesprod = " & chkWRegistroAvances & ",webentradasalmacenpt = " & chkWEntradaAlmacenPT & ", concluiroc = " & ChkConcluirOC & ", " & _
         "listapreciosMaq = " & chkListaPreciosMaq & ",pagoMaquila = " & chkPagoMaquila & ",Moduloweb = " & chkModuloWeb & ",eliminaavances = " & chkEliminaAvances & ",suspendido = " & ChkSuspendido & ",limitarweb = " & chkLimitarWeb & ",lunes = " & chkLunes & ", " & _
         "Martes = " & chkMartes & ",Miercoles = " & chkMiercoles & ",Jueves = " & chkJueves & ",viernes = " & chkViernes & ",sabado = " & chkSabado & ",domingo = " & chkDomingo & ",hilunes = '" & CDate(dtpHILunes) & "',hflunes = '" & CDate(dtpHFLunes) & "',himartes = '" & CDate(dtpHIMartes) & "',hfmartes = '" & CDate(dtpHFMartes) & "', " & _
         "himiercoles = '" & CDate(dtpHIMiercoles) & "',hfmiercoles = '" & CDate(dtpHFMiercoles) & "',hijueves = '" & CDate(dtpHIJueves) & "',hfjueves = '" & CDate(dtpHFJueves) & "',hiviernes = '" & CDate(dtpHIViernes) & "',hfviernes = '" & CDate(dtpHFViernes) & "', " & _
         "hisabado = '" & CDate(dtpHISabado) & "',hfsabado = '" & CDate(dtpHFSabado) & "',hidomingo = '" & CDate(dtpHIDomingo) & "',hfdomingo = '" & CDate(dtpHFDomingo) & "',altaconceptosnomina = " & chkAltaConceptosNomina & ",EMPLEADOS = " & chkEmpleados & ",explosionesoc = " & chkExplosionesOC & ", " & _
         "abrecierraExp = " & ChkAbreCierraExp & ",PrestacionNegativa = " & chkPrestacionNegativa & ",cambiabanda=" & chkCambiaBanda & ",comisionesven=" & chkComisionesVen & " ,webhistoriconomina= " & chkWebHistoricoNomina & ",costoinicial= " & chkCostoInicial & ",destajosenprod=" & chkDestajosenProd & " WHERE cveusuario = " & Me.txtCveUsuario & ""
         
         
         
         
         
        
        
        
        
        'rs.Update
        'MsgBox "Los cambios han sido guardados", vbInformation, "Hecho!"
    Else
        de.cn.Execute "insert into usuarios (usuario,contraseÑa,Nombre ,costos ,Produccion ,ventas ,cobranza,compras ,Almacenpt ,nominas,pagosprov ,cancelavta,ModificaDatosEmpresa,consumosrevisados, " & _
        "consumosliberados ,ActualizaCostosconsumos,cancelarentradamp,modificacostosmp ,cierrevalesdestajos, " & _
        "cancelalote,modificaprov,ModificUSUARIO,sinavances,paquetesoc,recibepaquete,modificaprecio," & _
        "ReimprimeDestajos,paressueltos,ordenHojaCostos,SESIONES,regavan,gencontrarecibo,aplicacontrarecibo, " & _
         "configuraciones,Auxcompras,Auxventas,Antigcompras,Antigventas,ContraCompras ,Cambiaprovcompra, " & _
         "modcliente,webavancesprod,webinventarioprod,webregistroavancesprod,webentradasalmacenpt, concluiroc, " & _
         "listapreciosMaq,pagoMaquila,Moduloweb,eliminaavances,suspendido,limitarweb,lunes, " & _
         "Martes,Miercoles,Jueves,viernes ,sabado,domingo,hilunes,hflunes,himartes,hfmartes , " & _
         "himiercoles,hfmiercoles,hijueves,hfjueves,hiviernes,hfviernes, " & _
         "hisabado,hfsabado,hidomingo,hfdomingo,altaconceptosnomina,EMPLEADOS,explosionesoc, " & _
         "abrecierraExp,PrestacionNegativa,cambiabanda,comisionesven,webhistoriconomina,costoinicial,DestajosenProd) values " & _
         "('" & Me.txtUsuario & "', '" & Me.txtContraseña & " ','" & txtNombre & "', " & chkCostos.Value & ", " & chkProduccion & ", " & chkVentas & ", " & chkCobranza & ", " & _
        "" & chkCompras & "," & chkAlmacenPt & "," & chkNomina & "," & chkPagos & "," & chkCancelaVenta & "," & chkModificaEmpresa & "," & chkRevisaConsumos & ", " & _
        "" & chkLiberaConsumos & "," & chkActualizaCostosconsumos & "," & chkCancelaCompra & "," & chkModificaCostos & "," & chkCierreValesDestajo & ", " & _
        "" & chkCancelarLotes & "," & chkModificaDatosProveedor & "," & chkUsuarios & "," & chkLotesSinAvances & "," & chkPaquetesOC & "," & ChkRecibepaquetesoc & "," & chkModificaPrecio & "," & _
        "" & chkReimVD & "," & chkParesSueltos & "," & chkOrdenHojaCostos & "," & chkSesiones & "," & chkAvances & "," & chkGenCR & "," & ChkAplicaCR & ", " & _
         "" & ChkConfiguraciones & "," & chkAuxCompras & "," & ChkAuxVentas & "," & chkAntigCompras & "," & chkAntigVentas & ", " & ChkContraCompras & ", " & chkCambiaProv & ", " & _
         "" & chkModCliente & "," & chkWAvances & ", " & chkWInventario & "," & chkWRegistroAvances & "," & chkWEntradaAlmacenPT & "," & ChkConcluirOC & ", " & _
         "" & chkListaPreciosMaq & "," & chkPagoMaquila & "," & chkModuloWeb & "," & chkEliminaAvances & "," & ChkSuspendido & "," & chkLimitarWeb & "," & chkLunes & ", " & _
         "" & chkMartes & "," & chkMiercoles & "," & chkJueves & "," & chkViernes & "," & chkSabado & ", " & chkDomingo & ", '" & CDate(dtpHILunes) & "', '" & CDate(dtpHFLunes) & "','" & CDate(dtpHIMartes) & "', '" & CDate(dtpHFMartes) & "', " & _
         "'" & CDate(dtpHIMiercoles) & "','" & CDate(dtpHFMiercoles) & "','" & CDate(dtpHIJueves) & "','" & CDate(dtpHFJueves) & "','" & CDate(dtpHIViernes) & "','" & CDate(dtpHFViernes) & "', " & _
         "'" & CDate(dtpHISabado) & "','" & CDate(dtpHFSabado) & "', '" & CDate(dtpHIDomingo) & "','" & CDate(dtpHFDomingo) & "'," & chkAltaConceptosNomina & ", " & chkEmpleados & ", " & chkExplosionesOC & ", " & _
         "" & ChkAbreCierraExp & "," & chkPrestacionNegativa & "," & chkCambiaBanda & "," & chkComisionesVen & "," & chkWebHistoricoNomina & "," & chkCostoInicial & "," & chkDestajosenProd & ")"
         
         



        'rs.Requery
        
    End If
    If Me.lblModifica = "MODIFICA" Then
        de.cn.Execute "delete from usuariosprocesosbandas where cveusuario= " & txtCveUsuario & ""
        
    End If
    'encuentra el usuario
        Dim rsUs As ADODB.Recordset
        Set rsUs = New ADODB.Recordset
        rsUs.Open "Select cveusuario from usuarios where usuario= '" & txtUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsUs.RecordCount = 0 Then
            MsgBox "Error clave de usuario no encontrada. LA INFORMACION NO FUE GUARDADA", vbCritical, "CCalzado"
            de.cn.RollbackTrans
            Exit Sub
        End If
    Dim insertPyB
    insertPyB = ""
    Dim lispyb, varCveProceso, varProceso, varcveBanda, varBanda

    For lispyb = 1 To sprProcesosBandas.MaxRows
        sprProcesosBandas.Row = lispyb
        sprProcesosBandas.Col = 1
        varCveProceso = sprProcesosBandas.Text
        sprProcesosBandas.Col = 3
        varcveBanda = sprProcesosBandas.Text
        insertPyB = insertPyB + "(" & rsUs!cveusuario & "," & varCveProceso & "," & varcveBanda & "  ),"
        
    Next lispyb
    If insertPyB <> "" Then
        insertPyB = Left(insertPyB, Len(insertPyB) - 1)
        insertPyB = "insert into usuariosprocesosbandas values " + insertPyB
        de.cn.Execute insertPyB
    End If
    
    rsUs.Close
    
    MsgBox "Usuario Guardado Correctamente", vbInformation, "Hecho!"
    de.cn.CommitTrans
    
    
    rsUsuarios.Requery
    txtUsuario_Validate True
    Exit Sub
errores:

MsgBox Err.Description
de.cn.RollbackTrans
End Sub

Private Sub btnNuevo_Click()
    Me.txtUsuario = ""
    Me.txtCveUsuario = ""
    txtUsuario_Validate True
    Me.txtUsuario.SetFocus
End Sub

Private Sub btnSiguiente_Click()
    On Error GoTo error
    If Me.lblModifica = "MODIFICA" Then rsUsuarios.MoveNext Else rsUsuarios.MoveFirst
    Me.txtUsuario = rsUsuarios!Usuario
    txtUsuario_Validate True
    Exit Sub
error:
    If rsUsuarios.BOF Or rsUsuarios.EOF Then
        MsgBox "No hay mas usuarios", vbInformation
        If rsUsuarios.RecordCount > 0 Then
            rsUsuarios.MovePrevious
        End If
     Else
        MsgBox Err.Description, vbCritical, "Error"
     End If
End Sub


Private Sub chkCostoInicial_Click()
If chkModificaCostos = 1 Then
    chkCostoInicial.Value = 0
End If
End Sub

Private Sub chkDomingo_Click()
If chkDomingo = 1 Then
    dtpHIDomingo.Enabled = True
    dtpHFDomingo.Enabled = True
Else
    dtpHIDomingo.Enabled = False
    dtpHFDomingo.Enabled = False
End If
End Sub

Private Sub chkJueves_Click()
If chkJueves = 1 Then
    dtpHIJueves.Enabled = True
    dtpHFJueves.Enabled = True
Else
    dtpHIJueves.Enabled = False
    dtpHFJueves.Enabled = False
End If
End Sub

Private Sub chkLimitarWeb_Click()
If chkLimitarWeb.Value = 1 Then Frame1.Visible = True Else Frame1.Visible = False
End Sub

Private Sub chkLunes_Click()
If chkLunes = 1 Then
    dtpHILunes.Enabled = True
    dtpHFLunes.Enabled = True
Else
    dtpHILunes.Enabled = False
    dtpHFLunes.Enabled = False
End If
End Sub

Private Sub chkMartes_Click()
If chkMartes = 1 Then
    dtpHIMartes.Enabled = True
    dtpHFMartes.Enabled = True
Else
    dtpHIMartes.Enabled = False
    dtpHFMartes.Enabled = False
End If
End Sub

Private Sub chkMiercoles_Click()
If chkMiercoles = 1 Then
    dtpHIMiercoles.Enabled = True
    dtpHFMiercoles.Enabled = True
Else
    dtpHIMiercoles.Enabled = False
    dtpHFMiercoles.Enabled = False
End If
End Sub

Private Sub chkPrestacionesNegativas_Click()

End Sub

Private Sub chkModificaCostos_Click()
If chkModificaCostos = 1 Then
    chkCostoInicial.Value = 0
    chkCostoInicial.Enabled = False
Else
    chkCostoInicial.Enabled = True
End If
End Sub

Private Sub chkSabado_Click()
If chkSabado = 1 Then
    dtpHISabado.Enabled = True
    dtpHFSabado.Enabled = True
Else
    dtpHISabado.Enabled = False
    dtpHFSabado.Enabled = False
End If
End Sub

Private Sub chkViernes_Click()
If chkViernes = 1 Then
    dtpHIViernes.Enabled = True
    dtpHFViernes.Enabled = True
Else
    dtpHIViernes.Enabled = False
    dtpHFViernes.Enabled = False
End If
End Sub



Private Sub Command3_Click()
Dim r
For r = 1 To sprBandas.MaxRows
sprBandas.Row = r
sprBandas.Col = 1
sprBandas.Value = 1
Next r

End Sub

Private Sub Command4_Click()
Dim r
For r = 1 To sprBandas.MaxRows
sprBandas.Row = r
sprBandas.Col = 1
sprBandas.Value = 0
Next r

End Sub

Private Sub cmdEnvia_Click()
Dim x, varCveProceso, varProceso, varcveBanda, varBanda, varCveMaquila, varMaquila

sprProcesos.Col = 1
sprProcesos.Row = sprProcesos.ActiveRow
varCveProceso = sprProcesos.Text
sprProcesos.Col = 2
varProceso = sprProcesos.Text


For x = 1 To sprBandas.MaxRows

    sprBandas.Row = x
    sprBandas.Col = 1
    If sprBandas.Value = 1 Then
        sprBandas.Col = 2
        varcveBanda = sprBandas.Text
        sprBandas.Col = 3
        varBanda = sprBandas.Text
        sprBandas.Col = 4
        varCveMaquila = sprBandas.Text
        sprBandas.Col = 5
        varMaquila = sprBandas.Text
        
        sprProcesosBandas.MaxRows = sprProcesosBandas.MaxRows + 1
        sprProcesosBandas.Row = sprProcesosBandas.MaxRows
        sprProcesosBandas.Col = 1
        sprProcesosBandas.Text = varCveProceso
        sprProcesosBandas.Col = 2
        sprProcesosBandas.Text = varProceso
        sprProcesosBandas.Col = 3
        sprProcesosBandas.Text = varcveBanda
        sprProcesosBandas.Col = 4
        sprProcesosBandas.Text = varBanda
        sprProcesosBandas.Col = 5
        sprProcesosBandas.Text = varCveMaquila
        sprProcesosBandas.Col = 6
        sprProcesosBandas.Text = varMaquila
        
    End If
    
Next x
MuestraBandas sprProcesos.ActiveRow
End Sub

Private Sub Form_Load()
    Set rsUsuarios = New ADODB.Recordset
    rsUsuarios.Open "SELECT * FROM usuarios WHERE cveusuario > 1 ", de.cn, adOpenKeyset, adLockReadOnly
    Set rsProcesos = New ADODB.Recordset
    rsProcesos.Open "Select * from procesosprod order by cveproceso", de.cn, adOpenKeyset, adLockReadOnly
        Dim x
    If rsProcesos.RecordCount > 0 Then sprProcesos.MaxRows = rsProcesos.RecordCount
    For x = 1 To rsProcesos.RecordCount
        sprProcesos.Row = x
        sprProcesos.Col = 1
        sprProcesos.Text = rsProcesos!cveproceso
        sprProcesos.Col = 2
        sprProcesos.Text = rsProcesos!proceso
        sprProcesos.Col = 3
        sprProcesos.Text = rsProcesos!cvedepartamento
        rsProcesos.MoveNext
    Next x
    sprProcesosBandas.MaxRows = 0
    
   
End Sub





Private Sub sprProcesos_Click(ByVal Col As Long, ByVal Row As Long)
MuestraBandas Row
End Sub
Private Sub MuestraBandas(ren As Long)
Dim x
Datos = ""
Datos = "(0"
For x = 1 To sprProcesosBandas.MaxRows
    sprProcesosBandas.Row = x
    sprProcesosBandas.Col = 1
    sprProcesos.Col = 1
    sprProcesos.Row = ren 'sprProcesos.ActiveRow
    If sprProcesos.Text = sprProcesosBandas.Text Then
        sprProcesosBandas.Col = 3
        Datos = Datos + "," + sprProcesosBandas.Text
    End If
Next x
Datos = Datos + ")"
Set rsBandas = New ADODB.Recordset
sprProcesos.Row = ren 'sprProcesos.ActiveRow
sprProcesos.Col = 3
If sprProcesos.Text = "" Then
MsgBox "Revise si hay bandas y procesos para poder asignar al usuario", vbInformation, "Error"
Exit Sub
End If
rsBandas.Open "Select * from vwBandasProd where cvedepartamento= " & sprProcesos.Text & " and cvebandaprod not in " & Datos & " order by cveMaquilador,cveBandaprod", de.cn, adOpenKeyset, adLockReadOnly
sprBandas.MaxRows = 0
sprBandas.MaxRows = rsBandas.RecordCount
 If rsBandas.RecordCount > 0 Then sprBandas.MaxRows = rsBandas.RecordCount
    For x = 1 To rsBandas.RecordCount
        
        sprBandas.Row = x
        sprBandas.Col = 1
        sprBandas.Value = 0
        sprBandas.Col = 2
        sprBandas.Text = rsBandas!CVEBANDAPROD
        sprBandas.Col = 3
        sprBandas.Text = rsBandas!BANDA
        sprBandas.Col = 4
        sprBandas.Text = rsBandas!cveMaquilador
        sprBandas.Col = 5
        sprBandas.Text = rsBandas!maquilador
        
        rsBandas.MoveNext
    Next x
End Sub






Private Sub sprProcesos_LeaveRow(ByVal Row As Long, ByVal RowWasLast As Boolean, ByVal RowChanged As Boolean, ByVal AllCellsHaveData As Boolean, ByVal NewRow As Long, ByVal NewRowIsLast As Long, Cancel As Boolean)
    'sprProcesos.ActiveRow = NewRow
    
    sprProcesos_Click 1, NewRow
End Sub

Private Sub sprProcesosBandas_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
sprProcesosBandas.DeleteRows Row, 1
sprProcesosBandas.MaxRows = sprProcesosBandas.MaxRows - 1
MuestraBandas sprProcesos.ActiveRow
End Sub

Private Sub txtContraseña_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then Me.txtConfirmar.SetFocus
End Sub

'Private Sub txtCveUsuario_KeyPress(KeyAscii As Integer)
'If KeyAscii = 13 Then txtcveUsuario_Validate True: Me.txtUsuario.SetFocus
'End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
 If KeyAscii = 13 Then Me.txtContraseña.SetFocus
End Sub

Private Sub txtUsuario_Change()
    'Me.lblModifica = "NUEVO"
    'btnNuevo_Click
End Sub

Private Sub txtUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtUsuario_Validate True: Me.txtNombre.SetFocus
End Sub

Private Sub txtUsuario_Validate(Cancel As Boolean)
    Dim rs As New ADODB.Recordset
    If UCase(txtUsuario) = "ADMIN" Or UCase(txtUsuario) = "ADMIN2" Or UCase(txtUsuario) = "INICIAL" Then
        MsgBox "USUARIO NO ADMINISTRABLE"
        btnNuevo_Click
        Exit Sub
    End If
        
    
        rs.Open "SELECT * FROM usuarios WHERE usuario = '" & Me.txtUsuario & "' AND cveusuario >= 1", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.BOF Or rs.EOF Then Me.lblModifica = "NUEVO" Else Me.lblModifica = "MODIFICA"
    If Me.lblModifica = "MODIFICA" Then
        txtCveUsuario = rs!cveusuario
        txtUsuario = rs!Usuario
        Me.txtContraseña = rs!contraseÑa
        Me.txtConfirmar = rs!contraseÑa
        
         txtNombre = rs!Nombre
         chkCostos.Value = rs!costos
         chkProduccion = rs!Produccion
         chkVentas = rs!ventas
         chkCobranza = rs!cobranza
         chkCompras = rs!compras
         chkAlmacenPt = rs!Almacenpt
         chkNomina = rs!nominas
         chkPagos = rs!pagosprov
         chkCancelaVenta = rs!cancelavta
        chkModificaEmpresa = rs!ModificaDatosEmpresa
         chkRevisaConsumos = rs!consumosrevisados
         chkLiberaConsumos = rs!consumosliberados
          chkActualizaCostosconsumos = rs!ActualizaCostosconsumos
         chkCancelaCompra = rs!cancelarentradamp
         chkModificaCostos = rs!modificacostosMP
         chkCierreValesDestajo = rs!cierrevalesdestajos
         chkCancelarLotes = rs!cancelalote
         chkModificaDatosProveedor = rs!modificaprov
         chkUsuarios = rs!ModificUSUARIO
          chkLotesSinAvances = rs!sinavances
           chkPaquetesOC = rs!paquetesoc
        ChkRecibepaquetesoc = rs!recibepaquete
        chkModificaPrecio = rs!modificaprecio
         chkReimVD = rs!ReimprimeDestajos
        chkParesSueltos = rs!paressueltos
        If IsNull(rs!ordenHojaCostos) Then chkOrdenHojaCostos = 0 Else chkOrdenHojaCostos.Value = rs!ordenHojaCostos
        If IsNull(rs!SESIONES) Then chkSesiones = 0 Else chkSesiones.Value = rs!SESIONES
        If IsNull(rs!regavan) Then chkAvances = 0 Else chkAvances.Value = rs!regavan
        If IsNull(rs!gencontrarecibo) Then chkGenCR = 0 Else chkGenCR.Value = rs!gencontrarecibo
        If IsNull(rs!aplicacontrarecibo) Then ChkAplicaCR = 0 Else ChkAplicaCR.Value = rs!aplicacontrarecibo
        If IsNull(rs!configuraciones) Then ChkConfiguraciones = 0 Else ChkConfiguraciones.Value = rs!configuraciones
        If IsNull(rs!Auxcompras) Then chkAuxCompras = 0 Else chkAuxCompras.Value = rs!Auxcompras
        If IsNull(rs!Auxventas) Then ChkAuxVentas = 0 Else ChkAuxVentas.Value = rs!Auxventas
        If IsNull(rs!Antigventas) Then chkAntigVentas = 0 Else chkAntigVentas.Value = rs!Antigventas
        If IsNull(rs!Antigcompras) Then chkAntigCompras = 0 Else chkAntigCompras.Value = rs!Antigcompras
        If IsNull(rs!ContraCompras) Then ChkContraCompras = 0 Else ChkContraCompras.Value = rs!ContraCompras
        If IsNull(rs!Cambiaprovcompra) Then chkCambiaProv = 0 Else chkCambiaProv.Value = rs!Cambiaprovcompra
        If IsNull(rs!modcliente) Then chkModCliente = 0 Else chkModCliente.Value = rs!modcliente
        If IsNull(rs!webavancesprod) Then chkWAvances = 0 Else chkWAvances.Value = rs!webavancesprod
        If IsNull(rs!webinventarioprod) Then chkWInventario = 0 Else chkWInventario.Value = rs!webinventarioprod
        If IsNull(rs!webregistroavancesprod) Then chkWRegistroAvances = 0 Else chkWRegistroAvances.Value = rs!webregistroavancesprod
        If IsNull(rs!webentradasalmacenpt) Then chkWEntradaAlmacenPT = 0 Else chkWEntradaAlmacenPT.Value = rs!webentradasalmacenpt
        If IsNull(rs!concluiroc) Then ChkConcluirOC = 0 Else ChkConcluirOC.Value = rs!concluiroc
        If IsNull(rs!listapreciosMaq) Then chkListaPreciosMaq = 0 Else chkListaPreciosMaq.Value = rs!listapreciosMaq
        If IsNull(rs!pagoMaquila) Then chkPagoMaquila = 0 Else chkPagoMaquila.Value = rs!pagoMaquila
        If IsNull(rs!Moduloweb) Then chkModuloWeb = 0 Else chkModuloWeb.Value = rs!Moduloweb
        If IsNull(rs!eliminaavances) Then chkEliminaAvances = 0 Else chkEliminaAvances.Value = rs!eliminaavances
        If IsNull(rs!suspendido) Then ChkSuspendido = 0 Else ChkSuspendido.Value = rs!suspendido
        If IsNull(rs!limitarweb) Then chkLimitarWeb = 0 Else chkLimitarWeb.Value = rs!limitarweb
         If IsNull(rs!costoinicial) Then chkCostoInicial = 0 Else chkCostoInicial.Value = rs!costoinicial
        If IsNull(rs!lunes) Then chkLunes = 0 Else chkLunes.Value = rs!lunes
        If chkLunes = 1 Then
            dtpHILunes.Enabled = True
            dtpHFLunes.Enabled = True
        Else
            dtpHILunes.Enabled = False
            dtpHFLunes.Enabled = False
        End If
        If IsNull(rs!Martes) Then chkMartes = 0 Else chkMartes.Value = rs!Martes
        If chkMartes = 1 Then
            dtpHIMartes.Enabled = True
            dtpHFMartes.Enabled = True
        Else
            dtpHIMartes.Enabled = False
            dtpHFMartes.Enabled = False
        End If
        If IsNull(rs!Miercoles) Then chkMiercoles = 0 Else chkMiercoles.Value = rs!Miercoles
        If chkMiercoles = 1 Then
            dtpHIMiercoles.Enabled = True
            dtpHFMiercoles.Enabled = True
        Else
            dtpHIMiercoles.Enabled = False
            dtpHFMiercoles.Enabled = False
        End If
        If IsNull(rs!Jueves) Then chkJueves = 0 Else chkJueves.Value = rs!Jueves
        If chkJueves = 1 Then
            dtpHIJueves.Enabled = True
            dtpHFJueves.Enabled = True
        Else
            dtpHIJueves.Enabled = False
            dtpHFJueves.Enabled = False
        End If
        If IsNull(rs!viernes) Then chkViernes = 0 Else chkViernes.Value = rs!viernes
        If chkViernes = 1 Then
            dtpHIViernes.Enabled = True
            dtpHFViernes.Enabled = True
        Else
            dtpHIViernes.Enabled = False
            dtpHFViernes.Enabled = False
        End If
        If IsNull(rs!sabado) Then chkSabado = 0 Else chkSabado.Value = rs!sabado
        If chkSabado = 1 Then
            dtpHISabado.Enabled = True
            dtpHFSabado.Enabled = True
        Else
            dtpHISabado.Enabled = False
            dtpHFSabado.Enabled = False
        End If
        If IsNull(rs!domingo) Then chkDomingo = 0 Else chkDomingo.Value = rs!domingo
        If chkDomingo = 1 Then
            dtpHIDomingo.Enabled = True
            dtpHFDomingo.Enabled = True
        Else
            dtpHIDomingo.Enabled = False
            dtpHFDomingo.Enabled = False
        End If
       If IsNull(rs!hilunes) Then dtpHILunes = "00:00:00" Else dtpHILunes = Str(rs!hilunes)
        If IsNull(rs!hflunes) Then dtpHFLunes.Value = "00:00:00" Else dtpHFLunes.Value = Str(rs!hflunes)
        If IsNull(rs!himartes) Then dtpHIMartes = "00:00:00" Else dtpHIMartes.Value = Str(rs!himartes)
        If IsNull(rs!hfmartes) Then dtpHFMartes = "00:00:00" Else dtpHFMartes.Value = Str(rs!hfmartes)
        If IsNull(rs!himiercoles) Then dtpHIMiercoles = "00:00:00" Else dtpHIMiercoles.Value = Str(rs!himiercoles)
        If IsNull(rs!hfmiercoles) Then dtpHFMiercoles = "00:00:00" Else dtpHFMiercoles.Value = Str(rs!hfmiercoles)
        If IsNull(rs!hijueves) Then dtpHIJueves = "00:00:00" Else dtpHIJueves.Value = Str(rs!hijueves)
        If IsNull(rs!hfjueves) Then dtpHFJueves = "00:00:00" Else dtpHFJueves.Value = Str(rs!hfjueves)
        If IsNull(rs!hiviernes) Then dtpHIViernes = "00:00:00" Else dtpHIViernes.Value = Str(rs!hiviernes)
        If IsNull(rs!hfviernes) Then dtpHFViernes = "00:00:00" Else dtpHFViernes.Value = Str(rs!hfviernes)
        If IsNull(rs!hisabado) Then dtpHISabado = "00:00:00" Else dtpHISabado.Value = Str(rs!hisabado)
        If IsNull(rs!hfsabado) Then dtpHFSabado = "00:00:00" Else dtpHFSabado.Value = Str(rs!hfsabado)
        If IsNull(rs!hidomingo) Then dtpHIDomingo = "00:00:00" Else dtpHIDomingo.Value = Str(rs!hidomingo)
        If IsNull(rs!hfdomingo) Then dtpHFDomingo = "00:00:00" Else dtpHFDomingo.Value = Str(rs!hfdomingo)
        
        If rs!limitarweb = 1 Then Frame1.Visible = True Else Frame1.Visible = False
        If IsNull(rs!altaconceptosnomina) Then chkAltaConceptosNomina = 0 Else chkAltaConceptosNomina.Value = rs!altaconceptosnomina
        If IsNull(rs!EMPLEADOS) Then chkEmpleados = 0 Else chkEmpleados.Value = rs!EMPLEADOS
        If IsNull(rs!explosionesoc) Then chkExplosionesOC = 0 Else chkExplosionesOC.Value = rs!explosionesoc
        If IsNull(rs!abrecierraExp) Then ChkAbreCierraExp = 0 Else ChkAbreCierraExp.Value = rs!abrecierraExp
        If IsNull(rs!PrestacionNegativa) Then chkPrestacionNegativa = 0 Else chkPrestacionNegativa.Value = rs!PrestacionNegativa
        If IsNull(rs!cambiabanda) Then chkCambiaBanda = 0 Else chkCambiaBanda.Value = rs!cambiabanda
        If IsNull(rs!comisionesven) Then chkComisionesVen = 0 Else chkComisionesVen.Value = rs!comisionesven
        If IsNull(rs!webhistoriconomina) Then chkWebHistoricoNomina = 0 Else chkWebHistoricoNomina.Value = rs!webhistoriconomina
        If IsNull(rs!destajosenprod) Then chkDestajosenProd = 0 Else chkDestajosenProd.Value = rs!destajosenprod
        Dim rsPyB As ADODB.Recordset
        Set rsPyB = New ADODB.Recordset
        rsPyB.Open "Select * from vwusuariosProcesosbandas where cveusuario= " & rs!cveusuario & " order by cveproceso,cvebanda", de.cn, adOpenKeyset, adLockReadOnly
        Dim l
        sprProcesosBandas.MaxRows = 0
        sprProcesosBandas.MaxRows = rsPyB.RecordCount
        For l = 1 To rsPyB.RecordCount
            sprProcesosBandas.Row = l
            sprProcesosBandas.Col = 1
            sprProcesosBandas.Text = rsPyB!cveproceso
            sprProcesosBandas.Col = 2
            sprProcesosBandas.Text = rsPyB!proceso
            sprProcesosBandas.Col = 3
            sprProcesosBandas.Text = rsPyB!cvebanda
            sprProcesosBandas.Col = 4
            sprProcesosBandas.Text = rsPyB!BANDA
            sprProcesosBandas.Col = 5
            sprProcesosBandas.Text = rsPyB!cveMaquilador
            sprProcesosBandas.Col = 6
            sprProcesosBandas.Text = rsPyB!maquilador
            rsPyB.MoveNext
        Next l
       rsPyB.Close
        
    Else
        Me.txtContraseña = ""
        Me.txtConfirmar = ""
        
         txtNombre = ""
         chkCostoInicial.Value = 0
         chkCostos.Value = 0
         chkProduccion = 0
         chkVentas = 0
         chkCobranza = 0
         chkCompras = 0
         chkAlmacenPt = 0
         chkNomina = 0
         chkPagos = 0
         chkCancelaVenta = 0
        chkModificaEmpres = 0
         chkRevisaConsumos = 0
         chkLiberaConsumos = 0
          chkActualizaCostosconsumos = 0
         chkCancelaCompra = 0
         chkModificaCostos = 0
         chkCierreValesDestajo = 0
         chkCancelarLotes = 0
         chkModificaDatosProveedor = 0
         chkUsuarios = 0
         chkLotesSinAvances = 0
          chkPaquetesOC = 0
        ChkRecibepaquetesoc = 0
        chkModificaPrecio = 0
        chkReimVD = 0
        chkParesSueltos = 0
        chkOrdenHojaCostos = 0
        chkSesiones = 0
        chkAvances = 0
        chkGenCR = 0
        ChkAplicaCR = 0
        ChkConfiguraciones = 0
        chkAuxCompras = 0
        ChkAuxVentas = 0
        chkAntigCompras = 0
        chkAntigVentas = 0
        ChkContraCompras = 0
        chkCambiaProv = 0
        chkModCliente = 0
        chkWAvances = 0
        chkWInventario = 0
        chkWRegistroAvances = 0
        chkWEntradaAlmacenPT = 0
        ChkConcluirOC = 0
        chkListaPreciosMaq = 0
        chkPagoMaquila = 0
        chkModuloWeb = 0
        chkEliminaAvances = 0
        chkLimitarWeb = 0
        chkLunes = 0
        chkMartes = 0
        chkMiercoles = 0
        chkJueves = 0
        chkViernes = 0
        chkSabado = 0
        chkDomingo = 0
        dtpHILunes = "00:00:00"
        dtpHILunes.Enabled = False
        dtpHFLunes = "00:00:00"
        dtpHFLunes.Enabled = False
        dtpHIMartes = "00:00:00"
        dtpHIMartes.Enabled = False
        dtpHFMartes = "00:00:00"
        dtpHFMartes.Enabled = False
        dtpHIMiercoles = "00:00:00"
        dtpHIMiercoles.Enabled = False
        dtpHFMiercoles = "00:00:00"
        dtpHFMiercoles.Enabled = False
        dtpHIJueves = "00:00:00"
        dtpHIJueves.Enabled = False
        dtpHFJueves = "00:00:00"
        dtpHFJueves.Enabled = False
        dtpHIViernes = "00:00:00"
        dtpHIViernes.Enabled = False
        
        dtpHFViernes = "00:00:00"
        dtpHFViernes.Enabled = False
        dtpHISabado = "00:00:00"
        dtpHISabado.Enabled = False
        dtpHFSabado = "00:00:00"
        dtpHFSabado.Enabled = False
        dtpHIDomingo = "00:00:00"
        dtpHIDomingo.Enabled = False
        dtpHFDomingo = "00:00:00"
        dtpHFDomingo.Enabled = False
        chkAltaConceptosNomina = 0
        chkExplosionesOC = 0
        ChkAbreCierraExp = 0
        chkPrestacionNegativa = 0
        chkEmpleados = 0
        chkCambiaBanda = 0
        chkComisionesVen = 0
        chkWebHistoricoNomina = 0
        chkDestajosenProd = 0
        'limpiar bandas y procesos asignados
        sprProcesosBandas.MaxRows = 0
        
    End If
    rs.Close
    MuestraBandas sprProcesos.ActiveRow
End Sub


