VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmConfiguraciones 
   BackColor       =   &H8000000D&
   Caption         =   "Configuraciones"
   ClientHeight    =   11700
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20580
   LinkTopic       =   "Form1"
   ScaleHeight     =   11700
   ScaleWidth      =   20580
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   1350
      Top             =   75
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmConfiguraciones.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin TabDlg.SSTab Produccion 
      Height          =   10515
      Left            =   450
      TabIndex        =   0
      Top             =   975
      Width           =   19440
      _ExtentX        =   34290
      _ExtentY        =   18547
      _Version        =   393216
      Tabs            =   7
      TabsPerRow      =   5
      TabHeight       =   520
      BackColor       =   -2147483635
      TabCaption(0)   =   "Nómina"
      TabPicture(0)   =   "frmConfiguraciones.frx":05EB
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Frame2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame19"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame21"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame22"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame23"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      TabCaption(1)   =   "Producción"
      TabPicture(1)   =   "frmConfiguraciones.frx":0607
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Frame13"
      Tab(1).Control(1)=   "Frame9"
      Tab(1).Control(2)=   "Frame4"
      Tab(1).Control(3)=   "Frame3"
      Tab(1).ControlCount=   4
      TabCaption(2)   =   "Ventas"
      TabPicture(2)   =   "frmConfiguraciones.frx":0623
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame5"
      Tab(2).ControlCount=   1
      TabCaption(3)   =   "Almacen PT"
      TabPicture(3)   =   "frmConfiguraciones.frx":063F
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame6"
      Tab(3).Control(1)=   "Frame7"
      Tab(3).Control(2)=   "Frame12"
      Tab(3).ControlCount=   3
      TabCaption(4)   =   "Almacen MP"
      TabPicture(4)   =   "frmConfiguraciones.frx":065B
      Tab(4).ControlEnabled=   0   'False
      Tab(4).Control(0)=   "Frame8"
      Tab(4).Control(1)=   "Frame10"
      Tab(4).Control(2)=   "Frame11"
      Tab(4).Control(3)=   "Frame18"
      Tab(4).ControlCount=   4
      TabCaption(5)   =   "Modulo Web"
      TabPicture(5)   =   "frmConfiguraciones.frx":0677
      Tab(5).ControlEnabled=   0   'False
      Tab(5).Control(0)=   "chkEntradaxAvance"
      Tab(5).ControlCount=   1
      TabCaption(6)   =   "Costos"
      TabPicture(6)   =   "frmConfiguraciones.frx":0693
      Tab(6).ControlEnabled=   0   'False
      Tab(6).Control(0)=   "chkPreciosLiberacion"
      Tab(6).ControlCount=   1
      Begin VB.Frame Frame23 
         Caption         =   "Datos para Cálculo de vacaciones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1665
         Left            =   300
         TabIndex        =   83
         Top             =   6750
         Width           =   3840
         Begin VB.TextBox txtPrima 
            Height          =   315
            Left            =   225
            TabIndex        =   87
            Top             =   1125
            Width           =   690
         End
         Begin VB.TextBox txtConceptoNomina 
            Height          =   315
            Left            =   225
            TabIndex        =   84
            Top             =   525
            Width           =   690
         End
         Begin VB.Label Label13 
            Caption         =   "% Prima Vacacional"
            Height          =   240
            Left            =   225
            TabIndex        =   88
            Top             =   900
            Width           =   2190
         End
         Begin VB.Label lblConcepto 
            Height          =   315
            Left            =   975
            TabIndex        =   86
            Top             =   525
            Width           =   2565
         End
         Begin VB.Label Label10 
            Caption         =   "Concepto Base:"
            Height          =   240
            Left            =   225
            TabIndex        =   85
            Top             =   300
            Width           =   1665
         End
      End
      Begin VB.Frame Frame22 
         Caption         =   "Ruta Foto Empleados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   9150
         TabIndex        =   73
         Top             =   5625
         Width           =   8190
         Begin VB.TextBox txtRutaFotoEmp 
            Height          =   320
            Left            =   825
            MaxLength       =   1000
            TabIndex        =   75
            Top             =   450
            Width           =   6090
         End
         Begin VB.CommandButton Command2 
            Caption         =   "Ruta"
            Height          =   540
            Left            =   7125
            TabIndex        =   74
            Top             =   300
            Width           =   690
         End
         Begin VB.Label Label7 
            BackStyle       =   0  'Transparent
            Caption         =   "Ruta:"
            ForeColor       =   &H80000007&
            Height          =   225
            Left            =   225
            TabIndex        =   76
            Top             =   525
            Width           =   630
         End
      End
      Begin VB.Frame Frame21 
         Caption         =   "Fecha inicial Pago Comisiones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   9150
         TabIndex        =   70
         Top             =   4425
         Width           =   8190
         Begin MSComCtl2.DTPicker dtpComisiones 
            Height          =   465
            Left            =   375
            TabIndex        =   71
            Top             =   375
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   820
            _Version        =   393216
            Format          =   67698689
            CurrentDate     =   45434
         End
      End
      Begin VB.Frame Frame19 
         Caption         =   "Reporte Listado de Nomina"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1065
         Left            =   300
         TabIndex        =   64
         Top             =   5550
         Width           =   8190
         Begin VB.OptionButton optSalto 
            Caption         =   "Salto de Pagina por Departamento"
            Height          =   390
            Left            =   150
            TabIndex        =   66
            Top             =   375
            Width           =   2565
         End
         Begin VB.OptionButton optSinSalto 
            Caption         =   "Sin salto de pagina por departamento"
            Height          =   390
            Left            =   4125
            TabIndex        =   65
            Top             =   300
            Width           =   2565
         End
      End
      Begin VB.Frame Frame18 
         Caption         =   "Orden en Pantalla Explosion"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   -74700
         TabIndex        =   60
         Top             =   4425
         Width           =   4740
         Begin VB.OptionButton optOrden1 
            Caption         =   "Orden x Clave Proveedor"
            Height          =   315
            Left            =   300
            TabIndex        =   62
            Top             =   300
            Width           =   3840
         End
         Begin VB.OptionButton optOrden2 
            Caption         =   "Orden x Nombre Proveedor"
            Height          =   315
            Left            =   300
            TabIndex        =   61
            Top             =   675
            Value           =   -1  'True
            Width           =   3840
         End
      End
      Begin VB.CheckBox chkPreciosLiberacion 
         Caption         =   "Sugerir captura de precio de venta al liberar un producto"
         Height          =   540
         Left            =   -74025
         TabIndex        =   53
         Top             =   1275
         Width           =   4515
      End
      Begin VB.Frame Frame13 
         Caption         =   "Fecha inicial Pago Maquila"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   -74775
         TabIndex        =   42
         Top             =   5175
         Width           =   8190
         Begin MSComCtl2.DTPicker dtpFechaPagoMaquilas 
            Height          =   465
            Left            =   450
            TabIndex        =   43
            Top             =   450
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   820
            _Version        =   393216
            Format          =   67698689
            CurrentDate     =   45434
         End
      End
      Begin VB.Frame Frame12 
         Caption         =   "Movimientos de Entrada Genéricas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   -74625
         TabIndex        =   40
         Top             =   2625
         Width           =   4740
         Begin VB.CheckBox chkImpEntradaalGrabar 
            Caption         =   "Imprimir Entrada al Grabar"
            Height          =   540
            Left            =   225
            TabIndex        =   41
            Top             =   375
            Width           =   4365
         End
      End
      Begin VB.CheckBox chkEntradaxAvance 
         Caption         =   "Entrada de suela al registrar Avance"
         Height          =   540
         Left            =   -74325
         TabIndex        =   37
         Top             =   1125
         Width           =   3090
      End
      Begin VB.Frame Frame11 
         Caption         =   "Entrada de Suela"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   -74700
         TabIndex        =   34
         Top             =   3150
         Width           =   4740
         Begin VB.TextBox txtProgSuela 
            Height          =   315
            Left            =   75
            TabIndex        =   35
            Text            =   "0"
            Top             =   375
            Width           =   1140
         End
         Begin VB.Label Label5 
            Caption         =   "Llevar control de suela a partir del programa especificado"
            Height          =   465
            Left            =   1425
            TabIndex        =   36
            Top             =   375
            Width           =   3240
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Ordenes de compra"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2640
         Left            =   -69300
         TabIndex        =   30
         Top             =   900
         Width           =   7440
         Begin VB.CheckBox chkOrdenes0 
            Caption         =   "Permite Generar ordenes de compra automáticas en 0"
            Height          =   195
            Left            =   75
            TabIndex        =   69
            Top             =   2175
            Width           =   5565
         End
         Begin VB.CheckBox chkOrdenessinprecio 
            Caption         =   "Imprimir ordenes de compra automáticas sin precio"
            Height          =   195
            Left            =   75
            TabIndex        =   50
            Top             =   1800
            Width           =   5565
         End
         Begin VB.CheckBox chkBloquearCpedir 
            Caption         =   "Deshabilitar Cantidad a Pedir para generar Ordenes de Compra Automaticas"
            Height          =   195
            Left            =   75
            TabIndex        =   39
            Top             =   1425
            Width           =   5865
         End
         Begin VB.CheckBox chkTomaExistenciaMP 
            Caption         =   "Tomar existencia de Materiales para generar Ordenes de Compra Automaticas"
            Height          =   390
            Left            =   75
            TabIndex        =   38
            Top             =   900
            Width           =   6165
         End
         Begin VB.TextBox txtDiasOC 
            Height          =   315
            Left            =   75
            TabIndex        =   31
            Text            =   "0"
            Top             =   375
            Width           =   540
         End
         Begin VB.Label Label4 
            Caption         =   "Cantidad de días para fecha de entrega de Materiales en orden de compra"
            Height          =   465
            Left            =   675
            TabIndex        =   32
            Top             =   375
            Width           =   6390
         End
      End
      Begin VB.CommandButton btnFichaTecnicaxx 
         BackColor       =   &H00FFFFFF&
         Height          =   465
         Left            =   4950
         Picture         =   "frmConfiguraciones.frx":06AF
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   -750
         Visible         =   0   'False
         Width           =   555
      End
      Begin VB.Frame Frame9 
         Caption         =   "Ruta de Etiqueta de PT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   -74775
         TabIndex        =   26
         Top             =   3975
         Width           =   8190
         Begin VB.CommandButton Command1 
            Caption         =   "Ruta"
            Height          =   540
            Left            =   7125
            TabIndex        =   33
            Top             =   300
            Width           =   690
         End
         Begin VB.TextBox txtRutaEtiquetaPT 
            Height          =   320
            Left            =   825
            MaxLength       =   1000
            TabIndex        =   27
            Top             =   450
            Width           =   6090
         End
         Begin VB.Label Label24 
            BackStyle       =   0  'Transparent
            Caption         =   "Ruta:"
            ForeColor       =   &H80000007&
            Height          =   225
            Left            =   225
            TabIndex        =   28
            Top             =   525
            Width           =   630
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Movimientos de Entrada MP"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2190
         Left            =   -74700
         TabIndex        =   23
         Top             =   900
         Width           =   5190
         Begin VB.CheckBox chkEntradasMp0 
            Caption         =   "Permite Entradas con costo 0"
            Height          =   195
            Left            =   225
            TabIndex        =   72
            Top             =   1800
            Width           =   4515
         End
         Begin VB.ComboBox cboTipoDocMP 
            Height          =   315
            ItemData        =   "frmConfiguraciones.frx":0F79
            Left            =   225
            List            =   "frmConfiguraciones.frx":0F86
            TabIndex        =   52
            Top             =   1200
            Width           =   1515
         End
         Begin VB.CheckBox chkMdyMi 
            Caption         =   "Permitir Captura Combinada ( Materiales Directos e Indirectos)  en un solo Movimiento de Entrada"
            Height          =   540
            Left            =   225
            TabIndex        =   24
            Top             =   375
            Width           =   4365
         End
         Begin VB.Label Label6 
            Caption         =   "Tipo de Documento predeterminado en compras"
            Height          =   240
            Left            =   225
            TabIndex        =   51
            Top             =   975
            Width           =   3690
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Movimientos de Entrada PT"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   -74550
         TabIndex        =   21
         Top             =   1275
         Width           =   4740
         Begin VB.CheckBox chkParcialidadesPT 
            Caption         =   "Permitir Parcialidades en Movimientos de Entrada"
            Height          =   540
            Left            =   225
            TabIndex        =   22
            Top             =   375
            Width           =   4365
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Entradas x medias"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1290
         Left            =   -68400
         TabIndex        =   16
         Top             =   1200
         Width           =   4815
         Begin VB.TextBox txtParesxMediaMax 
            Height          =   390
            Left            =   2925
            TabIndex        =   20
            Top             =   750
            Width           =   990
         End
         Begin VB.TextBox txtParesxMedia 
            Height          =   390
            Left            =   2250
            TabIndex        =   18
            Top             =   225
            Width           =   1065
         End
         Begin VB.Label Label3 
            Caption         =   "Cantidad sobrante que puede ser acumulada a la  Media:"
            Height          =   390
            Left            =   225
            TabIndex        =   19
            Top             =   825
            Width           =   2940
         End
         Begin VB.Label Label2 
            Caption         =   "Cantidad de Pares x Media:"
            Height          =   315
            Left            =   225
            TabIndex        =   17
            Top             =   300
            Width           =   2040
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Remisiones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1515
         Left            =   -74775
         TabIndex        =   12
         Top             =   825
         Width           =   9990
         Begin VB.TextBox txtNombrePagare 
            Height          =   315
            Left            =   225
            TabIndex        =   15
            Top             =   1050
            Width           =   9390
         End
         Begin VB.CheckBox chkPagare 
            Caption         =   "Mostrar Pagaré"
            Height          =   315
            Left            =   150
            TabIndex        =   13
            Top             =   300
            Width           =   2940
         End
         Begin VB.Label Label1 
            Caption         =   "Nombre Pagaré:"
            Height          =   240
            Left            =   150
            TabIndex        =   14
            Top             =   750
            Width           =   1665
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Cant. consumo en Tarjeta de Prodcción"
         Height          =   1665
         Left            =   -66150
         TabIndex        =   8
         Top             =   1200
         Width           =   3165
         Begin VB.OptionButton optNocantconsu 
            Caption         =   "No Mostrar Cantidad"
            Height          =   390
            Left            =   225
            TabIndex        =   10
            Top             =   750
            Width           =   1965
         End
         Begin VB.OptionButton optCantconsu 
            Caption         =   "Mostrar Cantidad"
            Height          =   465
            Left            =   225
            TabIndex        =   9
            Top             =   300
            Width           =   1740
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Formato Tarjeta producción"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2040
         Left            =   -74775
         TabIndex        =   7
         Top             =   900
         Width           =   18390
         Begin VB.Frame Frame20 
            Caption         =   "Etiqueta Nom 20"
            Height          =   1665
            Left            =   15075
            TabIndex        =   67
            Top             =   300
            Width           =   3090
            Begin VB.CheckBox chkEtiqNom20 
               Caption         =   "Incluir Etiqueta Nom 20 en tarjeta"
               Height          =   465
               Left            =   225
               TabIndex        =   68
               Top             =   300
               Width           =   2640
            End
         End
         Begin VB.Frame Frame17 
            Caption         =   "Numeración"
            Height          =   1665
            Left            =   11850
            TabIndex        =   57
            Top             =   300
            Width           =   3090
            Begin VB.OptionButton optFormatoTarjeta3 
               Caption         =   "Formato Amplio con Numeración al pie"
               Height          =   390
               Left            =   225
               TabIndex        =   80
               Top             =   1200
               Width           =   2640
            End
            Begin VB.OptionButton optFormatoTarjeta1 
               Caption         =   "Formato Predeterminado"
               Height          =   240
               Left            =   225
               TabIndex        =   59
               Top             =   375
               Width           =   2640
            End
            Begin VB.OptionButton optFormatoTarjeta2 
               Caption         =   "Formato con Numeracion al pie"
               Height          =   315
               Left            =   225
               TabIndex        =   58
               Top             =   750
               Width           =   2640
            End
         End
         Begin VB.Frame Frame16 
            Caption         =   "Consumo en Tarjeta"
            Height          =   1665
            Left            =   6000
            TabIndex        =   54
            Top             =   300
            Width           =   2565
            Begin VB.OptionButton optUCosteoTarjetaP 
               Caption         =   "Unidades de Costeo"
               Height          =   240
               Left            =   225
               TabIndex        =   56
               Top             =   375
               Width           =   1965
            End
            Begin VB.OptionButton optUCompraTarjetaP 
               Caption         =   "Unidades de compra"
               Height          =   315
               Left            =   225
               TabIndex        =   55
               Top             =   750
               Width           =   2115
            End
         End
         Begin VB.Frame Frame15 
            Caption         =   "Imagen "
            Height          =   1665
            Left            =   3375
            TabIndex        =   45
            Top             =   300
            Width           =   2565
            Begin VB.OptionButton optBoceto 
               Caption         =   "Boceto"
               Height          =   315
               Left            =   225
               TabIndex        =   49
               Top             =   750
               Width           =   1215
            End
            Begin VB.OptionButton optFoto 
               Caption         =   "Fotografía"
               Height          =   240
               Left            =   225
               TabIndex        =   48
               Top             =   375
               Width           =   1965
            End
         End
         Begin VB.Frame Frame14 
            Caption         =   "Fuente"
            Height          =   1665
            Left            =   225
            TabIndex        =   44
            Top             =   300
            Width           =   3090
            Begin VB.OptionButton optfuente10 
               Caption         =   "Tamaño de Fuente en consumo 10 pts."
               Height          =   465
               Left            =   75
               TabIndex        =   47
               Top             =   300
               Width           =   2940
            End
            Begin VB.OptionButton optFuenteESt 
               Caption         =   "Tamaño de Fuente en consumos Estandar"
               Height          =   465
               Left            =   75
               TabIndex        =   46
               Top             =   750
               Width           =   2940
            End
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Tamaño de Papeleta de Nomina"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1065
         Left            =   300
         TabIndex        =   4
         Top             =   4350
         Width           =   8190
         Begin VB.OptionButton optRenVar 
            Caption         =   "Formato con Renglones Variables."
            Height          =   390
            Left            =   4125
            TabIndex        =   6
            Top             =   300
            Width           =   2565
         End
         Begin VB.OptionButton optRenMax 
            Caption         =   "Formato con Renglones al Maximo fijos."
            Height          =   390
            Left            =   150
            TabIndex        =   5
            Top             =   375
            Width           =   2565
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Formato de Papeletas de Nomina"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3315
         Left            =   300
         TabIndex        =   1
         Top             =   975
         Width           =   18690
         Begin VB.TextBox txtLeyendaEspecial 
            Height          =   990
            Left            =   11550
            MaxLength       =   500
            MultiLine       =   -1  'True
            TabIndex        =   81
            Top             =   2175
            Width           =   6690
         End
         Begin VB.TextBox txtLeyendaNomina 
            Height          =   990
            Left            =   11550
            MaxLength       =   500
            MultiLine       =   -1  'True
            TabIndex        =   78
            Top             =   975
            Width           =   6690
         End
         Begin VB.OptionButton OptColPleca 
            Caption         =   "Percepciones y Deducciones en Columnas papel con Pleca"
            Height          =   465
            Left            =   11850
            TabIndex        =   77
            Top             =   300
            Width           =   2715
         End
         Begin VB.CheckBox chkMostrarSaldos 
            Caption         =   "Mostrar Saldos"
            Height          =   315
            Left            =   600
            TabIndex        =   63
            Top             =   1125
            Width           =   2415
         End
         Begin VB.OptionButton optColAmpliado 
            Caption         =   "Percepciones y Deducciones en Columnas con Información Fiscal"
            Height          =   465
            Left            =   8250
            TabIndex        =   25
            Top             =   300
            Width           =   2940
         End
         Begin VB.OptionButton optCol 
            Caption         =   "Percepciones y Deducciones en Columnas"
            Height          =   465
            Left            =   4125
            TabIndex        =   3
            Top             =   300
            Width           =   2940
         End
         Begin VB.OptionButton optAlin 
            Caption         =   "Percepciones y deducciones Alineados"
            Height          =   465
            Left            =   225
            TabIndex        =   2
            Top             =   375
            Width           =   2940
         End
         Begin VB.Label Label9 
            Caption         =   "Leyenda Papeleta Periodo Especial"
            Height          =   240
            Left            =   11625
            TabIndex        =   82
            Top             =   1950
            Width           =   2790
         End
         Begin VB.Label Label8 
            Caption         =   "Leyenda Papeleta Periodo Normal"
            Height          =   240
            Left            =   11625
            TabIndex        =   79
            Top             =   750
            Width           =   2790
         End
         Begin VB.Line Line4 
            BorderColor     =   &H00C0C0C0&
            X1              =   11325
            X2              =   11325
            Y1              =   150
            Y2              =   3150
         End
         Begin VB.Line Line3 
            X1              =   600
            X2              =   600
            Y1              =   750
            Y2              =   1125
         End
         Begin VB.Line Line2 
            BorderColor     =   &H00C0C0C0&
            X1              =   7650
            X2              =   7650
            Y1              =   150
            Y2              =   3150
         End
         Begin VB.Line Line1 
            BorderColor     =   &H00C0C0C0&
            X1              =   3600
            X2              =   3600
            Y1              =   225
            Y2              =   3150
         End
      End
   End
End
Attribute VB_Name = "frmConfiguraciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Private shlShell As shell32.Shell
'Private shlFolder As shell32.Folder
'Private Const BIF_RETURNONLYFSDIRS = &H1

Private Sub btnGuardar_Click()

    On Error GoTo error
    Dim VarImagen, varTipo, varUnidadTarjetaProd, varFormatoTarjeta, varOrdenExplosion, varSalto
    
    ' valido usuario
    varProceso = "Modifica Empresa"
    
    varAutorizado = ""
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then
        MsgBox "Usuario no autorizado para este procecso", vbCritical, "Mensaje"
        Exit Sub
    End If
    varAutorizado = ""
    varUsuarioCancela = 0
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If Not IsNumeric(txtParesxMedia) Then
        MsgBox "Proporcione un dato valido en pares x media", vbCritical, "Error"
        Exit Sub
    End If
    If Not IsNumeric(txtParesxMediaMax) Then
        MsgBox "Proporcione un dato valido en pares x media máximo", vbCritical, "Error"
        Exit Sub
    End If
    If CInt(txtParesxMedia) < CInt(txtParesxMediaMax) Then
      MsgBox "Los pares x media no pueden ser menor a la cantidad sobrante x media. REVISE", vbCritical, "Error"
        Exit Sub
    End If
    
    
    If optBoceto Then
        VarImagen = "B"
    Else
        VarImagen = "F"
    End If
    
    If optFormatoTarjeta1 Then
        varFormatoTarjeta = 1
    Else
        If optFormatoTarjeta2 Then
            varFormatoTarjeta = 2
        Else
            varFormatoTarjeta = 3
        End If
    End If
    
    If optOrden1 Then
        varOrdenExplosion = 1
    Else
        varOrdenExplosion = 2
    End If
    
    If cboTipoDocMP.Text = "Ninguno" Then
        varTipo = "N"
    Else
        varTipo = cboTipoDocMP.Text
    End If
     If optUCosteoTarjetaP Then
        varUnidadTarjetaProd = "Costeo"
    Else
        varUnidadTarjetaProd = "Compra"
    End If
    
    If optSalto Then
        varSalto = 1
    Else
        varSalto = 0
    End If
     If Trim(txtConceptoNomina) = "" Then txtConceptoNomina = "0"
     
     If Trim(txtDiasAño) = "" Then txtDiasAño = "0"
     If Trim(txtDiasAumento) = "" Then txtdiasaumneto = "0"
     If Trim(txtPrima) = "" Then txtPrima = "0"
     
    rs.Open "select * from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        de.cn.Execute "update configuraciones set  formato1nomina=" & Abs(optAlin.Value) & ",formato2nomina=" & Abs(optCol.Value) & ",tamañofijopapeleta=" & Abs(optRenMax.Value) & ",tamañovariablepapeleta=" & Abs(optRenVar.Value) & ",tamañofuenteestandartp=" & Abs(optFuenteESt.Value) & ",tamañofuente10tp=" & Abs(optfuente10.Value) & ",mostrarcantconsumotp=" & Abs(optCantconsu.Value) & ",NOmostrarcantconsumotp=" & Abs(optNocantconsu.Value) & ",MostrarPagare=" & Abs(chkPagare) & ",nombrepagare='" & txtNombrePagare & "',Paresxmedia=" & txtParesxMedia & ",Paresxmediamax=" & txtParesxMediaMax & ",parcialidadesPT=" & Abs(chkParcialidadesPT.Value) & ",capturamdymi=" & Abs(chkMdyMi.Value) & ",formato3nomina=" & Abs(optColAmpliado.Value) & ",RutaEtiquetaPT='" & Trim(txtRutaEtiquetaPT) & "',diasoc=" & txtDiasOC & ",progsuela= " & txtProgSuela & ",entradaxAvance=" & Abs(chkentradaxvance) & ",TomaexistenciaMP=" & Abs(chkTomaExistenciaMP) & ",bloquearcpedir=" & Abs(chkBloquearCpedir) & " " & _
                        ",ImpentradaalGrabar=" & Abs(chkImpEntradaalGrabar) & ",fechapagomaquilas='" & FechaFormatoSQL(dtpFechaPagoMaquilas) & "',imagentarjetaprod='" & VarImagen & "',ordenessinprecio=" & Abs(chkOrdenessinprecio) & ",tipodoccompras='" & varTipo & "',preciosliberacion=" & Abs(chkPreciosLiberacion) & ",unidadtarjetaprod='" & varUnidadTarjetaProd & "',formatotarjeta=" & varFormatoTarjeta & ",ordenexplosion=" & varOrdenExplosion & ",MostrarSaldosFormato1Nom=" & chkMostrarSaldos & ", saltolistadonomina=" & varSalto & ",etiquetanom20=" & chkEtiqNom20.Value & ", OrdenesCompra0=" & chkOrdenes0.Value & ",fechacomisiones='" & FechaFormatoSQL(dtpComisiones) & "',entradasmp0= " & chkEntradasMp0 & ",rutafotoemp='" & Trim(txtRutaFotoEmp) & "',formato4nomina=" & Abs(OptColPleca.Value) & ",leyendanomina='" & txtLeyendaNomina.Text & "',leyendanominaEspecial='" & txtLeyendaEspecial.Text & "' " & _
                        ",ConceptoNomina=" & txtConceptoNomina & ",prima= " & txtPrima & ""
        
    Else
        de.cn.Execute "insert configuraciones values(" & Abs(optAlin.Value) & "," & Abs(optCol.Value) & "," & Abs(optRenMax.Value) & "," & Abs(optRenVar.Value) & "," & Abs(optFuenteESt.Value) & "," & Abs(optfuente10.Value) & "," & Abs(optCantconsu.Value) & "," & Abs(optNocantconsu.Value) & "," & Abs(chkPagare) & ",'" & txtNombrePagare & "'," & txtParesxMedia & "," & txtParesxMediaMax & "," & Abs(chkParcialidadesPT.Value) & "," & Abs(chkMdyMi.Value) & "," & Abs(optColAmpliado.Value) & ",'" & Trim(txtRutaEtiquetaPT) & "'," & txtDiasOC & "," & txtProgSuela & "," & Abs(chkentradaxvance) & "," & Abs(chkTomaExistenciaMP) & "," & Abs(chkBloquearCpedir) & "," & Abs(chkImpEntradaalGrabar) & ",'" & FechaFormatoSQL(dtpFechaPagoMaquilas) & "','" & VarImagen & "'," & Abs(chkOrdenessinprecio) & ",'" & varTipo & "'," & Abs(chkPreciosLiberacion) & ",'" & varUnidadTarjetaProd & "'," & varFormatoTarjeta & "," & varOrdenExplosion & "," & chkMostrarSaldos & "," & varSalto & "," & chkEtiqNom20.Value & ", " & _
                        "" & chkOrdenes0.Value & ",'" & FechaFormatoSQL(dtpComisiones) & "'," & chkEntradasMp0 & ",'" & Trim(txtRutaFotoEmp) & "'," & Abs(OptColPleca.Value) & ",'" & txtLeyendaNomina.Text & "''" & txtLeyendaEspecial.Text & "'  " & _
                        "," & txtConceptoNomina & "," & txtPrima & ""
    End If
    
    MsgBox "Registro almacenado con éxito", vbInformation, "Mensaje"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub Command1_Click()
 On Error Resume Next
    CommonDialog1.ShowOpen
    If CommonDialog1.FileName <> Empty Then txtRutaEtiquetaPT = CommonDialog1.FileName
End Sub

Private Sub Command2_Click()
'On Error Resume Next
'CommonDialog1.dialo
'    CommonDialog1.ShowOpen
'    If CommonDialog1.FileName <> Empty Then txtRutaFotoEmp = CommonDialog1.FileName
' If shlShell Is Nothing Then
'        Set shlShell = New shell32.Shell
'    End If
'    Set shlFolder = shlShell.BrowseForFolder(Me.hwnd, "Select a Directory", BIF_RETURNONLYFSDIRS)
'    If Not shlFolder Is Nothing Then
'        MsgBox shlFolder.Title
'    End If
 Dim sTempDir As String
    On Error Resume Next
    sTempDir = CurDir    'Remember the current active directory
    CommonDialog1.DialogTitle = "Select a directory" 'titlebar
    CommonDialog1.InitDir = App.Path 'start dir, might be "C:\" or so also
    CommonDialog1.FileName = "Select a Directory"  'Something in filenamebox
    CommonDialog1.Flags = cdlOFNNoValidate + cdlOFNHideReadOnly
    CommonDialog1.Filter = "Directories|*.~#~" 'set files-filter to show dirs only
    CommonDialog1.CancelError = True 'allow escape key/cancel
    CommonDialog1.ShowSave   'show the dialog screen

    If Err <> 32755 Then    ' User didn't chose Cancel.
        Me.txtRutaFotoEmp.Text = CurDir
    End If

    ChDir sTempDir  'restore path to what it was at entering
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select * from configuraciones", de.cn, adOpenKeyset, adLockPessimistic
If rs.RecordCount = 0 Then
    MsgBox "No se ha detectado ninguna configuracion", vbCritical, "Cuidado"
    optAlin.Value = 0
    optCol = 0
    optRenMax.Value = 0
    optRenVar.Value = 0
    optFuenteESt.Value = 0
    optfuente10.Value = 0
    optCantconsu.Value = 0
    optNocantconsu.Value = 0
    chkPagare.Value = 0
    txtNombrePagare = ""
    txtParesxMedia = 0
    txtParesxMediaMax = 0
    chkParcialidadesPT = 0
    chkMdyMi = 0
    txtRutaEtiquetaPT = ""
    txtDiasOC = 0
    txtProgSuela = 0
    chkEntradaxAvance = 0
    chkTomaExistenciaMP = 0
    chkBloquearCpedir = 0
    chkImpEntradaalGrabar = 0
    dtpFechaPagoMaquilas = Date
    optFoto = True
    chkOrdenessinprecio = 0
    cboTipoDocMP.ListIndex = 2
    chkPreciosLiberacion = 0
    optUCosteoTarjetaP.Value = False
    optUCompraTarjetaP.Value = False
    optOrden1.Value = True
    chkMostrarSaldos.Value = 0
    optSalto.Value = 1
    optSinSalto.Value = 1
    chkEtiqNom20.Value = 0
    chkOrdenes0.Value = 0
    dtpComisiones = Date
    chkEntradasMp0 = 0
    txtRutaFotoEmp = ""
    txtLeyendaNomina = ""
    txtLeyendaEspecial = ""
    txtConceptoNomina = ""
    
    txtPrima = ""
    
Else
    optAlin.Value = rs!formato1nomina
    optCol = rs!formato2nomina
    optRenMax.Value = rs!tamañofijopapeleta
    optRenVar.Value = rs!tamañovariablepapeleta
    optFuenteESt.Value = rs!tamañofuenteestandartp
    optfuente10.Value = rs!tamañofuente10tp
    optCantconsu.Value = rs!mostrarcantconsumotp
    optNocantconsu.Value = rs!nomostrarcantconsumotp
    If IsNull(rs!mostrarpagare) Then chkPagare.Value = 0 Else chkPagare.Value = Abs(rs!mostrarpagare)
    If IsNull(rs!NombrePagare) Then txtNombrePagare = "" Else txtNombrePagare = rs!NombrePagare
    If IsNull(rs!ParesxMedia) Then txtParesxMedia = "0" Else txtParesxMedia = rs!ParesxMedia
    If IsNull(rs!ParesxMediamax) Then txtParesxMediaMax = "0" Else txtParesxMediaMax = rs!ParesxMediamax
    If IsNull(rs!parcialidadespt) Then chkParcialidadesPT.Value = 0 Else chkParcialidadesPT.Value = Abs(rs!parcialidadespt)
    If IsNull(rs!capturamdymi) Then chkMdyMi.Value = 0 Else chkMdyMi.Value = Abs(rs!capturamdymi)
    If IsNull(rs!formato3nomina) Then optColAmpliado.Value = 0 Else optColAmpliado.Value = Abs(rs!formato3nomina)
    If IsNull(rs!formato4nomina) Then OptColPleca.Value = 0 Else OptColPleca.Value = Abs(rs!formato4nomina)
    If IsNull(rs!rutaetiquetapt) Then txtRutaEtiquetaPT = "" Else txtRutaEtiquetaPT = rs!rutaetiquetapt
    If IsNull(rs!rutafotoEmp) Then txtRutaEmp = "" Else txtRutaFotoEmp = rs!rutafotoEmp
    If IsNull(rs!diasoc) Then txtDiasOC = "0" Else txtDiasOC = rs!diasoc
    If IsNull(rs!PROGSUELA) Then txtProgSuela = "0" Else txtProgSuela = rs!PROGSUELA
    If IsNull(rs!entradaxavance) Then chkEntradaxAvance.Value = 0 Else chkEntradaxAvance.Value = Abs(rs!entradaxavance)
    If IsNull(rs!TomaExistenciaMP) Then chkTomaExistenciaMP.Value = 0 Else chkTomaExistenciaMP.Value = Abs(rs!TomaExistenciaMP)
    If IsNull(rs!BloquearcPedir) Then chkBloquearCpedir.Value = 0 Else chkBloquearCpedir.Value = Abs(rs!BloquearcPedir)
    If IsNull(rs!ImpEntradaalgrabar) Then chkImpEntradaalGrabar.Value = 0 Else chkImpEntradaalGrabar.Value = Abs(rs!ImpEntradaalgrabar)
    If IsNull(rs!fechapagomaquilas) Then dtpFechaPagoMaquilas = Date Else dtpFechaPagoMaquilas = rs!fechapagomaquilas
    If IsNull(rs!imagentarjetaprod) Or rs!imagentarjetaprod <> "B" Then optFoto = True Else optBoceto = True
    If IsNull(rs!ordenessinprecio) Then chkOrdenessinprecio.Value = 0 Else chkOrdenessinprecio.Value = Abs(rs!ordenessinprecio)
    If IsNull(rs!preciosliberacion) Then chkPreciosLiberacion.Value = 0 Else chkPreciosLiberacion.Value = Abs(rs!preciosliberacion)
    If IsNull(rs!LeyendaNOmina) Then txtLeyendaNomina = "" Else txtLeyendaNomina = rs!LeyendaNOmina
    If IsNull(rs!LeyendaNominaEspecial) Then txtLeyendaEspecial = "" Else txtLeyendaEspecial = rs!LeyendaNominaEspecial
    If IsNull(rs!conceptonomina) Then
        txtConceptoNomina = ""
        lblConcepto = ""
    Else
        txtConceptoNomina.Text = rs!conceptonomina
        txtConceptoNomina_Validate True
    End If
    
    
    If IsNull(rs!prima) Then txtPrima = "0" Else txtPrima = rs!prima
    If IsNull(rs!tipodoccompras) Or rs!tipodoccompras = "N" Then
        cboTipoDocMP.ListIndex = 2
    Else
        If rs!tipodoccompras = "A" Then
            cboTipoDocMP.ListIndex = 0
        Else
            cboTipoDocMP.ListIndex = 1
        End If
        
    End If
    
    If IsNull(rs!unidadtarjetaprod) Then
        optUCosteoTarjetaP.Value = False
        optUCompraTarjetaP.Value = False
    Else
        If rs!unidadtarjetaprod = "Costeo" Then
            optUCosteoTarjetaP.Value = True
        Else
            optUCompraTarjetaP.Value = True
        End If
        
    
    End If
    
    
     If IsNull(rs!formatotarjeta) Then
        optFormatoTarjeta1.Value = False
        optFormatoTarjeta2.Value = False
        optFormatoTarjeta3.Value = False
    Else
        If rs!formatotarjeta = 1 Then
            optFormatoTarjeta1.Value = True
        Else
            If rs!formatotarjeta = 2 Then
                optFormatoTarjeta2.Value = True
            Else
                optFormatoTarjeta3.Value = True
            End If
        End If
        
    
    End If
    
    
     If IsNull(rs!ordenexplosion) Then
        optOrden1.Value = False
        optOrden2.Value = False
    Else
        If rs!ordenexplosion = 1 Then
            optOrden1.Value = True
        Else
            optOrden2.Value = True
        End If
        
    
    End If
    
    If IsNull(rs!mostrarsaldosformato1nom) Then chkMostrarSaldos.Value = 0 Else chkMostrarSaldos.Value = rs!mostrarsaldosformato1nom
    
    
    If IsNull(rs!Saltolistadonomina) Then
        optSalto.Value = False
        optSinSalto.Value = False
    Else
        If rs!Saltolistadonomina = 1 Then
            optSalto.Value = True
        Else
            optSinSalto.Value = True
        End If
        
    
    End If
    
    If IsNull(rs!etiquetanom20) Then chkEtiqNom20.Value = 0 Else chkEtiqNom20.Value = rs!etiquetanom20
    
    If IsNull(rs!ordenescompra0) Then chkOrdenes0.Value = 0 Else chkOrdenes0.Value = rs!ordenescompra0
    If IsNull(rs!fechacomisiones) Then dtpComisiones = Date Else dtpComisiones = rs!fechacomisiones
    If IsNull(rs!entradasmp0) Then chkEntradasMp0.Value = 0 Else chkEntradasMp0.Value = rs!entradasmp0
End If


End Sub

Private Sub txtConcepto_Change()
lblConcepto = ""
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)

End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)

End Sub

Private Sub txtConceptoNomina_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            txtConcepto_Validate True
        
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "conceptos"
            KeyAscii = 0
    End Select
End Sub

Private Sub txtConceptoNomina_Validate(Cancel As Boolean)
Dim rsCon As ADODB.Recordset
Set rsCon = New ADODB.Recordset
rsCon.Open "select * from conceptos where num_con= " & txtConceptoNomina.Text & "", de.cn, adOpenKeyset, adLockReadOnly
If rsCon.RecordCount > 0 Then
    lblConcepto = rsCon!des_con
Else
    lblConcepto = ""
    txtConceptoNomina = ""
End If
End Sub

Private Sub txtDiasAño_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            txtDiasAumento.SetFocus
        
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "conceptos"
            KeyAscii = 0
    End Select
End Sub

Private Sub txtDiasAumento_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            txtPrima.SetFocus
        
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "conceptos"
            KeyAscii = 0
    End Select
End Sub

Private Sub txtPrima_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
        Case 8, 13
            Exit Sub
       
        
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "conceptos"
            KeyAscii = 0
    End Select
End Sub
