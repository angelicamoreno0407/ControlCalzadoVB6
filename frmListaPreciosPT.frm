VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmListaPreciosPT 
   BackColor       =   &H00BF6624&
   Caption         =   "Lista de precios PT"
   ClientHeight    =   10695
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   15795
   LinkTopic       =   "Form1"
   ScaleHeight     =   10695
   ScaleWidth      =   15795
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox Check1 
      BackColor       =   &H00BF6624&
      Caption         =   "Actualizacion General de Precios"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   465
      Left            =   600
      TabIndex        =   71
      Top             =   9825
      Width           =   4065
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   2715
      Left            =   75
      TabIndex        =   2
      Top             =   900
      Width           =   15465
      _ExtentX        =   27279
      _ExtentY        =   4789
      _Version        =   393216
      Tabs            =   2
      Tab             =   1
      TabHeight       =   520
      BackColor       =   12543524
      TabCaption(0)   =   "Consultar Listas"
      TabPicture(0)   =   "frmListaPreciosPT.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "Frame10"
      Tab(0).Control(1)=   "Frame2"
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(3)=   "Frame3"
      Tab(0).Control(4)=   "Frame4"
      Tab(0).Control(5)=   "Frame5"
      Tab(0).Control(6)=   "btnMostrar"
      Tab(0).ControlCount=   7
      TabCaption(1)   =   "Agregar y Modificar Precios"
      TabPicture(1)   =   "frmListaPreciosPT.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "Frame7"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      Begin VB.Frame Frame10 
         Caption         =   "Mostrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   915
         Left            =   -71550
         TabIndex        =   72
         Top             =   1500
         Width           =   2715
         Begin VB.OptionButton optImpresora 
            Caption         =   "Imprimir"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1650
            TabIndex        =   74
            Top             =   300
            Width           =   990
         End
         Begin VB.OptionButton optPantalla 
            Caption         =   "Pantalla"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   73
            Top             =   300
            Value           =   -1  'True
            Width           =   990
         End
      End
      Begin VB.Frame Frame7 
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
         Height          =   1215
         Left            =   225
         TabIndex        =   52
         Top             =   675
         Width           =   14565
         Begin VB.CommandButton btnAgregaRen 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Actualizar Precios"
            Height          =   900
            Left            =   12375
            Picture         =   "frmListaPreciosPT.frx":0038
            Style           =   1  'Graphical
            TabIndex        =   68
            Top             =   225
            Width           =   1380
         End
         Begin VB.TextBox txtPrecioA 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   11325
            TabIndex        =   67
            Top             =   300
            Width           =   915
         End
         Begin VB.TextBox txtPrecioB 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   11325
            TabIndex        =   66
            Top             =   750
            Width           =   915
         End
         Begin VB.TextBox txtCteAgregar 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3225
            TabIndex        =   59
            Top             =   300
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Frame Frame8 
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
            Height          =   465
            Left            =   150
            TabIndex        =   56
            Top             =   200
            Width           =   2265
            Begin VB.OptionButton optPorCte 
               Caption         =   "Por cliente"
               ForeColor       =   &H00000000&
               Height          =   240
               Left            =   1050
               TabIndex        =   58
               Top             =   150
               Width           =   1140
            End
            Begin VB.OptionButton optGeneral 
               Caption         =   "General"
               ForeColor       =   &H00000000&
               Height          =   240
               Left            =   75
               TabIndex        =   57
               Top             =   150
               Value           =   -1  'True
               Width           =   915
            End
         End
         Begin VB.TextBox txtEstiloAgregar 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   600
            TabIndex        =   55
            Top             =   750
            Width           =   915
         End
         Begin VB.TextBox txtCorridaAgregar 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   4650
            TabIndex        =   54
            Top             =   750
            Width           =   915
         End
         Begin VB.CommandButton btnConsultaExistente 
            BackColor       =   &H00FFFFFF&
            Caption         =   "Consulta"
            CausesValidation=   0   'False
            Height          =   825
            Left            =   8925
            Picture         =   "frmListaPreciosPT.frx":0848
            Style           =   1  'Graphical
            TabIndex        =   53
            Top             =   225
            Visible         =   0   'False
            Width           =   885
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "Precio A:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10425
            TabIndex        =   70
            Top             =   375
            Width           =   900
         End
         Begin VB.Label Label6 
            BackStyle       =   0  'Transparent
            Caption         =   "Precio B:"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   10425
            TabIndex        =   69
            Top             =   825
            Width           =   900
         End
         Begin VB.Label lblCteAgregar 
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   4275
            TabIndex        =   65
            Top             =   375
            Visible         =   0   'False
            Width           =   5490
         End
         Begin VB.Label lblEtiqCte 
            BackStyle       =   0  'Transparent
            Caption         =   "Cliente:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2625
            TabIndex        =   64
            Top             =   375
            Visible         =   0   'False
            Width           =   600
         End
         Begin VB.Label Label3 
            BackStyle       =   0  'Transparent
            Caption         =   "Estilo:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   150
            TabIndex        =   63
            Top             =   825
            Width           =   525
         End
         Begin VB.Label lblEstiloAgregar 
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1575
            TabIndex        =   62
            Top             =   825
            Width           =   2340
         End
         Begin VB.Label Label8 
            BackStyle       =   0  'Transparent
            Caption         =   "Corrida:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4050
            TabIndex        =   61
            Top             =   825
            Width           =   675
         End
         Begin VB.Label lblCorridaAgregar 
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   5625
            TabIndex        =   60
            Top             =   825
            Width           =   2040
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Clientes"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   915
         Left            =   -74850
         TabIndex        =   47
         Top             =   450
         Width           =   4140
         Begin VB.TextBox txtCliente 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2775
            TabIndex        =   50
            Top             =   300
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.OptionButton optTodosCtes 
            Caption         =   "Todos"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   49
            Top             =   300
            Value           =   -1  'True
            Width           =   990
         End
         Begin VB.OptionButton optSoloUnCte 
            Caption         =   "Solo uno"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1650
            TabIndex        =   48
            Top             =   300
            Width           =   990
         End
         Begin VB.Label lblCliente 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   51
            Top             =   600
            Visible         =   0   'False
            Width           =   3540
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Estilos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   915
         Left            =   -70575
         TabIndex        =   42
         Top             =   450
         Width           =   3165
         Begin VB.OptionButton optUnEstilo 
            Caption         =   "Solo uno"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1125
            TabIndex        =   45
            Top             =   300
            Width           =   990
         End
         Begin VB.OptionButton optTodosEstilos 
            Caption         =   "Todos"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   44
            Top             =   300
            Value           =   -1  'True
            Width           =   765
         End
         Begin VB.TextBox txtEstilo 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2100
            TabIndex        =   43
            Top             =   300
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label lblEstilo 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   46
            Top             =   600
            Visible         =   0   'False
            Width           =   2715
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "Corridas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   915
         Left            =   -67275
         TabIndex        =   37
         Top             =   450
         Width           =   3090
         Begin VB.OptionButton optUnaCorrida 
            Caption         =   "Solo una"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1050
            TabIndex        =   40
            Top             =   300
            Width           =   990
         End
         Begin VB.OptionButton optTodasCorridas 
            Caption         =   "Todas"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   39
            Top             =   300
            Value           =   -1  'True
            Width           =   765
         End
         Begin VB.TextBox txtCorrida 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2025
            TabIndex        =   38
            Top             =   300
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label lblCorrida 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   41
            Top             =   600
            Visible         =   0   'False
            Width           =   2565
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Combinaciones"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   915
         Left            =   -64050
         TabIndex        =   32
         Top             =   450
         Width           =   3465
         Begin VB.OptionButton optUnaComb 
            Caption         =   "Solo uno"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1125
            TabIndex        =   35
            Top             =   300
            Width           =   990
         End
         Begin VB.OptionButton optTodasComb 
            Caption         =   "Todos"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   34
            Top             =   300
            Value           =   -1  'True
            Width           =   840
         End
         Begin VB.TextBox txtComb 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2250
            TabIndex        =   33
            Top             =   300
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label lblComb 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   36
            Top             =   600
            Visible         =   0   'False
            Width           =   2940
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Marcas"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   915
         Left            =   -74850
         TabIndex        =   27
         Top             =   1500
         Width           =   3165
         Begin VB.OptionButton optUnaMarca 
            Caption         =   "Solo uno"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   1125
            TabIndex        =   30
            Top             =   300
            Width           =   990
         End
         Begin VB.OptionButton optTodasMarcas 
            Caption         =   "Todos"
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   29
            Top             =   300
            Value           =   -1  'True
            Width           =   840
         End
         Begin VB.TextBox txtMarca 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2100
            TabIndex        =   28
            Top             =   300
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.Label lblMarca 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00000000&
            Height          =   240
            Left            =   225
            TabIndex        =   31
            Top             =   600
            Visible         =   0   'False
            Width           =   2715
         End
      End
      Begin VB.CommandButton btnMostrar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Mostrar"
         CausesValidation=   0   'False
         Height          =   825
         Left            =   -68550
         Picture         =   "frmListaPreciosPT.frx":0CA5
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   1575
         Width           =   885
      End
   End
   Begin VB.Frame Frame9 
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
      Height          =   915
      Left            =   5925
      TabIndex        =   22
      Top             =   9600
      Visible         =   0   'False
      Width           =   1365
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "SoloB"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   25
         Top             =   620
         Width           =   1140
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   24
         Top             =   380
         Width           =   1140
      End
      Begin VB.OptionButton optAmbosPU 
         BackColor       =   &H00BF6624&
         Caption         =   "Ambos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   75
         TabIndex        =   23
         Top             =   150
         Value           =   -1  'True
         Width           =   915
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Actualizar por"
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
      Height          =   915
      Left            =   7425
      TabIndex        =   11
      Top             =   9600
      Visible         =   0   'False
      Width           =   7665
      Begin VB.TextBox txtPrecio 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   825
         TabIndex        =   17
         ToolTipText     =   "Sustituye el precio actual por el precio indicado "
         Top             =   375
         Width           =   1080
      End
      Begin VB.TextBox txtPorcentaje 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3525
         TabIndex        =   16
         ToolTipText     =   "Agrega un porcentaje al precio actual"
         Top             =   375
         Width           =   705
      End
      Begin VB.TextBox txtSumaCantidad 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5925
         TabIndex        =   15
         ToolTipText     =   "Agrega la cantidad indicada al precio actual"
         Top             =   375
         Width           =   1080
      End
      Begin VB.CommandButton btnActualizaPorcentaje 
         BackColor       =   &H00FFFFFF&
         Height          =   525
         Left            =   4500
         Picture         =   "frmListaPreciosPT.frx":1102
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   225
         Width           =   510
      End
      Begin VB.CommandButton btnActualizaCantidad 
         BackColor       =   &H00FFFFFF&
         Height          =   525
         Left            =   7050
         Picture         =   "frmListaPreciosPT.frx":1712
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   225
         Width           =   510
      End
      Begin VB.CommandButton btnActualizaPrecio 
         BackColor       =   &H00FFFFFF&
         Height          =   525
         Left            =   1950
         Picture         =   "frmListaPreciosPT.frx":1D22
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   225
         Width           =   510
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Height          =   195
         Left            =   4275
         TabIndex        =   21
         Top             =   450
         Width           =   225
      End
      Begin VB.Label Label5 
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
         Height          =   195
         Left            =   150
         TabIndex        =   20
         Top             =   450
         Width           =   675
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Porcentaje:"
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
         Height          =   195
         Left            =   2550
         TabIndex        =   19
         Top             =   450
         Width           =   975
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Suma Cantidad:"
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
         Height          =   495
         Left            =   5100
         TabIndex        =   18
         Top             =   300
         Width           =   825
      End
   End
   Begin VB.CommandButton Command7 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   13050
      Picture         =   "frmListaPreciosPT.frx":2332
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   50
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton Command6 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   10575
      Picture         =   "frmListaPreciosPT.frx":2942
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   50
      Visible         =   0   'False
      Width           =   585
   End
   Begin VB.CommandButton Command4 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   11175
      Picture         =   "frmListaPreciosPT.frx":2F03
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   50
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton Command3 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   13425
      Picture         =   "frmListaPreciosPT.frx":363B
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   50
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   12525
      Picture         =   "frmListaPreciosPT.frx":3C32
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   50
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   11850
      Picture         =   "frmListaPreciosPT.frx":4259
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   50
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   750
      Picture         =   "frmListaPreciosPT.frx":48A1
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   0
      Picture         =   "frmListaPreciosPT.frx":4E8C
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1500
      Picture         =   "frmListaPreciosPT.frx":5756
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5565
      Left            =   300
      TabIndex        =   0
      Top             =   3825
      Width           =   15015
      _Version        =   524288
      _ExtentX        =   26485
      _ExtentY        =   9816
      _StockProps     =   64
      EditEnterAction =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   11
      MaxRows         =   1
      SpreadDesigner  =   "frmListaPreciosPT.frx":5C71
   End
End
Attribute VB_Name = "frmListaPreciosPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub ColoreaGrid()
    Dim r As Double
    
    With sprDet
        For r = 1 To .MaxRows   ' COLUMNAS
            .Row = r
            
            .Col = 8
            '.BackColor = RGB(245, 126, 31) ' naranja
            .BackColor = RGB(245, 160, 31) ' naranja semiclaro
            '.BackColor = RGB(216, 230, 348) ' azul claro
            '.BackColor = RGB(255, 255, 0)   ' amarillo claro
            '.BackColor = RGB(255, 164, 32)    ' naranja claro
            '.BackColor = RGB(245, 208, 51)       ' naranja claro otro
            .Col = 9
            '.BackColor = RGB(245, 208, 51)       ' naranja claro otro
            .BackColor = RGB(245, 160, 31) ' naranja semiclaro
            .Col = 10
            '.BackColor = RGB(245, 126, 31) 0 naranja
            .BackColor = RGB(200, 230, 320) ' azul claro otro
            '.BackColor = RGB(255, 255, 0)   ' amarillo claro
            '.BackColor = RGB(255, 164, 32)    ' naranja claro
            '.BackColor = RGB(245, 208, 51)       ' naranja claro otro
            .Col = 11
            .BackColor = RGB(200, 230, 320) ' azul claro otro
            
            .BackColorStyle = BackColorStyleOverVertGridOnly
            .BackColorStyle = BackColorStyleUnderGrid
        Next
    End With
End Sub

Private Sub btnActualizaCantidad_Click()
    On Error GoTo error
    
    Dim r As Double
    Dim varPUAnterior As Double
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            If optA Then
                .Col = 8: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 10: .Text = Format(Val(Format(txtSumaCantidad, "#0.00")) + varPUAnterior, "#,##0.00")
            ElseIf optB Then
                .Col = 9: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 11: .Text = Format(Val(Format(txtSumaCantidad, "#0.00")) + varPUAnterior, "#,##0.00")
            Else
                .Col = 8: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 10: .Text = Format(Val(Format(txtSumaCantidad, "#0.00")) + varPUAnterior, "#,##0.00")
                .Col = 9: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 11: .Text = Format(Val(Format(txtSumaCantidad, "#0.00")) + varPUAnterior, "#,##0.00")
            End If
        Next
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnActualizaPorcentaje_Click()
    On Error GoTo error
    
    'If Val(Format(txtPorcentaje, "#0.00")) >= 100 Then MsgBox "El porcentaje no debe ser mayor a 100 %", vbCritical, "Mensaje": txtPorcentaje = "": txtPorcentaje.SetFocus: Exit Sub
    If Val(Format(txtPorcentaje, "#0.00")) <= 0 Then MsgBox "El porcentaje no debe ser menor o igual a 0 %", vbCritical, "Mensaje": txtPorcentaje = "": txtPorcentaje.SetFocus: Exit Sub
    
    Dim r As Double
    Dim varPUAnterior As Double
    
    With sprDet
        If .MaxRows <= 0 Then MsgBox "No existen datos en pantalla para actualizar.", vbCritical, "Mensaje": btnMostrar.SetFocus: Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r

            If optA Then
                .Col = 8: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 10: .Text = Format(varPUAnterior + (varPUAnterior * (Val(Format(txtPorcentaje, "#0.00")) / 100)), "#,#0.00")
            ElseIf optB Then
                .Col = 9: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 11: .Text = Format(varPUAnterior + (varPUAnterior * (Val(Format(txtPorcentaje, "#0.00")) / 100)), "#,#0.00")
            Else
                .Col = 8: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 10: .Text = Format(varPUAnterior + (varPUAnterior * (Val(Format(txtPorcentaje, "#0.00")) / 100)), "#,#0.00")
                .Col = 9: varPUAnterior = Val(Format(.Text, "#0.00"))
                .Col = 11: .Text = Format(varPUAnterior + (varPUAnterior * (Val(Format(txtPorcentaje, "#0.00")) / 100)), "#,#0.00")
            End If
        Next
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnActualizaPrecio_Click()
    On Error GoTo error
    
    If Val(Format(txtPrecio, "#0.00")) <= 0 Then MsgBox "Indique un precio válido", vbCritical, "Mensaje": txtPrecio.SetFocus: Exit Sub
    Dim r As Double
    
    With sprDet
        If .MaxRows <= 0 Then MsgBox "No existen datos en pantalla para actualizar.", vbCritical, "Mensaje": btnMostrar.SetFocus: Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            
            If optA Then
                .Col = 10: .Text = Format(Val(Format(txtPrecio, "#0.00")), "#,#0.00")
            ElseIf optB Then
                .Col = 11: .Text = Format(Val(Format(txtPrecio, "#0.00")), "#,#0.00")
            Else
                .Col = 10: .Text = Format(Val(Format(txtPrecio, "#0.00")), "#,#0.00")
                .Col = 11: .Text = Format(Val(Format(txtPrecio, "#0.00")), "#,#0.00")
            End If
        Next
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error
    If optPorCte Then If Trim(txtCteAgregar) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCteAgregar.SetFocus: Exit Sub
    If Trim(txtEstiloAgregar) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": txtEstiloAgregar.SetFocus: Exit Sub
    If Trim(txtCorridaAgregar) = "" Then MsgBox "Indique la corrida.", vbCritical, "Mensaje": txtCorridaAgregar.SetFocus: Exit Sub
    If Val(Format(txtPrecioA, "#0.00")) = 0 And Val(Format(txtPrecioB, "#0.00")) = 0 Then MsgBox "Inique por lo menos uno de los dos precios", vbCritical, "Mensaje": txtPrecioA.SetFocus: Exit Sub
    
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim varCliente As String
    
    sprDet.MaxRows = 0
    
    If optGeneral Then
        varCliente = "0" '" and lp.cliente = 0"
    Else
        If Trim(txtCteAgregar) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": Exit Sub
        varCliente = Val(txtCteAgregar)
    End If
    
    rs.Open "select p.cveProducto, vwp.cveCliente, vwp.Cliente,  vwp.Estilo, vwp.Corrida, vwp.Combinacion, vwp.marca, isnull(lp.PrecioA, 0) as PrecioA, isnull(lp.PrecioB, 0) as precioB " & _
        "from Productos p " & _
        "inner join vwProductos vwP on p.cveProducto = vwp.cveProducto " & _
        "left join (select * from ListaPreciosPTPorCte where cliente = " & varCliente & ") lp on p.cveProducto = lp.Producto " & _
        "where vwp.cveEstilo = " & Val(txtEstiloAgregar) & " and vwp.cveCorrida = " & Val(txtCorridaAgregar), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = varCliente
                .Col = 2: If varCliente > 0 Then .Text = lblCteAgregar Else .Text = "General"
                .Col = 3: .Text = rs!Cveproducto
                .Col = 4: .Text = rs!Estilo
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!Combinacion
                .Col = 7: .Text = rs!marca
                .Col = 8: .Text = Format(rs!precioA, "#,##0.00"): .ForeColor = vbBlue: .FontBold = True
                .Col = 9: .Text = Format(rs!precioB, "#,##0.00"): .ForeColor = vbBlue: .FontBold = True
                .Col = 10: .Text = Format(Val(Format(txtPrecioA)), "#,##0.00")
                .Col = 11: .Text = Format(Val(Format(txtPrecioB)), "#,#0.00")
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen productos para mostrar.", vbCritical, "Mensaje"
    End If
    
    txtPrecioA = ""
    txtPrecioB = ""
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub btnAgregaRen2()
    On Error GoTo error
    If optPorCte Then If Trim(txtCteAgregar) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCteAgregar.SetFocus: Exit Sub
    If Trim(txtEstiloAgregar) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": txtEstiloAgregar.SetFocus: Exit Sub
    If Trim(txtCorridaAgregar) = "" Then MsgBox "Indique la corrida.", vbCritical, "Mensaje": txtCorridaAgregar.SetFocus: Exit Sub
    'If Val(Format(txtPrecioA, "#0.00")) = 0 And Val(Format(txtPrecioB, "#0.00")) = 0 Then MsgBox "Inique por lo menos uno de los dos precios", vbCritical, "Mensaje": txtPrecioA.SetFocus: Exit Sub
    
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim varCliente As String
    
    sprDet.MaxRows = 0
    
    If optGeneral Then
        varCliente = "0" '" and lp.cliente = 0"
    Else
        If Trim(txtCteAgregar) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": Exit Sub
        varCliente = Val(txtCteAgregar)
    End If
    
    rs.Open "select p.cveProducto, vwp.cveCliente, vwp.Cliente,  vwp.Estilo, vwp.Corrida, vwp.Combinacion, vwp.marca, isnull(lp.PrecioA, 0) as PrecioA, isnull(lp.PrecioB, 0) as precioB " & _
        "from Productos p " & _
        "inner join vwProductos vwP on p.cveProducto = vwp.cveProducto " & _
        "left join (select * from ListaPreciosPTPorCte where cliente = " & varCliente & ") lp on p.cveProducto = lp.Producto " & _
        "where vwp.cveEstilo = " & Val(txtEstiloAgregar) & " and vwp.cveCorrida = " & Val(txtCorridaAgregar), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = varCliente
                .Col = 2: If varCliente > 0 Then .Text = lblCteAgregar Else .Text = "General"
                .Col = 3: .Text = rs!Cveproducto
                .Col = 4: .Text = rs!Estilo
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!Combinacion
                .Col = 7: .Text = rs!marca
                .Col = 8: .Text = Format(rs!precioA, "#,##0.00"): .ForeColor = vbBlue: .FontBold = True
                .Col = 9: .Text = Format(rs!precioB, "#,##0.00"): .ForeColor = vbBlue: .FontBold = True
                .Col = 10: .Text = Format(rs!precioA, "#,##0.00")
                .Col = 11: .Text = Format(rs!precioB, "#,##0.00")
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen productos para mostrar.", vbCritical, "Mensaje"
    End If
    
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub btnConsultaExistente_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varFiltro As String
    
    If Trim(txtEstiloAgregar) = "" Then MsgBox "Indique el estilo.", vbCritical, "Mensaje": txtEstiloAgregar.SetFocus: Exit Sub
    If Trim(txtCorridaAgregar) = "" Then MsgBox "Indique la corrida.", vbCritical, "Mensaje": txtCorridaAgregar.SetFocus: Exit Sub
    
    If optGeneral Then
        varFiltro = " where l.cliente = 0"
    Else
        If Trim(txtCteAgregar) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": Exit Sub
        
        varFiltro = " where l.cliente = " & Val(txtCteAgregar)
    End If
    
    varFiltro = varFiltro & " and vwp.cveestilo = " & Val(txtEstiloAgregar) & " And vwp.cvecorrida = " & Val(txtCorridaAgregar)
    
    sprDet.MaxRows = 0
    
    rs.Open "select l.producto, c.cvecliente, c.cliente, vwp.estilo, vwp.corrida, vwp.Combinacion, vwp.marca, l.PrecioA, l.PrecioB " & _
        "from ListaPreciosPTPorCte l " & _
        "inner join vwProductos vwp on l.Producto = vwp.cveProducto " & _
        "inner join clientes c on l.cliente = c.cveCliente" & _
        varFiltro & _
        " order by c.cliente, vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!cvecliente
                .Col = 2: .Text = rs!cliente
                .Col = 3: .Text = rs!producto
                .Col = 4: .Text = rs!Estilo
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!Combinacion
                .Col = 7: .Text = rs!marca
                .Col = 8: .Text = Format(rs!precioA, "#,##0.00")
                .Col = 9: .Text = Format(rs!precioB, "#,##0.00")
                .Col = 10: .Text = Format(rs!precioA, "#,##0.00")
                .Col = 11: .Text = Format(rs!precioB, "#,##0.00")
                
                rs.MoveNext
            Loop
            
            ColoreaGrid
        End With
    Else
        'MsgBox "No existen datos para mostrar", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    'busca si es usuario autorizado
    Dim rsUs As ADODB.Recordset
    Set rsUs = New ADODB.Recordset
    rsUs.Open "Select modificaprecio from usuarios where cveusuario= " & varUsuario & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rsUs!modificaprecio <> 1 Then
        MsgBox "Usuario NO autorizado para modificar y agregar precios", vbCritical, "VERIFIQUE"
        rsUs.Close
        Exit Sub
    End If
    rsUs.Close
    If sprDet.MaxRows = 0 Then MsgBox "No existen datos para actualizar.", vbExclamation, "Mensaje":  Exit Sub
    
    If MsgBox("¿ Desea actualizar la lista de precios ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
    
    Dim varCte As Double
    Dim varProd As Double
    Dim varPUA As Double
    Dim varPUB As Double
    Dim r As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    With sprDet
        de.cn.BeginTrans
        
        For r = 1 To .MaxRows
            .Row = r
            
            .Col = 1: varCte = Val(.Text)
            .Col = 3: varProd = Val(.Text)
            .Col = 10: varPUA = Val(Format(.Text, "#0.00"))
            .Col = 11: varPUB = Val(Format(.Text, "#0.00"))
            
            If rs.State = 1 Then rs.Close
            rs.Open "select * from ListaPreciosPTPorCte where cliente = " & varCte & " and producto = " & varProd, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                de.cn.Execute "update ListaPreciosPTPorCte set precioa = " & varPUA & ", preciob = " & varPUB & ", usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "', modulomod = 'Lista de Precios' where cliente = " & varCte & " and producto = " & varProd
            Else
                de.cn.Execute "insert ListaPreciosPTPorCte values(" & varCte & ", " & varProd & ", " & varPUA & ", " & varPUB & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101', 'Lista de precios', 'Lista de precios')"
            End If
        Next
        de.cn.CommitTrans
        MsgBox "Datos actualizados correctamente", vbInformation, "Mensaje"
        txtPrecioA = ""
        txtPrecioB = ""
        btnConsultaExistente_Click
    End With
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varFiltro As String
    
    If optSoloUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    If optUnEstilo Then If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    If optUnaCorrida Then If Trim(txtCorrida) = "" Then MsgBox "Indique la corrida", vbCritical, "Mensaje": txtCorrida.SetFocus: Exit Sub
    If optUnaComb Then If Trim(txtComb) = "" Then MsgBox "Indique la combinacion", vbCritical, "Mensaje": txtComb.SetFocus: Exit Sub
    If optUnaMarca Then If Trim(txtMarca) = "" Then MsgBox "Indique la marca", vbCritical, "Mensaje": txtMarca.SetFocus: Exit Sub
    
    
    If optSoloUnCte Then varFiltro = " where l.cliente = " & Val(txtCliente)
    If optUnEstilo Then If Trim(varFiltro) = "" Then varFiltro = " where vwp.cveestilo = " & Val(txtEstilo) Else varFiltro = varFiltro & " and vwp.cveestilo = " & Val(txtEstilo)
    If optUnaCorrida Then If Trim(varFiltro) = "" Then varFiltro = " where vwp.cvecorrida = " & Val(txtCorrida) Else varFiltro = varFiltro & " and vwp.cvecorrida = " & Val(txtCorrida)
    If optUnaComb Then If Trim(varFiltro) = "" Then varFiltro = " where vwp.cvecombinacion = " & Val(txtComb) Else varFiltro = varFiltro & " and vwp.cvecombinacion = " & Val(txtComb)
    If optUnaMarca Then If Trim(varFiltro) = "" Then varFiltro = " where vwp.cvemarca = " & Val(txtMarca) Else varFiltro = varFiltro & " and vwp.cvemarca = " & Val(txtMarca)
    
    sprDet.MaxRows = 0
   If optPantalla Then
    rs.Open "select l.producto, c.cvecliente, c.cliente, vwp.estilo, vwp.corrida, vwp.Combinacion, vwp.marca, l.PrecioA, l.PrecioB " & _
        "from ListaPreciosPTPorCte l " & _
        "inner join vwProductos vwp on l.Producto = vwp.cveProducto " & _
        "inner join clientes c on l.cliente = c.cveCliente" & _
        varFiltro & _
        " order by c.cliente, vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!cvecliente
                .Col = 2: .Text = rs!cliente
                .Col = 3: .Text = rs!producto
                .Col = 4: .Text = rs!Estilo
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!Combinacion
                .Col = 7: .Text = rs!marca
                .Col = 8: .Text = Format(rs!precioA, "#,##0.00")
                .Col = 9: .Text = Format(rs!precioB, "#,##0.00")
                .Col = 10: .Text = Format(rs!precioA, "#,##0.00")
                .Col = 11: .Text = Format(rs!precioB, "#,##0.00")
                
                rs.MoveNext
            Loop
            
            ColoreaGrid
        End With
    Else
        MsgBox "No existen datos para mostrar", vbCritical, "Mensaje"
    End If
    End If
    
    
    If optImpresora Then
    arLisPreciosxCli.DataControl1.ConnectionString = de.cn.ConnectionString
    arLisPreciosxCli.DataControl1.Source = "select l.producto, c.cvecliente, c.cliente, vwp.estilo, vwp.corrida, vwp.Combinacion, vwp.marca, l.PrecioA, l.PrecioB " & _
        "from ListaPreciosPTPorCte l " & _
        "inner join vwProductos vwp on l.Producto = vwp.cveProducto " & _
        "inner join clientes c on l.cliente = c.cveCliente" & _
        varFiltro & _
        " order by c.cliente, vwp.estilo, vwp.corrida, vwp.combinacion "
        
    arLisPreciosxCli.Show
        
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Check1_Click()
If Check1.Value = 1 Then
    Frame9.Visible = True
    Frame6.Visible = True
Else
    Frame9.Visible = False
    Frame6.Visible = False
End If
End Sub

Private Sub Form_Load()
    sprDet.MaxRows = 0
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    'sprDet.Height = Me.Height - 5300
    'sprDet.Width = Me.Width - 800

End Sub

Private Sub optGeneral_Click()
    lblEtiqCte.Visible = False
    txtCteAgregar.Visible = False
    lblCteAgregar.Visible = False
End Sub

Private Sub optPorCte_Click()
    lblEtiqCte.Visible = True
    txtCteAgregar.Visible = True
    lblCteAgregar.Visible = True
    txtCteAgregar = ""
    'txtCteAgregar.SetFocus
End Sub

Private Sub optSoloUnCte_Click()
    txtCliente.Visible = True
    txtCliente = ""
    lblCliente.Visible = True
    
    sprDet.MaxRows = 0
    txtCliente.SetFocus
End Sub

Private Sub optTodasComb_Click()
    txtComb.Visible = False
    lblComb.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodasCorridas_Click()
    txtCorrida.Visible = False
    lblCorrida.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodasMarcas_Click()
    txtMarca.Visible = False
    lblMarca.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub OptTodosEstilos_Click()
    txtEstilo.Visible = False
    lblEstilo.Visible = False
    sprDet.MaxRows = 0
End Sub

Private Sub optUnaComb_Click()
    txtComb.Visible = True
    lblComb.Visible = True
    sprDet.MaxRows = 0
    txtComb.SetFocus
End Sub

Private Sub optUnaCorrida_Click()
    txtCorrida.Visible = True
    lblCorrida.Visible = True
    sprDet.MaxRows = 0
    txtCorrida.SetFocus
End Sub

Private Sub optUnaMarca_Click()
    txtMarca.Visible = True
    lblMarca.Visible = True
    sprDet.MaxRows = 0
    txtMarca.SetFocus
End Sub

Private Sub optUnEstilo_Click()
    txtEstilo.Visible = True
    lblEstilo.Visible = True
    sprDet.MaxRows = 0
    txtEstilo.SetFocus
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)
sprDet.MaxRows = 0
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If

        txtCliente_Validate True
        If Trim(txtCliente) <> "" Then btnMostrar.SetFocus
        Exit Sub
    End If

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
        MsgBox "No existe cliente con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Change()
    lblComb = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtComb_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtComb) = "" Then
            varAyudaCatalogo = "Combinaciones"
            frmAyudaCatalogos.Show 1
            txtComb = varcveAyuda
        End If

        txtComb_Validate True
        If Trim(txtComb) <> "" Then btnMostrar.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtComb) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from combinaciones where cvecombinacion = " & Val(txtComb), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtComb = rs!cvecombinacion
        lblComb = rs!Combinacion
    Else
        MsgBox "No existe combinación con la clave indicada", vbCritical, "Mansaje"
        txtComb = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Change()
    lblCorrida = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If

        txtCorrida_Validate True
        If Trim(txtCorrida) <> "" Then btnMostrar.SetFocus
        Exit Sub
    End If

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
    Else
        MsgBox "No existe corrida con la calve indicada", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub txtCorridaAgregar_Change()
    lblCorridaAgregar = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtCorridaAgregar_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCorridaAgregar) = "" Then
            varAyudaCatalogo = "Corridas"
            frmAyudaCatalogos.Show 1
            txtCorridaAgregar = varcveAyuda
        End If

        txtCorridaAgregar_Validate True
        If Trim(txtCorridaAgregar) <> "" Then txtPrecioA.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub txtCorridaAgregar_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtCorridaAgregar) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from corridas where cvecorrida = " & Val(txtCorridaAgregar), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorridaAgregar = rs!cvecorrida
        lblCorridaAgregar = rs!Corrida
        'btnConsultaExistente_Click
        btnAgregaRen2
    Else
        MsgBox "No existe corrida con la calve indicada", vbCritical, "Mensaje"
        txtCorridaAgregar = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCteAgregar_Change()
    lblCteAgregar = ""
    sprDet.MaxRows = 0
End Sub

Public Sub txtCteAgregar_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCteAgregar) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCteAgregar = varcveAyuda
        End If
        
        txtCteAgregar_Validate True
        If Trim(txtCteAgregar) <> "" Then txtEstiloAgregar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub txtCteAgregar_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtCteAgregar) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCteAgregar), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCteAgregar = rs!cvecliente
        lblCteAgregar = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada", vbCritical, "Mensaje"
        txtCteAgregar = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
    lblEstilo = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If

        txtEstilo_Validate True
        If Trim(txtEstilo) <> "" Then btnMostrar.SetFocus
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
    Else
        MsgBox "No existe estilo con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstiloAgregar_Change()
    lblEstiloAgregar = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtEstiloAgregar_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEstiloAgregar) = "" Then
            varAyudaCatalogo = "Estilos"
            frmAyudaCatalogos.Show 1
            txtEstiloAgregar = varcveAyuda
        End If

        txtEstiloAgregar_Validate True
        If Trim(txtEstiloAgregar) <> "" Then txtCorridaAgregar.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub txtEstiloAgregar_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtEstiloAgregar) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstiloAgregar), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstiloAgregar = rs!cveestilo
        lblEstiloAgregar = rs!Estilo
    Else
        MsgBox "No existe estilo con la clave indicada", vbCritical, "Mensaje"
        txtEstiloAgregar = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Change()
    lblMarca = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtMarca_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMarca) = "" Then
            varAyudaCatalogo = "Marcas"
            frmAyudaCatalogos.Show 1
            txtMarca = varcveAyuda
        End If

        txtMarca_Validate True
        If Trim(txtMarca) <> "" Then btnMostrar.SetFocus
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
    
    rs.Open "Select * from marcas where cvemarca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMarca = rs!cvemarca
        lblMarca = rs!marca
    Else
        MsgBox "No existe marca con la clave indicada", vbCritical, "Mensaje"
        txtMarca = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPorcentaje_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnActualizaPorcentaje.SetFocus: Exit Sub
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPorcentaje, KeyAscii
End Sub

Private Sub txtPrecio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnActualizaPrecio.SetFocus: Exit Sub
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPrecio, KeyAscii
End Sub

Private Sub txtPrecioA_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPrecioB.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPrecioA, KeyAscii
End Sub

Private Sub txtPrecioB_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPrecioB, KeyAscii
End Sub

Private Sub txtSumaCantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnActualizaCantidad.SetFocus: Exit Sub
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtSumaCantidad, KeyAscii
End Sub
