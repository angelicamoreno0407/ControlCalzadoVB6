VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmContraREcibos 
   BackColor       =   &H00BF6624&
   Caption         =   "Generación y Aplicacion de ContraRecibos"
   ClientHeight    =   11805
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   13920
   LinkTopic       =   "Form1"
   ScaleHeight     =   11805
   ScaleWidth      =   13920
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtRazonSocial 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1500
      TabIndex        =   1
      Top             =   450
      Width           =   960
   End
   Begin VB.TextBox txtProveedor 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1275
      TabIndex        =   0
      Top             =   75
      Width           =   960
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   10215
      Left            =   150
      TabIndex        =   4
      Top             =   1125
      Width           =   13065
      _ExtentX        =   23045
      _ExtentY        =   18018
      _Version        =   393216
      TabHeight       =   520
      TabCaption(0)   =   "Generar Contrarecibo"
      TabPicture(0)   =   "frmContraREcibos.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label3"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblSuma"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label2"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label6"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "sprDocs"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "dtpFecPago"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "cmdGraba"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "txtObservaciones"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "btnNuevo"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).ControlCount=   9
      TabCaption(1)   =   "Aplicación de contrarecibos"
      TabPicture(1)   =   "frmContraREcibos.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label10"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "Line4"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "Line5"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "lblTotalSeleccion"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "Label12"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "sprDetalles"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "dtpfc"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "btnAplicar"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "Frame1"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "sprContra"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "btnBuscar"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "btnAgregaRen"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).ControlCount=   12
      TabCaption(2)   =   "Consulta y Reimpresion"
      TabPicture(2)   =   "frmContraREcibos.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "btnConsuta"
      Tab(2).Control(1)=   "cmdBorra"
      Tab(2).Control(2)=   "btnImprime"
      Tab(2).Control(3)=   "txtFolio"
      Tab(2).Control(4)=   "sprCR"
      Tab(2).Control(5)=   "dtpfcc"
      Tab(2).Control(6)=   "Label8"
      Tab(2).Control(7)=   "lblreferencia"
      Tab(2).Control(8)=   "lblEstatus"
      Tab(2).Control(9)=   "lblTotal2"
      Tab(2).Control(10)=   "Label9"
      Tab(2).Control(11)=   "lblIndica"
      Tab(2).Control(12)=   "Label7"
      Tab(2).ControlCount=   13
      Begin VB.CommandButton btnConsuta 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Reporte"
         CausesValidation=   0   'False
         Height          =   850
         Left            =   -72000
         Picture         =   "frmContraREcibos.frx":0054
         Style           =   1  'Graphical
         TabIndex        =   32
         ToolTipText     =   "Imprimir"
         Top             =   525
         Width           =   700
      End
      Begin VB.CommandButton cmdBorra 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Cancelar"
         Height          =   850
         Left            =   -74475
         Picture         =   "frmContraREcibos.frx":122A
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   525
         Width           =   700
      End
      Begin VB.CommandButton btnImprime 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Imprimir"
         Height          =   850
         Left            =   -73755
         Picture         =   "frmContraREcibos.frx":16B3
         Style           =   1  'Graphical
         TabIndex        =   30
         ToolTipText     =   "Imprimir"
         Top             =   525
         Width           =   700
      End
      Begin VB.TextBox txtFolio 
         Height          =   300
         Left            =   -63720
         MaxLength       =   7
         TabIndex        =   27
         Top             =   675
         Width           =   1305
      End
      Begin VB.CommandButton btnAgregaRen 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Enviar  Selección>>"
         Height          =   1035
         Left            =   -64425
         Picture         =   "frmContraREcibos.frx":1B31
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   4650
         Width           =   1725
      End
      Begin VB.CommandButton btnBuscar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Buscar y deshacer Movimientos"
         CausesValidation=   0   'False
         Height          =   1035
         Left            =   -74625
         Picture         =   "frmContraREcibos.frx":2341
         Style           =   1  'Graphical
         TabIndex        =   25
         Top             =   2250
         Width           =   2265
      End
      Begin FPSpreadADO.fpSpread sprContra 
         Height          =   2265
         Left            =   -74850
         TabIndex        =   24
         Top             =   3375
         Width           =   9165
         _Version        =   524288
         _ExtentX        =   16166
         _ExtentY        =   3995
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
         SpreadDesigner  =   "frmContraREcibos.frx":279E
      End
      Begin VB.CommandButton btnNuevo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Nuevo"
         Height          =   855
         Left            =   225
         Picture         =   "frmContraREcibos.frx":2D28
         Style           =   1  'Graphical
         TabIndex        =   23
         Top             =   675
         Width           =   735
      End
      Begin VB.TextBox txtObservaciones 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1395
         MaxLength       =   30
         TabIndex        =   2
         Top             =   1725
         Width           =   8070
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H8000000D&
         Caption         =   "Datos de Abono"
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
         Height          =   1125
         Left            =   -69000
         TabIndex        =   8
         Top             =   1050
         Width           =   6435
         Begin VB.ComboBox cmbConceptos 
            BackColor       =   &H00FFFFFF&
            Height          =   315
            Left            =   1005
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   285
            Width           =   4965
         End
         Begin VB.TextBox txtRef_Pag 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Left            =   1155
            TabIndex        =   9
            Top             =   750
            Width           =   4845
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "Concepto:"
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   105
            TabIndex        =   12
            Top             =   315
            Width           =   765
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "Referencia:"
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   180
            TabIndex        =   11
            Top             =   750
            Width           =   840
         End
      End
      Begin VB.CommandButton btnAplicar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Aplicar"
         Height          =   850
         Left            =   -74700
         Picture         =   "frmContraREcibos.frx":35F2
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   450
         Width           =   700
      End
      Begin VB.CommandButton cmdGraba 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Guardar"
         CausesValidation=   0   'False
         Height          =   850
         Left            =   1020
         Picture         =   "frmContraREcibos.frx":42B4
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   675
         Width           =   700
      End
      Begin MSComCtl2.DTPicker dtpFecPago 
         Height          =   300
         Left            =   10560
         TabIndex        =   6
         Top             =   525
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   529
         _Version        =   393216
         Format          =   67239937
         CurrentDate     =   41817
      End
      Begin FPSpreadADO.fpSpread sprDocs 
         Height          =   4995
         Left            =   150
         TabIndex        =   3
         Top             =   2475
         Width           =   12030
         _Version        =   524288
         _ExtentX        =   21220
         _ExtentY        =   8811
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
         SpreadDesigner  =   "frmContraREcibos.frx":489F
      End
      Begin MSComCtl2.DTPicker dtpfc 
         Height          =   300
         Left            =   -73740
         TabIndex        =   16
         Top             =   1575
         Visible         =   0   'False
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   529
         _Version        =   393216
         Format          =   67239937
         CurrentDate     =   41817
      End
      Begin FPSpreadADO.fpSpread sprCR 
         Height          =   3570
         Left            =   -74400
         TabIndex        =   33
         Top             =   2700
         Width           =   12030
         _Version        =   524288
         _ExtentX        =   21220
         _ExtentY        =   6297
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
         SpreadDesigner  =   "frmContraREcibos.frx":4E30
      End
      Begin FPSpreadADO.fpSpread sprDetalles 
         Height          =   3570
         Left            =   -74550
         TabIndex        =   36
         Top             =   5925
         Width           =   12030
         _Version        =   524288
         _ExtentX        =   21220
         _ExtentY        =   6297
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
         SpreadDesigner  =   "frmContraREcibos.frx":5357
      End
      Begin MSComCtl2.DTPicker dtpfcc 
         Height          =   300
         Left            =   -73515
         TabIndex        =   41
         Top             =   1800
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   529
         _Version        =   393216
         Enabled         =   0   'False
         Format          =   67239937
         CurrentDate     =   41817
      End
      Begin VB.Label Label8 
         Caption         =   "Fecha:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -74400
         TabIndex        =   42
         Top             =   1800
         Width           =   885
      End
      Begin VB.Label lblreferencia 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   255
         Left            =   -74400
         TabIndex        =   40
         Top             =   2325
         Width           =   11880
      End
      Begin VB.Label lblEstatus 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C000&
         Height          =   255
         Left            =   -68700
         TabIndex        =   39
         Top             =   1050
         Width           =   1605
      End
      Begin VB.Label Label12 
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
         Height          =   255
         Left            =   -65475
         TabIndex        =   38
         Top             =   9600
         Width           =   660
      End
      Begin VB.Label lblTotalSeleccion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -64710
         TabIndex        =   37
         Top             =   9600
         Width           =   2175
      End
      Begin VB.Label lblTotal2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -64560
         TabIndex        =   35
         Top             =   6525
         Width           =   2175
      End
      Begin VB.Label Label9 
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
         Height          =   255
         Left            =   -65325
         TabIndex        =   34
         Top             =   6525
         Width           =   660
      End
      Begin VB.Label lblIndica 
         Alignment       =   2  'Center
         BackColor       =   &H80000005&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -68700
         TabIndex        =   29
         Top             =   675
         Width           =   1605
      End
      Begin VB.Label Label7 
         Caption         =   "Folio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -64350
         TabIndex        =   28
         Top             =   690
         Width           =   540
      End
      Begin VB.Line Line5 
         X1              =   -74775
         X2              =   -74550
         Y1              =   6225
         Y2              =   6225
      End
      Begin VB.Line Line4 
         X1              =   -74775
         X2              =   -74775
         Y1              =   5625
         Y2              =   6225
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones:"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   225
         TabIndex        =   18
         Top             =   1755
         Width           =   1140
      End
      Begin VB.Label Label10 
         Caption         =   "Fecha:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -74625
         TabIndex        =   17
         Top             =   1575
         Visible         =   0   'False
         Width           =   885
      End
      Begin VB.Label Label2 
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
         Height          =   255
         Left            =   9300
         TabIndex        =   15
         Top             =   7665
         Width           =   660
      End
      Begin VB.Label lblSuma 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFC0C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   9990
         TabIndex        =   14
         Top             =   7650
         Width           =   2175
      End
      Begin VB.Label Label3 
         Caption         =   "Pagar el :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   9675
         TabIndex        =   13
         Top             =   525
         Width           =   885
      End
   End
   Begin VB.Line Line3 
      BorderColor     =   &H00FFFFFF&
      X1              =   12750
      X2              =   12750
      Y1              =   0
      Y2              =   900
   End
   Begin VB.Line Line2 
      BorderColor     =   &H00FFFFFF&
      X1              =   150
      X2              =   12750
      Y1              =   900
      Y2              =   900
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   150
      X2              =   150
      Y1              =   0
      Y2              =   900
   End
   Begin VB.Label lblRazonSocial 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2550
      TabIndex        =   22
      Top             =   525
      Width           =   5280
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Razón social:"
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
      Left            =   300
      TabIndex        =   21
      Top             =   510
      Width           =   1200
   End
   Begin VB.Label Label11 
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
      Height          =   195
      Left            =   300
      TabIndex        =   20
      Top             =   135
      Width           =   975
   End
   Begin VB.Label lblProveedor 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2325
      TabIndex        =   19
      Top             =   150
      Width           =   5505
   End
End
Attribute VB_Name = "frmContraREcibos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAgregaRen_Click()
sprContra.Enabled = False
MuestraFolios

End Sub

Private Sub btnAplicar_Click()
    Dim r, x As Integer
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Dim varTrans As Boolean
    Dim varFolPag, varFolDet, varImporte, varAbono As Double
    Dim varRef, varFecha, varProv As String
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varFiltro
    varFiltro = "(0"
    
    For r = 1 To sprContra.MaxRows
        sprContra.Row = r
        sprContra.Col = 5
        If sprContra.Value = 1 Then
            sprContra.Col = 1
            varFiltro = varFiltro + "," + sprContra.Text
        End If
    Next r
    varFiltro = varFiltro + ")"
    If varFiltro = "(0)" Then
        MsgBox "No selecciono ningún contrarecibo"
        
        Exit Sub
    End If
    
    
    
    
    
    
    
    rs.Open "select * from usuarios where  cveusuario = " & varUsuario & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!aplicacontrarecibo = 0 Then
            MsgBox "Usuario sin permisos para cancelar, aplicar pagos y contrarecibos", vbCritical: Exit Sub
        End If
    End If
    
    On Error GoTo error
    
    varTrans = False
    
    With sprDetalles
        ' valido los folios de pagos
        If .MaxRows < 1 Then MsgBox "No hay documentos para afectar", vbCritical, "Mensaje": Exit Sub
        
        'If Trim(txtFolio) = "" Then MsgBox "Indique Contra-Recibo", vbCritical, "Mensaje": Exit Sub
        
        rsBus.Open "select distinct folio,estatus from enccontrarecibos where folio in " & varFiltro & "", de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            For r = 1 To rsBus.RecordCount
                If rsBus!Estatus <> 0 Then MsgBox "Contra-Recibo num. " & rsBus!folio & " estatus diferente a activo", vbCritical, "Mensaje": Exit Sub
                rsBus.MoveNext
            Next r
        Else
            MsgBox "No se localiza Contra-Recibo con esos folios folio", vbCritical, "Mensaje"
            Exit Sub
        End If
        
        If MsgBox("Confirme que desea aplicar los contrarecibos Seleccionados? ", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C IO N !!") = vbNo Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 1
            
            ' busco el folio en pagos para confirmar que si exista y despues hacer algunas validaciones
            If rsBus.State = 1 Then rsBus.Close
            rsBus.Open "select * from cargosprov where foliocargo = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
            If rsBus.RecordCount > 0 Then
                ' verifico que el folio tenga todavía el saldo que tenía cuando se hizo el contrarecibo
                .Col = 4
                If rsBus!saldo <> Val(Format(.Text, "#0.00")) Then
                    MsgBox "El folio " & rsBus!foliocargo & " ha cambiado su saldo desde que se generó el Contra-Recibo. " & vbCr & "               Debe  cancelar este Contra-Recibo y generar otro" & vbCr & "                      Proceso cancelado", vbCritical, "Mensaje"
                    Exit Sub
                End If
            Else
                MsgBox "No se localiza el folio " & Val(.Text) & " en los pagos. Proceso cancelado", vbCritical, "Mensaje"
                Exit Sub
            End If
        Next
        '   FIN DE VALIDACIONES
        
        If MsgBox("Se aplicará el abono con la cuenta  " & UCase(cmbConceptos.Text) & ". ¿ Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I Ó N !!") = vbNo Then Exit Sub
        
        ' busco el proveedor
        If rsBus.State = 1 Then rsBus.Close
'        rsBus.Open "select distinct p.prov_pag " & _
'            "from pagos p " & _
'            "inner join detcontrarecibos dc on p.fol_pag = dc.folio_pag " & _
'            "where dc.folio = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
'        If rsBus.RecordCount <> 1 Then MsgBox "Error al localizar el proveedor al que pertenecen los documentos", vbCritical, "Mensaje": Exit Sub
        varProv = txtProveedor
        varRS = txtRazonSocial
        
        '   guardo los registros y afecto pagos
        de.cn.BeginTrans
        varTrans = True
        
        '.Col = 1: varprov = Trim(.Text)
        .Col = 4
        
        ' busco el folio que sigue en pagos
        If rsBus.State = 1 Then rsBus.Close
        rsBus.Open "select max(folioabono) as FolioPag from abonosprov ", de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            If Not IsNull(rsBus!foliopag) Then
                varFolPag = rsBus!foliopag + 1
            Else
                varFolPag = 1
            End If
        Else
            varFolPag = 1
        End If
        
        ' genero la referencia
        For r = 1 To .MaxRows
            .Row = r
            .Col = 3
            If Trim(varRef) = "" Then varRef = Trim(.Text) Else varRef = varRef & " " & .Text
        Next
        varRef = varRef + "- " + txtRef_Pag
        'de.cn.Execute "Insert into PAGOS Values (" & varFolPag & ",'" & varprov & "', " & cmbConceptos.ItemData(cmbConceptos.ListIndex) & ",'" & varRef & "','" & FechaServidor & "'," & Format(lblSuma, "#0.00") & "," & Format(lblSuma, "#0.00") & ",'Aplicación de Contra Recibo " & txtFolio & "'," & Month(FechaNormalServidor) & ", " & txtFolio & ")"
        de.cn.Execute "insert AbonosProv values(" & varFolPag & ",  " & cmbConceptos.ItemData(cmbConceptos.ListIndex) & " , '" & varRef & "', " & Val(Format(lblTotalSeleccion, "#0.00")) & ", 'Aplicacion de Contrarecibo', '" & FechaServidor & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        ' Si es Pago Graba Detalles

        .Col = 1
        varImporte = Val(Format(lblTotalSeleccion, "#0.00"))
        For x = 1 To .MaxRows
           .Row = x
           .Col = 1: varFolDet = .Text
           .Col = 3: varRef = .Text
           .Col = 4: varAbono = .Text
           .Col = 5: varFecha = .Text
           
           'de.cn.Execute "Insert into PAGOSdet Values (" & varFolPag & "," & varFolDet & ", '" & varRef & "','" & DateValue(varFecha) & "'," & varImporte & "," & Format(varAbono, "#0.00") & ")"
           de.cn.Execute "Insert into abonosprovdet Values (" & varFolPag & "," & varFolDet & "," & Format(varAbono, "#0.00") & " ," & Format(varAbono, "#0.00") & ",0)"
           
           
           ' afecta saldos de los proveedores
           'de.cn.Execute "update pagos set sal_pag = sal_pag - " & varAbono & " where fol_pag = " & varFolDet
           de.cn.Execute "update cargosprov set saldo = saldo - " & varAbono & " where foliocargo = " & varFolDet
        Next x
        
        '   cambio el estatus al contrarecibo paradejarlo como aplicado
        de.cn.Execute "update enccontrarecibos set estatus = 1, usuarioaplica = '" & strUser & "', fechaaplicado = '" & FechaYHoraServidor & "',referencia='" & txtRef_Pag & "' where folio in " & varFiltro
        de.cn.CommitTrans
        MsgBox "Abono aplicados con éxito", vbInformation, "Mensaje"
        btnBuscar_Click
        
        varTrans = False
        
    End With
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnBuscar_Click()
Dim rsC As ADODB.Recordset
Set rsC = New ADODB.Recordset
lblTotalSeleccion = "0.00"
sprDetalles.MaxRows = 0
If Trim(txtProveedor) = "" Or Trim(txtRazonSocial) = "" Then
    MsgBox "Seleccione Proveedor y razon social valida", vbCritical, "CCalzado"
    Exit Sub
End If

rsC.Open "Select folio,estatus,fechaapagar,sum(saldo) as Monto,fechagenera  from vwcontrarecibos where estatus=0 and cveprov=" & txtProveedor & " and cvers= " & txtRazonSocial & " group by folio,estatus,fechaapagar,fechagenera  order by folio", de.cn, adOpenKeyset, adLockReadOnly

sprContra.Enabled = True
sprContra.MaxRows = 0
If rsC.RecordCount > 0 Then
   sprContra.MaxRows = rsC.RecordCount
   Dim x
   For x = 1 To rsC.RecordCount
    sprContra.Row = x
    sprContra.Col = 1
    sprContra.Text = rsC!folio
    sprContra.Col = 2
    sprContra.Text = rsC!fechaapagar
    sprContra.Col = 3
    sprContra.Text = Format(rsC!monto, "###,###.00")
    sprContra.Col = 4
    sprContra.Text = rsC!fechagenera
    rsC.MoveNext
   Next x
    
Else
    MsgBox "El proveedor no tiene contrarecibos Activos ", vbInformation, "CCalzado"
    Exit Sub
End If


End Sub

Private Sub btnConsuta_Click()
frmRepcontrarecibos.Show
End Sub

Private Sub btnImprime_Click()
 Dim rsBus As ADODB.Recordset
    Dim rsBusProv As ADODB.Recordset
    
    
    Set rsBus = New ADODB.Recordset
    Set rsBusProv = New ADODB.Recordset
    
    Dim varTrans As Boolean
    Dim r As Integer
    
    On Error GoTo error
    
    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": Exit Sub
    If sprCR.MaxRows = 0 Then MsgBox "No hay detalles del contrarecibo", vbCritical, "Mensaje": Exit Sub
    With arContraRecibo
        de.cn.BeginTrans
        varTrans = True
        
        de.cn.Execute "delete tmpcontrarecibo"
        de.cn.Execute "insert into tmpcontrarecibo select distinct dc.folio, vc.foliokardexmp, p.foliocargo as fol_pag, p.referencia + '  ' + convert(varchar(10), p.Fecha, 103) as ref_pag, dc.saldo, p.Fecha " & _
            "from detcontrarecibos dc " & _
            "inner join cargosprov p on dc.folio_pag =p.foliocargo " & _
            "inner join vwcontrarecibos vc on dc.folio=vc.folio and dc.Folio_Pag=vc.Folio_Pag " & _
            "where dc.folio = " & Val(txtFolio) & _
            " order by p.fecha "
        
        
        rsBus.Open "select * from tmpcontrarecibo", de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            For r = rsBus.RecordCount To 9
                de.cn.Execute "insert into tmpcontrarecibo values(0,0, '', '', 0, '21000101')"
            Next
        Else
            MsgBox "No hay detalle para mostrar en Contra-Recibo", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select * from tmpcontrarecibo order by fecha"
        
        If rsBus.State = 1 Then rsBus.Close
        rsBus.Open "select * from enccontrarecibos where folio = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            .txtFechaGen = Format(rsBus!fechagenera, "dd/mm/yyyy")
            .txtFechaPago = Format(rsBus!fechaapagar, "dd/mm/yyyy")
            .txtFechaGen2 = Format(rsBus!fechagenera, "dd/mm/yyyy")
            .txtFechaPago2 = Format(rsBus!fechaapagar, "dd/mm/yyyy")
        End If
        
        rsBus.Close
        rsBus.Open "select * from vwContrarecibos " & _
            "Where Folio = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            .lblProveedor = Str(rsBus!cveProv) + "-" + rsBus!RazonSocial
            .lblProveedor2 = Str(rsBus!cveProv) + "-" + rsBus!RazonSocial
        End If
        
        de.cn.CommitTrans
        varTrans = False
        
        .PageSettings.LeftMargin = 400
        .PageSettings.RightMargin = 200
        .PageSettings.TopMargin = 400
        .PageSettings.BottomMargin = 200
        
        .Show
    End With
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    sprDocs.MaxRows = 0
    sprCR.MaxRows = 0
    lblIndica = ""
    lblEstatus = ""
    txtFolio = ""
    lblTotal2 = "0.00"
    'lblConcepto.Visible = False
    cmbConceptos.Visible = False
    dtpFecPago.Value = Date + 7
End Sub

Private Sub cmdBorra_Click()
 On Error GoTo error
    
    Dim rsBus As ADODB.Recordset
    Dim rsBusDet As ADODB.Recordset
    Dim varTrans As Boolean
    
    Set rsBus = New ADODB.Recordset
    Set rsBusDet = New ADODB.Recordset
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rc
    
    rc = MsgBox("Esta seguro de Cancelar ContraRecibo?? ", vbYesNo, "CCalzado")
    If rc = vbNo Then Exit Sub
    
    
    rs.Open "select * from usuarios where  cveusuario = " & varUsuario & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!aplicacontrarecibo = 0 Then
            MsgBox "Usuario sin permisos para cancelar, aplicar pagos y contrarecibos", vbCritical: Exit Sub
        End If
    End If
    
    varTrans = False
    If sprCR.MaxRows = 0 Then MsgBox "No hay detalles del contrarecibo", vbCritical, "Mensaje": Exit Sub
    
    If lblIndica.Caption <> "Consulta" Then MsgBox "No se encuentra en modo de consulta. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    If Trim(txtFolio) = "" Then MsgBox "Indique el folio a cancelar", vbCritical, "Mensaje": Exit Sub
    
    rsBus.Open "select * from enccontrarecibos where folio = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    If rsBus.RecordCount > 0 Then
        If rsBus!Estatus <> 0 Then MsgBox "Folio con estatus diferente a activo. No se permite su cacelación", vbCritical, "Mensaje": Exit Sub
        
        de.cn.BeginTrans
        varTrans = True
        de.cn.Execute "update enccontrarecibos set estatus = 2, usuariocancela = '" & strUser & "', fechacancelado = '" & FechaYHoraServidor & "' where folio = " & Val(txtFolio)
        ' busco el detalle del contrarecibo para saber que folios tengo que dejar con contrarecibo = 0
        
        
        de.cn.CommitTrans
        varTrans = False
        MsgBox "Folio cancelado con éxito", vbInformation, "Mensaje"
        txtFolio_Validate True
    Else
        MsgBox "Folio no localizado", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdGraba_Click()
Dim rsBus, rsBusDoc As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Set rsBusDoc = New ADODB.Recordset
    Dim varFol_Pag As Double
    Dim varSaldo As Double
    
    Dim r As Integer
    Dim VarDetalle As Boolean
    Dim varFolio As Double
    Dim varContador As Integer
    
    VarDetalle = False
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from usuarios where  cveusuario = " & varUsuario & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!gencontrarecibo = 0 Then
            MsgBox "Usuario sin permisos para generar contrarecibos", vbCritical: Exit Sub
        End If
    End If
    
   ' If lblIndica <> "Nuevo" Then MsgBox "No se permite modificar un Contra-Recibo", vbCritical, "Mensaje": Exit Sub
    
    ' analizar bien como se va a manejar esto de las devoluciones
'    rsBus.Open "select * from devolucionesaprov where estatus = 0", De.cn, adOpenKeyset, adLockReadOnly
'    If rsBus.RecordCount > 0 Then MsgBox "Hay devoluciones pendientes de aplicar en pagos. No se permite generar contrarecibos", vbCritical, "Mensaje": Exit Sub
'    rsBus.Close
    
    If MsgBox("Confirme que la fecha a pagar es el día : " & dtpFecPago.Value, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C o n f i r m a c i ó n !!") = vbNo Then Exit Sub
    
    With sprDocs
        If .MaxRows < 1 Then MsgBox "No hay documentos para generar Contra-Recibo", vbCritical, "Mensaje": Exit Sub
        
        ' verifico que no se permitan mas de 10 documentos por contra recibo
        varContador = 0
        For r = 1 To .MaxRows
            .Row = r
            .Col = 6
            If .TypeButtonText = "No Seleccionar" Then
                varContador = varContador + 1
            End If
        Next
        If varContador > 10 Then MsgBox "Documento saturado. Seleccione hasta un máximo de 10 facturas", vbCritical, "Mensaje": Exit Sub
        
        de.cn.BeginTrans
        
        rsBus.Open "select max(folio) as FolioC from enccontrarecibos", de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            If Not IsNull(rsBus!folioc) Then
                varFolio = rsBus!folioc + 1
            Else
                varFolio = 1
            End If
        Else
            varFolio = 1
        End If
        
        ' Inserto detalle
        For r = 1 To .MaxRows
            .Row = r
            .Col = 6
            If .TypeButtonText = "No Seleccionar" Then
                ' verifico que no esté asignada a otro contrarecibo
                
                .Col = 1: varFol_Pag = Val(.Text)
                .Col = 4: varSaldo = Val(Format(.Text, "#0.00"))
                'este lo quito porque no modifique nada de cargoscli
                'de.cn.Execute "Update pagos set contrarecibo = " & varFolio & " where fol_pag = " & varFol_Pag
                ' guarda el detalle para cuando se quiera consultar se sepa que montos tenía en ese momento el documento,ya que el saldo va cambiando con los abonos
                de.cn.Execute "insert into detcontrarecibos values (" & varFolio & ", " & varFol_Pag & ", " & varSaldo & ")"
                VarDetalle = True
            End If
        Next
            txtRef_Pag = ""
        ' Si si se seleccionaron documentos para guardar en el detalle, entonces genero el encabezado
        If VarDetalle Then
            de.cn.Execute "insert into enccontrarecibos values (" & varFolio & ", 0, '" & FechaFormatoSQL(dtpFecPago.Value) & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '" & txtObservaciones & "', '" & txtRef_Pag & "')"
            de.cn.CommitTrans
            MsgBox "Documento generado con éxito", vbInformation, "Mensaje"
            
            txtFolio = varFolio
            txtFolio_Validate True
            'rsNavega.Requery
            
            btnImprime_Click
        Else
            MsgBox "No seleccionó documentos para el Contra-Recibo", vbCritical, "Mensaje"
        End If
    End With
End Sub

Private Sub Form_Load()
dtpFecPago = Date + 7
LlenaConceptos
End Sub
Private Sub LlenaConceptos()
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    With cmbConceptos
        .Clear
        rsBus.Open "select * from conceptospag where efecto='Abono' order by concepto", de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            rsBus.MoveFirst
            Do While Not rsBus.EOF
                .AddItem rsBus!Concepto
                .ItemData(cmbConceptos.NewIndex) = rsBus!cveconcepto
                rsBus.MoveNext
            Loop
        
            cmbConceptos.ListIndex = 0
        End If
    End With
End Sub

Private Sub sprDocs_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
 'If lblIndica.Caption <> "Nuevo" Then MsgBox "No se permite modificar los Contra-Recibos", vbCritical, "Mensaje": Exit Sub
    With sprDocs
        .Row = Row
        If Col = 6 Then
            .Col = Col
            If .TypeButtonText = "Seleccionar" Then
                .TypeButtonText = "No Seleccionar"
                .TypeButtonTextColor = vbRed
            ElseIf .TypeButtonText = "No Seleccionar" Then
                .TypeButtonText = "Seleccionar"
                .TypeButtonTextColor = vbBlack
            End If
        End If
    End With
    
    SumaImporte
    
End Sub

Private Sub sprDocs_Change(ByVal Col As Long, ByVal Row As Long)
'If Col = 5 Then
'
'    sprDocs.Col = 4
'    sprDocs.Row = Row
'    sprDocs.SetActiveCell 4, 2
'
'    SumaImporte
'
'End If
End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtFolio_Validate True: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtFolio_Validate(Cancel As Boolean)
    MuestraFolio
End Sub

Private Sub txtProveedor_Change()
    lblProveedor = ""
    txtRazonSocial = ""
    lblRazonSocial = ""
    sprDocs.MaxRows = 0
    'lblIndica = ""
        'lblEstatus = ""
        lblTotal2 = "0.00"
        'txtFolio = ""
        sprCR.MaxRows = 0
        sprContra.MaxRows = 0
        sprDetalles.MaxRows = 0
        lblTotalSeleccion = "0.00"
        sprDetalles.MaxRows = 0
    
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error

    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1

            txtProveedor = varcveAyuda
        End If

        txtProveedor_Validate True
        txtRazonSocial.SetFocus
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

    rs.Open "select * from Proveedores where cveProveedor = " & Val(txtProveedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
        
        'LlenaCargos
        'LlenaSaldosAFavor
    Else
        MsgBox "No existe Proveedor con esta clave", vbCritical, "Mensaje"
        txtProveedor = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Change()
    lblRazonSocial = ""
    sprDocs.MaxRows = 0
    'lblIndica = ""
        'lblEstatus = ""
        lblTotal2 = "0.00"
        'sprCR.MaxRows = 0
        'txtFolio = ""
        sprCR.MaxRows = 0
        sprContra.MaxRows = 0
        sprDetalles.MaxRows = 0
        lblTotalSeleccion = "0.00"
        sprDetalles.MaxRows = 0
    'txtFolio_Validate True
   
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
            varAyudaCatalogo = "RazonesSocialesProv"
            varAyudaFiltro = Val(txtProveedor)
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If
        
        txtRazonSocial_Validate True
        If Trim(txtRazonSocial) <> "" Then txtObservaciones.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
End Sub

Private Sub txtRazonSocial_Validate(Cancel As Boolean)
    If Trim(txtRazonSocial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from razonessocialesprov where proveedor = " & Val(txtProveedor) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtRazonSocial = rs!CveRazonSocial
        lblRazonSocial = rs!RazonSocial
        LlenaCargos
        
    Else
        MsgBox "No existe la razpon social con la clave indicada o no pertenece al proveedor seleccionado", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    
End Sub

Private Sub LlenaCargos()
    If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social.", vbCritical, "Mensaje": txtRazonSocial.SetFocus: Exit Sub
    
    
    Dim varTipoDoc As String
    Dim r As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprDocs.MaxRows = 0
    
    
    
    rs.Open "select CargosProv.*,EncKardexMP.FolioKardexMP from CargosProv LEFT OUTER JOIN EncKardexMP ON CargosProv.FolioCargo = EncKardexMP.FolioCargo where saldo > 0 and CargosProv.proveedor = " & Val(txtProveedor) & " and CargosProv.razonsocial = " & Val(txtRazonSocial) & " and CargosProv.foliocargo not in(select folio_pag from vwcontrarecibos where estatus<>2)", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDocs
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!foliocargo
                .Col = 2:  If IsNull(rs!foliokardexmp) Then .Text = "" Else .Text = rs!foliokardexmp
                .Col = 5: .Text = rs!Fecha
                .Col = 3: .Text = rs!referencia
                
                .Col = 4: .Text = Format(rs!saldo, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    
    
End Sub

Private Sub SumaImporte()
   Dim r As Integer
    Dim varSuma As Double
    
    With sprDocs
        If .MaxRows < 1 Then Exit Sub
        varSuma = 0
        For r = 1 To .MaxRows
            .Row = r
            
            .Col = 6
            'If lblIndica.Caption = "Nuevo" Then
                If .TypeButtonText = "No Seleccionar" Then
                    .Col = 4
                    varSuma = varSuma + Val(Format(.Text, "#0.00"))
                End If
'            Else
'                .Col = 5
'                varSuma = varSuma + Val(Format(.Text, "#0.00"))
'            End If
        Next
        lblSuma = Format(varSuma, "#,##0.00")
    End With
End Sub

Private Sub MuestraFolio()
    Dim rsBus As ADODB.Recordset
    Dim rsBusDet As ADODB.Recordset
        
    Set rsBus = New ADODB.Recordset
    Set rsBusDet = New ADODB.Recordset
    
    Dim r As Integer
    
    If Trim(txtFolio) = "" Then
        lblIndica = ""
        lblEstatus = ""
        lblTotal2 = "0.00"
        sprCR.MaxRows = 0
        Exit Sub
    End If
    
    
    sprCR.MaxRows = 0
    lblTotal2 = "0.00"
     lblReferencia = ""
    rsBus.Open "Select * from enccontrarecibos where folio = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    If rsBus.RecordCount > 0 Then
        lblIndica = "Consultar"
        
        'lblConcepto.Visible = True
        cmbConceptos.Visible = True
        
        dtpfcc.Value = rsBus!fechaapagar
        If IsNull(rsBus!referencia) Then lblReferencia = "" Else lblReferencia = rsBus!referencia
        
        If rsBus!Estatus = 0 Then lblEstatus = "Activo": lblEstatus.ForeColor = &HC000&
        If rsBus!Estatus = 1 Then lblEstatus = "Aplicado": lblEstatus.ForeColor = vbBlack
        If rsBus!Estatus = 2 Then lblEstatus = "Cancelado": lblEstatus.ForeColor = vbRed
    
        
            'si está cancelada o aplicada tomo los datos de la tabla del detalle
            rsBusDet.Open "select * from vwcontrarecibos " & _
            "where folio = " & Val(txtFolio) & " order by fecha", de.cn, adOpenKeyset, adLockReadOnly
        
        
        If rsBusDet.RecordCount > 0 Then
            Dim suma2
            suma2 = 0
            txtProveedor = rsBusDet!cveProv
            lblProveedor = rsBusDet!Proveedor
            txtRazonSocial = rsBusDet!cvers
            txtRazonSocial_Validate False
            'lblRazonSocial = rsBusDet!razonsocial
            With sprCR
                .MaxRows = rsBusDet.RecordCount
                For r = 1 To .MaxRows
                    .Row = r
                    
                    .Col = 1: .Text = rsBusDet!folio_Pag
                    .Col = 2: If IsNull(rsBusDet!foliokardexmp) Then .Text = "" Else .Text = rsBusDet!foliokardexmp
                    .Col = 3: .Text = rsBusDet!referencia
                    .Col = 4: .Text = Format(rsBusDet!saldo, "#,##0.00")
                    suma = suma + rsBusDet!saldo
                    .Col = 5: .Text = rsBusDet!Fecha
                    rsBusDet.MoveNext
                Next
            End With
        End If
        
        'SumaImporte
        lblTotal2 = Format(suma, "#,##0.00")
        
        lblIndica = "Consulta"
    Else
        lblIndica = ""
        lblEstatus = ""
        lblTotal2 = "0.00"
        MsgBox "Folio no localizado", vbCritical, "Mensaje"
    End If
End Sub
Private Sub MuestraFolios()
    Dim rsBus As ADODB.Recordset
    Dim rsBusDet As ADODB.Recordset
    Dim varFiltro
    varFiltro = "(0"
    Set rsBus = New ADODB.Recordset
    Set rsBusDet = New ADODB.Recordset
    
    Dim r As Integer
    
    sprDetalles.MaxRows = 0
    lblTotalSeleccion = "0.00"
    'txtRef_Pag = ""
    For r = 1 To sprContra.MaxRows
        sprContra.Row = r
        sprContra.Col = 5
        If sprContra.Value = 1 Then
            sprContra.Col = 1
            varFiltro = varFiltro + "," + sprContra.Text
        End If
    Next r
    varFiltro = varFiltro + ")"
    If varFiltro = "(0)" Then
        MsgBox "No selecciono ningún contrarecibo"
        sprContra.Enabled = True
        Exit Sub
    End If
    'si está cancelada o aplicada tomo los datos de la tabla del detalle
    rsBusDet.Open "select * from vwcontrarecibos where folio in " & varFiltro & " order by folio, fecha", de.cn, adOpenKeyset, adLockReadOnly
        
        
        If rsBusDet.RecordCount > 0 Then
            Dim suma
            suma = 0
            With sprDetalles
                .MaxRows = rsBusDet.RecordCount
                For r = 1 To .MaxRows
                    .Row = r
                    
                    .Col = 1: .Text = rsBusDet!folio_Pag
                    .Col = 2: If IsNull(rsBusDet!foliokardexmp) Then .Text = "" Else .Text = rsBusDet!foliokardexmp
                    .Col = 3: .Text = rsBusDet!referencia
                    .Col = 4: .Text = Format(rsBusDet!saldo, "#,##0.00")
                    suma = suma + rsBusDet!saldo
                    .Col = 5: .Text = rsBusDet!Fecha
                    .Col = 6: .Text = rsBusDet!folio
                    rsBusDet.MoveNext
                Next
            End With
        End If
        
        'SumaImporte
        lblTotalSeleccion = Format(suma, "#,##0.00")
        
   
End Sub


