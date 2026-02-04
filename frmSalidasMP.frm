VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmSalidasMP 
   BackColor       =   &H00BF6624&
   Caption         =   "Salidas de material"
   ClientHeight    =   9345
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   15270
   LinkTopic       =   "Form1"
   ScaleHeight     =   9345
   ScaleWidth      =   15270
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnImprimirVale 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Vale"
      CausesValidation=   0   'False
      DisabledPicture =   "frmSalidasMP.frx":0000
      DownPicture     =   "frmSalidasMP.frx":08CA
      DragIcon        =   "frmSalidasMP.frx":1194
      Height          =   735
      Left            =   7725
      MouseIcon       =   "frmSalidasMP.frx":1A5E
      Picture         =   "frmSalidasMP.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   57
      ToolTipText     =   "Vale"
      Top             =   8700
      Visible         =   0   'False
      Width           =   760
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2445
      MaskColor       =   &H80000013&
      Picture         =   "frmSalidasMP.frx":2BF2
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   150
      Picture         =   "frmSalidasMP.frx":34BC
      Style           =   1  'Graphical
      TabIndex        =   51
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   915
      Picture         =   "frmSalidasMP.frx":3D86
      Style           =   1  'Graphical
      TabIndex        =   50
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1680
      MaskColor       =   &H80000013&
      Picture         =   "frmSalidasMP.frx":4650
      Style           =   1  'Graphical
      TabIndex        =   49
      Top             =   8700
      Width           =   760
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Height          =   570
      Left            =   150
      TabIndex        =   39
      Top             =   2400
      Width           =   14460
      Begin VB.TextBox txtBanda 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   5925
         TabIndex        =   46
         Top             =   150
         Width           =   795
      End
      Begin VB.TextBox txtCortador 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   10635
         TabIndex        =   41
         Top             =   150
         Width           =   795
      End
      Begin VB.TextBox txtMaquila 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   750
         TabIndex        =   40
         Top             =   150
         Width           =   795
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Banda:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   5325
         TabIndex        =   48
         Top             =   225
         Width           =   525
      End
      Begin VB.Label lblBanda 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   6750
         TabIndex        =   47
         Top             =   210
         Width           =   3075
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Cortador:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   9975
         TabIndex        =   45
         Top             =   210
         Width           =   720
      End
      Begin VB.Label lblCortador 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   11475
         TabIndex        =   44
         Top             =   210
         Width           =   2775
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Maquila:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   120
         TabIndex        =   43
         Top             =   210
         Width           =   645
      End
      Begin VB.Label lblMaquila 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1620
         TabIndex        =   42
         Top             =   210
         Width           =   3450
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4950
      Picture         =   "frmSalidasMP.frx":4F1A
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   8700
      Width           =   760
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   315
      Left            =   1320
      TabIndex        =   32
      Top             =   8250
      Width           =   10560
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Height          =   1830
      Left            =   150
      TabIndex        =   26
      Top             =   540
      Width           =   8235
      Begin VB.TextBox txtProveedor 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   4575
         TabIndex        =   55
         Top             =   600
         Visible         =   0   'False
         Width           =   795
      End
      Begin VB.TextBox txtReferencia 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   975
         TabIndex        =   1
         Top             =   180
         Width           =   2385
      End
      Begin VB.TextBox txtConcepto 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   975
         TabIndex        =   2
         Top             =   540
         Width           =   795
      End
      Begin VB.TextBox txtAlmacen 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   975
         TabIndex        =   3
         Top             =   960
         Width           =   795
      End
      Begin VB.TextBox txtExplosion 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   975
         TabIndex        =   27
         Top             =   1380
         Width           =   1170
      End
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   555
         Left            =   5400
         TabIndex        =   56
         Top             =   675
         Visible         =   0   'False
         Width           =   2775
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Explosión:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   75
         TabIndex        =   53
         Top             =   1425
         Width           =   795
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Referencia:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   120
         TabIndex        =   37
         Top             =   240
         Width           =   795
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Concepto:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   120
         TabIndex        =   31
         Top             =   600
         Width           =   795
      End
      Begin VB.Label lblConcepto 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1800
         TabIndex        =   30
         Top             =   600
         Width           =   2775
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Almacén:"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   1020
         Width           =   795
      End
      Begin VB.Label lblAlmacen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1800
         TabIndex        =   28
         Top             =   1020
         Width           =   3525
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Height          =   1395
      Left            =   9375
      TabIndex        =   18
      Top             =   525
      Width           =   5235
      Begin VB.TextBox txtAutorizo 
         Height          =   285
         Left            =   1035
         TabIndex        =   21
         Top             =   930
         Width           =   4005
      End
      Begin VB.TextBox txtRealizo 
         Height          =   285
         Left            =   1035
         TabIndex        =   20
         Top             =   225
         Width           =   4005
      End
      Begin VB.TextBox txtRecibio 
         Height          =   285
         Left            =   1035
         TabIndex        =   19
         Top             =   570
         Width           =   4005
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Autorizó:"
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
         Left            =   225
         TabIndex        =   24
         Top             =   945
         Width           =   795
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Realizó:"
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
         Left            =   225
         TabIndex        =   23
         Top             =   255
         Width           =   795
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Recibió:"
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
         Left            =   225
         TabIndex        =   22
         Top             =   630
         Width           =   795
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   1140
      Left            =   150
      TabIndex        =   11
      Top             =   3000
      Width           =   14445
      Begin VB.CommandButton btnAgregar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   960
         Left            =   13350
         Picture         =   "frmSalidasMP.frx":5505
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   150
         Width           =   900
      End
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   900
         TabIndex        =   14
         Top             =   330
         Width           =   900
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   285
         Left            =   11475
         TabIndex        =   13
         Top             =   585
         Width           =   1400
      End
      Begin VB.TextBox txtExistencia 
         Alignment       =   1  'Right Justify
         ForeColor       =   &H00404040&
         Height          =   285
         Left            =   11475
         TabIndex        =   12
         Top             =   240
         Width           =   1400
      End
      Begin VB.Label lblUnidad 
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
         Height          =   240
         Left            =   7725
         TabIndex        =   54
         Top             =   375
         Width           =   1830
      End
      Begin VB.Label Label9 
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
         Left            =   10320
         TabIndex        =   25
         Top             =   300
         Width           =   1005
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
         TabIndex        =   17
         Top             =   375
         Width           =   795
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
         Left            =   10320
         TabIndex        =   16
         Top             =   660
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
         Height          =   240
         Left            =   1860
         TabIndex        =   15
         Top             =   375
         Width           =   5550
      End
   End
   Begin VB.TextBox txtFolio 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   960
      MaxLength       =   8
      TabIndex        =   0
      Top             =   120
      Width           =   1275
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   3420
      Picture         =   "frmSalidasMP.frx":5D15
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   6735
      Picture         =   "frmSalidasMP.frx":65DF
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmSalidasMP.frx":6AFA
      DownPicture     =   "frmSalidasMP.frx":73C4
      DragIcon        =   "frmSalidasMP.frx":7C8E
      Height          =   735
      Left            =   5715
      MouseIcon       =   "frmSalidasMP.frx":8558
      Picture         =   "frmSalidasMP.frx":8E22
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir"
      Top             =   8700
      Width           =   760
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4185
      Picture         =   "frmSalidasMP.frx":96EC
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   8700
      Width           =   760
   End
   Begin FPSpreadADO.fpSpread sprSalidas 
      Height          =   3810
      Left            =   150
      TabIndex        =   10
      Top             =   4275
      Width           =   14595
      _Version        =   524288
      _ExtentX        =   25744
      _ExtentY        =   6720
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
      MaxCols         =   6
      MaxRows         =   0
      SpreadDesigner  =   "frmSalidasMP.frx":9B49
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2580
      TabIndex        =   36
      Top             =   180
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
      Left            =   3180
      TabIndex        =   35
      Top             =   180
      Width           =   2730
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones"
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   120
      TabIndex        =   33
      Top             =   8310
      Width           =   1095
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
      Height          =   240
      Left            =   180
      TabIndex        =   9
      Top             =   120
      Width           =   1020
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
      Height          =   330
      Left            =   8700
      TabIndex        =   8
      Top             =   120
      Width           =   2010
   End
End
Attribute VB_Name = "frmSalidasMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim varExistencia As Boolean
Dim rsNavega As adodb.Recordset

Private Sub LimpiaCampos()
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from usuarios where cveusuario = " & varUsuario, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then txtRealizo = rs!Nombre
    
    txtReferencia = ""
    txtConcepto = ""
    lblConcepto = ""
    txtAlmacen = ""
    txtObservaciones = ""
    txtRecibio = ""
    txtAutorizo = ""
    lblFecha = Date
    txtFolio = ""
    txtExplosion = ""
    txtMaquila = ""
    txtBanda = ""
    txtCortador = ""
    btnImprimirVale.Visible = False
    txtMaterial = ""
    txtExistencia = ""
    txtCantidad = ""
    sprSalidas.MaxRows = 0
    lblIndica = "NUEVO"
End Sub

Private Sub LlenaNavega()
    If rsNavega.State = 1 Then rsNavega.Close
    rsNavega.Open "select foliokardexmp from enckardexmp k inner join ConceptosMovMP c on k.concepto = c.cveconcepto   where efecto = 'S' ", de.cn, adOpenKeyset, adLockReadOnly
End Sub

Private Sub MuestraDatos()
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    Dim i As Double
    Dim r As Double
    
    
    If rs.State = 1 Then rs.Close
    rs.Open "select dk.renglon, unidad, ek.fechamov, ek.proveedor, c.pproceso, p.proveedor as provdes, ek.referencia, dk.foliokardexmp, ek.concepto as cveConcepto, c.concepto, ek.Almacen as cveAlmacen, al.almacen, ek.explosion, ek.Recibio, ek.Realizo, ek.Autorizo, " & _
        "dk.material as cvematerial, m.Material, dk.Cantidad, ek.Observaciones, ek.maquila, ek.banda, ek.cortador " & _
        "from enckardexmp ek " & _
        "inner join DetKardexMP dk on ek.foliokardexmp = dk.FolioKardexMP " & _
        "inner join materiales m on  dk.Material = m.cveMaterial " & _
        "inner join UnidadesMP ump on m.UnidadCpa = ump.cveunidad " & _
        "inner join proveedores p on ek.proveedor = p.cveProveedor " & _
        "inner join ConceptosMovMP c on  ek.Concepto = c.cveConcepto " & _
        "inner join almacenes al on  ek.Almacen = al.cvealmacen " & _
        "where c.efecto = 'S' and ek.foliokardexmp = " & Val(txtFolio) & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        lblIndica = "CONSULTA"
        txtFolio = rs!foliokardexmp
        txtReferencia = rs!referencia
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        txtRealizo = rs!realizo
        txtAutorizo = rs!autorizo
        txtRecibio = rs!recibio
        lblFecha = rs!Fechamov
        If rs!pproceso = 1 Then
            txtProveedor.Visible = True
            lblProveedor.Visible = True
            btnImprimirVale.Visible = True
            txtProveedor.Text = rs!Proveedor
            lblProveedor.Caption = rs!Provdes
        Else
            txtProveedor.Visible = False
            lblProveedor.Visible = False
            btnImprimirVale.Visible = False
            txtProveedor.Text = ""
            lblProveedor.Caption = ""
        End If
        
        txtExplosion = rs!Explosion
        If rs!maquila > 0 Then txtMaquila = rs!maquila: txtMaquila_Validate True Else txtMaquila = ""
        If rs!banda > 0 Then txtBanda = rs!banda: txtBanda_Validate True Else txtBanda = ""
        If rs!cortador > 0 Then txtCortador = rs!cortador: txtCortador_Validate True Else txtCortador = ""
        
        txtObservaciones = rs!OBServaciones
        
        With sprSalidas
           .MaxRows = rs.RecordCount
           rs.MoveFirst
           r = 1
           Do While Not rs.EOF
               .Row = r
               .Col = 1: .Text = rs!renglon
               .Col = 2: .Text = rs!cvematerial
               .Col = 3: .Text = rs!Material
               .Col = 4: .Text = rs!unidad
               .Col = 5: .Text = Format(rs!Cantidad, "#,#0.00")

               rs.MoveNext
               r = r + 1
           Loop
        End With
    End If
End Sub

Private Sub RestoExistencia()
    Dim r As Double
    Dim rs As adodb.Recordset
    Dim varmaterial As Integer
    Dim varCantidad As Double
    
    Set rs = New adodb.Recordset
    
    varExistencia = False
    
    With sprSalidas
        If .MaxRows < 1 Then Exit Sub
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2: varmaterial = Val(Format(.Text, "#0.00"))
                
                .Col = 5: varCantidad = txtCantidad + Val(Format(.Text, "#0.00"))
                
                If rs.State = 1 Then rs.Close
                rs.Open "select * from inventariomp where material = " & varmaterial, de.cn, adOpenKeyset, adLockReadOnly
                
                If varCantidad > rs!Existencia Then
                    MsgBox "Se excede la cantidad en existencia", vbCritical: Exit Sub
                Else
                    .Col = 5: .Text = varCantidad
                End If
            Next
        varExistencia = True
    End With
    
    rs.Close
End Sub

'Private Sub validoExistencia()
'    Dim r As Double
'    Dim rs As ADODB.Recordset
'    Dim varMaterial As Integer
'    Dim varCantidad As Double
'
'    Set rs = New ADODB.Recordset
'
'    varExistencia = False
'
'End Sub

Private Sub btnAgregar_Click()
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim r As Double
    Dim varmaterial As Double
    Dim varCantidad As Double
    Dim varRenConMaterial As Double
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    If txtCantidad = "" Then MsgBox "Favor de indicar la cantidad", vbCritical: txtCantidad.SetFocus: Exit Sub
    'If txtExistencia <= "0" Then MsgBox "El material no tiene existencia  en almacen", vbCritical: txtCantidad.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique un almacén.", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    If Trim(txtMaterial) = "" Then MsgBox "Indique el material.", vbCritical, "Mensaje": txtMaterial.SetFocus: Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    ' recupero la existencia del material
    rs.Open "select * from inventariomp where material = " & Val(txtMaterial) & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then
        MsgBox "No existe material en el inventario. ", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    Else
        If rs!Existencia <= 0 Then
            MsgBox "Material sin existencia en el inventario.", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
    End If
    
    ' sumo la cantidad que se agregó previamente al grid del mismo material
    varCantidad = 0
    varRenConMaterial = 0
    
    With sprSalidas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2: varmaterial = Val(Format(.Text, "#0"))
                
                If varmaterial = Val(txtMaterial) Then
                    .Col = 5:
                    varRenConMaterial = r
                    varCantidad = varCantidad + Val(Format(.Text, "#0.00"))
                End If
            Next
        End If
    End With
    
    
    If varCantidad > 0 Then
        If varCantidad + Val(Format(txtCantidad, "#0.00")) > rs!Existencia Then
            MsgBox "La cantidad a agregar mas la cantidad agregada previamente supera la existencia en el almacén seleccionado.", vbCritical, "Mensaje"
            txtCantidad.SetFocus
            de.cn.RollbackTrans
            Exit Sub
        End If
    Else
        If varCantidad + Val(Format(txtCantidad, "#0.00")) > rs!Existencia Then
            MsgBox "La cantidad a agregar supera la exitencia en el almacén seleccionado.", vbCritical, "Mensaje"
            txtCantidad.SetFocus
            de.cn.RollbackTrans
            Exit Sub
        End If
    End If
     
    ' si pasó la validación anterios agrego los datos al grid
    If rs.State = 1 Then rs.Close
    rs.Open "select cveMaterial, m.Material, unidadcpa as unidad, u.Unidad " & _
        "from materiales m " & _
        "inner join UnidadesMP u on m.unidadcpa = u.cveUnidad " & _
        "where cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly

    With sprSalidas
        If varRenConMaterial = 0 Then   ' sino se ha agregado previamente el material al grid
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            .Col = 2: .Text = rs!cvematerial
            .Col = 3: .Text = rs!Material
            .Col = 4: .Text = rs!unidad
            .Col = 5: .Text = Format(Val(Format(txtCantidad, "#0.00")), "#,##0.00")
        Else    ' si ya se agregó previamente el material al grid
            .Row = varRenConMaterial
            .Col = 5: .Text = Format(Val(Format(.Text, "#0.00")) + Val(Format(txtCantidad, "#0.00")), "#,##0.00")
        End If
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    txtCantidad = ""
    txtMaterial = ""
    lblMaterial = ""
    txtExistencia = ""
    txtMaterial.SetFocus
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    
    With rsNavega
        If .RecordCount > 0 Then
            .MovePrevious

            If .BOF Then .MoveFirst
              txtFolio = !foliokardexmp
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim rs As adodb.Recordset
    Dim rsFolio As adodb.Recordset
    Dim rsFolioCargo As adodb.Recordset
    Dim varCampos As String
    Dim varExplosion As Double
    
    Dim varRenglon As Double
    Dim varmaterial As Double
  
    Dim varCantidad As Double

    Dim rsInventario As adodb.Recordset
    Dim varExistencia As Double
    Dim varFolio As Double
    Dim varTrans As Boolean
    Dim varProveedor As Double
    Dim r As Double
    Dim i As Double
    
    Set rs = New adodb.Recordset
    Set rsFolio = New adodb.Recordset
    Set rsFolioCargo = New adodb.Recordset
    Set rsInventario = New adodb.Recordset
    
    Set rs = New adodb.Recordset
    Set rsFolio = New adodb.Recordset
    Set rsFolioCargo = New adodb.Recordset
    Set rsInventario = New adodb.Recordset
    
    If Trim(txtExplosion) <> "" Then varExplosion = Val(txtExplosion) Else varExplosion = 0

    If lblIndica = "CONSULTA" Then MsgBox "No se puede modificar este movimiento", vbExclamation, "MENSAJE": Exit Sub
    If Val(txtConcepto) = 1 Then MsgBox "No se permite hacer SALIDAS POR DEVOLUCION en este módulo. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
    
    varTrans = False
    
    'If optPrograma = True Then If Trim(txtExplosion) = "" Then MsgBox "Indique el programa", vbCritical, "MENSAJE": txtExplosion.SetFocus: Exit Sub
    If Trim(txtConcepto) = "" Then MsgBox "Indique un concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacen", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    If sprSalidas.MaxRows = 0 Then MsgBox "No ha indicado ningun material", vbCritical, "Mensaje": Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    If Trim(txtExplosion) <> "" Then
        rs.Open " select * from ExplosionDeMP where explosion = " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then
            MsgBox "No existe explosión con el número indicado. Proceso cancelado", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
    End If
    
    ' si el concepto seleccionado es 5, Salida a producción., verificar si la explosión está vacía, confirmar si asi desea continuar. Puede ser que si necesite hacer un salida sin explosión, por ejemplo cuando es material indirecto.
    If Val(txtConcepto) = 5 Then
        If Trim(txtExplosion) = "" Then
            If MsgBox("¿ Desea continuar sin número de explosión ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡ C O N F I R M A C I Ó N !!") = vbNo Then de.cn.RollbackTrans: Exit Sub
        End If
    End If
    
    '  2020/08/01  Isra Valido la existencia dentro de la transacción antes de afectar definitivamente el inventario
    With sprSalidas
        For r = 1 To .MaxRows
            .Row = r
            .Col = 2: varmaterial = Val(.Text)
            .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))
            
            If rs.State = 1 Then rs.Close
            rs.Open "select * from inventariomp where almacen = " & Val(txtAlmacen) & " and material = " & varmaterial, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                If rs!Existencia < varCantidad Then
                    MsgBox "La existencia del material  " & varmaterial & "  en almacén   " & lblAlmacen & "   es menor que la cantidad a la que desea darle salida. Proceso cancelado.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            Else
                MsgBox "Error al localizar la existencias del material   " & varmaterial & "   al almacén   " & lblAlmacen & "   ¡ Proceso cancelado !", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            End If
        Next
    End With
    
    ''recupero folio del encabezado del kardex
    If rsFolio.State = 1 Then rsFolio.Close
    rsFolio.Open "select isnull(max(FolioKardexMP),0) + 1 as folio from EncKardexMP ", de.cn, adOpenKeyset, adLockReadOnly
    
    varFolio = rsFolio!folio
    Dim cveProveedor As Integer
    cveProveedor = 0
    If txtProveedor.Visible = True Then
        cveProveedor = txtProveedor.Text
        btnImprimirVale.Visible = True
    Else
        cveProveedor = 0
    End If
    Dim MatDir
    MatDir = 0
    varCampos = rsFolio!folio & ", '', " & Val(txtConcepto) & ",  " & Val(txtAlmacen) & " , " & cveProveedor & ", 0, " & varExplosion & ", 0, " & Val(txtMaquila) & ", " & Val(txtBanda) & ", " & Val(txtCortador) & ", '" & Trim(txtReferencia) & "', '" & FechaServidor & "', " & _
        "  0 , 0, 0, 0, 0, 0,1, '" & Trim(txtRealizo) & "', '" & Trim(txtRecibio) & "' , '" & Trim(txtAutorizo) & "', '" & Trim(txtObservaciones) & "','', 0,'A', 0, " & varUsuario & ", '" & FechaYHoraServidor & "', 0,0, 0, '20010101', 'A'," & MatDir & ""

    de.cn.Execute "insert into enckardexmp values  (" & varCampos & ")"
     
     ''inserto el detalle del kardex
    With sprSalidas
        For r = 1 To .MaxRows
            .Row = r
             varRenglon = varRenglon + 1
            .Col = 2: varmaterial = Val(Format(.Text, "#0.00"))
            .Col = 5: varCantidad = Val(Format(.Text, "#0.00"))

            de.cn.Execute "insert into detkardexmp values(" & varFolio & ", " & varRenglon & ", '" & varmaterial & "', 0, " & varCantidad & ", 0)"
            
            ' afecto inventario
            
            If rsInventario.State = 1 Then rsInventario.Close
            rsInventario.Open "select * from inventarioMP where material = " & varmaterial & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
            If rsInventario.RecordCount > 0 Then
                varExistencia = rsInventario!Existencia - varCantidad
                de.cn.Execute "update inventariomp set  existencia = " & varExistencia & "  where material = " & varmaterial & " and almacen = " & Val(txtAlmacen)
            Else
                MsgBox "El material: " & varmaterial & ", no tiene existencia en inventario ", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            End If
        Next
    End With

    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Documento almacenado con éxito", vbInformation, "Mensaje"
    rsNavega.Requery
    txtFolio = varFolio
    MuestraDatos

    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    If Trim(txtFolio) = "" Then MsgBox "Indique el folio", vbCritical, "Mensaje": txtFolio.SetFocus: Exit Sub
    
    With arReporteSalidasDeMP
        .adoDatos.ConnectionString = de.cn.ConnectionString
              .adoDatos.Source = "select ek.fechaMov, ek.foliokardexmp, c.concepto, a.almacen, ek.explosion, " & _
                "dk.renglon, m.cvematerial, m.material, u.unidad, dk.cantidad, ek.autorizo, ek.realizo, ek.recibio, ek.observaciones, isnull(ma.maquilador, '') as Maquilador, isnull(bp.Banda, '') as Banda " & _
                "from enckardexmp ek  " & _
                "inner join detkardexmp dk on ek.foliokardexmp = dk.foliokardexmp " & _
                "inner join almacenes a on ek.almacen = a.cvealmacen  " & _
                "inner join proveedores p on ek.proveedor = p.cveproveedor " & _
                "inner join ConceptosMovMp c on ek.concepto = c.cveconcepto  " & _
                "inner join materiales m on dk.material = m.cvematerial " & _
                "left join maquiladoras ma on ek.maquila = ma.cvemaquilador " & _
                "inner join unidadesmp u on m.unidadcpa = u.cveunidad   " & _
                "left join bandasprod bp on ek.banda = bp.cveBandaProd " & _
                " where ek.foliokardexmp = " & Val(txtFolio) & " "
        
        .PageSettings.LeftMargin = 900
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
         .lblFecImpresa = FechaYHoraNormalServidor
         
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimirVale_Click()
    If Trim(txtFolio.Text) = "" Then MsgBox "Ingrese el numero de folio", vbCritical: Exit Sub
    With arValeSalidaProc
        .ado.ConnectionString = de.cn.ConnectionString
        .ado.Source = "Select dk.foliokardexmp, dk.Material as cveMaterial, cmp.Concepto, ek.Proveedor as cveProveedor, p.Proveedor, " & _
                        "m.Material , dk.PU, dk.Cantidad, dk.Importe " & _
                        "from DetKardexMP dk " & _
                        "inner join EncKardexMP ek on dk.FolioKardexMP = ek.FolioKardexMP " & _
                        "inner join Proveedores p on ek.Proveedor = p.cveProveedor " & _
                        "inner join ConceptosMovMP cmp on ek.Concepto = cmp.cveConcepto " & _
                        "inner join Materiales m on dk.Material = m.cveMaterial where dk.foliokardexmp = " & txtFolio & ""
        .Show
    End With
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error
    Dim resp
    resp = MsgBox("Esta seguro de agregar un nuevo registro?. SE ELIMINARA EL CONTENIDO DE LA PANTALLA", vbYesNo, "Control Calzado")
    If resp = vbYes Then
        LimpiaCampos
        txtReferencia.SetFocus
        End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
    On Error GoTo error
    sprSalidas.MaxRows = 0

    Set rsNavega = New adodb.Recordset
    LlenaNavega
    LimpiaCampos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprSalidas_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    If Col = 6 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite la modificación de la salidad", vbCritical, "Mensaje": Exit Sub
        
        With sprSalidas
            .DeleteRows Row, 1
            .MaxRows = .MaxRows - 1
        End With
        
        'SumaCantidad
        txtMaterial.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub

Private Sub txtAlmacen_GotFocus()
Dim RSbusCPre As adodb.Recordset
Set RSbusCPre = New adodb.Recordset
'busca el concepto de entrada predeterminado
If txtAlmacen <> "" Then Exit Sub
RSbusCPre.Open "Select * from almacenes where predeterminado=1 and tipo='MP'", de.cn, adOpenKeyset, adLockReadOnly
If RSbusCPre.RecordCount > 0 Then
    txtAlmacen = RSbusCPre!cvealmacen
    lblAlmacen = RSbusCPre!almacen
End If
RSbusCPre.Close
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        txtExplosion.SetFocus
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
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from Almacenes  where tipo = 'MP' and cveAlmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        txtAlmacen.SetFocus
    Else
        MsgBox "No existe concepto con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAutorizo_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtMaterial.SetFocus: Exit Sub
End Sub

Private Sub txtBanda_Change()
    lblBanda = ""
End Sub

Private Sub txtBanda_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtBanda) = "" Then
            If Trim(txtMaquila) = "" Then MsgBox "Indique la maquila", vbCritical, "Mensaje": txtMaquila.SetFocus: Exit Sub
            If Val(txtMaquila) = 0 Then MsgBox "Indique una maquila válida", vbCritical, "Mensaje": txtMaquila.SetFocus: Exit Sub
            
            varAyudaFiltro = Val(txtMaquila)
            varAyudaCatalogo = "BandasProd"
            
            frmAyudaCatalogos.Show 1
            txtBanda = varcveAyuda
        End If
        
        txtBanda_Validate True
        If Trim(txtBanda) <> "" Then txtMaterial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtBanda_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtBanda) = "" Then Exit Sub
    If Trim(txtMaquila) = "" Then Exit Sub
    If Val(txtMaquila) = 0 Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from bandasProd where cvebandaprod = " & Val(txtBanda) & " and cvemaquilador = " & Val(txtMaquila), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtBanda = rs!cveBandaProd
        lblBanda = rs!banda
    Else
        MsgBox "No existe banda con la clave indicada o no pertenece a la maquila seleccionada.", vbCritical, "Mensaje"
        txtBanda = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregar.SetFocus:  Exit Sub
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtConcepto_Change()
    lblConcepto = ""
    txtProveedor = ""
    lblProveedor = ""
    txtProveedor.Visible = False
    lblProveedor.Visible = False
End Sub

Private Sub txtConcepto_GotFocus()
Dim RSbusCPre As adodb.Recordset
Set RSbusCPre = New adodb.Recordset
'busca el concepto de entrada predeterminado

RSbusCPre.Open "Select * from conceptosMovMP where predeterminado=1 and efecto='S'", de.cn, adOpenKeyset, adLockReadOnly
If RSbusCPre.RecordCount > 0 Then
    txtConcepto = RSbusCPre!cveconcepto
    lblConcepto = RSbusCPre!Concepto
End If
RSbusCPre.Close
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtConcepto) = "" Then
            varAyudaCatalogo = "ConceptosMovMPSalida"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtConcepto = varcveAyuda
        End If
        
        txtConcepto_Validate True
       ' If Trim(txtConcepto) <> "" Then 'txtAlmacen.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    If lblIndica <> "NUEVO" Then Exit Sub
    Dim rsCon As adodb.Recordset
    Set rsCon = New adodb.Recordset
    On Error GoTo error
    If Trim(txtConcepto) = "" Then Exit Sub
    rsCon.Open "Select * from conceptosMovMP where cveConcepto = " & txtConcepto & "", de.cn, adOpenStatic, adLockReadOnly
    If Val(txtConcepto) = 1 Then MsgBox "No se permite hacer SALIDAS POR DEVOLUCION en este módulo.", vbCritical, "Mensaje": txtConcepto = "": Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from ConceptosMovMP  where efecto = 'S' and cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        txtAlmacen.SetFocus
        If rsCon!pproceso = 1 And rsCon!Efecto = "S" Then txtProveedor.Visible = True: lblProveedor.Visible = True: txtProveedor.SetFocus Else txtProveedor.Visible = False: lblProveedor.Visible = False: txtAlmacen.SetFocus
        '' verificar que tipo de concepto es el que voy a usar para las salidas
    Else
        MsgBox "No existe concepto con esta clave o no pertenece a los conceptos de salida", vbCritical, "Mensaje"
        txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCortador_Change()
    lblCortador = ""
End Sub

Private Sub txtCortador_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCortador) = "" Then
            varAyudaCatalogo = "Empleados"
            frmAyudaCatalogos.Show 1
            txtCortador = varcveAyuda
        End If
        
        txtCortador_Validate True
        If Trim(txtCortador) <> "" Then txtMaterial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCortador_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCortador) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from empleados where cveempleado = " & Val(txtCortador), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCortador = rs!cveempleado
        lblCortador = rs!empleado
    Else
        MsgBox "No existe cortador con la clave indicada.", vbCritical, "Mensaje"
        txtCortador = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExistencia_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtExplosion_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtExplosion) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open " select * from ExplosionDeMP where explosion = " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then MsgBox "No existe explosión con el número indicado.", vbCritical, "Mensaje": txtExplosion = ""
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtFolio) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find " FolioKardexMP = " & Val(txtFolio)
            End If

            txtFolio_Validate True
            txtReferencia.SetFocus: Exit Sub
        End If
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtFolio_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtFolio) = "" Then Exit Sub

    MuestraDatos
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaquila_Change()
    lblMaquila = ""
End Sub

Private Sub txtMaquila_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMaquila) = "" Then
            varAyudaCatalogo = "MaquilasProd"
            frmAyudaCatalogos.Show 1
            txtMaquila = varcveAyuda
        End If
        
        txtMaquila_Validate True
        If Trim(txtMaquila) <> "" Then txtBanda.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaquila_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaquila) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from maquiladoras where cvemaquilador = " & Val(txtMaquila), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMaquila = rs!cveMaquilador
        lblMaquila = rs!maquilador
    Else
        MsgBox "No existe maquila con la clave indicada", vbCritical, "Mensaje"
        txtMaquila = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Change()
    txtCantidad = ""
    txtExistencia = ""
    'restoExistencia
End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            varAyudaCatalogo = "Materiales"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtMaterial = varcveAyuda
        End If
        
        txtMaterial_Validate True
        If Trim(txtCantidad) <> "" Then txtCantidad.SetFocus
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
    
    Dim rs As adodb.Recordset
    Dim rsExi As adodb.Recordset
    Set rs = New adodb.Recordset
    Set rsExi = New adodb.Recordset
    
    If txtAlmacen = "" Then MsgBox "Indique el almacen", vbCritical, "Mensaje": txtMaterial = "": txtAlmacen.SetFocus: Exit Sub
    
    rs.Open "select m.*, u.unidad " & _
        "from materiales m " & _
        "inner join unidadesMP u on m.unidadcpa = u.cveunidad " & _
        "Where cveMaterial = " & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        ''checo existencia en almacen de materia prima
        rsExi.Open "select cveMaterial, m.Material,unidadcpa as unidad, u.Unidad, i.existencia " & _
        "from materiales m " & _
        "inner join UnidadesMP u on m.unidadcpa = u.cveUnidad " & _
        "inner join inventariomp  i on i.Material = m.cveMaterial  where cvematerial = " & Val(txtMaterial) & " and almacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
        
        If rsExi.RecordCount > 0 Then
            If rsExi!Existencia <= 0 Then
                MsgBox "Material sin existencia en almacen", vbCritical, "Mensaje": txtMaterial = "": txtMaterial.SetFocus: txtMaterial = "": Exit Sub
            End If
        Else
            MsgBox "Material sin existencia en almacen", vbCritical, "Mensaje": txtMaterial = "": txtMaterial.SetFocus: txtMaterial = "": Exit Sub
        End If
        txtMaterial = rs!cvematerial
        lblMaterial = rs!Material
        txtExistencia = rsExi!Existencia
        txtCantidad.SetFocus

    Else
        MsgBox "No existe material con esta clave", vbCritical, "Mensaje"
        txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtMaterial.SetFocus: Exit Sub
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        txtExplosion_Validate True:  txtRecibio.SetFocus: Exit Sub
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            txtProveedor = varcveAyuda
            lblProveedor = varDescAyuda
        End If
        txtProveedor_Validate True
       ' If Trim(txtConcepto) <> "" Then 'txtAlmacen.SetFocus
        Exit Sub
    End If
End Sub

Private Sub txtProveedor_Validate(Cancel As Boolean)
    If Trim(txtProveedor.Text) = "" Then Exit Sub
    Dim rsProv As adodb.Recordset
    Set rsProv = New adodb.Recordset
    rsProv.Open "Select * from proveedores where cveProveedor = " & txtProveedor.Text & "", de.cn, adOpenStatic, adLockReadOnly
    lblProveedor = rsProv!Proveedor
    txtAlmacen.SetFocus
End Sub

Private Sub txtRealizo_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
    
    ' 2020/07/03. Isra.  Como ya se va a tomar el nombre de usuario del sistema, no tiene caso pedir el nombre de quien lo realizó.
    'If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    'If KeyAscii = 13 Then txtRecibio.SetFocus: Exit Sub
End Sub

Private Sub txtRecibio_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtAutorizo.SetFocus: Exit Sub
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "Indique el tipo de documento", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MoveFirst
            txtFolio = !foliokardexmp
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
            txtFolio = !foliokardexmp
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
            txtFolio = !foliokardexmp
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
     If KeyAscii = 13 Then txtConcepto.SetFocus: Exit Sub
End Sub
