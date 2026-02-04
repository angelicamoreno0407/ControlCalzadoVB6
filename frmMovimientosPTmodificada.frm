VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmMovimientosPTmodificada 
   BackColor       =   &H00BF6624&
   Caption         =   "Movimientos de Entrada PT"
   ClientHeight    =   9420
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14790
   LinkTopic       =   "Form1"
   ScaleHeight     =   9420
   ScaleWidth      =   14790
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtAlmacenDestino 
      Height          =   315
      Left            =   6825
      TabIndex        =   48
      Top             =   1350
      Width           =   795
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma de Entrada"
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
      Left            =   3525
      TabIndex        =   42
      Top             =   0
      Width           =   10815
      Begin VB.OptionButton optLotesMedias 
         BackColor       =   &H8000000D&
         Caption         =   "Cambio de Lotes a Medias"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   4575
         TabIndex        =   54
         Top             =   225
         Width           =   1440
      End
      Begin VB.OptionButton OptMediasPares 
         BackColor       =   &H8000000D&
         Caption         =   "Cambio de Medias a Pares"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   8100
         TabIndex        =   51
         Top             =   225
         Width           =   1440
      End
      Begin VB.OptionButton OptParesMedias 
         BackColor       =   &H8000000D&
         Caption         =   "Cambio de Pares a Medias"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   6375
         TabIndex        =   47
         Top             =   225
         Width           =   1440
      End
      Begin VB.OptionButton optLotesStock 
         BackColor       =   &H8000000D&
         Caption         =   "Cambio de Lotes a Pares"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   2775
         TabIndex        =   46
         Top             =   225
         Width           =   1590
      End
      Begin VB.OptionButton optPorPares 
         BackColor       =   &H8000000D&
         Caption         =   "Por pares"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   1425
         TabIndex        =   44
         Top             =   225
         Width           =   1065
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H8000000D&
         Caption         =   "Por Lote"
         CausesValidation=   0   'False
         ForeColor       =   &H00FFFFFF&
         Height          =   570
         Left            =   150
         TabIndex        =   43
         Top             =   225
         Width           =   990
      End
   End
   Begin VB.TextBox txtAlmacen 
      Height          =   315
      Left            =   975
      TabIndex        =   40
      Top             =   1350
      Width           =   795
   End
   Begin VB.TextBox txtConcepto 
      Height          =   315
      Left            =   1050
      TabIndex        =   38
      Top             =   975
      Width           =   795
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2520
      MaskColor       =   &H80000013&
      Picture         =   "frmMovimientosPTmodificada.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   8250
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   225
      Picture         =   "frmMovimientosPTmodificada.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   8250
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   990
      Picture         =   "frmMovimientosPTmodificada.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   8250
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1755
      MaskColor       =   &H80000013&
      Picture         =   "frmMovimientosPTmodificada.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   8250
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   3825
      Picture         =   "frmMovimientosPTmodificada.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   8250
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7125
      Picture         =   "frmMovimientosPTmodificada.frx":2BF2
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   8250
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   6075
      MaskColor       =   &H8000000D&
      Picture         =   "frmMovimientosPTmodificada.frx":310D
      Style           =   1  'Graphical
      TabIndex        =   31
      ToolTipText     =   "Imprimir"
      Top             =   8250
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma"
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
      Height          =   1185
      Left            =   225
      TabIndex        =   17
      Top             =   2100
      Width           =   13890
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   990
         MaxLength       =   15
         TabIndex        =   3
         Top             =   300
         Width           =   1305
      End
      Begin VB.TextBox txtLote 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3420
         MaxLength       =   15
         TabIndex        =   2
         Top             =   300
         Visible         =   0   'False
         Width           =   1755
      End
      Begin VB.CommandButton btnAgregaRen 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   960
         Left            =   12375
         Picture         =   "frmMovimientosPTmodificada.frx":39D7
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   150
         Width           =   1275
      End
      Begin VB.TextBox txtCant 
         Alignment       =   2  'Center
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "#,##0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
         Height          =   315
         Left            =   6000
         MaxLength       =   6
         TabIndex        =   4
         Top             =   300
         Width           =   960
      End
      Begin VB.TextBox txtMedia 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   3405
         MaxLength       =   15
         TabIndex        =   52
         Top             =   300
         Visible         =   0   'False
         Width           =   1755
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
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
         Height          =   220
         Left            =   150
         TabIndex        =   45
         Top             =   750
         Width           =   510
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   9000
         TabIndex        =   30
         Top             =   750
         Width           =   2625
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca:"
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
         Left            =   8325
         TabIndex        =   29
         Top             =   750
         Width           =   720
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto:"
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
         Left            =   150
         TabIndex        =   28
         Top             =   345
         Width           =   870
      End
      Begin VB.Label lblLote 
         BackStyle       =   0  'Transparent
         Caption         =   "Lote:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2775
         TabIndex        =   24
         Top             =   375
         Visible         =   0   'False
         Width           =   510
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   750
         TabIndex        =   23
         Top             =   750
         Width           =   1710
      End
      Begin VB.Label lblDescCorrida 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida:"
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
         Left            =   2475
         TabIndex        =   22
         Top             =   750
         Width           =   690
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   3150
         TabIndex        =   21
         Top             =   750
         Width           =   900
      End
      Begin VB.Label lblDescComb 
         BackStyle       =   0  'Transparent
         Caption         =   "Comb.:"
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
         Left            =   4275
         TabIndex        =   20
         Top             =   750
         Width           =   570
      End
      Begin VB.Label lblComb 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   4950
         TabIndex        =   19
         Top             =   750
         Width           =   3375
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Cant.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   5595
         TabIndex        =   18
         Top             =   330
         Width           =   375
      End
      Begin VB.Label lbLMedia 
         BackStyle       =   0  'Transparent
         Caption         =   "Media"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2850
         TabIndex        =   53
         Top             =   360
         Visible         =   0   'False
         Width           =   510
      End
   End
   Begin VB.TextBox txtReferencia 
      Height          =   315
      Left            =   1200
      TabIndex        =   0
      Top             =   600
      Width           =   2145
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5310
      Picture         =   "frmMovimientosPTmodificada.frx":41E7
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   8250
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4575
      Picture         =   "frmMovimientosPTmodificada.frx":47D2
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   8250
      Width           =   735
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   315
      Left            =   1425
      TabIndex        =   1
      Top             =   1725
      Width           =   12585
   End
   Begin VB.TextBox txtFolio 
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
      Height          =   390
      Left            =   1080
      TabIndex        =   9
      Top             =   105
      Width           =   1365
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4530
      Left            =   225
      TabIndex        =   6
      Top             =   3450
      Width           =   13935
      _Version        =   524288
      _ExtentX        =   24580
      _ExtentY        =   7990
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
      MaxCols         =   9
      MaxRows         =   1
      SpreadDesigner  =   "frmMovimientosPTmodificada.frx":4C2F
   End
   Begin VB.Label lbldestino 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacén Destino:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   5550
      TabIndex        =   50
      Top             =   1425
      Width           =   1575
   End
   Begin VB.Label lblAlmacenDestino 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   7650
      TabIndex        =   49
      Top             =   1425
      Width           =   2790
   End
   Begin VB.Label lblAlmacen 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1800
      TabIndex        =   41
      Top             =   1425
      Width           =   2790
   End
   Begin VB.Label lblConcepto 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1875
      TabIndex        =   39
      Top             =   1050
      Width           =   2790
   End
   Begin VB.Label lblFecha 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12525
      TabIndex        =   27
      Top             =   1275
      Width           =   1905
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Concepto:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   26
      Top             =   1050
      Width           =   825
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacén:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   25
      Top             =   1425
      Width           =   675
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Referencia:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   16
      Top             =   645
      Width           =   915
   End
   Begin VB.Label lblTotalCant 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   12945
      TabIndex        =   15
      Top             =   8160
      Width           =   915
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Tot. Prs.:"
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
      Left            =   11985
      TabIndex        =   14
      Top             =   8160
      Width           =   855
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   225
      TabIndex        =   13
      Top             =   1785
      Width           =   1155
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Left            =   11700
      TabIndex        =   12
      Top             =   975
      Width           =   1875
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   11925
      TabIndex        =   11
      Top             =   1275
      Width           =   555
   End
   Begin VB.Label Label1 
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
      Height          =   255
      Left            =   300
      TabIndex        =   10
      Top             =   150
      Width           =   735
   End
End
Attribute VB_Name = "frmMovimientosPTmodificada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset

Private Sub LlenaRsNavega()
    If rsNavega.State = 1 Then rsNavega.Close
    If optPorLote Then
        rsNavega.Open "select foliokardexpt from enckardexptporlotes", de.cn, adOpenKeyset, adLockReadOnly
    Else
        rsNavega.Open "select foliokardexpt from enckardexpt", de.cn, adOpenKeyset, adLockReadOnly
    End If
End Sub

Private Sub MuestraDatos()
    Dim i As Integer
    If Trim(txtFolio) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Dim rsDet As ADODB.Recordset
    Dim r As Integer
    Set rs = New ADODB.Recordset
    Set rsDet = New ADODB.Recordset

    limpiaObjetos
    
    If optPorLote Then
        rs.Open "select e.FolioKardexPT, e.fechamov, e.referencia, e.observaciones, e.almacen, c.cveconcepto, c.concepto, a.cvealmacen, a.almacen, e.fechareg " & _
            "from enckardexptporlotes e " & _
            "inner join conceptosmovpt c on e.concepto = c.cveconcepto " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "Where e.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    Else
        rs.Open "select e.FolioKardexPT, e.fechamov, e.referencia, e.observaciones, e.almacen, c.cveconcepto, c.concepto, a.cvealmacen, a.almacen, e.fechareg " & _
            "from enckardexpt e " & _
            "inner join conceptosmovpt c on e.concepto = c.cveconcepto " & _
            "inner join almacenes a on e.almacen = a.cvealmacen " & _
            "Where e.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
    End If
    
    If rs.RecordCount > 0 Then
        txtReferencia = rs!referencia
        txtObservaciones = rs!OBServaciones
'        If rs!Estatus = "C" Then lblEstatus = "ACTIVA"
'        If rs!Estatus = "X" Then lblEstatus = "CANCELADA"
'        If rs!Estatus = "A" Then lblEstatus = "APLICADA"
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!ALMACEN
        
        lblFecha = rs!fechareg
        btnAgregaRen.Enabled = False
        'SumaTotales

        lblIndica = "CONSULTA"

        If optPorLote Then
            rsDet.Open "select distinct d.foliokardexpt, d.renglon, d.lote, dp.producto, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.combinacion, vwp.marca, d.Cantidad " & _
                "from detkardexptporlotes d " & _
                "inner join lotes l on d.lote = l.lote " & _
                "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                "inner join vwProductos vwP on dp.producto = vwp.cveproducto " & _
                "Where d.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
        Else
            rsDet.Open "select d.foliokardexpt, d.renglon, d.lote, d.producto, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.combinacion, vwp.marca, d.Cantidad " & _
                "from detkardexpt d " & _
                "inner join vwProductos vwP on d.producto = vwp.cveproducto " & _
                "Where d.FolioKardexPT = " & Val(txtFolio), de.cn, adOpenKeyset, adLockReadOnly
        End If
        
        If rsDet.RecordCount > 0 Then
            rsDet.MoveFirst
            With sprDet
                .MaxRows = rsDet.RecordCount
                r = 1
                Do While Not rsDet.EOF
                    .Row = r
                    .Col = 1: .Text = rsDet!renglon
                    .Col = 2
                    If IsNull(rsDet!LOTE) Then .Text = "" Else .Text = rsDet!LOTE
                    .Col = 3: .Text = rsDet!producto
                    .Col = 4: .Text = rsDet!Estilo
                    .Col = 5: .Text = rsDet!Corrida
                    .Col = 6: .Text = rsDet!Combinacion
                    .Col = 7: .Text = rsDet!marca
                    .Col = 8: .Text = Format(rsDet!Cantidad, "#,##0")

                    rsDet.MoveNext
                    r = r + 1
                Loop
            End With

            SumaTotales
        End If

        optPorLote.Enabled = False
        optPorPares.Enabled = False
    Else
        limpiaObjetos
    End If
End Sub


Private Sub SumaTotales()
    Dim varTotPrs As Double
    Dim varTotImp As Double
    Dim r As Integer

    lblTotalCant = ""

    With sprDet
        If .MaxRows <= 0 Then Exit Sub

        For r = 1 To .MaxRows
            .Row = r
            .Col = 8: varTotPrs = varTotPrs + Val(Format(.Text, "#0"))
        Next

        lblTotalCant = Format(varTotPrs, "#,##0")
    End With
End Sub

Private Sub limpiaObjetos()
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtReferencia = ""
    txtObservaciones = ""
    sprDet.MaxRows = 0
    lblTotalCant = ""
    lblFecha = ""
    txtLote = ""
    btnAgregaRen.Enabled = True
    optPorLote.Enabled = True
    optPorPares.Enabled = True
    optLotesStock.Enabled = True
    optLotesMedias.Enabled = True
    OptParesMedias.Enabled = True
    OptMediasPares.Enabled = True
    txtAlmacenDestino = ""
    lblAlmacenDestino = ""
    txtAlmacenDestino.Visible = False
    lblAlmacenDestino.Visible = False
    lbLMedia.Visible = False
    txtMedia = ""
    txtMedia.Visible = False
    txtConcepto = ""
    txtAlmacen = ""
    txtConcepto.Enabled = True
    txtAlmacen.Enabled = True
    
    lblIndica = "NUEVO"
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error
    If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub

    Dim r As Double
    Dim varEfecto As String
    Dim varParesOriginalesDelLote As Double
    Dim varPrsYaIngresadosDeProd As Double
    Dim varTrans As Boolean
    Dim varLote As Double
    Dim varProcesoFinalizadorGeneral As Integer
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    varTrans = False

    ' Junio de 2020  Isra. en este módulo no se necesita usar las salidas por lote, ya que todo lo que sale debe ser de almacén de PT
    'If optPorLote Then If val(txtConcepto) > 50 Then MsgBox "No se permite generar salidas POR LOTE en este módulo", vbCritical, "Mensaje": Exit Sub

    If optPorLote Or optLotesStock Or optLotesMedias Then
        If Trim(txtLote) = "" Then MsgBox "Indique el lote", vbCritical, "Mensaje": txtLote.SetFocus: Exit Sub
    Else
        If Val(txtProducto) = 0 Then MsgBox "Indique un producto válido", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    End If

    If Trim(txtCant) = "" Or Val(Format(txtCant, "#0")) = 0 Then MsgBox "Indique la cantidad", vbCritical, "Mensaje": txtCant.SetFocus: Exit Sub
    If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    
    'PRIMERO TENGO QUE VALIDAR SI ES EL MOVIMIENTO LOTES A STOCK O LOTES A MEDIAS, VALIDAR QUE
    'EL LOTE ESTE INGRESADO EN EL ALMACEN Y QUE TENGA EXISTENCIA
    If optLotesStock Or optLotesMedias Then
        Dim RsLI As ADODB.Recordset
        Set RsLI = New ADODB.Recordset
        RsLI.Open "select * from inventarioptpor lotes where lote=" & txtLote & "", de.cn, adOpenKeyset, adLockReadOnly
        If RsLI.RecordCount > 0 Then
            If RsLI!ALMACEN <> Trim(txtAlmacen) Then
                MsgBox "El amacen de origen no corresponde a la ubicación del LOTE. el Origen es " & RsLI!ALMACEN & "", vbCritical, "Error"
                RsLI.Close
                Exit Sub
                
            End If
            
            If RsLI!Existencia <= 0 Then
                MsgBox "El LOTE no tiene existencia. el Origen es " & RsLI!ALMACEN & "", vbCritical, "Error"
                RsLI.Close
                Exit Sub
                
            End If
            
        Else
            MsgBox "El Lote no ha sido ingresado al almacen de PRODUCTO TERMINADO", vbInformation, "  Error "
            RsLI.Close
            Exit Sub
        
        End If
    End If
    
    de.cn.BeginTrans
    varTrans = True


    ' ISRA.  OBTENGO EL EFECTO QUE TIENE EL CONCEPTO ELEGIDO
    If rs.State = 1 Then rs.Close
    rs.Open "select * from conceptosMovPT where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        varEfecto = rs!Efecto
    Else
        MsgBox "No se localiza el concepto seleccionado. Verifique los datos", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rs.Close

    ' ISRA.  SI EL LA FORMA ES POR LOTES Y EL CONCEPTO ES UNA ENTRADA DE PRODUCCIÓN, VERIFICO QUE EL LOTE YA TENGA REGISTRO EN EL PROCESO FINALIZADOR GENERAL DE TODO EL PROCESO DE PRODUCCIÓN
    If optPorLote Then
        If varEfecto = "E" Then ' SI ES UNA ENTRADA
            If Val(txtConcepto) = 1 Then    ' concepto entrada de producción
                ' busco el proceso finalizador general
                If rs.State = 1 Then rs.Close   ' busco el último proceso de producción
                rs.Open "select * from procesosprod where finalizadorgeneral = 1", de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    varProcesoFinalizadorGeneral = rs!cveproceso
                Else
                    MsgBox "No se ha declarado un proceso finalizador general de producción para validar la salida de producción del lote. Proceso cancelado.", vbCritical, "Mensaje"
                    Exit Sub
                End If
                rs.Close
                'primero busco si es un lote sin avances si no valida que tenga proceso finalizador
                'si si es sin avances no lo valida
                rs.Open "select lote,sinavances from lotes where lote= " & Val(txtLote) & "", de.cn, adOpenKeyset, adLockReadOnly
                If rs!sinavances <> 1 Then
                    rs.Close

                    ' busco si el lote ya tuvo avance el proceso finalizador general
                    rs.Open "select * from avancesprod where lote = " & Val(txtLote) & " and cveproceso = " & varProcesoFinalizadorGeneral, de.cn, adOpenKeyset, adLockReadOnly
                    If rs.RecordCount <= 0 Then MsgBox "Lote no cuenta con registro en el proceso final de producción.", vbCritical, "Mensaje": txtLote = "": txtLote.SetFocus: de.cn.RollbackTrans: Exit Sub
                    rs.Close
                End If
            End If
        End If
    End If
    
    If optPorLote Then   ' SI ES POR LOTE        ----------------------------------------------------------------------------
        ' valido que no se haya agregado el lote con anterioridad
        With sprDet
            If .MaxRows > 0 Then
                r = 1
                .Col = 2
                For r = 1 To .MaxRows
                    .Row = r
                    If Val(.Text) = Val(txtLote) Then MsgBox "Lote ya agregado con anterioridad", vbCritical, "Mensaje": txtLote = "": de.cn.RollbackTrans: txtLote.SetFocus: Exit Sub
                Next
            End If
        End With

        ' obtengo la cantidad de pares por la que se generò el lote en producciòn
        If rs.State = 1 Then rs.Close
        rs.Open "select sum(totprsprogramados) as totprsprogramados from lotes where lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            varParesOriginalesDelLote = rs!TotPrsProgramados
        Else
            MsgBox "No se localiza el lote para validar la cantidad de pares por la que se generó en producción", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rs.Close

        If varEfecto = "E" Then ' SI ES ENTRADA POR LOTES
            '   VALIDACIONES DEL LOTE
            If Val(txtConcepto) = 1 Then   ' SI ES UNA ENTRADA DE PRODUCCIÒN VALIDO LOS PARES PENDIENTES DE INGRESAR DE PRODUCCIÒN

                '   --------------------------------------
                ' verifico que no se den entrada a mas pares que los que están pendientes de entrar de producción para ese lote
                varPrsYaIngresadosDeProd = 0
                If rs.State = 1 Then rs.Close
                ' busco el total de pares ya ingresados de producción para este lote
                rs.Open "select isnull(sum(cantidad), 0) as IngresadoDeProd " & _
                    "from enckardexptporlotes e " & _
                    "inner join detkardexptporlotes d on e.FolioKardexPT =  d.FolioKardexPT " & _
                    "Where e.Concepto = 1 And d.Lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    varPrsYaIngresadosDeProd = rs!IngresadoDeProd
                End If

                If (Val(Format(txtCant, "#0")) + varPrsYaIngresadosDeProd) > varParesOriginalesDelLote Then
                    MsgBox "Los pares que desea ingresar al almacén mas los ya ingresados para el lote   " & Val(txtLote) & ",   supera la cantidad de pares con la que se generó el lote en producción. Proceso cancelado" & vbCr & vbCr & "Pares producidos:  " & varParesOriginalesDelLote & vbCr & "Pares ingresados  :  " & varPrsYaIngresadosDeProd & vbCr & "Pares a ingresar  :  " & Val(Format(txtCant, "#0")), vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                '   ---------------------------------------


                '   **********************************
                If rs.State = 1 Then rs.Close
                rs.Open "select sum(existenciaenprod) as existenciaenprod from lotes where lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    If Val(Format(txtCant, "#0")) > rs!Existenciaenprod Then
                        MsgBox "Los pares a agregar son mayores que los pares que están pendientes de ingresar de producción. Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                Else
                    MsgBox "No se localiza lote para validar su existencia en producción. Proceso cancelado", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                '   ***********************************

            Else    ' Isra, SI LA ENTRADA ES POR CUALQUIER OTRO CONCEPTO VALIDO QUE NO SE LE DE ENTRADA A MAS PARES DEL LOS QUE TIENE EN LA TABLA DE DETPEDIDOS
                If Val(Format(txtCant, "#0")) > varParesOriginalesDelLote Then
                    MsgBox "La cantidad que desea ingresar al almacén, es mayor que la cantidad con la que se generó el lote en producción. Proceso cancelado", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If

                ' busco la existencia del lote de todos los almacenes donde pueda estar el lote
                rs.Open "select lote, sum(existencia) as existencia from inventarioptporlotes where lote = " & Val(txtLote) & " group by lote", de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    ' si ya està el lote en el inventario
                    If (Val(Format(txtCant, "#0")) + rs!Existencia) > varParesOriginalesDelLote Then
                        MsgBox "La cantidad que desea ingresar mas la existencia que ya tiene el lote en los inventario, supera la cantidad de pares con la que se generó el lote en producción. Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                Else
                    ' si aún no entra el lote al inventario
                    If Val(Format(txtCant, "#0")) > varParesOriginalesDelLote Then
                        MsgBox "La cantidad que desea ingresar supera la cantidad con la que se generó el lote. Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                End If
            End If


        ElseIf varEfecto = "S" Then ' SI ES SALIDA POR LOTES
            rs.Open "select * from inventarioptporlotes where almacen = " & Val(txtAlmacen) & " and lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                If Val(Format(txtCant, "#0")) > rs!Existencia Then MsgBox "La cantidad ingresada es mayor que la existencia del lote. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            Else
                MsgBox "No se localiza lote en el inventrio de PT para validar su existencia. Proceso cancelado", vbCritical, "Mensaje"
                de.cn.RollbackTrans
                Exit Sub
            End If
        End If

        ' agrego al grid por lotes
        With sprDet
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows

            .Col = 2: .Text = Val(txtLote)
            .Col = 3: .Text = Val(txtProducto)
            .Col = 4: .Text = Trim(lblEstilo)
            .Col = 5: .Text = Trim(lblCorrida)
            .Col = 6: .Text = Trim(lblComb)
            .Col = 7: .Text = Trim(lblMarca)
            .Col = 8: .Text = Format(Val(Format(txtCant, "#0")), "#,##0")
        End With



    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------

    End If
    ' SI ES POR PARES EL MOVIMIENTO         --------------------------------------------------------------------
    If optpares Then
        Dim varProducto As Double

        Dim varCantAgregada As Double
        Dim varAgregado As Boolean

        varAgregado = False

        varProducto = Val(txtProducto)

        ' verifico si ya se agregó el estilo, corrida y combinación
        With sprDet

'            '  verifico si el producto ya está agregado al grid, si es así, obtengo la acantidad agregada para las validaciones posteriores
            varCantAgregada = 0
            If .MaxRows > 0 Then
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 3:
                    If Trim(.Text) = varProducto Then .Col = 8: varCantAgregada = varCantAgregada + Val(Format(.Text, "#0"))
                Next
            End If

            '    cuando es por pares, solo se valida los movimientos de las salidas, ya que las entradas, pueden darle entradas a las cantidades que ellos quieran
            If varEfecto = "S" Then  ' si es salida, verifico existencias
                rs.Open "select * from inventariopt where almacen = " & Val(txtAlmacen) & " and producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    If rs!Existencia < (varCantAgregada + Val(Format(txtCant, "#0"))) Then MsgBox "La cantidad deseada supera la existencia del producto", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                Else
                    MsgBox "No existe el producto en el inventario para el almacén seleccionado. Proceso cancelado", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            End If

            ' si todo es correcto, verifico si ya existe el producto para agregar la cantidad, si no es asi, agrego el renglón nuevo
            If .MaxRows > 0 Then
                    varProducto = Val(txtProducto)

                    For r = 1 To .MaxRows
                        .Row = r
                        .Col = 3:
                        If Trim(.Text) = varProducto Then
                            .Col = 8
                            .Text = Format(Val(Format(.Text, "#0")) + Val(Format(txtCant, "#0")), "#,##0")
                            varAgregado = True
                        End If
                    Next
                End If

                If varAgregado = False Then ' si no se agregó a un producto ya existente, agrego un renglón nuevo
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    .Col = 2: .Text = Val(txtLote)
                    .Col = 3: .Text = Val(txtProducto)
                    .Col = 4: .Text = lblEstilo
                    .Col = 5: .Text = lblCorrida
                    .Col = 6: .Text = lblComb
                    .Col = 7: .Text = lblMarca
                    .Col = 8: .Text = Val(Format(txtCant, "#0"))
                End If
        End With
    End If

    de.cn.CommitTrans
    varTrans = False

    SumaTotales

    txtProducto = ""
    txtCant = ""
    txtLote = ""

    optPorLote.Enabled = False
    optPorPares.Enabled = False
    optLotesStock.Enabled = False
    optLotesMedias.Enabled = False
    OptParesMedias.Enabled = False
    ' deshabilito los combo de conceptos y almcèn para evitar errores en las valdiaciones
    txtConcepto.Enabled = False
    txtAlmacen.Enabled = False


    If optPorLote Then txtLote.SetFocus Else txtProducto.SetFocus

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
            txtFolio = !foliokardexpt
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
    'On Error GoTo error

    If lblIndica <> "NUEVO" Then MsgBox "No se permite modifica movimientos", vbCritical, "Mensaje": Exit Sub

    If MsgBox(" ¿  Desea generar una entrada al almacén  :  " & UCase(Trim(lblAlmacen)) & "   ?", vbQuestion + vbYesNo + vbDefaultButton2, " ¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub

    If Val(Format(lblTotalCant)) <= 0 Then MsgBox "No hay pares capturados para la devolución", vbCritical, "Mensaje": Exit Sub
    If sprDet.MaxRows <= 0 Then MsgBox "No hay detalle para almacenar en la devolución", vbCritical, "Mensaje": Exit Sub

    ' si es salida por lotes no se debe permitir en este módulo
    'If Val(txtConcepto) >= 50 And optPorLote Then MsgBox "No se permite realizar salidas por lotes en este módulo, ya que el inventario se encuentra por pares. Proceso cancelado", vbCritical, "Mensaje": Exit Sub

    '  2020/08/22 ISRA. No permitir dar entradas por devolución  en este mòdulo, ya que al usar ese concepto se debe generar una NC para el cliente, para eso usar el módulo de devoluciones.
    If Val(txtConcepto) = 3 Then MsgBox "No se permite realizar ENTRADAS POR DEVOLUCIÓN en este módulo. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    '  2020/08/22 ISRA. No permitir dar salidas por devolución  en este mòdulo, ya que al usar ese concepto se debe generar una NC para el para el proveedor (maquilador) del producto, para eso usar el módulo de devoluciones a proveedores.
    If Val(txtConcepto) = 7 Then MsgBox "No se permite realizar SALIDAS POR DEVOLUCIÓN en este módulo. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtConcepto) = 5 Then MsgBox "No se permite realizar SALIDAS POR VENTAS en este módulo. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtConcepto) = 4 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de VENTAS a CLIENTES.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub


    Dim varFolioKardexPT As Double
    Dim varCadenaK As String
    Dim varTrans As Boolean
    Dim varAlmacen As Integer
    Dim varEstilo As String
    Dim varCorrida As Integer
    Dim varDescCorr As String
    Dim varDescComb As String
    Dim varComb As Integer
    Dim varCantPrs As Integer
    Dim varEfecto As String
    Dim varLote As Double
    Dim varFormaES As String
    Dim r As Integer
    Dim varParesRen As Double
    Dim varProducto As Double
    Dim varParesOriginalesDelLote As Double
    Dim varPrsYaIngresadosDeProd As Double
    Dim varPrsAIngresarXLote As Double
    Dim varPrsRestantes As Double
    
    Dim rsInv As ADODB.Recordset
    Dim rs As ADODB.Recordset
    Dim rsLotesAgrupados As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsInv = New ADODB.Recordset
    Set rsLotesAgrupados = New ADODB.Recordset
    
    If optPorPares Then varFormaES = "POR PARES"
    If optPorLote Then varFormaES = "POR LOTE"

    de.cn.BeginTrans
    varTrans = True

    ' OBTENGO EL EFECTO QUE TIENE EL CONCEPTO ELEGIDO
    rs.Open "select * from conceptosMovPT where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        varEfecto = rs!Efecto
    Else
        MsgBox "No se localiza el concepto seleccionado. Verifique los datos", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rs.Close


    ' valido las existencias    &&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    With sprDet
        If optPorLote Then  ' MOVIMEINTO POR LOTES
            If varEfecto = "E" Then ' SI ES ENTRADA POR LOTES
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 2: varLote = Val(.Text)  ' columna del lote
                    .Col = 8: varParesRen = Val(Format(.Text, "#0"))    ' columna de total de pares en el renglón

                    ' RECUPERO LOS PARES CON LOS QUE SE GENERÒ EL LOTE EN EL DETALLE DEL PEDIDO
                    varParesOriginalesDelLote = 0
                    If rs.State = 1 Then rs.Close
                    rs.Open "select sum(totprsprogramados) as TotPrsProgramados from lotes where lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                    If rs.RecordCount > 0 Then
                        varParesOriginalesDelLote = rs!TotPrsProgramados
                    Else
                        MsgBox "No se localiza el lote para obtener los pares con los que se generó para producción. Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If


                    If Val(txtConcepto) = 1 Then   ' SI ES UNA ENTRADA DE PRODUCCIÒN VALIDO LOS PARES PENDIENTES DE INGRESAR DE PRODUCCIÒN
                        '   --------------------------------------
                        ' verifico que no se den entrada a mas pares que los que están pendientes de entrar de producción para ese lote
                        varPrsYaIngresadosDeProd = 0
                        If rs.State = 1 Then rs.Close
                        ' busco el total de pares ya ingresados de producción para este lote
                        rs.Open "select isnull(sum(cantidad), 0) as IngresadoDeProd " & _
                            "from enckardexptporlotes e " & _
                            "inner join detkardexptporlotes d on e.FolioKardexPT =  d.FolioKardexPT " & _
                            "Where e.Concepto = 1 And d.Lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                        If rs.RecordCount > 0 Then
                            varPrsYaIngresadosDeProd = rs!IngresadoDeProd
                        End If

                        If (varParesRen + varPrsYaIngresadosDeProd) > varParesOriginalesDelLote Then
                            MsgBox "La cantidad que desea ingresar al almacén mas los pares ya ingresados de producción para el lote   " & varLote & ",   supera la cantidad de pares con la que se generó el lote en producción. Proceso cancelado", vbCritical, "Mensaje"
                            de.cn.RollbackTrans
                            Exit Sub
                        End If
                        '   ---------------------------------------


                        '   ****************************************
                        ' comparo los pares que se quieren ingresar al almacèn contra los pares que se tienen en producción
                        If rs.State = 1 Then rs.Close
                        rs.Open "select sum(existenciaenprod) as existenciaenprod from lotes where lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                        If rs.RecordCount > 0 Then
                            If varParesRen > rs!Existenciaenprod Then
                                MsgBox "Los pares a agregar para el lote  " & varLote & "   son mayores que los pares que están pendientes de ingresar de producción. Proceso cancelado", vbCritical, "Mensaje"
                                de.cn.RollbackTrans
                                Exit Sub
                            End If
                        Else
                            MsgBox "No se localiza lote para validar su existencia en producción. Proceso cancelado", vbCritical, "Mensaje"
                            de.cn.RollbackTrans
                            Exit Sub
                        End If
                        '   *****************************************
                    Else    ' SI LA ENTRADA ES POR CUALQUIER OTRO CONCEPTO VALIDO QUE NO SE LE DE ENTRADA A MAS PARES DEL LOS QUE TIENE EN LA TABLA DE DETPEDIDOS
                        '   /////////////////////////////////////
                        ' busco la existencia del lote de todos los almacenes donde pueda estar el lote
                        If rs.State = 1 Then rs.Close
                        rs.Open "select lote, sum(existencia) as existencia from InventarioPTPorLotes where lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
                        If rs.RecordCount > 0 Then
                            ' si ya està el lote en el inventario
                            If (varParesRen + rs!Existencia) > varParesOriginalesDelLote Then
                                MsgBox "La cantidad que desea ingresar mas la existencia que ya tiene el lote en los inventario, supera la cantidad de pares con la que se generó el lote en producción. Proceso cancelado", vbCritical, "Mensaje"
                                de.cn.RollbackTrans
                                Exit Sub
                            End If
                        Else
                            ' si aún no entra el lote al inventario
                            If varParesRen > varParesOriginalesDelLote Then
                                MsgBox "La cantidad que desea ingresar supera la cantidad con la que se generó el lote. Proceso cancelado", vbCritical, "Mensaje"
                                de.cn.RollbackTrans
                                Exit Sub
                            End If
                        End If
                        '   /////////////////////////////////////
                    End If
                Next

            ElseIf varEfecto = "S" Then ' SI ES SALIDA POR LOTES
                For r = 1 To .MaxRows
                    .Row = r
                    .Col = 2: varLote = Val(.Text)  ' columna del lote
                    .Col = 8: varParesRen = Val(Format(.Text, "#0"))    ' columna de total de pares en el renglón
                    
                    If rs.State = 1 Then rs.Close
                    rs.Open "select * from inventarioptporlotes where almacen = " & Val(txtAlmacen) & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                    If rs.RecordCount > 0 Then
                        If varParesRen > rs!Existencia Then MsgBox "La cantidad ingresada es mayor que la existencia del lote  " & varLote & ".   Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    Else
                        MsgBox "No se localiza lote en el inventrio de PT para validar su existencia. Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                Next
            Else    ' si por error se genera un concpeto con un efecto que no es E o S
                MsgBox "No se reconoce el tipo de efecto que tiene la cuenta. Avise a su prveedor de sistemas.", vbCritical, "Mensaje"
                de.cn.RollbackTrans
                Exit Sub
            End If

        ' POR PARES SUELTOS
        ' POR PARES SUELTOS
        ElseIf optPorPares Or optLotesStock Then ' POR PARES SUELTOS
            With sprDet
                If varEfecto = "S" Then ' si es salida
                    For r = 1 To .MaxRows
                        .Row = r
                        .Col = 3: varProducto = Val(.Text)
                        .Col = 8: varParesRen = Val(Format(.Text, "#0"))

                        If rs.State = 1 Then rs.Close
                        rs.Open "select * from inventariopt where almacen = " & Val(txtAlmacen) & " and producto = " & varProducto
                        If rs.RecordCount > 0 Then
                            If varParesRen > rs!Existencia Then
                                MsgBox "La cantidad deseada del producto  " & varProducto & ",  renglón    " & r & "   es mayor que las existencias del producto. Proceso cancelado", vbCritical, "Mensaje"
                                de.cn.RollbackTrans
                                Exit Sub
                            End If
                        Else
                            MsgBox "No hay existencias para el producto   " & varProducto & ". Proceso cancelado", vbCritical, "Mensaje"
                            de.cn.RollbackTrans
                            Exit Sub
                        End If
                    Next
                End If
            End With
        End If
    End With
    '   fin de validaciones de la existencia    &&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    
    '   SI LAS EXISTENCIAS SON CORRECTAS AHORA SI AFECTO LOS INVENTARIOS
    
    ' OBTENGO LOS FOLIOS DEL KARDEX
    If rs.State = 1 Then rs.Close
    If optPorPares Or optLotesStock Then
        rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardexPT from enckardexpt", de.cn, adOpenKeyset, adLockReadOnly
        varFolioKardexPT = rs!foliokardexpt
    Else
        If optPorLote Then
            rs.Open "select isnull(max(foliokardexpt), 0) + 1  as FolioKardexPT from enckardexptporlotes", de.cn, adOpenKeyset, adLockReadOnly
            varFolioKardexPT = rs!foliokardexpt
        End If
    End If
    
    ' inserto encabezados
    If optPorLote Then
        de.cn.Execute "insert enckardexptporlotes values(" & varFolioKardexPT & ", " & Val(txtConcepto) & ", " & Val(txtAlmacen) & ", '" & Trim(txtReferencia) & "', '" & Trim(txtObservaciones) & "', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "')"
    Else
        If optPorPares Or optLotesStock Then
            de.cn.Execute "insert enckardexpt values(" & varFolioKardexPT & ", " & Val(txtConcepto) & ", " & Val(txtAlmacen) & ", '" & Trim(txtReferencia) & "', '" & Trim(txtObservaciones) & "', '" & FechaServidor & "', '" & varUsuario & "', '" & FechaYHoraServidor & "')"
        End If
    End If

    ' inserto detalles
    With sprDet
        For r = 1 To .MaxRows
            .Row = r

            varCadenaK = varFolioKardexPT & ", " & r

            .Col = 2:   ' lote
                varLote = Val(.Text)
                If optPorLote Then varCadenaK = varCadenaK & ", " & Val(.Text)
            .Col = 3:   ' producto
                If optPorPares Or optLotesStock Then varCadenaK = varCadenaK & ", " & Trim(.Text)
                varProducto = Trim(.Text)
            .Col = 8:   ' Cantidad pares
                
                If optLotesStock Then
                    varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0")) & ", " & varLote
                Else
                    If optPorLote Then
                        varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0"))
                    Else
                        If optPorPares Then
                            varCadenaK = varCadenaK & ", " & Val(Format(.Text, "#0")) & ", 0"
                        End If
                    End If
                    
                
                End If
                
                varCantPrs = Val(Format(.Text, "#0"))

            If optPorLote Then
                de.cn.Execute "insert detkardexptPorlotes values(" & varCadenaK & ")"
            Else
                If optPorPares Or optLotesStock Then
                    de.cn.Execute "insert detkardexpt values(" & varCadenaK & ")"
                End If
            End If
            
            If varEfecto = "E" Then  ' SI ES ENTRADA
                If optPorLote Then ' descuento al lote la existencia, para que ya no se muestre en producción y llevar el cotrol de lo que ya entró al almacén de producción

                    ' recupero todos los renglones del lote de la tabla del lote para ir descontando a su existencia los pares que se van ingresando al almacén
                    If rsLotesAgrupados.State = 1 Then rsLotesAgrupados.Close
                    rsLotesAgrupados.Open "select * from lotes where lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                    If rsLotesAgrupados.RecordCount > 0 Then
                        rsLotesAgrupados.MoveFirst
                        varPrsRestantes = varCantPrs    ' pares indicado a ingresar al inventario del lote
                        
                        Do While Not rsLotesAgrupados.EOF
                            ' voy afectando la existencia de cada lote agrupado en la tabla de lotes
                            If varPrsRestantes > 0 Then
                                If varPrsRestantes < rsLotesAgrupados!Existenciaenprod Then ' si los pares a descontar son menores que la existencia del lote
                                    de.cn.Execute "update lotes set existenciaenprod = existenciaenprod - " & varPrsRestantes & " where lote = " & varLote & " and pedido = " & rsLotesAgrupados!pedido & " and renpedido = " & rsLotesAgrupados!renpedido
                                    varPrsRestantes = varPrsRestantes - varPrsRestantes
                                Else    ' si los pares a descontar son mayores o iguales a la existencia del lote
                                    de.cn.Execute "update lotes set existenciaenprod = existenciaenprod - " & rsLotesAgrupados!Existenciaenprod & " where lote = " & varLote & " and pedido = " & rsLotesAgrupados!pedido & " and renpedido = " & rsLotesAgrupados!renpedido
                                    varPrsRestantes = varPrsRestantes - rsLotesAgrupados!Existenciaenprod
                                End If
                                
                            End If
                            rsLotesAgrupados.MoveNext
                        Loop
                        
                        ' 2020/07/15  ISRA. Se supone ques el siguiente mensaje nunca se debe presentar, si se presenta hay que revisar el error al descontar los pares a los lotes en la líneas de código anterior
                        ' valido que no se generen negativos en la variable varPrsRestantes,
                        ' si se generan negativos es pq no estoy descontando bien los pares a cada lote cuando estos son agrupados
                        If varPrsRestantes < 0 Then MsgBox "Se generaron negativos al decontar los pares en la existencia de los lotes. Informe a sistemas. Proceso cancelado.", vbCritical, "ERROR": de.cn.RollbackTrans: Exit Sub
                        
                        ' se supone que el total de los pares del lote debe coicidir con la cantidad que se va a ingresar al almacén, ya que el lote siempre de da entrada en su totalidad, por lo que este mensaje no se debe de mostrar nunca
                        If varPrsRestantes <> 0 Then MsgBox "Existe una inconsistencia entre la cantidad de pares a ingresar al almacén y la existencia del lote  " & varLote & " . Veifíquela.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        
                    Else
                        MsgBox "Error al localizar el lote para actualizar su existencia. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    End If
                    
                    If rsInv.State = 1 Then rsInv.Close
                    rsInv.Open "select * from inventarioptPorLotes where almacen = " & Val(txtAlmacen) & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                    If rsInv.RecordCount > 0 Then
                        de.cn.Execute "update inventarioPTPorLotes set existencia = existencia + " & varCantPrs & " where almacen = " & Val(txtAlmacen) & " and lote = " & varLote
                    Else
                        de.cn.Execute "insert InventarioPTPorLotes values(" & Val(txtAlmacen) & ", " & varLote & ", " & varCantPrs & ")"
                    End If
                Else    ' SI ES UNA ENTRADA POR PARES o de lotes a stock
                    If optPorPares Or optLotesStock Then
                        ' REVISO SI YA EXISTE EL PRODUCTO EN EL INVENTARIO Y ALMACÉN SELECCIONADO
                        If rsInv.State = 1 Then rsInv.Close
                        rsInv.Open "select * from inventarioPT where almacen = " & Val(txtAlmacen) & " and producto = " & varProducto, de.cn, adOpenKeyset, adLockReadOnly
                        If rsInv.RecordCount > 0 Then   ' si ya existe el producto en el inventario por pares solo actualizao
                            de.cn.Execute "update inventariopt set existencia = existencia + " & varCantPrs & " where almacen = " & Val(txtAlmacen) & " and producto = " & varProducto
                        Else    ' si no existe el producto en el inventario lo inserto
                            de.cn.Execute "Insert into inventariopt values (" & Val(txtAlmacen) & ", " & varProducto & ", " & varCantPrs & ")"
                        End If
                        
                        '****************************aqui va lo de la entrada de lotes a pares
                        
                        If optLotesStock Then
                        ' recupero todos los renglones del lote de la tabla del lote para ir descontando a su existencia los pares que se van ingresando al almacén
                            If rsLotesAgrupados.State = 1 Then rsLotesAgrupados.Close
                            rsLotesAgrupados.Open "select * from lotes where lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                            If rsLotesAgrupados.RecordCount > 0 Then
                                rsLotesAgrupados.MoveFirst
                                varPrsRestantes = varCantPrs    ' pares indicado a ingresar al inventario del lote
                                
                                Do While Not rsLotesAgrupados.EOF
                                    ' voy afectando la existencia de cada lote agrupado en la tabla de lotes
                                    If varPrsRestantes > 0 Then
                                        If varPrsRestantes < rsLotesAgrupados!Existenciaenprod Then ' si los pares a descontar son menores que la existencia del lote
                                            de.cn.Execute "update lotes set existenciaenprod = existenciaenprod - " & varPrsRestantes & " where lote = " & varLote & " and pedido = " & rsLotesAgrupados!pedido & " and renpedido = " & rsLotesAgrupados!renpedido
                                            varPrsRestantes = varPrsRestantes - varPrsRestantes
                                        Else    ' si los pares a descontar son mayores o iguales a la existencia del lote
                                            de.cn.Execute "update lotes set existenciaenprod = existenciaenprod - " & rsLotesAgrupados!Existenciaenprod & " where lote = " & varLote & " and pedido = " & rsLotesAgrupados!pedido & " and renpedido = " & rsLotesAgrupados!renpedido
                                            varPrsRestantes = varPrsRestantes - rsLotesAgrupados!Existenciaenprod
                                        End If
                                        
                                    End If
                                    rsLotesAgrupados.MoveNext
                                Loop
                                
                                ' 2020/07/15  ISRA. Se supone ques el siguiente mensaje nunca se debe presentar, si se presenta hay que revisar el error al descontar los pares a los lotes en la líneas de código anterior
                                ' valido que no se generen negativos en la variable varPrsRestantes,
                                ' si se generan negativos es pq no estoy descontando bien los pares a cada lote cuando estos son agrupados
                                If varPrsRestantes < 0 Then MsgBox "Se generaron negativos al decontar los pares en la existencia de los lotes. Informe a sistemas. Proceso cancelado.", vbCritical, "ERROR": de.cn.RollbackTrans: Exit Sub
                                
                                ' se supone que el total de los pares del lote debe coicidir con la cantidad que se va a ingresar al almacén, ya que el lote siempre de da entrada en su totalidad, por lo que este mensaje no se debe de mostrar nunca
                                If varPrsRestantes <> 0 Then MsgBox "Existe una inconsistencia entre la cantidad de pares a ingresar al almacén y la existencia del lote  " & varLote & " . Veifíquela.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                                
                            Else
                                MsgBox "Error al localizar el lote para actualizar su existencia. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                            End If
                            
                            End If
                            '*****************************fin de lo de la entrada de lotes a pares
                        
                        
                        
                        
                    End If 'fin de la entrada con opcion optpares y optlotespares
                End If
            Else    ' SI ES SALIDA
                If optPorPares Then ' SI ES UNA ENTRADA POR PARES
                    If rsInv.State = 1 Then rsInv.Close
                    rsInv.Open "select * from inventarioPT where almacen = " & Val(txtAlmacen) & " and producto = " & varProducto, de.cn, adOpenKeyset, adLockReadOnly
                    If rsInv.RecordCount > 0 Then
                        ' valido nuevamente la existencia
                        If rsInv!Existencia < varCantPrs Then MsgBox "La existencia del " & vbCr & "producto  : " & varProducto & vbCr & "Almacén  :  " & lblAlmacen & vbCr & " es menor a la cantidad deseada", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    
                        de.cn.Execute "update inventariopt set existencia = existencia - " & varCantPrs & " where almacen = " & Val(txtAlmacen) & " and producto = " & varProducto
                    Else
                        MsgBox "No existe el registro con producto  :  " & varProducto & vbCr & ", Almacén  :   " & lblAlmacen & vbCr & "Proceso cancelado ", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                Else    ' SI ES UN SALIDA POR LOTES
                    If rsInv.State = 1 Then rsInv.Close
                    rsInv.Open "select * from inventarioPTPorLotes where almacen = " & Val(txtAlmacen) & " and lote = " & varLote, de.cn, adOpenKeyset, adLockReadOnly
                    If rs.RecordCount > 0 Then
                        If rsInv!Existencia < varCantPrs Then MsgBox "Lote con existencia menor a la que deses dar salida. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        
                        de.cn.Execute "update inventarioPTPorLotes set existencia = existencia - " & varCantPrs & " where almacen = " & Val(txtAlmacen) & " and lote = " & varLote
                    Else
                        MsgBox "No existe lote en inventario con número :  " & varLote & "  Proceso cancelado.", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                End If
            End If
        Next
    End With

    de.cn.CommitTrans
    varTrans = False
    MsgBox "Datos almacenados correctamente", vbInformation, "Mensaje"
    limpiaObjetos
    txtFolio = varFolioKardexPT
    
    MuestraDatos
    rsNavega.Requery
    rsNavega.MoveLast
    
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    If lblIndica = "NUEVO" Then MsgBox "Folio no almacenado. No se permite imprimirlo", vbCritical, "Mensaje": Exit Sub
    If Trim(txtFolio) = "" Then MsgBox "Induque el folio", vbCritical, "Mensaje"

    With arMovAlmacenPT
        .adoDatos.ConnectionString = de.cn.ConnectionString
        If optPorPares Then
            .adoDatos.Source = "select e.foliokardexpt, e.referencia, c.Concepto, a.cvealmacen, a.Almacen, 'POR PARES' as formaes, e.observaciones, e.fechareg, d.renglon, 0 AS Lote, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.Combinacion, d.cantidad, e.observaciones " & _
                "from enckardexpt e " & _
                "inner join Almacenes a on e.Almacen = a.cveAlmacen " & _
                "inner join ConceptosMovPT c on e.Concepto = c.cveconcepto " & _
                "inner join detkardexpt d on e.foliokardexpt = d.FolioKardexPT " & _
                "inner join vwProductos vwP on d.producto = vwp.cveproducto " & _
                "where e.FolioKardexPT = " & Val(txtFolio)
        Else
            .adoDatos.Source = "select e.foliokardexpt, e.referencia, c.Concepto, a.cvealmacen, a.Almacen, 'POR LOTES' as formaes, e.observaciones, e.fechareg " & _
                ", d.renglon, d.lote, vwp.Estilo, vwp.cvecorrida, vwp.Corrida, vwp.cvecombinacion, vwp.Combinacion, d.cantidad, e.observaciones " & _
                "from EncKardexPTPorLotes e " & _
                "inner join Almacenes a on e.Almacen = a.cveAlmacen " & _
                "inner join ConceptosMovPT c on e.Concepto = c.cveconcepto " & _
                "inner join DetKardexPTPorLotes d on e.foliokardexpt = d.FolioKardexPT " & _
                "inner join (select distinct lote, pedido, renPedido from lotes) l on d.Lote = l.Lote " & _
                "inner join DetPedidos dp on l.pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
                "inner join vwProductos vwP on dp.producto = vwp.cveproducto " & _
                "Where e.FolioKardexPT = " & Val(txtFolio)
        End If
        
        .lblFecImp = FechaYHoraNormalServidor
        .PageSettings.LeftMargin = 700
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 600
        .PageSettings.BottomMargin = 200
        .PageSettings.PaperSize = 1

        .Show

    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtFolio = ""
    limpiaObjetos
    lblIndica = "NUEVO"
    txtReferencia.SetFocus
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .RecordCount > 0 Then
            .MoveFirst
            txtFolio = !foliokardexpt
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
        If .RecordCount > 0 Then
            .MoveNext

            If .EOF Then .MoveLast
            txtFolio = !foliokardexpt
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
        If rsNavega.RecordCount > 0 Then
            .MoveLast

            txtFolio = !foliokardexpt
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cboAlmacen_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtObservaciones.SetFocus: Exit Sub
    KeyAscii = 0
End Sub

Private Sub Form_Load()
    On Error GoTo error
    sprDet.MaxRows = 0
    lblIndica = "NUEVO"

    Set rsNavega = New ADODB.Recordset
    LlenaRsNavega
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optLotesMedias_Click()
lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtAlmacen = ""
    lblAlmacen = ""
    lblAlmacenDestino = ""
    txtAlmacenDestino = ""
    lbldestino.Visible = True
    txtAlmacenDestino.Visible = True
    lblAlmacenDestino.Visible = True
    txtMedia.Visible = False
    lbLMedia.Visible = False
    txtLote.Visible = True
    lblLote.Visible = True
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub optLotesStock_Click()
lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtAlmacen = ""
    lblAlmacen = ""
    lblAlmacenDestino = ""
    txtAlmacenDestino = ""
    lbldestino.Visible = True
    txtAlmacenDestino.Visible = True
    lblAlmacenDestino.Visible = True
    txtMedia.Visible = False
    lbLMedia.Visible = False
    txtLote.Visible = True
    lblLote.Visible = True
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub OptMediasPares_Click()
lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtAlmacen = ""
    lblAlmacen = ""
    lblAlmacenDestino = ""
    txtAlmacenDestino = ""
    lbldestino.Visible = True
    txtAlmacenDestino.Visible = True
    lblAlmacenDestino.Visible = True
    txtMedia.Visible = True
    lbLMedia.Visible = True
    txtLote.Visible = False
    lblLote.Visible = False
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub OptParesMedias_Click()
lblLote.Visible = False
    txtLote.Visible = False
    txtAlmacen = ""
    lblAlmacen = ""
    lblAlmacenDestino = ""
    txtAlmacenDestino = ""
    lbldestino.Visible = True
    txtAlmacenDestino.Visible = True
    lblAlmacenDestino.Visible = True
    txtMedia.Visible = False
    lbLMedia.Visible = False
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub optPorLote_Click()
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    txtAlmacen = ""
    lblAlmacen = ""
    lblAlmacenDestino = ""
    txtAlmacenDestino = ""
    lbldestino.Visible = False
    txtAlmacenDestino.Visible = False
    lblAlmacenDestino.Visible = False
    txtMedia.Visible = False
    lbLMedia.Visible = False
    txtLote.Visible = True
    lblLote.Visible = True
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub optPorPares_Click()
    lblLote.Visible = False
    txtLote.Visible = False
    txtAlmacen = ""
    lblAlmacen = ""
    lblAlmacenDestino = ""
    txtAlmacenDestino = ""
    lbldestino.Visible = False
    txtAlmacenDestino.Visible = False
    lblAlmacenDestino.Visible = False
    txtMedia.Visible = False
    lbLMedia.Visible = False
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
    sprDet.MaxRows = 0
    txtReferencia.SetFocus
    LlenaRsNavega
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    If Col = 9 Then
        If lblIndica <> "NUEVO" Then MsgBox "No se permite modificar registro", vbCritical, "Mensaje": Exit Sub

        sprDet.DeleteRows Row, 1
        sprDet.MaxRows = sprDet.MaxRows - 1

        SumaTotales
        If optPorLote Then txtLote.SetFocus Else txtProducto.SetFocus
    End If
End Sub


Private Sub txtAlmacen_Change()
    lblAlmacen = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesPT"
            frmAyudaCatalogos.Show 1
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then txtObservaciones.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    If Trim(txtAlmacen) = "" Then Cancel = True
    If optPorLote = False And optPorPares = False And optLotesStock = False Then
        MsgBox "seleccione primero La forma de movimiento"
        Cancel = True
        txtAlmacen = ""
        txtAlmacen.SetFocus
        Exit Sub
    End If
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where tipo = 'PT' and cvealmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If optPorLote Then
            If rs!clase = "S" Or rs!clase = "M" Then
                MsgBox "Almacen no valido ya que no es para entrada x Lotes"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        If optPorPares Then
            If rs!clase = "L" Or rs!clase = "M" Then
                MsgBox "Almacen no valido ya que no es para entrada x Lotes"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If

        If optLotesStock Then
            If rs!clase <> "L" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para  Lotes"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        If optLotesMedias Then
            If rs!clase <> "L" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para  Lotes"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        If OptParesMedias Then
            If rs!clase <> "S" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para entrada x Lotes"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        If OptMediasPares Then
            If rs!clase <> "M" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para entrada x Lotes"
                txtAlmacen = ""
                lblAlmacen = ""
                Exit Sub
            End If
        End If
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!ALMACEN
    Else
        MsgBox "No existe almacen con la clave indicada", vbCritical, "Mensaje"
        txtAlmacen = ""
        lblAlmacen = ""
    End If
End Sub

Private Sub txtAlmacenDestino_KeyPress(KeyAscii As Integer)
If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacenDestino) = "" Then
            varAyudaCatalogo = "AlmacenesPT"
            frmAyudaCatalogos.Show 1
            txtAlmacenDestino = varcveAyuda
        End If
        
        txtAlmacenDestino_Validate True
        If Trim(txtAlmacenDestino) <> "" Then txtObservaciones.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtAlmacenDestino_Validate(Cancel As Boolean)
If Trim(txtAlmacenDestino) = "" Then Cancel = True
    If optPorLote = False And optPorPares = False And optLotesStock = False And optLotesMedias = False And OptParesMedias = False And OptMediasPares = False Then
        MsgBox "seleccione primero La forma de movimiento"
        Cancel = True
        txtAlmacenDestino = ""
        txtAlmacenDestino.SetFocus
        Exit Sub
    End If
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where tipo = 'PT' and cvealmacen = " & Val(txtAlmacenDestino), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If optPorLote Then
            
                MsgBox "esta forma no utiliza Almacen Destino"
                txtAlmacenDestino = ""
                lblAlmacenDestino = ""
                Exit Sub
            
        End If
        If optPorPares Then
            
                MsgBox "Esta forma no utiliza almacen Destino"
                txtAlmacenDestino = ""
                lblAlmacenDestino = ""
                Exit Sub
            
        End If

        If optLotesStock Then
            If rs!clase <> "S" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para  Pares"
                txtAlmacenDestino = ""
                lblAlmacenDestino = ""
                Exit Sub
            End If
        End If
        If optLotesMedias Then
            If rs!clase <> "M" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para  Medias"
                txtAlmacenDestino = ""
                lblAlmacenDestino = ""
                Exit Sub
            End If
        End If
        If OptParesMedias Then
            If rs!clase <> "M" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para entrada x Medias"
                txtAlmacenDestino = ""
                lblAlmacenDestino = ""
                Exit Sub
            End If
        End If
        If OptMediasPares Then
            If rs!clase <> "S" And rs!clase <> "A" Then
                MsgBox "Almacen no valido ya que no es para entrada x Pares"
                txtAlmacenDestino = ""
                lblAlmacenDestino = ""
                Exit Sub
            End If
        End If
        txtAlmacenDestino = rs!cvealmacen
        lblAlmacenDestino = rs!ALMACEN
    Else
        MsgBox "No existe almacen con la clave indicada", vbCritical, "Mensaje"
        txtAlmacenDestino = ""
        lblAlmacenDestino = ""
    End If
End Sub

Private Sub txtCant_Change()
    ' 2020/02/20  Alma me comenta que cuando es por lotes, no se permite editar la cantidad, ya que el lote siempre debe entrar en su totalidad
    
    'CalculaImprteRen
End Sub

Private Sub txtCant_GotFocus()
    SeleccionaTexto txtCant
End Sub

Private Sub txtCant_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    'If optPorLote Then KeyAscii = 0: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub




'Private Sub txtComb_KeyPress(KeyAscii As Integer)
'    KeyAscii = 0
''    On Error GoTo error
''    If optPorLote Then KeyAscii = 0: Exit Sub
''    If KeyAscii = 13 Then
''        If Trim(txtComb) = "" Then
''            varAyudaCatalogo = "Combinaciones"
''            varEstiloAyuda = Trim(txtEstilo)
''            frmAyudaCatalogos.Show 1
''            txtComb = varcveAyuda
''            lblComb = varDescAyuda
''            txtCant.SetFocus
''        End If
''
''        txtComb_Validate True
''        Exit Sub
''    End If
''    Exit Sub
''
''error:
''    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub txtConcepto_Change()
    lblConcepto = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtConcepto) = "" Then
            varAyudaCatalogo = "ConceptosMovPT"
            frmAyudaCatalogos.Show 1
            txtConcepto = varcveAyuda
        End If
        
        txtConcepto_Validate True
        If Trim(txtConcepto) <> "" Then txtAlmacen.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    If Trim(txtConcepto) = "" Then Cancel = True
    If optPorLote = False And optPorPares = False And optLotesStock = False And optLotesMedias = False And OptParesMedias = False Then
        MsgBox "seleccione primero La forma de movimiento"
        Cancel = True
        txtConcepto = ""
        txtConcepto.SetFocus
        Exit Sub
    End If
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    ' 2020/08/22  Isra.  No permitir usar los siguientes conceptos en este mòdulo, ya que al usar estos conceptos se deben generar notasde crèdito a los clientes o a los proveedores en su caso
    If Val(txtConcepto) = 3 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de devoluciones de clientes.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
    If Val(txtConcepto) = 7 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de devoluciones a CLIENTES.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
    If Val(txtConcepto) = 5 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de VENTAS a CLIENTES.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
    
    If Val(txtConcepto) = 4 Then MsgBox "No se permite usar este concepto en este módulo, utilice el de VENTAS a CLIENTES.", vbCritical, "Mensaje": txtConcepto = "":  Exit Sub
    rs.Open "select * from conceptosmovpt where cveconcepto = " & Val(txtConcepto) & " and cveconcepto in (1,2)", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        'If optLotesStock Or optLotesMedias Then
            If rs!Efecto = "S" Then
                'MsgBox "La forma de movimiento Lotes a Pares solo es para Entradas a Stock. NO SE PERMITEN SALIDAS", vbInformation, "ERROR"
                MsgBox "Este Modulo es solo para Entradas. NO SE PERMITEN SALIDAS", vbInformation, "ERROR"
                txtConcepto = ""
                lblConcepto = ""
                Exit Sub
            End If
        'End If
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
    Else
        MsgBox "No existe concepto con la clave indicada", vbCritical, "Mensaje"
        txtConcepto = ""
    End If
End Sub



Private Sub txtFolio_Change()
    limpiaObjetos
End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
    'If Trim(txtFolio) = "" Then txtReferencia.SetFocus: Exit Sub

    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtFolio) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find "FolioKardexPT = " & Val(txtFolio)
            End If
            txtFolio_Validate True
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

Private Sub txtLote_Change()
    txtProducto = ""
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    txtCant = ""
End Sub

Private Sub txtlote_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtLote_Validate True: Exit Sub

    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtLote_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtLote) = "" Then Exit Sub
    If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtLote = "": txtConcepto.SetFocus: Exit Sub
    Dim varEfecto As String
    
    Dim rs As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    
    ' busco el efecto del concepto para validar si es una entrada o salida
    rs.Open "select * from ConceptosMovPT where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        varEfecto = rs!Efecto
    Else
        MsgBox "Error al identificar el efecto del concepto.", vbCritical, "Mensaje"
        txtLote = ""
        txtConcepto.SetFocus
        Exit Sub
    End If
    
    rs.Close
    
    If varEfecto = "E" Then ' si es una entrada al almacén checo la existencia del lote en producción
        rs.Open "select vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca, sum(l.existenciaenprod) as existencia " & _
            "from lotes l " & _
            "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "inner join vwproductos vwp on dp.producto = vwp.cveproducto " & _
            "Where l.lote = " & Val(txtLote) & _
            "group by vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca ", de.cn, adOpenKeyset, adLockReadOnly
    Else    ' si es una salida por lotes, checo la existencia en el invetario por lotes
        rs.Open "select vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca, i.existencia " & _
            "from InventarioPTPorLotes i " & _
            "inner join lotes l on i.lote = l.lote " & _
            "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "inner join vwproductos vwp on dp.producto = vwp.cveproducto " & _
            "Where almacen = " & Val(txtAlmacen) & " and i.lote = " & Val(txtLote), de.cn, adOpenKeyset, adLockReadOnly
    End If
    
    If rs.RecordCount > 0 Then
        If varEfecto = "E" Then If rs!Existencia <= 0 Then MsgBox "Lote sin existencia en producción.", vbCritical, "Mensaje": txtLote = "": Exit Sub
        If varEfecto = "S" Then If rs!Existencia <= 0 Then MsgBox "Lote sin existencia en inventario de PT.", vbCritical, "Mensaje": txtLote = "": Exit Sub
        
        txtProducto = rs!Cveproducto
        lblEstilo = rs!Estilo
        lblCorrida = rs!Corrida
        lblComb = rs!Combinacion
        lblMarca = rs!marca
        txtCant = rs!Existencia
        btnAgregaRen.SetFocus
    Else
        MsgBox "No existen información con este número de lote", vbCritical, "Mensae": txtLote = "": Exit Sub
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub





Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then
        If optPorPares Then txtProducto.SetFocus
        If optPorLote Then txtLote.SetFocus
    End If
End Sub

Private Sub txtProducto_Change()
    lblEstilo = ""
    lblCorrida = ""
    lblComb = ""
    lblMarca = ""
    txtCant = ""
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If optPorLote Then KeyAscii = 0: Exit Sub
    
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            varProductoAyuda = 0
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
        End If

        txtProducto_Validate True
        If Trim(txtProducto) <> "" Then txtCant.SetFocus Else txtProducto.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProducto) = "" Then Exit Sub
    If optPorLote Then Exit Sub
    
    Dim rs As ADODB.Recordset

    Set rs = New ADODB.Recordset

    rs.Open "select p.cveproducto, p.consumosliberados, p.descontinuado, vwp.cveestilo, vwp.estilo, vwp.cvecorrida, vwp.corrida, vwp.cvecombinacion, vwp.combinacion, vwp.cvemarca, vwp.marca " & _
        "from productos p " & _
        "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
        "where p.cveProducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        ' valido el estatus del producto
        If rs!consumosliberados <> 1 Then MsgBox "Producto no liberado para su producción. ", vbCritical, "Mensaje": txtProducto = "": txtProducto.SetFocus: Exit Sub
        If rs!descontinuado = 1 Then MsgBox "Producto descontinuado por lo que no se permite su producción.", vbCritical, "Mensaje": txtProducto = "": txtProducto.SetFocus: Exit Sub

        txtProducto = rs!Cveproducto
        lblEstilo = rs!Estilo
        lblCorrida = rs!Corrida
        lblComb = rs!Combinacion
        lblMarca = rs!marca
    Else
        MsgBox "No existe producto con la clave indicada", vbCritical, "Mensaje"
        txtProducto = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtReferencia_KeyPress(KeyAscii As Integer)
    If lblIndica = "CONSULTA" Then MsgBox "No se permite editar movimientos", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    If KeyAscii = 13 Then txtConcepto.SetFocus: Exit Sub
End Sub
