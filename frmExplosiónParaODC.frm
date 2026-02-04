VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmExplosiónParaODC 
   BackColor       =   &H00BF6624&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Explosión de MP para ODC"
   ClientHeight    =   10995
   ClientLeft      =   150
   ClientTop       =   540
   ClientWidth     =   20370
   FillColor       =   &H00FFFFFF&
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   18
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H008080FF&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10995
   ScaleWidth      =   20370
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnPDF 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   750
      Left            =   19200
      Picture         =   "frmExplosiónParaODC.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   34
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   855
   End
   Begin VB.CommandButton btnMostrarProgramas 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar prog."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   3750
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   2400
      Width           =   1725
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo documento"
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
      Height          =   540
      Left            =   7200
      TabIndex        =   30
      Top             =   3675
      Width           =   1740
      Begin VB.OptionButton optTipoDocB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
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
         Left            =   900
         TabIndex        =   32
         Top             =   225
         Width           =   615
      End
      Begin VB.OptionButton optTipoDocA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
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
         Left            =   225
         TabIndex        =   31
         Top             =   225
         Width           =   615
      End
   End
   Begin VB.CheckBox chkPrecios 
      BackColor       =   &H00BF6624&
      Caption         =   "Imprimir sin precios"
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
      Height          =   255
      Left            =   9000
      TabIndex        =   28
      Top             =   3900
      Value           =   1  'Checked
      Width           =   2700
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Datos para OC"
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
      Height          =   1440
      Left            =   7125
      TabIndex        =   23
      Top             =   2175
      Width           =   4665
      Begin VB.TextBox txtObservaciones 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   150
         MultiLine       =   -1  'True
         TabIndex        =   24
         Top             =   825
         Width           =   4410
      End
      Begin MSComCtl2.DTPicker dtpFEntrega 
         Height          =   360
         Left            =   1800
         TabIndex        =   25
         Top             =   225
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   635
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   12583104
         CalendarForeColor=   8388608
         CalendarTitleBackColor=   12582912
         CalendarTitleForeColor=   8388608
         CalendarTrailingForeColor=   4194368
         Format          =   67764225
         CurrentDate     =   43489
      End
      Begin VB.Label lblFCancelada 
         BackStyle       =   0  'Transparent
         Caption         =   "Observaciones:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   150
         TabIndex        =   27
         Top             =   600
         Width           =   1785
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha de entrega:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   150
         TabIndex        =   26
         Top             =   300
         Width           =   1620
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
      Height          =   765
      Left            =   7125
      TabIndex        =   19
      Top             =   1350
      Width           =   4665
      Begin VB.CommandButton btnBuscaPais 
         BackColor       =   &H00FFFFFF&
         Height          =   360
         Left            =   2550
         Picture         =   "frmExplosiónParaODC.frx":07FE
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   225
         Width           =   495
      End
      Begin VB.TextBox txtExplosion 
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
         Height          =   360
         Left            =   1050
         TabIndex        =   21
         Top             =   225
         Width           =   1485
      End
      Begin VB.CommandButton btnMostrar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "CONSULTAR"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   405
         Left            =   3150
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   225
         Visible         =   0   'False
         Width           =   1410
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Explosión:"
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
         Left            =   75
         TabIndex        =   22
         Top             =   300
         Width           =   945
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   1440
      Left            =   3750
      TabIndex        =   14
      Top             =   2820
      Width           =   2715
      Begin VB.CommandButton btnGenerar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "GENERAR"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   75
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   825
         Width           =   1725
      End
      Begin VB.TextBox txtAlmacen 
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
         Height          =   315
         Left            =   1125
         TabIndex        =   15
         Top             =   180
         Width           =   675
      End
      Begin VB.Label lblAlmacen 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   75
         TabIndex        =   18
         Top             =   525
         Width           =   2430
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Almacen:"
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
         Left            =   75
         TabIndex        =   17
         Top             =   210
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnCerrar 
      Height          =   1215
      Left            =   4875
      Picture         =   "frmExplosiónParaODC.frx":0ACE
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Cerrar explosión"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnAbrirExp 
      Height          =   1215
      Left            =   6225
      Picture         =   "frmExplosiónParaODC.frx":144E
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Abrir explosión"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnTodas 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Todos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   3750
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1350
      Width           =   900
   End
   Begin VB.CommandButton btnNinguno 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ninguno"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   3750
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1725
      Width           =   900
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   1215
      Left            =   0
      Picture         =   "frmExplosiónParaODC.frx":1F61
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Guardar explosión"
      Top             =   0
      Width           =   1095
   End
   Begin VB.CommandButton btnImReporte 
      Height          =   1215
      Left            =   3675
      Picture         =   "frmExplosiónParaODC.frx":26FD
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir explosión"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnImprimirODC 
      BackColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   2400
      Picture         =   "frmExplosiónParaODC.frx":33CD
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Imprimir ODC"
      Top             =   0
      Visible         =   0   'False
      Width           =   1230
   End
   Begin FPSpreadADO.fpSpread sprODCGen 
      Height          =   3420
      Left            =   11850
      TabIndex        =   3
      Top             =   900
      Width           =   8280
      _Version        =   524288
      _ExtentX        =   14605
      _ExtentY        =   6032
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
      SpreadDesigner  =   "frmExplosiónParaODC.frx":3ED3
   End
   Begin VB.CommandButton btnGenerarODC 
      BackColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   1125
      Picture         =   "frmExplosiónParaODC.frx":43F4
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Generar Todas las ODC "
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin FPSpreadADO.fpSpread sprProgramas 
      Height          =   2985
      Left            =   120
      TabIndex        =   10
      Top             =   1320
      Width           =   3585
      _Version        =   524288
      _ExtentX        =   6324
      _ExtentY        =   5265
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
      SpreadDesigner  =   "frmExplosiónParaODC.frx":4CF7
   End
   Begin FPSpreadADO.fpSpread sprDetalle 
      Height          =   5730
      Left            =   150
      TabIndex        =   1
      Top             =   4380
      Width           =   19995
      _Version        =   524288
      _ExtentX        =   35269
      _ExtentY        =   10107
      _StockProps     =   64
      EditModePermanent=   -1  'True
      EditModeReplace =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      GridColor       =   16711808
      MaxCols         =   13
      MaxRows         =   1
      SpreadDesigner  =   "frmExplosiónParaODC.frx":523B
   End
   Begin VB.Label lblEstatus 
      BackStyle       =   0  'Transparent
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
      Height          =   495
      Left            =   8025
      TabIndex        =   13
      Top             =   825
      Visible         =   0   'False
      Width           =   3015
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FF0000&
      BackStyle       =   0  'Transparent
      Caption         =   "ÓRDENES GENERADAS DE LA EXPLOSIÓN CONSULTADA"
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
      Height          =   225
      Left            =   11850
      TabIndex        =   7
      Top             =   675
      Width           =   6705
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H008E0EED&
      BackStyle       =   0  'Transparent
      Caption         =   "EXPLOSIÓN DE MATERIALES POR PROVEDORES PARA ODC"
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
      Height          =   360
      Left            =   7755
      TabIndex        =   0
      Top             =   0
      Width           =   8955
   End
End
Attribute VB_Name = "frmExplosiónParaODC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varProveedor2 As String
Dim varProveedor As String
Dim varFolio As Double
Dim TomaExistenciaMP, BloquearcPedir
Dim VarOrdenes0
Dim Permitido As Boolean


''CUANDO GUARDE EN LA TABLA ExplosionDeMP, GUARDAREMOS UN ESTATUS QUE SIGNIFICA S = SIN GENERAR
''UNA VES QUE SE HAYA GENERADOLA ORDEN DE COMPRA SE CAMBIARA EL ESTATUS DE LA TABLA ExplosionDeMP  A "G" = Generada4

Private Sub ConsultarPrograma()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    If rs.State = 1 Then rs.Close
    rs.Open "Select distinct programa , fechainicioprod from lotes  where explosion = " & Val(txtExplosion) & " group by programa, fechainicioprod  order by programa ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprProgramas
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Programa
                .Col = 2: .Text = rs!fechaInicioProd
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
        
        sprProgramas.Enabled = True
        sprProgramas.Col = 3
        sprProgramas.col2 = 3
        sprProgramas.Row = 1
        sprProgramas.Row2 = sprProgramas.MaxRows
        sprProgramas.BlockMode = True
        
        sprProgramas.Lock = True
        sprProgramas.BlockMode = False
        btnTodas.Visible = False
        btnNinguno.Visible = False
    End If
End Sub

Private Sub MuestraProgramas()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprProgramas.MaxRows = 0
    rs.Open "Select distinct programa, fechainicioprod from lotes  where explosion = 0 group by programa, fechainicioprod order by programa ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprProgramas
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!Programa
                .Col = 2: .Text = rs!fechaInicioProd
                .Col = 3: .Value = False
                r = r + 1
                rs.MoveNext
            Loop
        End With
        sprDetalle.MaxRows = 0
        sprODCGen.MaxRows = 0
        
        
    Else
        'MsgBox "No hay PROGRAMAS para explosionar ", vbCritical, "Mensaje"
    End If
    lblEstatus = ""
End Sub

Private Sub OrdenesGeneradas()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprODCGen.MaxRows = 0
    
    rs.Open "select p.proveedor as prov ,e.* from EncODCProv  e inner join proveedores p on e.Proveedor = p.cveProveedor where e.tipo = 'A' AND e.explosion =  " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprODCGen
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!folioodc
                .Col = 2: .Text = rs!Prov
                
                If rs!Estatus = "A" Then
                    .Col = 3: .Text = "ACTIVA"
                Else
                    If rs!Estatus = "G" Then
                        .Col = 3: .Text = "APLICADA"
                    Else
                        .Col = 3: .Text = "CANCELADA"
                    End If
                End If
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No hay ordenes generadas para mostrar", vbCritical, "Mensaje"
    End If
End Sub


Private Sub ImprimirPDFTodos()
    On Error GoTo error
    
    Dim oPDF As ActiveReportsPDFExport.ARExportPDF
    Dim rs As ADODB.Recordset
    Dim r As Double
    Dim rsEmp As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsEmp = New ADODB.Recordset
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
   ' If txtNumOC = "" Then MsgBox "Indique una orden de compra", vbCritical, "MENSAJE": Exit Sub
    If Trim(txtExplosion) = "" Then MsgBox "Indique una explosion valida", vbCritical, "MENSAJE": Exit Sub
    
    Dim ret As String
    ' Le pasa la leyenda del cuadro de diálogo y el path inicial
    ret = Buscar_Carpeta(" ... Seleccione una carpeta ")
  
    'rsD.Open "select * from EncODCProv ",de.cn,
    
    rsEmp.Open "select e.*, c.Ciudad as DescCd, edo.Estado as desEdo, p.Pais as DescPais " & _
        "from empresa e " & _
        "inner join ciudades c on e.ciudad = c.cveCiudad " & _
        "inner join Estados edo on c.Estado = edo.cveEstado " & _
        "inner join Paises p on edo.Pais = p.cvePais", de.cn, adOpenKeyset, adLockReadOnly
            
            
    rsBus.Open "select * from EncODCProv where  TIPO = 'A' AND explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rsBus.RecordCount > 0 Then
        rsBus.MoveFirst
        r = 1
        Do While Not rsBus.EOF
       
            With arRepODC
                If rs.State = 1 Then rs.Close
                rs.Open "select * from EncODCProv where  TIPO = 'A' AND explosion = " & Val(txtExplosion) & " AND PROVEEDOR= " & rsBus!Proveedor & " ", de.cn, adOpenKeyset, adLockReadOnly
                
                .adoDatos.ConnectionString = de.cn.ConnectionString
'                .adoDatos.Source = "select e.FolioODC, e.explosion, p.cveProveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cveMaterial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
'                    "from EncODCProv e " & _
'                    "inner join proveedores p on e.proveedor = p.cveProveedor " & _
'                    "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
'                    "inner join materiales m on d.material = m.cveMaterial " & _
'                    "Where e.FolioODC = " & Val(rsBus!folioodc)
'
                    
                If chkPrecios.Value = 0 Then
                    .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveProveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad)  as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cveMaterial, m.material, ump.unidad as unidadCpa, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
                        "from EncODCProv e " & _
                        "inner join proveedores p on e.proveedor = p.cveProveedor " & _
                        "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                        "inner join materiales m on d.material = m.cveMaterial " & _
                        "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                        "Where e.FolioODC = " & Val(rsBus!folioodc)
                Else
                    .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveProveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad)  as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, '' as Subtotal, '' as IVA, '' as Total, e.Observaciones, d.renglon, m.cveMaterial, m.material, ump.unidad as unidadCpa, d.cantidad, '' as pu, '' as importe " & _
                        "from EncODCProv e " & _
                        "inner join proveedores p on e.proveedor = p.cveProveedor " & _
                        "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                        "inner join materiales m on d.material = m.cveMaterial " & _
                        "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                        "Where e.FolioODC = " & Val(rsBus!folioodc)
                End If
                    
               
                    
                    
                    
                    
                    
                    
                    
                    
                    
                    
                    
                    
                    
                    
                
                '.lblFecImp = FechaYHoraNormalServidor
                
                .PageSettings.LeftMargin = 600
                .PageSettings.RightMargin = 50
                .PageSettings.TopMargin = 1200
                .PageSettings.BottomMargin = 300
                
                
                If rsEmp.RecordCount > 0 Then
                    .lblDireccion = rsEmp!calle & ",  Ext. " & rsEmp!numext & ",  Int. " & rsEmp!numint
                    .lblColonia = rsEmp!Colonia
                    .lblCiudad = rsEmp!desccd
                    .lbltelefonos = rsEmp!telefono
                    .lblMail = rsEmp!email
                End If
                
                .Run
    '            arRepODC.Show
                Set oPDF = New ActiveReportsPDFExport.ARExportPDF
                oPDF.FileName = ret & "\ODC " & rsBus!folioodc & " Exp " & rsBus!Explosion & " Prov " & rsBus!Proveedor & ".PDF"
                oPDF.Export arRepODC.Pages
        '       rsproveedores.MoveNext
                .Restart
                'arRepODC.Show
            End With
        
          r = r + 1
          rsBus.MoveNext
        Loop
    End If

    
    '''imprimir
    
'
'    arRepODC.adoDatos.ConnectionString = De.cn.ConnectionString
'     arRepODC.adoDatos.Source = "select e.FolioODC, e.explosion, p.num_prov, p.nom_prov, p.CAL_PROV + ', ' + p.col_prov + ', ' + p.ciu_prov + ', ' + p.pai_prov as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.num_mate, m.des_mate, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
'                "from EncODCProv e " & _
'                "inner join PROVEEDO p on e.proveedor = p.num_prov " & _
'                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
'                "inner join material m on d.material = m.NUM_MATE " & _
'                "Where e.FolioODC = " & val(varFolio)
'    arRepODC.Show
'
'
'
'
'
'    MsgBox "Ordenes Generadas Correctamente", vbInformation, "Orden Compra"
'
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Function Buscar_Carpeta(Optional Titulo As String, Optional Path_Inicial As Variant) As String
    On Local Error GoTo errFunction
      
    Dim objShell As Object
    Dim objFolder As Object
    Dim o_Carpeta As Object
      
    ' Nuevo objeto Shell.Application
    Set objShell = CreateObject("Shell.Application")
      
    On Error Resume Next
    'Abre el cuadro de diálogo para seleccionar
    Set objFolder = objShell.BrowseForFolder( _
                            0, _
                            Titulo, _
                            0, _
                            Path_Inicial)
      
    ' Devuelve solo el nombre de carpeta
    Set o_Carpeta = objFolder.Self
      
    ' Devuelve la ruta completa seleccionada en el diálogo
    Buscar_Carpeta = o_Carpeta.Path
    Exit Function
    
'Error
errFunction:
    MsgBox Err.Description, vbCritical
    Buscar_Carpeta = vbNullString
End Function

Private Sub ImprimirPDF()
    On Error GoTo error
    
    Dim oPDF As ActiveReportsPDFExport.ARExportPDF
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
   ' If txtNumOC = "" Then MsgBox "Indique una orden de compra", vbCritical, "MENSAJE": Exit Sub
  
    Dim ret As String
    ' Le pasa la leyenda del cuadro de iálogo y el path inicial
    ret = Buscar_Carpeta(" ... Seleccione una carpeta ")
  
    With arRepODC
        rs.Open "select * from EncODCProv where folioodc = " & Val(varFolio), de.cn, adOpenKeyset, adLockReadOnly
        
        .adoDatos.ConnectionString = de.cn.ConnectionString
        
        If chkPrecios.Value = 0 Then
            .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveProveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad)  as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cveMaterial, m.material, ump.unidad as unidadCpa, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
                "from EncODCProv e " & _
                "inner join proveedores p on e.proveedor = p.cveProveedor " & _
                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                "inner join materiales m on d.material = m.cveMaterial " & _
                "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                "Where e.FolioODC = " & Val(varFolio) & " order by d.renglon "
        Else
            .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveProveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad)  as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, '' as Subtotal, '' as IVA, '' as Total, e.Observaciones, d.renglon, m.cveMaterial, m.material, ump.unidad as unidadCpa, d.cantidad, '' as pu, '' as importe " & _
                "from EncODCProv e " & _
                "inner join proveedores p on e.proveedor = p.cveProveedor " & _
                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                "inner join materiales m on d.material = m.cveMaterial " & _
                "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                "Where e.FolioODC = " & Val(varFolio) & " order by d.renglon "
        End If
        
        '.lblFecImp = FechaYHoraNormalServidor
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1200
        .PageSettings.BottomMargin = 300
        
        .Run
        
        Set oPDF = New ActiveReportsPDFExport.ARExportPDF
        oPDF.FileName = ret & "\ODC " & Val(varFolio) & " Exp " & rs!Explosion & " Prov " & rs!Proveedor & ".PDF"
        oPDF.Export arRepODC.Pages
'        rsproveedores.MoveNext
'        arOrdenCompra.Restart
         .Show
    End With

    MsgBox "Ordenes Generadas Correctamente", vbInformation, "Orden Compra"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub GeneraExplosionPorProgyProv()
    On Error GoTo error
    
    If optTipoDocA.Value = False And optTipoDocB.Value = False Then MsgBox "Indique el tipo de documentos para la OC.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim rsP As ADODB.Recordset
    Set rsP = New ADODB.Recordset
    
    Dim rsD As ADODB.Recordset
    Set rsD = New ADODB.Recordset
    
    Dim r As Integer
    Dim varCadena As String
    Dim varTrans As Boolean
    Dim varSubTotal As Double
    Dim varTotal As Double
    Dim varIVA As Double
    Dim varTipoDoc As String
    Dim varTasaIVA As Double
    Dim rsEmp As ADODB.Recordset
    Dim rsNuevoSubTotal As ADODB.Recordset
    
    Set rsEmp = New ADODB.Recordset
    Set rsNuevoSubTotal = New ADODB.Recordset
    
    
    varTrans = False
    
    ' validaciones
    If MsgBox("SE GENERARÁ OC CON TODOS LOS RENGLONES DEL PROVEEDOR SELECCIONADO. Confirme que la fecha de entrega es   :   " & dtpFEntrega.Value & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    If Trim(txtExplosion) = "" Then MsgBox "No ha indicado el número de explosion", vbExclamation, "Mensaje":  Exit Sub
    
    If optTipoDocA Then varTipoDoc = "A" Else varTipoDoc = "B"
    
    de.cn.BeginTrans
    varTrans = True
    
    varTasaIVA = 0
    
    If optTipoDocA Then
        rsEmp.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
        If rsEmp.RecordCount > 0 Then
            varTasaIVA = rsEmp!iva / 100
        Else
            varTasaIVA = 0
        End If
    End If
    
'    If lblIndica = "NUEVO" Then
        If optTipoDocA Then
            rsP.Open "select ExplosionDeMP.Proveedor, sum(ExplosionDeMP.CantApedir * m.CostoA) as subTotal,sum(ExplosionDeMP.CantApedir) as Cant from ExplosionDeMP inner join Materiales m on ExplosionDeMP.Material = m.cveMaterial  where ExplosionDeMP.estatus='S' and ExplosionDeMP.explosion = " & Val(txtExplosion) & " and ExplosionDeMP.proveedor = '" & varProveedor & "'  group by ExplosionDeMP.Proveedor ", de.cn, adOpenKeyset, adLockReadOnly
        Else
            rsP.Open "select ExplosionDeMP.Proveedor, sum(ExplosionDeMP.CantApedir * m.CostoB) as subTotal,sum(ExplosionDeMP.CantApedir) as Cant from ExplosionDeMP inner join Materiales m on ExplosionDeMP.Material = m.cveMaterial  where ExplosionDeMP.estatus='S' and ExplosionDeMP.explosion = " & Val(txtExplosion) & " and ExplosionDeMP.proveedor = '" & varProveedor & "'  group by ExplosionDeMP.Proveedor ", de.cn, adOpenKeyset, adLockReadOnly
        End If
        Permitido = False
            If rsP!subTotal = 0 And VarOrdenes0 = 1 Then Permitido = True
            If rsP!subTotal = 0 And VarOrdenes0 = 0 Then Permitido = False
            If rsP!subTotal > 0 Then Permitido = True
            
        If Permitido And rsP!cant > 0 Then
            varSubTotal = Format(rsP!subTotal, "##0.00")
            varIVA = Format(rsP!subTotal * varTasaIVA, "##0.00")
            varTotal = varSubTotal + varIVA
            
            rs.Open "select isnull(max(folioodc), 0) + 1 as Folio from encODCProv", de.cn, adOpenKeyset, adLockReadOnly
            varFolio = rs!folio
            ' encabezado
            de.cn.Execute "insert EncODCProv values(" & varFolio & ", " & Val(txtExplosion) & ", '" & varProveedor & "', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFEntrega.Value) & "', 'A', " & Val(Format(varSubTotal, "#0.00")) & ", " & Val(Format(varIVA, "#0.00")) & ", " & Val(Format(varTotal, "#0.00")) & ", '" & Trim(txtObservaciones) & "', 'A', '" & varTipoDoc & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101', '', '20010101', '','D')"
            
            ' detalle
            If rsD.State = 1 Then rsD.Close
            rsD.Open "select ep.Renglon, ep.Explosion, ep.Proveedor, p.proveedor, ep.Material as cvematerial, m.material, ump.unidad as UnidadCpa, ep.Pares, ep.Cantidad, m.costoA, m.costoB, " & _
                "ep.Existencia, ep.CantSugerida, ep.CantApedir, ep.Estatus, ep.costo " & _
                "from ExplosionDeMP ep " & _
                "inner join proveedores p on  ep.Proveedor = p.cveProveedor " & _
                "inner join materiales m on ep.Material = m.cvematerial " & _
                "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
                "where ep.cantapedir>0 and ep.estatus='S' and ep.proveedor = '" & varProveedor & "' and explosion = " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
    
            If rsD.RecordCount > 0 Then
                rsD.MoveFirst
                r = 1
                Do While Not rsD.EOF
                    If rsD!cantapedir > 0 Then
                        If optTipoDocA Then
                            ' si es A, tomo el costo A que se usó en la explosión de materiales
                            de.cn.Execute "insert DetODCProv values(" & varFolio & ", " & r & ", " & rsD!cvematerial & ", " & rsD!cantapedir & ", " & rsD!costoA & " )"
                        Else
                            ' si es B, tomo el costo B de los materiales
                            de.cn.Execute "insert DetODCProv values(" & varFolio & ", " & r & ", " & rsD!cvematerial & ", " & rsD!cantapedir & ", " & rsD!costoB & " )"
                        End If
                    End If
                    
                    de.cn.Execute "update ExplosionDeMP set estatus = 'G' where renglon = " & rsD!renglon & " and explosion= " & Val(txtExplosion)
                    r = r + 1
                    rsD.MoveNext
                Loop
                
                rsNuevoSubTotal.Open "select  isnull(sum(cantidad * pu), 0)  as  Subtotal from DetODCProv where FolioODC = " & varFolio, de.cn, adOpenKeyset, adLockReadOnly
                If rsNuevoSubTotal.RecordCount > 0 Then
                    de.cn.Execute "update encODCProv set subtotal = " & rsNuevoSubTotal!subTotal & ", iva = " & rsNuevoSubTotal!subTotal * varTasaIVA & ", total = " & rsNuevoSubTotal!subTotal + (rsNuevoSubTotal!subTotal * varTasaIVA) & " where folioODC = " & varFolio
                Else
                    MsgBox "Error al actualizar el subtotal de la ODC  :   " & varFolio, vbCritical, "Mensaje"
                End If
                
                
                ' 2020/10/07. Isra.  A petición de vicky, se necesita seleccionar el precio A o B, según lo deseen, para generar las OC, como el precio se toma de la explosión de materiales previamente generada y allí siempre se toma el precio A, tengo que actualizar el PU y totales de la OC que se está generando, por eso se hace el siguiente update
                
            End If
            
            de.cn.Execute "insert OCGeneradasXProgProv values (" & Val(txtExplosion) & ", '" & Trim(varProveedor) & "', " & varFolio & ")"
            
            de.cn.CommitTrans
            varTrans = False
            
            optTipoDocA.Value = False
            optTipoDocB.Value = False
            
            MsgBox "Orden generada con éxito", vbInformation, "Mensaje"
            ImprimirPDF
        Else
            MsgBox "El subtotal de la orden de compras es cero, por lo que no se generará esta.", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            varTrans = False
        End If
        
        
     ' End If
    
'    'txtNumOC = rs!Folio
'    MuestraDatos
'    'btnImprimir_Click
'
'    rsNavega.Requery
'    rsNavega.MoveLast
    
    'btnNuevo_Click
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAbrirExp_Click()
    On Error GoTo error
    varAutorizado = "NO AUTORIZADO"
    varProceso = "AbrirCerrarExplosion"
    frmContraseña.Show 1
    
    If varAutorizado = "NO AUTORIZADO" Then: Exit Sub
    
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar la Explosion", vbCritical, "Mensaje": Exit Sub
    If MsgBox("Confirme que desea abrir la explosión   :   " & txtExplosion & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
        
    ''estatus de la factura a = activa , d = desactivada
    de.cn.Execute "update  ExplosionDeMP  set EstatusExp = 'A',usuarioapertura= " & varUsuario & ",fechaapertura='" & FechaYHoraServidor & "' WHERE EXPLOSION = " & Val(txtExplosion) & " "
    MsgBox "Explosión ABIERTA con éxito", vbExclamation, "MENSAJE"
    btnMostrar_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub btnBuscaPais_Click()
    On Error GoTo error
    varAyudaCatalogo = "ExplosionMP"
    varDescAyuda = ""
    frmAyudaCatalogos.Show 1
    txtExplosion = varcveAyuda
    txtExplosion_Validate True
    txtExplosion.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnCerrar_Click()
    On Error GoTo error
    
    varAutorizado = "NO AUTORIZADO"
    varProceso = "AbrirCerrarExplosion"
    frmContraseña.Show 1
    
    If varAutorizado = "NO AUTORIZADO" Then: Exit Sub
     
     If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar la Explosion", vbCritical, "Mensaje": Exit Sub
    If MsgBox("Confirme que desea cerrar la explosión   :   " & txtExplosion & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
        
    ''estatus de la factura a = activa , d = desactivada
    de.cn.Execute "update  ExplosionDeMP  set EstatusExp = 'D',usuariocierre= " & varUsuario & ",fechacierre='" & FechaYHoraServidor & "' WHERE EXPLOSION = " & Val(txtExplosion) & " "
    MsgBox "Explosión finalizada con éxito", vbExclamation, "MENSAJE"
    btnMostrar_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGenerar_Click()
    On Error GoTo error
     'If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el Explosion", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    varTrans = False
    Dim varOrden, strOrden
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    Dim rsOrden As ADODB.Recordset
    Set rsOrden = New ADODB.Recordset
    
    rsOrden.Open "select ordenexplosion from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If rsOrden!ordenexplosion = 1 Then
        varOrden = " order by P.cveproveedor, m.material "
    Else
        varOrden = " order by P.proveedor, m.material "
    End If
    rsOrden.Close
    
    
    
    sprDetalle.MaxRows = 0
    
    If Val(txtAlmacen) = 0 Then MsgBox "Indique un almacén.", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
    Dim resp
    If optTipoDocA = False And optTipoDocB = False Then
        MsgBox "No selecciono ningun tipo ", vbInformation, "CCalzado"
        Exit Sub
    End If
    If optTipoDocA Then
        resp = MsgBox("Se generará explosion de tipo ***** A ***** esta seguro?", vbYesNo, "CCalzado")
        If resp = vbNo Then Exit Sub
        
    End If
    If optTipoDocB Then
        resp = MsgBox("Se generará explosion de tipo ***** B ***** esta seguro?", vbYesNo, "CCalzado")
        If resp = vbNo Then Exit Sub
        
    End If
    
    With sprProgramas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = .MaxCols
                If .Value = 1 Then
                    .Col = 1
                    If Trim(varFiltro) = "" Then
                        varFiltro = "  programa in(" & Trim(.Text)
                    Else
                        varFiltro = varFiltro & ", " & Trim(.Text)
                    End If
                End If
            Next
        End If
    End With
    
    If varFiltro = "" Then
        MsgBox "Debe seleccionar por lo menos un programa", vbExclamation, "Mensaje": Exit Sub
    End If
    
    de.cn.BeginTrans
    varTrans = True
    
    'Buscar inventario.Fi12
    sprDetalle.MaxRows = 0
'    rs.Open "select  m.cveMaterial, m.material, p.cveproveedor as cveProv, p.proveedor , " & _
'        "sum(a.TotPrsProgramados) as pares, sum( c.consumo * a.TotPrsProgramados) as cantidad, cast(sum( c.consumo * a.TotPrsProgramados) as int) as cantSindecimal, sum(c.consumo * a.TotPrsProgramados) - cast(sum( c.consumo * a.TotPrsProgramados) as int) as decimal ," & _
'        "ump.unidad,isnull(i.existencia,0) as existencia , M.COSTOA " & _
'        "from lotes a " & _
'        "inner join detpedidos dp on a.pedido =  dp.pedido and a.RenPedido = dp.renglon " & _
'        "inner join consumosxpieza c on c.producto = dp.producto " & _
'        "inner join materiales m on c.material = m.cvematerial " & _
'        "inner join UnidadesMp ump on m.unidadcpa = ump.cveunidad " & _
'        "left join inventariomp i on m.cvematerial = i.material AND almacen = " & Val(Me.txtAlmacen) & _
'        "inner join deptosprod d on c.departamento = d.cveDepartamento " & _
'        "inner join proveedores  p on m.proveedor = p.cveproveedor " & _
'        "Where " & varFiltro & ")  and p.cveproveedor not in (select proveedor from OCGeneradasXProgProv where programa = " & Val(txtExplosion) & ")" & _
'        "group by  m.cvematerial, m.material, p.cveproveedor, p.proveedor,ump.unidad , i.existencia, COSTOA " & _
'        "order by P.cveproveedor, m.material", de.cn, adOpenKeyset, adLockReadOnly


'       ¡¡¡¡¡COMENTAR!!!! SI NO SE NECESITA QUE LOS MATERIALES INDIRECTOS NO SEAN INCLUIDOS Y REGRESAR EL ")" AL WHERE. Ulises 01/03/2022
    
    varFiltro = varFiltro & ") "
    Dim tipodoc  As String
    If optTipoDocA Then tipodoc = " M.COSTOA" Else tipodoc = "M.COSTOB"
    rs.Open "select  m.cveMaterial, m.material, m.claseMat, p.cveproveedor as cveProv, p.proveedor , " & _
        "sum(a.TotPrsProgramados) as pares, sum((c.consumoxpar / m.EquivalenciaUCosteo) * a.TotPrsProgramados) as cantidad, cast(sum((c.consumoxpar / m.EquivalenciaUCosteo) * a.TotPrsProgramados) as int) as cantSindecimal, sum((c.consumoxpar / m.EquivalenciaUCosteo) * a.TotPrsProgramados) - cast(sum((c.consumoxpar / m.EquivalenciaUCosteo) * a.TotPrsProgramados) as int) as decimal ," & _
        "ump.unidad,isnull(i.existencia,0) as existencia , " & tipodoc & " as COSTOA " & _
        "from lotes a " & _
        "inner join detpedidos dp on a.pedido =  dp.pedido and a.RenPedido = dp.renglon " & _
        "inner join (select Producto, material, sum(consumo) as consumoxpar from ConsumosXPieza group by Producto, Material) c on c.producto = dp.producto " & _
        "inner join materiales m on c.material = m.cvematerial " & _
        "inner join UnidadesMp ump on m.unidadcpa = ump.cveunidad " & _
        "left join inventariomp i on m.cvematerial = i.material AND almacen = " & Val(Me.txtAlmacen) & _
        "inner join proveedores  p on m.proveedor = p.cveproveedor " & _
        "Where " & varFiltro & "  and p.cveproveedor not in (select proveedor from OCGeneradasXProgProv where programa = " & Val(txtExplosion) & ")" & _
        "group by  m.cvematerial, m.material,m.claseMat, p.cveproveedor, p.proveedor,ump.unidad , i.existencia, " & tipodoc & " " & _
        " " & varOrden & "", de.cn, adOpenKeyset, adLockReadOnly
        

    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprDetalle
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 2: .Text = rs!cveProv
                .Col = 3: .Text = rs!Proveedor
                .Col = 4: .Text = rs!cvematerial
                .Col = 5: .Text = rs!Material
                .Col = 6: .Text = rs!unidad
                .Col = 7: .Text = rs!Pares
                .Col = 8: .Text = Format(rs!Cantidad, "#,##0.0000")
                If TomaExistenciaMP Then
                    .Col = 9: .Text = Format(rs!Existencia, "#,##0.0000")
                Else
                    .Col = 9: .Text = "0.0000"
                End If
                 If rs!decimal > 0 Then
                    .Col = 10: .Text = Format(rs!cantSindecimal + 1, "#,##0.0000")
                     .Col = 11: .Text = Format(rs!cantSindecimal + 1, "#,##0.0000")
                Else
                     .Col = 10: .Text = Format(rs!Cantidad, "#,##0.0000")
                      .Col = 11: .Text = Format(rs!Cantidad, "#,##0.0000")
                End If
                    .Col = 12: .Text = Format(rs!costoA, "#,##0.0000")
                r = r + 1
                rs.MoveNext
            Loop
            
            btnGuardar.Visible = True
        End With
        
    Else
        MsgBox "No hay información para mostrar", vbCritical, "Mensaje"
    End If
    
    
    de.cn.CommitTrans
    varTrans = False
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGenerarODC_Click()
    On Error GoTo error
    
    If sprDetalle.MaxRows <= 0 Then MsgBox "No existen órdenes de compra por generar.", vbExclamation, "Mensaje": Exit Sub
    
    Dim rspro As ADODB.Recordset
    Set rspro = New ADODB.Recordset
    
    rspro.Open "select * from ExplosionDeMP where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rspro.RecordCount > 0 Then
    
        If rspro!estatusexp = "D" Then
            MsgBox "La explosion se encuetra cerrada NO ES POSIBLE MODIFICAR ", vbInformation, "CCalzado"
            
            Exit Sub
        End If
    End If
    btnGuardar_Click
    If permExplosionesOC = 0 Then
        Exit Sub
    End If
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim rsP As ADODB.Recordset
    Dim rsIva As ADODB.Recordset
    
    Set rsP = New ADODB.Recordset
    Set rsIva = New ADODB.Recordset
    
    Dim rsD As ADODB.Recordset
    Set rsD = New ADODB.Recordset
    Dim r As Integer
    Dim varCadena As String
    Dim varTrans As Boolean
    Dim varSubTotal As Double
    Dim varTotal As Double
    Dim varIVA As Double
    Dim varRenglon As Double
    Dim varTipoDoc As String
    Dim rsCosto As ADODB.Recordset
    Dim varTasaIVA As Double
    
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de explosión", vbExclamation, "Mensaje": txtExplosion.SetFocus: Exit Sub
    'If optTipoDocA = False And optTipoDocB = False Then MsgBox "Indique el tipo de documento.", vbCritical, "Mensaje": Exit Sub
     Dim resp
    If optTipoDocA = False And optTipoDocB = False Then
        MsgBox "No selecciono ningun tipo de documento ", vbInformation, "CCalzado"
        Exit Sub
    End If
    If optTipoDocA Then
        resp = MsgBox("Se generará ordenes de compra de tipo ***** A ***** esta seguro?", vbYesNo, "CCalzado")
        If resp = vbNo Then Exit Sub
        
    End If
    If optTipoDocB Then
        resp = MsgBox("Se generará ordenes de compra de tipo ***** B ***** esta seguro?", vbYesNo, "CCalzado")
        If resp = vbNo Then Exit Sub
        
    End If
    
    varTrans = False
    
    Set rsCosto = New ADODB.Recordset
    
    ' validaciones
   
    If MsgBox("Confirme que la fecha de entrega es   :   " & dtpFEntrega.Value & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    If Trim(txtExplosion) = "" Then MsgBox "No ha indicado el número de explosión", vbExclamation, "Mensaje":  Exit Sub
    
    If optTipoDocA Then varTipoDoc = "A" Else varTipoDoc = "B"
    
    de.cn.BeginTrans
    varTrans = True
    
    ' 2020/10/12  ISRA. recupero la tasa de iva de la empresa
    varTasaIVA = 0
    If varTipoDoc = "A" Then
        rsIva.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
        If rsIva.RecordCount > 0 Then
            varTasaIVA = rsIva!iva / 100
        Else
            MsgBox "Empresa sin datos configurados. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        End If
    End If
    
'    If lblIndica = "NUEVO" Then
    If rsP.State = 1 Then rsP.Close
    'rsP.Open "select Proveedor, sum(CantApedir * Costo) as subTotal from ExplosionDeMP where Explosion = " & txtExplosion & " and estatus ='S' group by Proveedor ", de.cn, adOpenKeyset, adLockReadOnly
    If varTipoDoc = "A" Then
        rsP.Open "select e.Proveedor, sum((e.CantApedir * m.CostoA)) as subtotal,sum(e.cantapedir) as cant " & _
            "from ExplosionDeMP e " & _
            "inner join Materiales m on e.Material = m.cveMaterial " & _
            "where e.explosion = " & Val(txtExplosion) & " and estatus = 'S' " & _
            "group by e.Proveedor ", de.cn, adOpenKeyset, adLockReadOnly
    Else
        rsP.Open "select e.Proveedor, sum((e.CantApedir * m.CostoB)) as subtotal,sum(e.cantapedir) as cant " & _
            "from ExplosionDeMP e " & _
            "inner join Materiales m on e.Material = m.cveMaterial " & _
            "where e.explosion = " & Val(txtExplosion) & " and estatus = 'S' " & _
            "group by e.Proveedor ", de.cn, adOpenKeyset, adLockReadOnly
    End If

    If rsP.RecordCount > 0 Then
        rsP.MoveFirst
        r = 1
        Do While Not rsP.EOF
            varSubTotal = Format(rsP!subTotal, "#0.00")
            varIVA = Format(rsP!subTotal * varTasaIVA, "#0.00")
            varTotal = varSubTotal + varIVA
            Permitido = False
            If varTotal = 0 And VarOrdenes0 = 1 Then Permitido = True
            If varTotal = 0 And VarOrdenes0 = 0 Then Permitido = False
            If varTotal > 0 Then Permitido = True
            
             
            ' encabezado
            If Permitido And rsP!cant > 0 Then
                
                    If rs.State = 1 Then rs.Close
                    rs.Open "select isnull(max(folioodc), 0) + 1 as Folio from encODCProv", de.cn, adOpenKeyset, adLockReadOnly
                    varFolio = rs!folio
                
                    de.cn.Execute "insert EncODCProv values(" & varFolio & ", " & Val(txtExplosion) & ", '" & rsP!Proveedor & "', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFEntrega.Value) & "', 'A', " & Val(Format(varSubTotal, "#0.00")) & ", " & Val(Format(varIVA, "#0.00")) & ", " & Val(Format(varTotal, "#0.00")) & ", '" & Trim(txtObservaciones) & "', 'A', '" & varTipoDoc & "', " & varUsuario & ", '" & FechaYHoraServidor & "', '', '20010101', '', '20010101', '  ','D')"
                  
                    ' detalle
                    If rsD.State = 1 Then rsD.Close
    '                rsD.Open "select ep.Renglon, ep.Explosion, ep.Proveedor as cveproveedr, p.proveedor, ep.Material as cvematerial, m.material, ump.unidad as unidadCpa, ep.Pares, ep.Cantidad, " & _
    '                    "ep.Existencia, ep.CantSugeridad, ep.CantApedir, ep.Estatus, ep.costo " & _
    '                    "from ExplosionDeMP ep " & _
    '                    "inner join proveedores p on  ep.Proveedor = p.cveproveedor " & _
    '                    "inner join materiales m on ep.Material = m.cvematerial " & _
    '                    "INNER JOIN UNIDADESMP ump on m.unidadcpa = ump.cveunidad " & _
    '                    "where ep.explosion = " & Val(txtExplosion) & " and ep.proveedor = '" & rsP!Proveedor & "' ", de.cn, adOpenKeyset, adLockReadOnly
    
                    ' 2020/07/29  isra. la consulta anterior si sirve, solo que se consultan campos que no se usan por lo que voy a probar rediseñarla
                    rsD.Open "select ep.Renglon, ep.Material as cvematerial, ep.CantApedir, ep.costo " & _
                        "from ExplosionDeMP ep " & _
                        "where ep.cantapedir>0 and ep.estatus='S' and ep.explosion = " & Val(txtExplosion) & " and ep.proveedor = " & rsP!Proveedor, de.cn, adOpenKeyset, adLockReadOnly
                        
                        varRenglon = rsD!renglon
                 
                    If rsD.RecordCount > 0 Then
                        rsD.MoveFirst
                        r = 1
                        Do While Not rsD.EOF
                            If rsD!cantapedir > 0 Then
                                If rsCosto.State = 1 Then rsCosto.Close
                                If varTipoDoc = "A" Then
                                    rsCosto.Open "select CostoA as Costo from materiales where cvematerial = " & rsD!cvematerial, de.cn, adOpenKeyset, adLockReadOnly
                                Else
                                    rsCosto.Open "select CostoB as Costo from materiales where cvematerial = " & rsD!cvematerial, de.cn, adOpenKeyset, adLockReadOnly
                                End If
                                
                                If rsCosto.RecordCount <= 0 Then MsgBox "Error al recuperar el costo del material con clave  :  " & rsD!cvematerial & ". Proceso cancelado.", vbCritical, "Mensaje"
                                
                                de.cn.Execute "insert DetODCProv values(" & varFolio & ", " & r & ", " & rsD!cvematerial & ", " & rsD!cantapedir & ", " & rsCosto!Costo & " )"
                            End If
                            de.cn.Execute "update ExplosionDeMP set estatus = 'G' where renglon = " & rsD!renglon & " and explosion = " & Val(txtExplosion) & " "
                            r = r + 1
                            rsD.MoveNext
                        Loop
                    End If
                  
                    de.cn.Execute "insert OCGeneradasXProgProv values (" & Val(txtExplosion) & ", '" & Trim(varProveedor) & "', " & varFolio & ")"
               
            End If
            
            r = r + 1
            rsP.MoveNext
        Loop
    Else
        MsgBox "No hay ordenes para generar del número de explosión indicada ", vbExclamation, "Mensaje": txtExplosion.SetFocus: de.cn.RollbackTrans: Exit Sub
    End If
     
    de.cn.CommitTrans
    varTrans = False
     
    MsgBox "Orden generada con éxito", vbInformation, "Mensaje"
    ImprimirPDFTodos
    'btnImprimirODC_Click
    btnMostrar_Click
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    'If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de Explosion", vbExclamation: txtExplosion.SetFocus: Exit Sub
    If sprDetalle.MaxRows = 0 Then MsgBox "No hay ningun dato por guardar", vbExclamation: Exit Sub
    
    'AQUI AGREGUE EL PERMISO
'    varAutorizado = "NO AUTORIZADO"
'    varProceso = "ExplosionesOC"
'    frmContraseña.Show 1
'
'    If varAutorizado = "NO AUTORIZADO" Then: Exit Sub

'solo checa el permiso

If permExplosionesOC = 0 Then
    MsgBox "Usuario no autorizado para generar explosiones y ordenes de compra", vbInformation, "CCalzado"
    Exit Sub
End If

    
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim r As Double
    Dim varCadena As String
    
    Dim varRenglon As Double
    Dim varExistencia As Double
    Dim varCantSug As Double
    Dim varCantPedir As Double
    Dim varCosto As Double
    Dim varExplosion As Double
    Dim varFiltro As String

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim rspro As ADODB.Recordset
    Set rspro = New ADODB.Recordset
    
    Dim rsExplosion As ADODB.Recordset
    Set rsExplosion = New ADODB.Recordset

    ''' seleciono los programas para guardar el numero de explosion
    If btnMostrar.Visible = False Then
        If btnGenerar.Visible = True Then
            With sprProgramas
                If .MaxRows > 0 Then
                    For r = 1 To .MaxRows
                        .Row = r
                        .Col = .MaxCols
                        If .Value = 1 Then
                            .Col = 1
                            If Trim(varFiltro) = "" Then
                                varFiltro = "  programa in(" & Trim(.Text)
                            Else
                                varFiltro = varFiltro & ", " & Trim(.Text)
                            End If
                        End If
                    Next
                End If
            End With
            
            If varFiltro = "" Then
                MsgBox "No se ha indicado por lo menos un programa. Proceso cancelado", vbExclamation, "Mensaje": Exit Sub
            End If
        End If
    End If
    
    de.cn.BeginTrans
    varTrans = True
    
    '' busco el siguiente folio de la explosion
    rsExplosion.Open "select isnull(max(Explosion),0) + 1   as NumExplo from ExplosionDeMP ", de.cn, adOpenKeyset, adLockReadOnly
    varExplosion = rsExplosion!numexplo
    rsExplosion.Close
    
    
    rspro.Open "select * from ExplosionDeMP where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rspro.RecordCount > 0 Then
    '  SI SE DESEA ACTUALIZAR LA EXPLOSIÓN QUE SE ESTÁ CONSULTANDO
    'primero va checar si no esta cerrada
        If rspro!estatusexp = "D" Then
            MsgBox "La explosion se encuetra cerrada NO ES POSIBLE MODIFICAR ", vbInformation, "CCalzado"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        With sprDetalle
            For r = 1 To .MaxRows
            Dim varMaterial
                .Row = r
                
''                If rs.State = 1 Then rs.Close
''                rs.Open "select isnull(max(renglon),0) + 1 as renglon from ExplosionDeMP", de.cn, adOpenKeyset, adLockReadOnly
''
''                varCadena = rs!renglon & ", " & Val(txtExplosion) & ""
                .Col = 4: varMaterial = CInt(.Text)
                .Col = 1: varRenglon = Val(.Text)
               
                .Col = 9: varExistencia = Val(Format(.Text, "#0.0000"))      ' existencia
                .Col = 10: varCantSug = Val(Format(.Text, "#0.0000"))     ' cantSugeridad
                .Col = 11: varCantPedir = Val(Format(.Text, "#0.0000"))    ' cantAPedir
                .Col = 12: varCosto = Val(Format(.Text, "#0.0000"))
            
                de.cn.Execute "update ExplosionDeMP set existencia = " & varExistencia & ", cantsugerida = " & varCantSug & ", cantapedir = " & varCantPedir & ", costo = " & varCosto & "  where renglon = " & varRenglon & " and explosion = " & Val(txtExplosion) & " and material=" & varMaterial & " "
            Next
        End With
    Else    ' SI SE QUIERE GUARDAR UNA NUEVA EXPLOSIÓN
        With sprDetalle
            For r = 1 To .MaxRows
                .Row = r
                
'                If rs.State = 1 Then rs.Close
'                rs.Open "select isnull(max(renglon),0) + 1 as renglon from ExplosionDeMP", de.cn, adOpenKeyset, adLockReadOnly
                
                'varCadena = varExplosion & ", " & rs!renglon & " "
                varCadena = varExplosion & ", " & r
                
                .Col = 2: varCadena = varCadena & ", " & Val(.Text) ' proveedor
                .Col = 4: varCadena = varCadena & ", " & Val(Format(.Text))     ' material
               
                '.Col = 6: varCadena = varCadena & ", '" & Trim(.Text) ' unidad
                .Col = 7: varCadena = varCadena & ", " & Val(.Text)    ' pares
                .Col = 8: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))   ' cantidad
                .Col = 9: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))     ' existencia
                .Col = 10: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))     ' cantSugeridad
                .Col = 11: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))   ' cantAPedir
                .Col = 12: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))   ' costo
                
                de.cn.Execute "insert ExplosionDeMP values(" & varCadena & ",'S','A'," & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101', 0, '20010101')"
            Next
        End With
        
        txtExplosion = varExplosion
        sprProgramas.Enabled = False
        de.cn.Execute "update lotes set explosion =  " & varExplosion & " where " & varFiltro & ") "
        btnMostrar_Click
    End If
    
    de.cn.CommitTrans
    varTrans = False
    
    MuestraProgramas
    
    btnGenerarODC.Visible = True
    btnImprimirODC.Visible = True
    btnImReporte.Visible = True

    MsgBox "Datos guardados con éxito", vbInformation, "Mensaje"
    txtExplosion.SetFocus
    btnGenerar.Visible = False
    btnMostrar.Visible = True
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimirODC_Click()
    On Error GoTo error
    
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de explosión", vbExclamation, "MENSAJE": txtExplosion.SetFocus: Exit Sub
    With arRepODC
        .adoDatos.ConnectionString = de.cn.ConnectionString
        'arOrdenCompra.adoDatos.Source = "select * from vwimpordencompra where programa=" & txtProg & " order by programa,nom_prov,DMAT_ALM"
        
        'arRepODC.adoDatos.Source = "select * from vwimpordencompra  where año= " & txtaño & " and programa= " & txtProg & " and especial=" & txtEsp & " and totalpedida<>0 order by programa,nom_prov,DMAT_ALM"
        
        
        If chkPrecios Then
            .adoDatos.Source = "select E.TIPO, e.FolioODC, e.explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, '' As Subtotal, '' as IVA, '' as Total, e.Observaciones, d.renglon, m.cvematerial, m.material, ump.unidad as unidadcpa, d.cantidad, '' as pu, '' as importe " & _
            "from EncODCProv e " & _
            "inner join proveedores p on e.proveedor = p.cveproveedor " & _
            "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
            "inner join materiales m on d.material = m.cvematerial " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            "Where E.TIPO = 'A' AND e.explosion = " & Val(txtExplosion) & _
            " order by e.FolioODC,d.renglon"
        Else
            .adoDatos.Source = "select E.TIPO, e.FolioODC, e.explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cvematerial, m.material, ump.unidad as unidadcpa, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
            "from EncODCProv e " & _
            "inner join proveedores p on e.proveedor = p.cveproveedor " & _
            "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
            "inner join materiales m on d.material = m.cvematerial " & _
            "inner join unidadesmp ump on m.unidadcpa = ump.cveunidad " & _
            "Where E.TIPO = 'A' AND e.explosion = " & Val(txtExplosion) & _
            " order by e.FolioODC,d.renglon"
        
        End If
        
        
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1200
        .PageSettings.BottomMargin = 300
        
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical
End Sub

Private Sub btnImReporte_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsE As ADODB.Recordset
    Set rsE = New ADODB.Recordset
    Dim r As Double
    
    de.cn.BeginTrans
    
    de.cn.Execute "delete  ReporteExpODC"
    
    If rs.State = 1 Then rs.Close
'    rs.Open "SELECT  eo.FolioODC, e.Programa , e.Proveedor, e.Material, e.Cantidad, e.Existencia, e.CantSugeridad, e.CantApedir " & _
'    "FROM dbo.EncODCProv AS eo " & _
'    "LEFT OUTER JOIN dbo.ExplosionDeMP AS e ON eo.Proveedor = e.Proveedor AND eo.Programa = eo.Programa " & _
'    "WHERE (e.Programa = " & val(txtExplosion) & ")", De.cn, adOpenKeyset, adLockReadOnly

   
   rs.Open "SELECT  ISNULL(eo.FolioODC,'') AS FOLIOODC, e.explosion , e.Proveedor, e.Material, e.Cantidad, e.Existencia, e.CantSugerida, e.CantApedir " & _
        "FROM dbo.ExplosionDeMP  AS e " & _
        "LEFT OUTER JOIN dbo.EncODCProv AS eO ON  e.Proveedor = eo.Proveedor and e.explosion = eo.explosion  " & _
        "AND eo.explosion = eo.explosion WHERE (e.explosion = " & Val(txtExplosion) & ") ", de.cn, adOpenKeyset, adLockReadOnly


    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        Do While Not rs.EOF
            If rsE.State = 1 Then rsE.Close
            rsE.Open "select proveedor, SUM(de.cantidad) as dcan_entr from enckardexmp  ee inner join detkardexmp de on ee.FolioKardexMP = de.FolioKardexMP INNER JOIN conceptosmovmp cmp ON ee.concepto = cmp.cveconcepto Where ee.estatus<>'C' and cmp.efecto = 'E' AND OC <> 0 AND OC = " & rs!folioodc & " And de.material = " & rs!Material & "  group by   ee.proveedor", de.cn, adOpenKeyset, adLockReadOnly
            If rsE.RecordCount > 0 Then
                de.cn.Execute "Insert Into reporteExpODC values(" & rs!folioodc & ", " & Val(txtExplosion) & ", '" & rs!Proveedor & "', " & rs!Material & ", " & rs!Cantidad & ", " & rs!Existencia & ", " & rs!cantsugerida & ", " & rs!cantapedir & ", '','" & rs!Proveedor & "', " & rsE!dcan_entr & "  )"
            Else
                de.cn.Execute "Insert Into reporteExpODC values(" & rs!folioodc & ", " & Val(txtExplosion) & ", '" & rs!Proveedor & "', " & rs!Material & ", " & rs!Cantidad & ", " & rs!Existencia & ", " & rs!cantsugerida & ", " & rs!cantapedir & ", '','', 0 )"
            End If
            r = r + 1
            rs.MoveNext
        Loop
    End If
    
    With arRepExpODC
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = " select folioodc, explosion, ProveedorODC, p.proveedor, m.cvematerial as cvemate, m.material, Cantidad, " & _
            "Existencia , cantsug, cantaped, CantSurtida ,  cantaped - CantSurtida as Total " & _
            "from ReporteExpODC  odc " & _
            "inner join materiales m on  odc.Material = m.cvematerial " & _
            "inner join proveedores p on odc.ProveedorODC = p.cveproveedor " & _
            "order by  Proveedor,material"
        
        '.lblFecImp = FechaYHoraNormalServidor
         .lblFecha = FechaYHoraNormalServidor
         Dim varCantPed As Double
         Dim varCantSur As Double
'
'         varCantPed = Format(.adoDatos.Recordset!cantaped, "###,###,##0.0000")
'         varCantSur = Format(.adoDatos.Recordset!cantsurtida, "###,###,##0.0000")
''
'         If varCantPed < varCantSur Then
'            .Field32 = varCantPed - varCantSur
'         Else
'            .Field32 = varCantSur - varCantPed
'         End If
'
         
        .PageSettings.LeftMargin = 655
        .PageSettings.RightMargin = 10
        .PageSettings.TopMargin = 1000
        .PageSettings.BottomMargin = 300
        
        .Label27 = "Explosión de materiales NO." & txtExplosion & ""
        
        .Show
    End With
    
    de.cn.CommitTrans
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar la explosión", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim rspro As ADODB.Recordset
    Set rspro = New ADODB.Recordset
    
    rspro.Open "select * from ExplosionDeMP where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rspro.RecordCount > 0 Then
    '  SI SE DESEA ACTUALIZAR LA EXPLOSIÓN QUE SE ESTÁ CONSULTANDO
    'primero va checar si no esta cerrada
        If rspro!estatusexp = "D" Then
            btnAbrirExp.Visible = True
            btnCerrar.Visible = False
        Else
            btnAbrirExp.Visible = False
            btnCerrar.Visible = True
        End If

    End If
    
    sprDetalle.MaxRows = 0
    Dim varOrden
    Dim rsOrden As ADODB.Recordset
    Set rsOrden = New ADODB.Recordset

    rsOrden.Open "select ordenexplosion from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If rsOrden!ordenexplosion = 1 Then
        varOrden = " order by P.cveproveedor, m.material "
    Else
        varOrden = " order by P.proveedor, m.material "
    End If
    rsOrden.Close
    
    
    
    rs.Open "select ep.Renglon, ep.explosion, ep.Proveedor as cveproveedor, p.proveedor, ep.Material as cvematerial, m.material, ump.unidad as UnidadCpa, ep.Pares, ep.Cantidad, " & _
        "ep.Existencia, ep.CantSugerida, ep.CantApedir, ep.Estatus, costo,estatusexp " & _
        "from ExplosionDeMP ep " & _
        "inner join proveedores p on  ep.Proveedor = p.cveproveedor " & _
        "inner join materiales m on ep.Material = m.cvematerial " & _
        "inner join unidadesMP ump on m.unidadcpa = ump.cveunidad " & _
        "where  ep.estatus <> 'G' AND explosion = " & Val(txtExplosion) & " " & varOrden & " ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprDetalle
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!renglon
                .Col = 2: .Text = rs!cveProveedor
                .Col = 3: .Text = rs!Proveedor
                .Col = 4: .Text = rs!cvematerial
                .Col = 5: .Text = rs!Material
                .Col = 6: .Text = rs!unidadcpa
                .Col = 7: .Text = rs!Pares
                If Format(rs!Cantidad, "#,##0.0000") = 0 Then
                .Col = 8: .Text = ""
                Else
                .Col = 8: .Text = Format(rs!Cantidad, "#,##0.0000")
                End If
                If Format(rs!Existencia, "#,##0.0000") = 0 Then
                    .Col = 9: .Text = ""
                Else
                .Col = 9: .Text = Format(rs!Existencia, "#,##0.0000")
                End If
                If Format(rs!cantsugerida, "#,##0.0000") = 0 Then
                    .Col = 10: .Text = ""
                Else
                .Col = 10: .Text = Format(rs!cantsugerida, "#,##0.0000")
                End If
                If Format(rs!cantapedir, "#,##0.0000") = 0 Then
                    .Col = 11: .Text = ""
                Else
                    .Col = 11: .Text = Format(rs!cantapedir, "#,##0.0000")
                End If
                If Format(rs!Costo, "#,##0.0000") = 0 Then
                    .Col = 12: .Text = 0
                Else
                    .Col = 12: .Text = Format(rs!Costo, "#,##0.0000")
                End If
                r = r + 1
                rs.MoveNext
            Loop
        End With
        'OrdenesGeneradas
        'ConsultarPrograma
        'MuestraProgramas
        
        btnGenerarODC.Visible = True
        btnImprimirODC.Visible = True
        btnImReporte.Visible = True
        'btnCerrar.Visible = True
        'btnAbrirExp.Visible = True
        lblEstatus = "Consulta": lblEstatus.Visible = True
        btnGuardar.Visible = True
        
    Else
        'OrdenesGeneradas
        'ConsultarPrograma
        If rs.State = 1 Then rs.Close
        rs.Open "select * from ExplosionDeMP where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            btnGenerarODC.Visible = True
            btnImprimirODC.Visible = True
            btnImReporte.Visible = True
            'btnCerrar.Visible = True
            'btnAbrirExp.Visible = True
            lblEstatus.Visible = True: lblEstatus = "Consulta"
        Else
            MsgBox "No hay información para mostrar", vbCritical, "Mensaje": Exit Sub
        End If
    End If
    
    OrdenesGeneradas
    ConsultarPrograma
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrarProgramas_Click()
    MuestraProgramas
    btnGuardar.Visible = True
    btnGenerarODC.Visible = False
    btnImprimirODC.Visible = False
    btnImprimirODC.Visible = False
    btnImReporte.Visible = False
    btnAbrirExp.Visible = False
    btnCerrar.Visible = False
    btnGenerar.Visible = True
    
    txtAlmacen = ""
End Sub

Private Sub btnNinguno_Click()
    Dim r As Double
    
    With sprProgramas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = .MaxCols: .Value = 0
            Next
        End If
    End With
    sprDetalle.MaxRows = 0
End Sub

Private Sub btnPDF_Click()
ImprimirPDFTodos
End Sub

Private Sub btnTodas_Click()
     Dim r As Double
    
    With sprProgramas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = .MaxCols: .Value = 1
            Next
        End If
    End With
    sprDetalle.MaxRows = 0
End Sub

Private Sub Form_Load()

    On Error GoTo error
    Dim busdias As ADODB.Recordset
    Set busdias = New ADODB.Recordset
    busdias.Open "select diasoc,tomaexistenciaMP,bloquearcpedir,ordenescompra0 from configuraciones", de.cn, adOpenKeyset, adLockPessimistic
    If IsNull(busdias!ordenescompra0) Then VarOrdenes0 = 0 Else VarOrdenes0 = busdias!ordenescompra0
    If IsNull(busdias!diasoc) Then dtpFEntrega = Date + 0 Else dtpFEntrega = Date + busdias!diasoc
    If IsNull(busdias!TomaExistenciaMP) Then TomaExistenciaMP = False Else TomaExistenciaMP = busdias!TomaExistenciaMP
   If IsNull(busdias!BloquearcPedir) Then BloquearcPedir = False Else BloquearcPedir = busdias!BloquearcPedir
   
   If BloquearcPedir Then
    sprDetalle.Col = 11
    sprDetalle.CellType = CellTypeStaticText
   Else
    sprDetalle.Col = 11
    sprDetalle.CellType = CellTypeEdit
   End If
   'para ordenes de compra sin precio
    Dim rsCon As ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    rsCon.Open "Select isnull(ordenessinprecio,0)as sinPrecio,tipodoccompras from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If rsCon!sinprecio Then
        chkPrecios = 1
    Else
        chkPrecios = 0
    End If
    If IsNull(rsCon!tipodoccompras) Or rsCon!tipodoccompras = "N" Then
        optTipoDocA = False
        optTipoDocB = False
    Else
        If rsCon!tipodoccompras = "A" Then
            optTipoDocA = True
            optTipoDocB = False
        Else
            optTipoDocA = False
            optTipoDocB = True
        End If
    End If
    rsCon.Close

   
   
   
   'fin ordenes de compra sin precio
   
   
   
    MuestraProgramas
    'btnNinguno_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDetalle.Height = Me.Height - 6200
    sprDetalle.Width = Me.Width - 700
End Sub

Private Sub sprDetalle_Change(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    Dim existenciaDesc As Double
    Dim existenciaSdesc As Double
    
    If Col = 9 Then
        Dim Existencia As Double
        Dim varCantPedir As Double
        sprDetalle.Row = Row
        
        sprDetalle.Col = 9
        
        If sprDetalle.Text <> "" Then
            Existencia = CDbl(sprDetalle.Text)
            If Existencia < 0 Then
                MsgBox "Existencia Negativa no es valida. Corrija!!", vbCritical, "Error"
                sprDetalle.Text = ""
                Existencia = 0
            End If
        End If
        sprDetalle.Col = 8
        If sprDetalle.Text <> "" Then varCantPedir = CDbl(sprDetalle.Text)
        sprDetalle.Col = 10
        If Existencia >= varCantPedir Then
            sprDetalle.Text = 0
        Else
             existenciaDesc = varCantPedir - Existencia
             existenciaDesc = (varCantPedir - Existencia) - Fix(existenciaDesc)
             
             If existenciaDesc > 0 Then
             sprDetalle.Text = Format(Fix(varCantPedir - Existencia) + 1, "###,###,##0.0000")
             Else
                sprDetalle.Text = Format(varCantPedir - Existencia, "###,###,##0.0000")
             End If
        End If
        
        sprDetalle.Col = 11
        If Existencia >= varCantPedir Then
            sprDetalle.Text = 0
        Else
             existenciaDesc = varCantPedir - Existencia
             existenciaDesc = (varCantPedir - Existencia) - Fix(existenciaDesc)
             'sprDetalle.Text = Format(varCantPedir - Existencia, "###,###,##0.0000")
             If existenciaDesc > 0 Then
             sprDetalle.Text = Format(Fix(varCantPedir - Existencia) + 1, "###,###,##0.0000")
             Else
                sprDetalle.Text = Format(varCantPedir - Existencia, "###,###,##0.0000")
             End If
        End If
        sprDetalle.Col = Col
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDetalle_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    varProveedor = ""
    With sprDetalle
        If Col = .MaxCols Then
                If permExplosionesOC = 0 Then
                    MsgBox "Usuario no autorizado para generar explosiones y ordenes de compra", vbInformation, "CCalzado"
                     Exit Sub
                End If
               .Row = Row
               If btnMostrar.Visible = False Then MsgBox "Favor de guardar la explosión": Exit Sub
               .Col = 2: varProveedor = Trim(.Text)
               
               If optTipoDocA.Value = False And optTipoDocB.Value = False Then MsgBox "Indique el tipo de documentos para la OC.", vbCritical, "Mensaje": Exit Sub
               btnGuardar_Click
               If btnAbrirExp.Visible Then Exit Sub
               GeneraExplosionPorProgyProv
               btnMostrar_Click
        End If
        
        If Col = 2 Then
            .Row = .Row
             .Col = 2: varProveedor = Trim(.Text)
             
            sprDetalle_KeyPress True
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub sprDetalle_KeyPress(KeyAscii As Integer)
    On Error GoTo error
   ' varProveedor2 = ""
    If KeyAscii = 13 Then
        If sprDetalle.ActiveCol = 2 Then
    
            sprDetalle.Col = sprDetalle.ActiveCol
            sprDetalle.Row = sprDetalle.ActiveRow
             
            With sprDetalle
                If .Text = "" Then
                    varAyudaCatalogo = "Proveedores"
                    frmAyudaCatalogos.Show 1
                    .Col = 2: .Text = varcveAyuda
                End If
                '.Col = 2: .Text = varProveedor2
                 
                sprDetalle_Validate True
            End With
        End If
        If sprDetalle.ActiveCol = 9 Then
            If sprDetalle.Row + 1 <> sprDetalle.MaxRows Then
                'sprDetalle.Row = sprDetalle.Row + 1
                'sprDetalle.Col = 9
                sprDetalle.SetActiveCell 9, sprDetalle.ActiveRow + 1
            End If
        End If
        If sprDetalle.ActiveCol = 11 Then
            If sprDetalle.Row + 1 <> sprDetalle.MaxRows Then
                'sprDetalle.Row = sprDetalle.Row + 1
                'sprDetalle.Col = 9
                sprDetalle.SetActiveCell 11, sprDetalle.ActiveRow + 1
            End If
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDetalle_LeaveCell(ByVal Col As Long, ByVal Row As Long, ByVal NewCol As Long, ByVal NewRow As Long, Cancel As Boolean)
'     sprDetalle.Col = Col
'
'    sprDetalle.Col = 2
'    sprDetalle.FontSize = 14
'    sprDetalle.FontBold = False
End Sub

Private Sub sprDetalle_Validate(Cancel As Boolean)
     'If Trim() = "" Then Exit Sub
    
    
End Sub

Private Sub sprODCGen_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    With sprODCGen
        If Col = .MaxCols Then
            .Row = Row
            .Col = 1
            frmOrdenesDECompras.Show
            frmOrdenesDECompras.txtNumOC = Val(.Text)
            frmOrdenesDECompras.MuestraDatos
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprProgramas_Click(ByVal Col As Long, ByVal Row As Long)
    With sprProgramas
        If Col = .MaxCols Then
            If btnMostrar.Visible Then Exit Sub
            .Row = Row
            .Col = Col
             If .Value = 1 Or .Value = 0 Then
                 sprDetalle.MaxRows = 0
             End If

        End If
    End With
End Sub

Private Sub sprProgramas_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub
Private Sub txtAlmacen_GotFocus()
Dim RSbusCPre As ADODB.Recordset
Set RSbusCPre = New ADODB.Recordset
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
    
    If KeyAscii <> 13 Then ValidaSoloEntero (KeyAscii): Exit Sub
    If Me.txtAlmacen = "" Then
        varAyudaCatalogo = "AlmacenesMP"
        varDescAyuda = ""
        frmAyudaCatalogos.Show 1
        Me.txtAlmacen = varcveAyuda
        Me.lblAlmacen = varDescAyuda
        Me.txtExplosion.SetFocus
    End If
    txtAlmacen_Validate True
    
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where cvealmacen = '" & Trim(txtAlmacen) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        Me.txtExplosion.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExplosion_Change()
    sprDetalle.MaxRows = 0
    sprODCGen.MaxRows = 0
    btnMostrar.Visible = False
    btnGenerar.Visible = False
    btnImprimirODC.Visible = False
    btnImReporte.Visible = False
    btnGenerarODC.Visible = False
    btnAbrirExp.Visible = False
    btnCerrar.Visible = False
    btnGuardar.Visible = False
    sprProgramas.MaxRows = 0
    lblEstatus = "": lblEstatus.Visible = False
    'MuestraProgramas
    sprProgramas.Enabled = True
    btnGenerar.Visible = True
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtExplosion) <> "" Then
            txtExplosion_Validate True
        End If
        
        If Trim(txtExplosion) <> "" Then
            btnMostrar.Visible = True
            btnMostrar.SetFocus
        End If
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExplosion_LostFocus()
    On Error GoTo error
    txtExplosion_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExplosion_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtExplosion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from ExplosionDeMP where explosion = " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        btnMostrar.Visible = True
        btnGenerar.Visible = False
        sprProgramas.Enabled = False
    Else
        btnGenerar.Visible = True
        MsgBox "Numero de explosión no valido", vbExclamation, "Mensaje": txtExplosion = "": Exit Sub
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


