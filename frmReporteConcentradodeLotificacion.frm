VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmReporteConcentradodeLotificacion 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte concentrado de lotificacción"
   ClientHeight    =   6495
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7620
   LinkTopic       =   "Form1"
   ScaleHeight     =   6495
   ScaleWidth      =   7620
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Formato"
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
      Left            =   3825
      TabIndex        =   31
      Top             =   1950
      Width           =   3390
      Begin VB.OptionButton optCS 
         BackColor       =   &H00BF6624&
         Caption         =   "Con Suela"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   33
         Top             =   300
         Width           =   1380
      End
      Begin VB.OptionButton optSS 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin Suela"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2025
         TabIndex        =   32
         Top             =   300
         Value           =   -1  'True
         Width           =   1260
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Mostrar en tarjeta"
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
      Height          =   840
      Left            =   300
      TabIndex        =   24
      Top             =   975
      Width           =   5715
      Begin VB.OptionButton optConNombre 
         BackColor       =   &H00BF6624&
         Caption         =   "Nombre de cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   27
         Top             =   300
         Width           =   1665
      End
      Begin VB.OptionButton optSinNombre 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin nombre de cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1875
         TabIndex        =   26
         Top             =   300
         Width           =   1890
      End
      Begin VB.OptionButton optDescCorta 
         BackColor       =   &H00BF6624&
         Caption         =   "Descripción corta"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3900
         TabIndex        =   25
         Top             =   300
         Value           =   -1  'True
         Width           =   1665
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Ordenar"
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
      Left            =   300
      TabIndex        =   21
      Top             =   5325
      Width           =   1815
      Begin VB.OptionButton optOrdenPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   23
         Top             =   300
         Value           =   -1  'True
         Width           =   930
      End
      Begin VB.OptionButton optOrdenPorEstilo 
         BackColor       =   &H00BF6624&
         Caption         =   "Por estilo"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   22
         Top             =   600
         Width           =   1110
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma "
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
      Left            =   300
      TabIndex        =   12
      Top             =   1950
      Width           =   3390
      Begin VB.OptionButton optDesglozada 
         BackColor       =   &H00BF6624&
         Caption         =   "Desglozada"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2025
         TabIndex        =   14
         Top             =   300
         Width           =   1260
      End
      Begin VB.OptionButton optConcentrada 
         BackColor       =   &H00BF6624&
         Caption         =   "Concentrada"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   13
         Top             =   300
         Value           =   -1  'True
         Width           =   1380
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtrar por "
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
      Height          =   2340
      Left            =   300
      TabIndex        =   2
      Top             =   2850
      Width           =   6765
      Begin VB.CheckBox Check1 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo un estilo"
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   225
         TabIndex        =   30
         Top             =   1875
         Width           =   1290
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1725
         TabIndex        =   28
         Top             =   1875
         Visible         =   0   'False
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpFechaI 
         Height          =   315
         Left            =   3225
         TabIndex        =   16
         Top             =   750
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67043329
         CurrentDate     =   43993
      End
      Begin VB.OptionButton optFechaProduccion 
         BackColor       =   &H00BF6624&
         Caption         =   "Fecha de inicio de producción"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   15
         Top             =   825
         Width           =   2505
      End
      Begin VB.TextBox txtPrograma 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1875
         TabIndex        =   8
         Top             =   300
         Width           =   1100
      End
      Begin VB.TextBox txtSemana 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   3675
         TabIndex        =   7
         Top             =   1275
         Visible         =   0   'False
         Width           =   810
      End
      Begin VB.OptionButton optPrograma 
         BackColor       =   &H00BF6624&
         Caption         =   "Programa"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   6
         Top             =   360
         Value           =   -1  'True
         Width           =   1155
      End
      Begin VB.OptionButton optSemana 
         BackColor       =   &H00BF6624&
         Caption         =   "Semana"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   5
         Top             =   1305
         Width           =   1035
      End
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   1740
         TabIndex        =   4
         Top             =   1260
         Visible         =   0   'False
         Width           =   1155
      End
      Begin VB.TextBox txtPrograma2 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   3315
         TabIndex        =   3
         Top             =   300
         Width           =   1100
      End
      Begin MSComCtl2.DTPicker dtpFechaF 
         Height          =   315
         Left            =   5025
         TabIndex        =   17
         Top             =   750
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67043329
         CurrentDate     =   43993
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3075
         TabIndex        =   29
         Top             =   1875
         Visible         =   0   'False
         Width           =   3540
      End
      Begin VB.Label lblSemana 
         BackColor       =   &H00BF6624&
         BackStyle       =   0  'Transparent
         Caption         =   "Semana:"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   3000
         TabIndex        =   20
         Top             =   1350
         Visible         =   0   'False
         Width           =   690
      End
      Begin VB.Label lblFechaF 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   4650
         TabIndex        =   19
         Top             =   825
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Label lblFechaI 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2850
         TabIndex        =   18
         Top             =   825
         Visible         =   0   'False
         Width           =   360
      End
      Begin VB.Label lblProgDel 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1425
         TabIndex        =   11
         Top             =   375
         Width           =   435
      End
      Begin VB.Label lblAño 
         BackColor       =   &H00BF6624&
         BackStyle       =   0  'Transparent
         Caption         =   "Año:"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   1275
         TabIndex        =   10
         Top             =   1350
         Visible         =   0   'False
         Width           =   540
      End
      Begin VB.Label lblProgAl 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2910
         TabIndex        =   9
         Top             =   360
         Width           =   435
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmReporteConcentradodeLotificacion.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmReporteConcentradodeLotificacion.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmReporteConcentradodeLotificacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim varFiltro As String
    Dim varOrden As String
    Dim varCadena As String
    ' validaciones y filtros
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    If optPrograma Then
        If Trim(txtPrograma) = "" Then MsgBox "Indique el programa", vbCritical, "Mensaje": txtPrograma.SetFocus: Exit Sub
        If Trim(txtPrograma2) = "" Then MsgBox "Indique el programa 2", vbCritical, "Mensaje": txtPrograma2.SetFocus: Exit Sub
        If Val(txtPrograma) > Val(txtPrograma2) Then MsgBox "El programa inicial debe ser menor o igual que el programa final", vbCritical, "Mensaje": txtPrograma.SetFocus: Exit Sub
        
        rs.Open "select * from lotes where programa = " & Val(txtPrograma), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe programa con el número  " & Val(txtPrograma) & "   Proceso cancelado.", vbCritical, "Mensaje": txtPrograma.SetFocus: Exit Sub
        rs.Close
        
        rs.Open "select * from lotes where programa = " & Val(txtPrograma2), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe programa con el número  " & Val(txtPrograma2) & "   Proceso cancelado.", vbCritical, "Mensaje": txtPrograma2.SetFocus: Exit Sub
        rs.Close
    
        varFiltro = "where (l.programa  >= " & txtPrograma & " and l.programa   <= " & txtPrograma2 & ")"
    ElseIf optSemana Then
        If Trim(txtSemana) = "" Then MsgBox "Indique la semana", vbCritical, "Mensaje": txtSemana.SetFocus: Exit Sub
        If Trim(txtAño) = "" Then MsgBox "Indique el año", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
        
        varFiltro = " where l.semana = " & Trim(txtSemana) & " and l.año = " & Trim(txtAño)
    ElseIf optFechaProduccion Then
        If dtpFechaI.Value > dtpFechaF.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final.", vbCritical, "Mensaje": dtpFechaI.SetFocus: Exit Sub
        
        varFiltro = " where (l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "')"
    End If
    
    If Check1.Value = 1 Then
        varFiltro = varFiltro & " and e.cveEstilo = " & txtEstilo
    End If
    
    
    
    ' orden
    If optOrdenPorLote Then varOrden = " order by orden1"
    If optOrdenPorEstilo Then varOrden = " order by orden2, orden3, orden4"
    
    
    If optConcentrada Then
        varCadena = "select l.lote as orden1,e.cveEstilo,  e.Estilo as orden2, c.Corrida as orden3, cb.Combinacion as orden4, p.cveproducto, l.año, l.Semana, l.Programa, l.lote, sum(l.totprsprogramados) as pares, e.Estilo, c.cveCorrida, c.Corrida, cb.cvecombinacion, cb.Combinacion, '' as cvecliente, 0 as pedido, '' as referenciaCte, '' as cliente, '' as DescCorta, " & _
            "sum(l.p10) as p10, sum(l.p105) as p105, sum(l.p11) as p11, sum(l.p115) as p115, sum(l.p12) as p12, sum(l.p125) as p125, sum(l.p13) as p13, sum(l.p135) as p135, sum(l.p14) as p14, sum(l.p145) as p145, sum(l.p15) as p15, sum(l.p155) as p155, sum(l.p16) as p16, sum(l.p165) as p165, " & _
            "sum(l.p17) as p17, sum(l.p175) as p175, sum(l.p18) as p18, sum(l.p185) as p185, sum(l.p19) as p19, sum(l.p195) as p195, sum(l.p20) as p20, sum(l.p205) as p205, sum(l.p21) as p21, sum(l.p215) as p215, sum(l.p22) as p22, sum(l.p225) as p225, sum(l.p23) as p23, sum(l.p235) as p235, " & _
            "sum(l.p24) as p24, sum(l.p245) as p245, sum(l.p25) as p25, sum(l.p255) as p255, sum(l.p26) as p26, sum(l.p265) as p265, sum(l.p27) as p27, sum(l.p275) as p275, sum(l.p28) as p28, sum(l.p285) as p285, sum(l.p29) as p29, sum(l.p295) as p295, sum(l.p30) as p30, sum(l.p305) as p305, sum(l.p31) as p31, sum(l.p315) as p315,min(ep.fentrega) as fentrega, m.marca,ps.Nombresuela " & _
            "from lotes l " & _
            "inner join  DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "inner join encpedidos ep on dp.Pedido = ep.Pedido  " & _
            "inner join Productos p on dp.Producto = p.cveProducto   " & _
            "left join estilos e on p.Estilo = e.cveEstilo " & _
            "left join Corridas c on p.Corrida = c.cveCorrida  " & _
            "left join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
            "left join marcas m on p.marca = m.cvemarca " & _
            "left join Clientes  cl on ep.Cliente = cl.cveCliente " & _
            "left join vwProductosSuela ps on p.cveProducto = ps.Producto   " & _
            varFiltro & _
            "group by p.cveproducto, l.año, l.Semana, l.Programa, l.lote,e.cveEstilo,  e.Estilo, c.cveCorrida, c.Corrida, cb.cvecombinacion, cb.Combinacion,  m.marca, ps.Nombresuela  " & _
            varOrden
    Else
        varCadena = "select l.lote as orden1, e.Estilo as orden2, c.Corrida as orden3, cb.Combinacion as orden4, p.cveproducto, l.año, l.Semana, l.Programa, l.lote, sum(l.totprsprogramados) as pares , e.Estilo, c.cveCorrida,c.Corrida, cb.cvecombinacion, cb.Combinacion, '' as cvecliente, ep.pedido, ep.referenciaCte, cl.cliente, cl.descCorta, " & _
            "sum(l.p10) as p10, sum(l.p105) as p105, sum(l.p11) as p11, sum(l.p115) as p115, sum(l.p12) as p12, sum(l.p125) as p125, sum(l.p13) as p13, sum(l.p135) as p135, sum(l.p14) as p14, sum(l.p145) as p145, sum(l.p15) as p15, sum(l.p155) as p155, sum(l.p16) as p16, sum(l.p165) as p165, " & _
            "sum(l.p17) as p17, sum(l.p175) as p175, sum(l.p18) as p18, sum(l.p185) as p185, sum(l.p19) as p19, sum(l.p195) as p195, sum(l.p20) as p20, sum(l.p205) as p205, sum(l.p21) as p21, sum(l.p215) as p215, sum(l.p22) as p22, sum(l.p225) as p225, sum(l.p23) as p23, sum(l.p235) as p235, " & _
            "sum(l.p24) as p24, sum(l.p245) as p245, sum(l.p25) as p25, sum(l.p255) as p255, sum(l.p26) as p26, sum(l.p265) as p265, sum(l.p27) as p27, sum(l.p275) as p275, sum(l.p28) as p28, sum(l.p285) as p285, sum(l.p29) as p29, sum(l.p295) as p295, sum(l.p30) as p30, sum(l.p305) as p305, sum(l.p31) as p31, sum(l.p315) as p315, ep.fentrega, m.marca,ps.Nombresuela " & _
            "from lotes l " & _
            "inner join  DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "inner join encpedidos ep on dp.Pedido = ep.Pedido  " & _
            "inner join Productos p on dp.Producto = p.cveProducto   " & _
            "left join estilos e on p.Estilo = e.cveEstilo " & _
            "left join Corridas c on p.Corrida = c.cveCorrida  " & _
            "left join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
            "left join marcas m on p.marca = m.cvemarca " & _
            "left join Clientes  cl on ep.Cliente = cl.cveCliente " & _
            "left join vwProductosSuela ps on p.cveProducto = ps.Producto   " & _
            varFiltro & _
            "group by p.cveproducto, l.año, l.Semana, l.Programa, l.lote, e.Estilo, c.cveCorrida, c.Corrida, cb.cvecombinacion, cb.Combinacion, ep.pedido, ep.referenciaCte, cl.cliente, cl.descCorta, ep.fentrega, m.marca,ps.NombreSuela " & _
            varOrden
    End If
    
    If optOrdenPorLote Then
        If optCS Then
             With arReporteConcentradodeLotificacion
        
         
             .adoDatos.ConnectionString = de.cn.ConnectionString
             .adoDatos.Source = varCadena
             
             
             .PageSettings.PaperSize = 1
             .PageSettings.Orientation = ddOLandscape
             .PageSettings.LeftMargin = 250
             .PageSettings.RightMargin = 0
             .PageSettings.TopMargin = 700
             .PageSettings.BottomMargin = 200
            
             If optPrograma Then
                 .lblParam1 = "Programa del  " & Trim(txtPrograma) & "  al  " & Trim(txtPrograma2)
             ElseIf optSemana Then
                 .lblParam1 = "Año  :   " & Trim(txtAño) & "   Semana  :  " & Trim(txtAño)
             ElseIf optFechaProduccion Then
                 .lblParam1 = "Lotes con fecha de inicio de producción del   " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
             End If
             
             If optConcentrada Then .lblTitulo = "Concentrado de Lotificación" Else .lblTitulo = "Desglose de Lotificación"
             
             If optDescCorta Then .txtCliente.DataField = "DescCorta"
             If optSinNombre Then .txtCliente.Visible = False
             
             .lblFecImp = FechaYHoraNormalServidor
             .Show
            End With
        End If
        If optSS Then
             With arReporteConcentradodeLotificacionSinSuela
        
         
             .adoDatos.ConnectionString = de.cn.ConnectionString
             .adoDatos.Source = varCadena
             
             
             .PageSettings.PaperSize = 1
             .PageSettings.Orientation = ddOLandscape
             .PageSettings.LeftMargin = 250
             .PageSettings.RightMargin = 0
             .PageSettings.TopMargin = 700
             .PageSettings.BottomMargin = 200
            
             If optPrograma Then
                 .lblParam1 = "Programa del  " & Trim(txtPrograma) & "  al  " & Trim(txtPrograma2)
             ElseIf optSemana Then
                 .lblParam1 = "Año  :   " & Trim(txtAño) & "   Semana  :  " & Trim(txtAño)
             ElseIf optFechaProduccion Then
                 .lblParam1 = "Lotes con fecha de inicio de producción del   " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
             End If
             
             If optConcentrada Then .lblTitulo = "Concentrado de Lotificación" Else .lblTitulo = "Desglose de Lotificación"
             
             If optDescCorta Then .txtCliente.DataField = "DescCorta"
             If optSinNombre Then .txtCliente.Visible = False
             
             .lblFecImp = FechaYHoraNormalServidor
             .Show
            End With
        End If
    Else
        With arReporteConcentradodeLotificacionOrdenadoPorEstilo
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = varCadena
            
            
            .PageSettings.PaperSize = 1
            .PageSettings.Orientation = ddOLandscape
            .PageSettings.LeftMargin = 250
            .PageSettings.RightMargin = 0
            .PageSettings.TopMargin = 700
            .PageSettings.BottomMargin = 200
           
            If optPrograma Then
                .lblParam1 = "Programa del  " & Trim(txtPrograma) & "  al  " & Trim(txtPrograma2)
            ElseIf optSemana Then
                .lblParam1 = "Año  :   " & Trim(txtAño) & "   Semana  :  " & Trim(txtAño)
            ElseIf optFechaProduccion Then
                .lblParam1 = "Lotes con fecha de inicio de producción del   " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
            End If
            
            If optConcentrada Then .lblTitulo = "Concentrado de Lotificación" Else .lblTitulo = "Desglose de Lotificación"
            
            If optDescCorta Then .txtCliente.DataField = "DescCorta"
            If optSinNombre Then .txtCliente.Visible = False
            
            
            .lblFecImp = FechaYHoraNormalServidor
            .Show
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "ERROR"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Check1_Click()
    If Check1.Value = 1 Then txtEstilo.Visible = True Else txtEstilo.Visible = False
End Sub

Private Sub Form_Load()
    On Error GoTo error
    txtSemana.Visible = False
    txtAño.Visible = False
    lblaño.Visible = False
    txtAño = AñoServidor
    txtSemana = SemanaServidor
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "select  max(programa)as programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
    txtPrograma.Text = rs!Programa
    txtPrograma2.Text = rs!Programa
    dtpFechaI.Value = Date
    dtpFechaF.Value = Date
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub optFechaProduccion_Click()
    lblFechaI.Visible = True
    lblFechaF.Visible = True
    dtpFechaI.Visible = True
    dtpFechaF.Visible = True
    
    txtSemana.Visible = False
    txtAño.Visible = False
    lblaño.Visible = False
    lblSemana.Visible = False
    
    txtPrograma.Visible = False
    txtPrograma2.Visible = False
    lblProgAl.Visible = False
    lblProgDel.Visible = False

End Sub

Private Sub optPrograma_Click()
    txtPrograma.Text = ""
    txtPrograma2.Text = ""

    txtPrograma.Visible = True
    txtPrograma2.Visible = True
    lblProgDel.Visible = True
    lblProgAl.Visible = True
    txtSemana.Visible = False
    txtAño.Visible = False
    lblaño.Visible = False
    lblSemana.Visible = False
    
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
End Sub

Private Sub optSemana_Click()
    txtSemana.Visible = True
    txtAño.Visible = True
    lblaño.Visible = True
    lblSemana.Visible = True

    txtPrograma.Visible = False
    txtPrograma2.Visible = False
    lblProgAl.Visible = False
    lblProgDel.Visible = False
    
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        txtAño_Validate True
        btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "ERROR"
End Sub

Private Sub txtAño_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select  * from lotes where año = " & Val(txtAño) & " and semana = " & Val(txtSemana), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAño = rs!año
    Else
        MsgBox "No hay registros para este año con la semana indicada", vbCritical, "Mensaje"
        txtAño = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
        If KeyAscii = 13 Then
            If Trim(txtEstilo) = "" Then
                varAyudaCatalogo = "Estilos"
                varcveAyuda = ""
                frmAyudaCatalogos.Show 1
                txtEstilo = varcveAyuda
                lblEstilo = varDescAyuda
            End If
            Exit Sub
        End If
        
        ValidaSoloEntero KeyAscii
        Exit Sub
        
error:
        MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPrograma_Change()
    txtPrograma2 = ""
End Sub

Private Sub txtPrograma_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        txtPrograma_Validate True
        txtPrograma2.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "ERROR"
End Sub

Private Sub txtPrograma_Validate(Cancel As Boolean)
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If Trim(txtPrograma) = "" Then Exit Sub
    
    rs.Open "select  * from lotes where programa = " & Val(txtPrograma), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPrograma = rs!Programa
    Else
        MsgBox "No hay registros con el programa indicado", vbCritical, "Mensaje"
        txtPrograma = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPrograma2_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        txtPrograma2_Validate True
        If Trim(txtPrograma2) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "ERROR"
End Sub

Private Sub txtPrograma2_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtPrograma2) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select  * from lotes where programa = " & Val(txtPrograma2), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPrograma2 = rs!Programa
    Else
        MsgBox "No hay registros con el programa indicado", vbCritical, "Mensaje"
        txtPrograma2 = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        txtSemana_Validate True
        txtAño.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    
    Exit Sub
error:
MsgBox Err.Description, vbCritical, "ERROR"
End Sub

Private Sub txtSemana_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select  * from lotes where semana = " & Val(txtSemana), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtSemana = rs!semana
    Else
        MsgBox "No hay registros con la semana indicada", vbCritical, "Mensaje"
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
