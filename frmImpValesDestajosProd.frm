VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmImpValesDestajosProd 
   BackColor       =   &H00BF6624&
   Caption         =   "Vales de destajo"
   ClientHeight    =   6540
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13635
   ForeColor       =   &H8000000E&
   LinkTopic       =   "Form1"
   ScaleHeight     =   6540
   ScaleWidth      =   13635
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtros"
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
      Height          =   4065
      Left            =   525
      TabIndex        =   6
      Top             =   1800
      Width           =   12015
      Begin FPSpreadADO.fpSpread sprDestajos 
         Height          =   2415
         Left            =   6900
         TabIndex        =   25
         Top             =   1050
         Width           =   4815
         _Version        =   524288
         _ExtentX        =   8493
         _ExtentY        =   4260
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
         SpreadDesigner  =   "frmImpValesDestajosProd.frx":0000
      End
      Begin VB.CommandButton cmdFiltraDestajos 
         Caption         =   "Filtrar Destajos"
         Height          =   465
         Left            =   6900
         TabIndex        =   24
         Top             =   450
         Width           =   1065
      End
      Begin VB.TextBox txtDel 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   14
         Top             =   450
         Width           =   1485
      End
      Begin VB.TextBox txtAl 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4605
         TabIndex        =   13
         Top             =   450
         Width           =   1485
      End
      Begin VB.OptionButton optInicioProd 
         BackColor       =   &H00BF6624&
         Caption         =   "Por inicio de producción"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   12
         Top             =   930
         Width           =   2115
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   11
         Top             =   675
         Width           =   990
      End
      Begin VB.OptionButton optPorPrograma 
         BackColor       =   &H00BF6624&
         Caption         =   "Por programa"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   10
         Top             =   300
         Value           =   -1  'True
         Width           =   1365
      End
      Begin VB.OptionButton optPorSemana 
         BackColor       =   &H00BF6624&
         Caption         =   "Por semana"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   9
         Top             =   1275
         Width           =   1215
      End
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2925
         MaxLength       =   4
         TabIndex        =   7
         Top             =   1275
         Visible         =   0   'False
         Width           =   915
      End
      Begin MSComCtl2.DTPicker dtpFechaI 
         Height          =   315
         Left            =   2775
         TabIndex        =   8
         Top             =   870
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70582273
         CurrentDate     =   43706
      End
      Begin MSComCtl2.DTPicker dtpFechaF 
         Height          =   315
         Left            =   4575
         TabIndex        =   15
         Top             =   870
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70582273
         CurrentDate     =   43706
      End
      Begin VB.Label lblDel 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   22
         Top             =   525
         Width           =   285
      End
      Begin VB.Label lblAl 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   21
         Top             =   510
         Width           =   225
      End
      Begin VB.Label lblFechaF 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   20
         Top             =   975
         Visible         =   0   'False
         Width           =   225
      End
      Begin VB.Label lblFechaI 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   19
         Top             =   990
         Visible         =   0   'False
         Width           =   285
      End
      Begin VB.Label lblAño 
         BackStyle       =   0  'Transparent
         Caption         =   "Año:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   18
         Top             =   1350
         Visible         =   0   'False
         Width           =   435
      End
      Begin VB.Label lblSemanaF 
         BackStyle       =   0  'Transparent
         Caption         =   "a la"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   17
         Top             =   1725
         Visible         =   0   'False
         Width           =   300
      End
      Begin VB.Label lblSemanaI 
         BackStyle       =   0  'Transparent
         Caption         =   "semana de la"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1725
         TabIndex        =   16
         Top             =   1740
         Visible         =   0   'False
         Width           =   1035
      End
   End
   Begin VB.Frame Frame1 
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
      Left            =   525
      TabIndex        =   3
      Top             =   900
      Width           =   5040
      Begin VB.CheckBox chkEncabezado 
         BackColor       =   &H8000000D&
         Caption         =   "Incluir encabezado"
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   3150
         TabIndex        =   23
         Top             =   300
         Width           =   1665
      End
      Begin VB.OptionButton optFormato2 
         BackColor       =   &H00BF6624&
         Caption         =   "Formato 2"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1650
         TabIndex        =   5
         Top             =   300
         Width           =   1140
      End
      Begin VB.OptionButton optFormato1 
         BackColor       =   &H00BF6624&
         Caption         =   "Formato 1"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   4
         Top             =   300
         Value           =   -1  'True
         Width           =   1290
      End
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmImpValesDestajosProd.frx":04EB
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmImpValesDestajosProd.frx":0948
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1500
      Picture         =   "frmImpValesDestajosProd.frx":1212
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmImpValesDestajosProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnBuscar_Click()
    frmConsultaProgramasGenerados.Show
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim varFiltro As String
    Dim varCadena As String
    Dim varDepto As String
    Dim r As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If optPorPrograma Then
        If Trim(txtDel) = "" Then MsgBox "Indique el programa inicial", vbCritical, "Mensaje": Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique el programa final", vbCritical, "Mensaje": Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "El programa inicial debe ser menor o igual que el programa final", vbCritical, "Mensaje": Exit Sub
        
        varFiltro = " where mo.imprimir = 1 and (l.programa between " & Val(txtDel) & " and " & Val(txtAl) & ")"
    ElseIf optPorLote Then
        If Trim(txtDel) = "" Then MsgBox "Indique el lote inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique el lote final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "El lote inicial debe ser menor o igual que el lote final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " where mo.imprimir = 1 and (l.lote between " & Val(txtDel) & " and " & Val(txtAl) & ")"
    ElseIf optInicioProd Then
        If dtpFechaI.Value > dtpFechaF.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final.", vbCritical, "Mensaje": dtpFechaI.SetFocus
        
        varFiltro = " where mo.imprimir = 1 and l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "'"
    ElseIf optPorSemana Then
        If Val(txtAño) = 0 Then MsgBox "Indique un año válido.", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
        If Val(txtDel) = 0 Then MsgBox "Indique una semana inicial válida.", vbCritical, "Mensaje": txtDel.SetFocus
        If Val(txtAl) = 0 Then MsgBox "Indique una semana final válida.", vbCritical, "Mensaje": txtAl.SetFocus
        
        If Val(txtDel) > Val(txtAl) Then MsgBox "La semana inicial debe ser menor o igual que la semana final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " where mo.imprimir = 1 and l.año = " & Val(txtAño) & " and (l.semana between " & Val(txtDel) & " and " & Val(txtAl) & ")"
    End If
    Dim rec
    Dim vardestajo
    vardestajo = ""
     vardestajo = " and F.cveFraccion in (0"
    For rec = 1 To sprDestajos.MaxRows
       
        sprDestajos.Row = rec
        sprDestajos.Col = 3
        If sprDestajos.Value = 1 Then
            sprDestajos.Col = 1
            vardestajo = vardestajo + "," + sprDestajos.Text
        End If
        
       
    Next rec
     vardestajo = vardestajo + " ) "
     If vardestajo = " and F.cveFraccion in (0 ) " Then vardestajo = ""
    sprDestajos.MaxRows = 0
    
'    varCadena = "select l.año, l.semana, l.programa, l.lote, e.estilo, f.CveFraccion, f.Fraccion, mo.Costo, sum(l.totprsprogramados) as ParesLote, p.cveproducto, convert(varchar(4), f.CveFraccion) + convert(varchar(7), l.lote) as Codigo, mo.Costo * sum(l.totprsprogramados) as ImporteVale, c.corrida " & _
'                "from Lotes l " & _
'                "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
'                "inner join Productos p on dp.Producto = p.cveProducto " & _
'                "inner join estilos e on p.estilo = e.cveestilo " & _
'                "inner join MObra mo on dp.producto = mo.producto " & _
'                "inner join fracciones f on mo.fraccion = f.CveFraccion " & _
'                "inner join corridas c on p.corrida = c.cvecorrida " & _
'                varFiltro & _
'                "group by l.año, l.semana, l.programa, l.lote, e.estilo, f.CveFraccion, f.Fraccion, mo.Costo, p.cveproducto, c.corrida, f.OrdenImpValesDestajos " & _
'                " order by l.lote, f.OrdenImpValesDestajos desc "
    varCadena = "select  distinct mo.Departamento,dpr.orden,l.año, l.semana,  CASE WHEN  (select  count(lt.RazonSocial) from (select distinct Encpedidos.RazonSocial from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN 0 ELSE rz.cveRazonSocial end AS cveRazonSocial," & _
" CASE WHEN  (select  count(lt.ReferenciaCTE) from (select distinct Encpedidos.ReferenciaCte from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN '0' ELSE ep.referenciacte end AS referenciacte,CASE WHEN  (select  count(lt.fentrega) from (select distinct Encpedidos.fentrega from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN '' ELSE ep.fentrega end AS fentrega,CASE WHEN  (select  count(lt.Pedido) from (select distinct Encpedidos.Pedido from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN '' ELSE ep.pedido end AS pedido, " & _
" CASE WHEN  (select  count(lt.Cliente) from (select distinct Encpedidos.Cliente from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN 0 ELSE cli.cveCliente end AS cveCliente,CASE WHEN  (select  count(lt.Cliente) from (select distinct Encpedidos.Cliente from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN 'Varios Clientes' ELSE cli.CLiente end AS CLiente, l.programa, com.combinacion, l.lote, e.estilo, f.CveFraccion, f.Fraccion," & _
"isnull(dl.p10, 0) as p10, isnull(dl.p105, 0) as p105, isnull(dl.p11, 0) as p11, isnull(dl.p115, 0) as p115, isnull(dl.p12, 0) as p12, isnull(dl.p125, 0) as p125, isnull(dl.p13, 0) as p13, isnull(dl.p135, 0) as p135, isnull(dl.p14, 0) as p14, isnull(dl.p145, 0) as p145, isnull(dl.p15, 0) as p15, isnull(dl.p155, 0) as p155, isnull(dl.p16, 0) as p16, isnull(dl.p165, 0) as p165, isnull(dl.p17, 0) as p17, isnull(dl.p175, 0) as p175, isnull(dl.p18, 0) as p18, isnull(dl.p185, 0) as p185, isnull(dl.p19, 0) as p19,isnull(dl.p195, 0) as p195, isnull(dl.p20, 0) as p20, isnull(dl.p205, 0) as p205, isnull(dl.p21, 0) as p21, isnull(dl.p215, 0) as p215, isnull(dl.p22, 0) as p22, isnull(dl.p225, 0) as p225, isnull(dl.p23, 0) as p23, isnull(dl.p235, 0) as p235, isnull(dl.p24, 0) as p24, isnull(dl.p245, 0) as p245, " & _
"isnull(dl.p25, 0) as p25, isnull(dl.p255, 0) as p255, isnull(dl.p26, 0) as p26, isnull(dl.p265, 0) as p265, isnull(dl.p27, 0) as p27, isnull(dl.p275, 0) as p275, isnull(dl.p28, 0) as p28, isnull(dl.p285, 0) as p285, isnull(dl.p29, 0) as p29, isnull(dl.p295, 0) as p295, isnull(dl.p30, 0) as p30, isnull(dl.p305, 0) as p305, isnull(dl.p31, 0) as p31, isnull(dl.p315, 0) as p315, mo.Costo,  (select sum(totprsprogramados) from lotes where lote=L.lote)   as ParesLote, p.cveproducto, m.marca, h.horma, l.año, l.semana, l.programa, " & _
"CASE WHEN  (select  count(lt.Cliente) from (select distinct Encpedidos.Cliente from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN 0 ELSE ep.cliente end AS cliente,CASE WHEN  (select  count(lt.Cliente) from (select distinct Encpedidos.Cliente from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN 'Varios Clientes' ELSE  cli.cliente end AS cliente,CASE WHEN  (select  count(lt.RazonSocial) from (select distinct Encpedidos.RazonSocial from Encpedidos inner join lotes on EncPedidos.Pedido =Lotes.Pedido  where lotes.Lote=l.Lote) lt)>1  THEN 'Varias R. S.' ELSE rz.razonSocial end AS razonSocial, " & _
"convert(varchar(4), f.CveFraccion) + convert(varchar(7), l.lote) as Codigo, mo.Costo * (select sum(totprsprogramados) from lotes where lote=L.lote) as ImporteVale, " & _
"c.corrida from Lotes l  " & _
"Inner Join (  " & _
"select lote,  " & _
"sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12) as p12, sum(p125) as p125, sum(p13) as p13, sum(p135) as p135, sum(p14) as p14, sum(p145) as p145, sum(p15) as p15, sum(p155) as p155, sum(p16) as p16, sum(p165) as p165, sum(p17) as p17, sum(p175) as p175, sum(p18) as p18, sum(p185) as p185, sum(p19) as p19, sum(p195) as p195, " & _
"sum(p20) as p20, sum(p205) as p205, sum(p21) as p21, sum(p215) as p215, sum(p22) as p22, sum(p225) as p225, sum(p23) as p23, sum(p235) as p235, sum(p24) as p24, sum(p245) as p245, " & _
"sum(p25) as p25, sum(p255) as p255, sum(p26) as p26,sum(p265) as p265, sum(p27) as p27, sum(p275) as p275, sum(p28) as p28, sum(p285) as p285, sum(p29) as p29, sum(p295) as p295, sum(p30) as p30, sum(p305) as p305, sum(P31) as p31, sum(P315) as p315, sum(totprsprogramados) as totprslote " & _
"From Lotes " & _
"group by  lote " & _
"    ) dl on l.Lote = dl.Lote " & _
"inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon inner join EncPedidos ep on l.pedido = ep.pedido " & _
"inner join Clientes cli on ep.Cliente = cli.cvecliente " & _
"inner join RazonesSociales rz on ep.Cliente = rz.Cliente and ep.RazonSocial = rz.cveRazonSocial inner join Productos p on dp.Producto = p.cveProducto inner join Marcas m on p.Marca = m.cveMarca inner join Hormas h on p.Horma = h.cveHorma  inner join estilos e on p.estilo = e.cveestilo inner join MObra mo on dp.producto = mo.producto inner join fracciones f on mo.fraccion = f.CveFraccion inner join DeptosProd dpr on mo.Departamento= dpr.cvedepartamento inner join corridas c on p.corrida = c.cvecorrida " & _
"inner join Combinaciones com on p.combinacion = com.cvecombinacion " & _
 varFiltro & vardestajo & _
"group by  mo.Departamento,dpr.orden,l.año, l.semana, rz.cveRazonSocial,  ep.pedido,  ep.referenciacte, ep.fentrega, l.programa, com.combinacion, l.lote, cli.cveCliente, cli.CLiente, " & _
"e.estilo, f.CveFraccion, f.Fraccion, isnull(dl.p10, 0), isnull(dl.p105, 0), isnull(dl.p11, 0), isnull(dl.p115, 0), isnull(dl.p12, 0), isnull(dl.p125, 0), isnull(dl.p13, 0), isnull(dl.p135, 0), isnull(dl.p14, 0), isnull(dl.p145, 0), isnull(dl.p15, 0), isnull(dl.p155, 0), isnull(dl.p16, 0), isnull(dl.p165, 0), isnull(dl.p17, 0), isnull(dl.p175, 0), isnull(dl.p18, 0), isnull(dl.p185, 0), isnull(dl.p19, 0), isnull(dl.p195, 0), isnull(dl.p20, 0), isnull(dl.p205, 0), isnull(dl.p21, 0), isnull(dl.p215, 0), isnull(dl.p22, 0), isnull(dl.p225, 0), isnull(dl.p23, 0), isnull(dl.p235, 0), isnull(dl.p24, 0), isnull(dl.p245, 0), isnull(dl.p25, 0), isnull(dl.p255, 0), isnull(dl.p26, 0), isnull(dl.p265, 0), isnull(dl.p27, 0), isnull(dl.p275, 0), isnull(dl.p28, 0), isnull(dl.p285, 0), isnull(dl.p29, 0), isnull(dl.p295, 0), isnull(dl.p30, 0), isnull(dl.p305, 0), isnull(dl.p31, 0), isnull(dl.p315, 0), " & _
"mo.Costo , p.cveproducto, m.marca, h.horma, l.año, l.semana, l.programa, ep.cliente, cli.cliente, rz.razonSocial, c.corrida, f.OrdenImpValesDestajos order by  l.lote,dpr.orden"
 Dim varCadena2
 
varCadena2 = "select distinct l.programa " & _
"from Lotes l  " & _
"Inner Join (  " & _
"select lote,  " & _
"sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12) as p12, sum(p125) as p125, sum(p13) as p13, sum(p135) as p135, sum(p14) as p14, sum(p145) as p145, sum(p15) as p15, sum(p155) as p155, sum(p16) as p16, sum(p165) as p165, sum(p17) as p17, sum(p175) as p175, sum(p18) as p18, sum(p185) as p185, sum(p19) as p19, sum(p195) as p195, " & _
"sum(p20) as p20, sum(p205) as p205, sum(p21) as p21, sum(p215) as p215, sum(p22) as p22, sum(p225) as p225, sum(p23) as p23, sum(p235) as p235, sum(p24) as p24, sum(p245) as p245, " & _
"sum(p25) as p25, sum(p255) as p255, sum(p26) as p26,sum(p265) as p265, sum(p27) as p27, sum(p275) as p275, sum(p28) as p28, sum(p285) as p285, sum(p29) as p29, sum(p295) as p295, sum(p30) as p30, sum(p305) as p305, sum(P31) as p31, sum(P315) as p315, sum(totprsprogramados) as totprslote " & _
"From Lotes " & _
"group by  lote " & _
"    ) dl on l.Lote = dl.Lote " & _
"inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon inner join EncPedidos ep on l.pedido = ep.pedido " & _
"inner join Clientes cli on ep.Cliente = cli.cvecliente " & _
"inner join RazonesSociales rz on ep.Cliente = rz.Cliente and ep.RazonSocial = rz.cveRazonSocial inner join Productos p on dp.Producto = p.cveProducto inner join Marcas m on p.Marca = m.cveMarca inner join Hormas h on p.Horma = h.cveHorma  inner join estilos e on p.estilo = e.cveestilo inner join MObra mo on dp.producto = mo.producto inner join fracciones f on mo.fraccion = f.CveFraccion inner join DeptosProd dpr on mo.Departamento= dpr.cvedepartamento inner join corridas c on p.corrida = c.cvecorrida " & _
"inner join Combinaciones com on p.combinacion = com.cvecombinacion " & _
 varFiltro & _
"group by  mo.Departamento,dpr.orden,l.año, l.semana, rz.cveRazonSocial,  ep.pedido,  ep.referenciacte, ep.fentrega, l.programa, com.combinacion, l.lote, cli.cveCliente, cli.CLiente, " & _
"e.estilo, f.CveFraccion, f.Fraccion, isnull(dl.p10, 0), isnull(dl.p105, 0), isnull(dl.p11, 0), isnull(dl.p115, 0), isnull(dl.p12, 0), isnull(dl.p125, 0), isnull(dl.p13, 0), isnull(dl.p135, 0), isnull(dl.p14, 0), isnull(dl.p145, 0), isnull(dl.p15, 0), isnull(dl.p155, 0), isnull(dl.p16, 0), isnull(dl.p165, 0), isnull(dl.p17, 0), isnull(dl.p175, 0), isnull(dl.p18, 0), isnull(dl.p185, 0), isnull(dl.p19, 0), isnull(dl.p195, 0), isnull(dl.p20, 0), isnull(dl.p205, 0), isnull(dl.p21, 0), isnull(dl.p215, 0), isnull(dl.p22, 0), isnull(dl.p225, 0), isnull(dl.p23, 0), isnull(dl.p235, 0), isnull(dl.p24, 0), isnull(dl.p245, 0), isnull(dl.p25, 0), isnull(dl.p255, 0), isnull(dl.p26, 0), isnull(dl.p265, 0), isnull(dl.p27, 0), isnull(dl.p275, 0), isnull(dl.p28, 0), isnull(dl.p285, 0), isnull(dl.p29, 0), isnull(dl.p295, 0), isnull(dl.p30, 0), isnull(dl.p305, 0), isnull(dl.p31, 0), isnull(dl.p315, 0), " & _
"mo.Costo , p.cveproducto, m.marca, h.horma, l.año, l.semana, l.programa, ep.cliente, cli.cliente, rz.razonSocial, c.corrida, f.OrdenImpValesDestajos "

Dim rsbusHist As ADODB.Recordset
Set rsbusHist = New ADODB.Recordset
rsbusHist.Open varCadena2, de.cn, adOpenKeyset, adLockReadOnly
Dim reimp As Boolean
reimp = False
If rsbusHist.RecordCount > 0 Then
    Dim h
    Dim rsbusprog As ADODB.Recordset
    Set rsbusprog = New ADODB.Recordset
    For h = 1 To rsbusHist.RecordCount
        rsbusprog.Open "Select * from ReimpVale where programa= " & rsbusHist!Programa & "", de.cn, adOpenKeyset
        If rsbusprog.RecordCount > 0 Then
            reimp = True
            Exit For
        Else
            reimp = False
        End If
        rsbusprog.Close
        rsbusHist.MoveNext
    Next h
    'aqui busco los programas
End If

'aqui inserto la historia de las impresiones
If rsbusHist.RecordCount > 0 Then
    rsbusHist.MoveFirst
    For h = 1 To rsbusHist.RecordCount
        de.cn.Execute "insert into reimpvale values( " & varUsuario & ",'" & FechaYHoraServidor & "'," & rsbusHist!Programa & ") "
        rsbusHist.MoveNext
    Next h
End If
rsbusHist.Close
If reimp = True Then
    MsgBox "Los vales de destajo de este programa ya fueron impresos. se solicitará permiso para REIMPRIMIR", vbInformation
    varProceso = "ReimprimeDestajos"


    varAutorizado = ""
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then
        MsgBox "Usuario no autorizado para este procecso", vbCritical, "Mensaje"
        Exit Sub
    End If
End If



                
    If optFormato1 Then
        With arValesDestajos
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = varCadena
            Dim rsDatosREcibo As ADODB.Recordset
            Set rsDatosREcibo = New ADODB.Recordset
            rsDatosREcibo.Open "Select ISNULL(TOPMARGINDESTAJOSF1,0) AS TM from generales", de.cn, adOpenKeyset, adLockReadOnly
            .PageSettings.TopMargin = rsDatosREcibo!TM
            .PageSettings.LeftMargin = 370
            .PageSettings.RightMargin = 50
            
            If optPorPrograma Then .lblParam1 = "Programa del   " & txtDel & "   al   " & txtAl
            If optPorLote Then .lblParam1 = "Lotes del   " & txtDel & "   al   " & txtAl
            If optInicioProd Then .lblParam1 = "Inicio de producción del   " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
            If optPorSemana Then .lblParam1 = "Año  " & txtAño & "   Semanas de la    " & txtDel & "    a la    " & txtAl
            If chkEncabezado.Value = 0 Then .GroupHeader1.Visible = False
            .lblFecImp = FechaYHoraNormalServidor
            
            .Show
        End With
    Else
        
        With arValesDestajosFormato2
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = varCadena

            .PageSettings.TopMargin = 200
            .PageSettings.LeftMargin = 500
            .PageSettings.RightMargin = 50
            .PageSettings.BottomMargin = 200

            If optPorPrograma Then .lblParam1 = "Programa del   " & txtDel & "   al   " & txtAl
            If optPorLote Then .lblParam1 = "Lotes del   " & txtDel & "   al   " & txtAl
            If optInicioProd Then .lblParam1 = "Inicio de producción del   " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
            If optPorSemana Then .lblParam1 = "Año  " & txtAño & "   Semanas de la    " & txtDel & "    a la    " & txtAl
            If chkEncabezado.Value = 0 Then .GroupHeader1.Visible = False
            .lblFecImp = FechaYHoraNormalServidor

            .Show
        End With

''''''        2020/10/25 Isra. Terminar y probar el siguiente código
''''''        Dim varCadenaInserta As String
''''''        'Dim r As Integer
''''''        Dim varLote As Double
''''''
''''''        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
''''''
''''''        If rs.RecordCount > 0 Then
''''''            rs.MoveFirst
''''''
''''''            de.cn.Execute "delete tmpImpValesDestajos3Col"
''''''
''''''            varLote = rs!lote
''''''
''''''            Do While Not rs.EOF
''''''                For r = 1 To 3
''''''                    If varLote = rs!lote Then|
''''''                        If Trim(varCadenaInserta) = "" Then
''''''                            varCadenaInserta = rs!lote & ", '" & rs!estilo & "', '" & rs!corrida & "', " & rs!pareslote & ", " & rs!cvefraccion & ", '" & rs!fraccion & "', '" & rs!codigo & "', " & rs!importevale
''''''                        Else
''''''                            varCadenaInserta = varCadenaInserta & ", " & rs!cvefraccion & ", '" & rs!fraccion & "', '" & rs!codigo & "', " & rs!importevale
''''''                        End If
''''''                        rs.MoveNext
''''''                    Else
''''''                        varLote = rs!lote
''''''                        Exit For
''''''                    End If
''''''                Next
''''''
''''''                If varCadenaInserta <> "" Then
''''''                    For r = r To 3
''''''                        varCadenaInserta = varCadenaInserta & ", 0, '', '', 0"
''''''                    Next
''''''
''''''                    de.cn.Execute "insert tmpImpValesDestajos3Col values(" & varCadenaInserta & ")"
''''''                    varCadenaInserta = ""
''''''                End If
''''''            Loop
''''''
''''''
''''''            With arValesDestajosFormato3
''''''                .adoDatos.ConnectionString = de.cn.ConnectionString
''''''                .adoDatos.Source = " select * from tmpImpValesDestajos3Col order by lote"
''''''
''''''                .PageSettings.TopMargin = 200
''''''                .PageSettings.LeftMargin = 500
''''''                .PageSettings.RightMargin = 50
''''''                .PageSettings.BottomMargin = 200
''''''
''''''                If optPorPrograma Then .lblParam1 = "Programa del   " & txtDel & "   al   " & txtAl
''''''                If optPorLote Then .lblParam1 = "Lotes del   " & txtDel & "   al   " & txtAl
''''''                If optInicioProd Then .lblParam1 = "Inicio de producción del   " & dtpFechaI.Value & "   al   " & dtpFechaF.Value
''''''                If optPorSemana Then .lblParam1 = "Año  " & txtAño & "   Semanas de la    " & txtDel & "    a la    " & txtAl
''''''
''''''                .lblFecImp = FechaYHoraNormalServidor
''''''
''''''                .Show
''''''            End With
''''''        Else
''''''            MsgBox "No existen datos para procesar", vbExclamation, "Mensaje"
''''''        End If
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub


Private Sub Command1_Click()

End Sub

Private Sub cmdFiltraDestajos_Click()
 Dim varFiltro As String
    Dim varCadena As String
    Dim varDepto As String
    Dim r As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If optPorPrograma Then
        If Trim(txtDel) = "" Then MsgBox "Indique el programa inicial", vbCritical, "Mensaje": Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique el programa final", vbCritical, "Mensaje": Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "El programa inicial debe ser menor o igual que el programa final", vbCritical, "Mensaje": Exit Sub
        
        varFiltro = " where mo.imprimir = 1 and (l.programa between " & Val(txtDel) & " and " & Val(txtAl) & ")"
    ElseIf optPorLote Then
        If Trim(txtDel) = "" Then MsgBox "Indique el lote inicial", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique el lote final", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
        If Val(txtDel) > Val(txtAl) Then MsgBox "El lote inicial debe ser menor o igual que el lote final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " where mo.imprimir = 1 and (l.lote between " & Val(txtDel) & " and " & Val(txtAl) & ")"
    ElseIf optInicioProd Then
        If dtpFechaI.Value > dtpFechaF.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final.", vbCritical, "Mensaje": dtpFechaI.SetFocus
        
        varFiltro = " where mo.imprimir = 1 and l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "'"
    ElseIf optPorSemana Then
        If Val(txtAño) = 0 Then MsgBox "Indique un año válido.", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
        If Val(txtDel) = 0 Then MsgBox "Indique una semana inicial válida.", vbCritical, "Mensaje": txtDel.SetFocus
        If Val(txtAl) = 0 Then MsgBox "Indique una semana final válida.", vbCritical, "Mensaje": txtAl.SetFocus
        
        If Val(txtDel) > Val(txtAl) Then MsgBox "La semana inicial debe ser menor o igual que la semana final", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        
        varFiltro = " where mo.imprimir = 1 and l.año = " & Val(txtAño) & " and (l.semana between " & Val(txtDel) & " and " & Val(txtAl) & ")"
    End If
    
    varCadena = "select distinct f.CveFraccion, f.Fraccion " & _
" from Lotes l  " & _
"Inner Join (  " & _
"select lote,  " & _
"sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12) as p12, sum(p125) as p125, sum(p13) as p13, sum(p135) as p135, sum(p14) as p14, sum(p145) as p145, sum(p15) as p15, sum(p155) as p155, sum(p16) as p16, sum(p165) as p165, sum(p17) as p17, sum(p175) as p175, sum(p18) as p18, sum(p185) as p185, sum(p19) as p19, sum(p195) as p195, " & _
"sum(p20) as p20, sum(p205) as p205, sum(p21) as p21, sum(p215) as p215, sum(p22) as p22, sum(p225) as p225, sum(p23) as p23, sum(p235) as p235, sum(p24) as p24, sum(p245) as p245, " & _
"sum(p25) as p25, sum(p255) as p255, sum(p26) as p26,sum(p265) as p265, sum(p27) as p27, sum(p275) as p275, sum(p28) as p28, sum(p285) as p285, sum(p29) as p29, sum(p295) as p295, sum(p30) as p30, sum(p305) as p305, sum(P31) as p31, sum(P315) as p315, sum(totprsprogramados) as totprslote " & _
"From Lotes " & _
"group by  lote " & _
"    ) dl on l.Lote = dl.Lote " & _
"inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon inner join EncPedidos ep on l.pedido = ep.pedido " & _
"inner join Clientes cli on ep.Cliente = cli.cvecliente " & _
"inner join RazonesSociales rz on ep.Cliente = rz.Cliente and ep.RazonSocial = rz.cveRazonSocial inner join Productos p on dp.Producto = p.cveProducto inner join Marcas m on p.Marca = m.cveMarca inner join Hormas h on p.Horma = h.cveHorma  inner join estilos e on p.estilo = e.cveestilo inner join MObra mo on dp.producto = mo.producto inner join fracciones f on mo.fraccion = f.CveFraccion inner join DeptosProd dpr on mo.Departamento= dpr.cvedepartamento inner join corridas c on p.corrida = c.cvecorrida " & _
"inner join Combinaciones com on p.combinacion = com.cvecombinacion " & _
 varFiltro & _
"group by  mo.Departamento,dpr.orden,l.año, l.semana, rz.cveRazonSocial,  ep.pedido,  ep.referenciacte, ep.fentrega, l.programa, com.combinacion, l.lote, cli.cveCliente, cli.CLiente, " & _
"e.estilo, f.CveFraccion, f.Fraccion, isnull(dl.p10, 0), isnull(dl.p105, 0), isnull(dl.p11, 0), isnull(dl.p115, 0), isnull(dl.p12, 0), isnull(dl.p125, 0), isnull(dl.p13, 0), isnull(dl.p135, 0), isnull(dl.p14, 0), isnull(dl.p145, 0), isnull(dl.p15, 0), isnull(dl.p155, 0), isnull(dl.p16, 0), isnull(dl.p165, 0), isnull(dl.p17, 0), isnull(dl.p175, 0), isnull(dl.p18, 0), isnull(dl.p185, 0), isnull(dl.p19, 0), isnull(dl.p195, 0), isnull(dl.p20, 0), isnull(dl.p205, 0), isnull(dl.p21, 0), isnull(dl.p215, 0), isnull(dl.p22, 0), isnull(dl.p225, 0), isnull(dl.p23, 0), isnull(dl.p235, 0), isnull(dl.p24, 0), isnull(dl.p245, 0), isnull(dl.p25, 0), isnull(dl.p255, 0), isnull(dl.p26, 0), isnull(dl.p265, 0), isnull(dl.p27, 0), isnull(dl.p275, 0), isnull(dl.p28, 0), isnull(dl.p285, 0), isnull(dl.p29, 0), isnull(dl.p295, 0), isnull(dl.p30, 0), isnull(dl.p305, 0), isnull(dl.p31, 0), isnull(dl.p315, 0), " & _
"mo.Costo , p.cveproducto, m.marca, h.horma, l.año, l.semana, l.programa, ep.cliente, cli.cliente, rz.razonSocial, c.corrida, f.OrdenImpValesDestajos "
rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
Dim x
sprDestajos.MaxRows = 0
sprDestajos.MaxRows = rs.RecordCount
For x = 1 To rs.RecordCount
sprDestajos.Row = x
sprDestajos.Col = 1
sprDestajos.Text = rs!cveFraccion
sprDestajos.Col = 2
sprDestajos.Text = rs!fraccion
rs.MoveNext



Next x

End Sub

Private Sub Form_Load()
    dtpFechaI.Value = Date
    dtpFechaF.Value = Date
    Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select  max(programa)as programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
txtDel.Text = rs!Programa
txtAl.Text = rs!Programa
End Sub

Private Sub optInicioProd_Click()
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = False
    lblAl.Visible = False
    txtDel.Visible = False
    txtAl.Visible = False
    
    lblFechaI.Visible = True
    lblFechaF.Visible = True
    dtpFechaI.Visible = True
    dtpFechaF.Visible = True
    
    dtpFechaI.SetFocus
End Sub

Private Sub optPorLote_Click()
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = True
    lblAl.Visible = True
    txtDel.Visible = True
    txtAl.Visible = True
    
    txtDel = ""
    txtAl = ""
    
    txtDel.Top = 450
    txtAl.Top = 450
    
    txtDel.SetFocus
End Sub

Private Sub optPorPrograma_Click()
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = False
    txtAño.Visible = False
    
    lblSemanaI.Visible = False
    lblSemanaF.Visible = False
    
    lblDel.Visible = True
    lblAl.Visible = True
    txtDel.Visible = True
    txtAl.Visible = True
    
    txtDel = ""
    txtAl = ""
    txtDel.Top = 450
    txtAl.Top = 450
    
    txtDel.SetFocus
End Sub

Private Sub optPorSemana_Click()
    lblFechaI.Visible = False
    lblFechaF.Visible = False
    dtpFechaI.Visible = False
    dtpFechaF.Visible = False
    
    lblaño.Visible = True
    txtAño.Visible = True
    
    lblDel.Visible = False
    lblAl.Visible = False
    
    txtDel.Visible = True
    txtAl.Visible = True
    lblSemanaI.Visible = True
    lblSemanaF.Visible = True
    
    txtDel = ""
    txtAl = ""
    txtDel.Top = 1650
    txtAl.Top = 1650
    
    txtAño.SetFocus
End Sub

Private Sub txtAl_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        'txtAl_Validate True
        If Trim(txtAl) <> "" Then
            txtAl_Validate True
            If Trim(txtAl) <> "" Then btnImprimir.SetFocus
        End If
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAl_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtAl) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If optPorPrograma Then
        rs.Open "Select * from lotes where programa = " & Val(txtAl), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe programa con el número indicado", vbCritical, "Mensaje": txtAl = "": Exit Sub
    ElseIf optPorLote Then
        rs.Open "Select * from lotes where lote = " & Val(txtAl), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe lote con el número indicado", vbCritical, "Mensaje": txtAl = "": Exit Sub
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtDel.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtDel_Change()
    txtAl = ""
End Sub

Private Sub txtDel_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtDel) <> "" Then
            txtDel_Validate True
            If Trim(txtDel) <> "" Then txtAl.SetFocus
            Exit Sub
        End If
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDel_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtDel) = "" Then Exit Sub
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    

    If optPorPrograma Then
        rs.Open "Select * from lotes where programa = " & Val(txtDel), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe programa con el número indicado", vbCritical, "Mensaje": txtDel = "": Exit Sub
    ElseIf optPorLote Then
        rs.Open "Select * from lotes where lote = " & Val(txtDel), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount <= 0 Then MsgBox "No existe lote con el número indicado", vbCritical, "Mensaje": txtDel = "": Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

