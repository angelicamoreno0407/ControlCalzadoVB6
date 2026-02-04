VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEstadistica 
   BackColor       =   &H8000000D&
   Caption         =   "Estadisticas por producto"
   ClientHeight    =   4185
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4380
   LinkTopic       =   "Form1"
   ScaleHeight     =   4185
   ScaleWidth      =   4380
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtCorrida 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1500
      TabIndex        =   8
      Top             =   2175
      Width           =   1215
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmEstadistica.frx":0000
      DownPicture     =   "frmEstadistica.frx":08CA
      DragIcon        =   "frmEstadistica.frx":1194
      Height          =   735
      Left            =   1875
      MouseIcon       =   "frmEstadistica.frx":1A5E
      Picture         =   "frmEstadistica.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir"
      Top             =   3300
      Width           =   760
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Filtros"
      ForeColor       =   &H8000000E&
      Height          =   3015
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   4065
      Begin VB.OptionButton optCorr 
         BackColor       =   &H8000000D&
         Caption         =   "Por Corrida"
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   150
         TabIndex        =   14
         Top             =   1950
         Width           =   1215
      End
      Begin VB.TextBox txtCombinacion 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         TabIndex        =   10
         Top             =   2550
         Width           =   1215
      End
      Begin VB.OptionButton optCom 
         BackColor       =   &H8000000D&
         Caption         =   "Por Combinación"
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   150
         TabIndex        =   9
         Top             =   2400
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   1350
         TabIndex        =   5
         Top             =   975
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   80150529
         CurrentDate     =   44237
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1350
         TabIndex        =   4
         Top             =   1500
         Width           =   1215
      End
      Begin VB.OptionButton optFecha 
         BackColor       =   &H8000000D&
         Caption         =   "Por Fecha"
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   150
         TabIndex        =   3
         Top             =   900
         Width           =   1365
      End
      Begin VB.OptionButton optEst 
         BackColor       =   &H8000000D&
         Caption         =   "Por Estilo"
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   150
         TabIndex        =   2
         Top             =   1425
         Width           =   1065
      End
      Begin VB.OptionButton optTodos 
         BackColor       =   &H8000000D&
         Caption         =   "Todos"
         ForeColor       =   &H8000000E&
         Height          =   390
         Left            =   150
         TabIndex        =   1
         Top             =   450
         Width           =   990
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2700
         TabIndex        =   6
         Top             =   975
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         _Version        =   393216
         Format          =   80150529
         CurrentDate     =   44237
      End
      Begin VB.Label lblCombinacion 
         BackColor       =   &H8000000D&
         ForeColor       =   &H8000000E&
         Height          =   390
         Left            =   2700
         TabIndex        =   13
         Top             =   2550
         Width           =   1215
      End
      Begin VB.Label lblCorrida 
         BackColor       =   &H8000000D&
         ForeColor       =   &H8000000E&
         Height          =   390
         Left            =   2700
         TabIndex        =   12
         Top             =   2025
         Width           =   1215
      End
      Begin VB.Label lblEstilo 
         BackColor       =   &H8000000D&
         ForeColor       =   &H8000000E&
         Height          =   390
         Left            =   2700
         TabIndex        =   11
         Top             =   1500
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmEstadistica"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
Dim rsEmpresa As ADODB.Recordset
Set rsEmpresa = New ADODB.Recordset
rsEmpresa.Open "Select * from empresa", de.cn, adOpenStatic, adLockReadOnly
Dim varFiltro As String
   ' MsgBox "Formulario no concliuido", vbCritical
   ' Exit Sub
    With arEstadisticas
        If rsEmpresa!NombreComercial <> "" Then
            .Label13.Caption = rsEmpresa!NombreComercial
        Else
            .Label13.Caption = " "
        End If
        .lblFecImp = Date + Time
        If optTodos = True Then
            .lblPor = "Todos los estilos, todas las corridas, todas las combinaciones"
        End If
        If optFecha.Value = True Then
         .lblPor = "Por Fecha de facturación"
          varFiltro = "Where fechaemision between '" & FechaFormatoSQL(dtpDel.Value) & "' and '" & FechaFormatoSQL(dtpAl.Value) & "'"
        End If
        If optCom.Value = True Then
        .lblPor = "Por Combinacion"
         If Trim(txtCombinacion.Text) = "" Then MsgBox "Ingrese la combinacion", vbCritical: Exit Sub
         varFiltro = " where cveCombinacion = " & txtCombinacion.Text & ""
        End If
        If optEst = True Then
         .lblPor = "Por Estilo"
         If Trim(txtEstilo.Text) = "" Then MsgBox "Ingrese el estilo", vbCritical: Exit Sub
         varFiltro = " where cveEstilo = " & txtEstilo.Text & ""
        End If
        If optCorr.Value = True Then
         .lblPor = "Por Corrida"
         If Trim(txtCorrida.Text) = "" Then MsgBox "Ingrese la corrida", vbCritical: Exit Sub
         varFiltro = " where cveCorrida = " & txtCorrida.Text & ""
        End If
        .ado.ConnectionString = de.cn.ConnectionString
        .ado.Source = "Select  es.cveEstilo, ef.fechaemision, c.cveCorrida, com.cveCombinacion, es.Estilo,  com.Combinacion, c.Corrida,  c.PuntoI, c.PuntoF, " & _
                        "SUM(df.Cantidad) as Pares,(case p.descontinuado when 0 then 'Activo' when 1 then 'Inactivo' end) Estatus, " & _
                        "'0' as p0, SUM(dp.P10) as p10, SUM(dp.p105) as p105, SUM(dp.P11) as p11, SUM(dp.P115) as p115, SUM(dp.P12) as p12,  " & _
                        "SUM(dp.P125) as p125, SUM(dp.P13) as p13, SUM(dp.p135) as p135, SUM(dp.P14) as p14, SUM(dp.P145) as p145,  " & _
                        "SUM(dp.P15) as p15, SUM(dp.P155) as p155, SUM(dp.P16) as p16, SUM(dp.P165) as p165, SUM(dp.P17) as p17,  " & _
                        "SUM(dp.p175) as p175, SUM(dp.P18) as p18, SUM(dp.P185) as p185, SUM(dp.p19) as p19, SUM(dp.p195) as p195,  " & _
                        "SUM(dp.p20) as p20, SUM(dp.p205) as p205, SUM(dp.p21) as p21, SUM(dp.p215) as p215, SUM(dp.p22) as p22,  " & _
                        "SUM(dp.p225) as p225, SUM(dp.p23) as p23, SUM(dp.p235) as p235, SUM(dp.p24) as p24, SUM(dp.P245) as p245,  " & _
                        "SUM(dp.p25) as p25, SUM(dp.p255) as p255, SUM(dp.p26) as p26, SUM(dp.p265) as p265, SUM(dp.p27) as p27,  " & _
                        "SUM(dp.p275) as p275, SUM(dp.p28) as p28, SUM(dp.P285) as p285, SUM(dp.p29) as p29, SUM(dp.p295) as p295,  " & _
                        "SUM(dp.P30) as p30, SUM(dp.p305) as p305, SUM(dp.P31) as p31, SUM(dp.P315) as p315  " & _
                        "from DetFacturas df  " & _
                        "inner join encfacturas ef on df.numfactura = ef.numfactura " & _
                        "inner join Lotes l on df.Lote = l.Lote " & _
                        "inner join Productos p on df.Producto = p.cveProducto  " & _
                        "inner join Estilos es on p.Estilo = es.cveEstilo " & _
                        "inner join DetPedidos dp on df.Pedido = dp.Pedido and l.RenPedido = dp.Renglon  " & _
                        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
                        "inner join Combinaciones com on p.Combinacion = com.cveCombinacion " & _
                        varFiltro & _
                        "group by   es.cveEstilo, ef.fechaemision, es.Estilo,com.cveCombinacion,  com.Combinacion, c.Corrida, c.cveCorrida, c.PuntoI, c.PuntoF, p.Descontinuado " & _
                        "order by es.cveEstilo,  c.cveCorrida, cveCombinacion"
'        .ado.Source = "Select p.Estilo, es.estilo, com.cveCombinacion, com.Combinacion, c.Corrida, c.cveCorrida, c.PuntoI, c.PuntoF, " & _
'        "SUM(df.Cantidad) as Pares,(case p.descontinuado when 0 then 'Activo' when 1 then 'Inactivo' end) Estatus, " & _
'        "0 as p0, SUM(dp.P10) as p10, SUM(dp.p105) as p105, SUM(dp.P11) as p11, SUM(dp.P115) as p115, SUM(dp.P12) as p12, " & _
'        "SUM(dp.P125) as p125, SUM(dp.P13) as p13, SUM(dp.p135) as p135, SUM(dp.P14) as p14, SUM(dp.P145) as p145, " & _
'        "SUM(dp.P15) as p15, SUM(dp.P155) as p155, SUM(dp.P16) as p16, SUM(dp.P165) as p165, SUM(dp.P17) as p17, " & _
'        "SUM(dp.p175) as p175, SUM(dp.P18) as p18, SUM(dp.P185) as p185, SUM(dp.p19) as p19, SUM(dp.p195) as p195, " & _
'        "SUM(dp.p20) as p20, SUM(dp.p205) as p205, SUM(dp.p21) as p21, SUM(dp.p215) as p215, SUM(dp.p22) as p22, " & _
'        "SUM(dp.p225) as p225, SUM(dp.p23) as p23, SUM(dp.p235) as p235, SUM(dp.p24) as p24, SUM(dp.P245) as p245, " & _
'        "SUM(dp.p25) as p25, SUM(dp.p255) as p255, SUM(dp.p26) as p26, SUM(dp.p265) as p265, SUM(dp.p27) as p27, " & _
'        "SUM(dp.p275) as p275, SUM(dp.p28) as p28, SUM(dp.P285) as p285, SUM(dp.p29) as p29, SUM(dp.p295) as p295, " & _
'        "SUM(dp.P30) as p30, SUM(dp.p305) as p305, SUM(dp.P31) as p31, SUM(dp.P315) as p315 " & _
'        "from DetFacturas df " & _
'        "inner join Productos p on df.Producto = p.cveProducto " & _
'        "inner join Estilos es on p.Estilo = es.cveEstilo " & _
'        "inner join DetPedidos dp on df.Pedido = dp.Pedido and df.renglon = dp.renglon " & _
'        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
'        "inner join Combinaciones com on p.Combinacion = com.cveCombinacion " & _
'        "group by   p.Estilo, es.estilo, com.cveCombinacion, com.Combinacion, c.Corrida, c.cveCorrida, c.PuntoI, c.PuntoF, p.Descontinuado " & _
'        "order by p.Estilo, Corrida "
         arEstadisticas.Show
    End With
End Sub

Private Sub optCom_Click()
    dtpDel.Visible = False
    dtpAl.Visible = False
    txtEstilo.Visible = False
    txtCorrida.Visible = False
    txtCombinacion.Visible = True
    lblEstilo.Visible = False
    lblCorrida.Visible = False
    lblCombinacion.Visible = True
End Sub

Private Sub optCorr_Click()
    dtpDel.Visible = False
    dtpAl.Visible = False
    txtEstilo.Visible = False
    txtCorrida.Visible = True
    txtCombinacion.Visible = False
    lblEstilo.Visible = False
    lblCorrida.Visible = True
    lblCombinacion.Visible = False
End Sub

Private Sub optEst_Click()
    dtpDel.Visible = False
    dtpAl.Visible = False
    txtEstilo.Visible = True
    txtCorrida.Visible = False
    txtCombinacion.Visible = False
    lblEstilo.Visible = True
    lblCorrida.Visible = False
    lblCombinacion.Visible = False
End Sub

Private Sub optFecha_Click()
    dtpDel.Visible = True
    dtpAl.Visible = True
    txtEstilo.Visible = False
    txtCorrida.Visible = False
    txtCombinacion.Visible = False
    lblEstilo.Visible = False
    lblCorrida.Visible = False
    lblCombinacion.Visible = False
End Sub

Private Sub optTodos_Click()
    dtpDel.Visible = False
    dtpAl.Visible = False
    txtEstilo.Visible = False
    txtCorrida.Visible = False
    txtCombinacion.Visible = False
    lblEstilo.Visible = False
    lblCorrida.Visible = False
    lblCombinacion.Visible = False
End Sub

Private Sub txtCombinacion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtCombinacion.Text) = "" Then
        varAyudaCatalogo = "Combinaciones"
        frmAyudaCatalogos.Show 1
        txtCombinacion.Text = varcveAyuda
        lblCombinacion.Caption = varDescAyuda
    Else
    FuncionesGlobales.ValidaSoloEntero (KeyAscii)
    End If
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtCorrida.Text) = "" Then
        varAyudaCatalogo = "Coridas"
        frmAyudaCatalogos.Show 1
        txtCorrida.Text = varcveAyuda
    lblCorrida.Caption = varDescAyuda
    Else
    FuncionesGlobales.ValidaSoloEntero (KeyAscii)
    End If
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
        If KeyAscii = 13 And Trim(txtEstilo.Text) = "" Then
        varAyudaCatalogo = "Estilos"
        frmAyudaCatalogos.Show 1
        txtEstilo.Text = varcveAyuda
        lblEstilo.Caption = varDescAyuda
    Else
    FuncionesGlobales.ValidaSoloEntero (KeyAscii)
    End If
End Sub
