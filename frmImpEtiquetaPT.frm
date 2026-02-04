VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmImpEtiquetaPT 
   BackColor       =   &H00BF6624&
   Caption         =   "Imprimir etiqueta de PT"
   ClientHeight    =   4515
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7920
   LinkTopic       =   "Form1"
   ScaleHeight     =   4515
   ScaleWidth      =   7920
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Exportar"
      Height          =   850
      Left            =   0
      Picture         =   "frmImpEtiquetaPT.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   0
      Width           =   810
   End
   Begin VB.Frame Frame2 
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
      Height          =   615
      Left            =   450
      TabIndex        =   19
      Top             =   1050
      Width           =   3015
      Begin VB.OptionButton optPakar 
         BackColor       =   &H00BF6624&
         Caption         =   "Pakar"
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
         Height          =   280
         Left            =   1500
         TabIndex        =   21
         Top             =   225
         Width           =   1215
      End
      Begin VB.OptionButton optGeneral 
         BackColor       =   &H00BF6624&
         Caption         =   "General"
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
         Height          =   280
         Left            =   225
         TabIndex        =   20
         Top             =   225
         Value           =   -1  'True
         Width           =   1215
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   2190
      Left            =   450
      TabIndex        =   2
      Top             =   1800
      Width           =   6615
      Begin VB.TextBox txtDel 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   10
         Top             =   450
         Width           =   1485
      End
      Begin VB.TextBox txtAl 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4605
         TabIndex        =   9
         Top             =   450
         Width           =   1485
      End
      Begin VB.OptionButton optInicioProd 
         BackColor       =   &H00BF6624&
         Caption         =   "Por inicio de producción"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   8
         Top             =   930
         Width           =   2115
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   7
         Top             =   675
         Width           =   990
      End
      Begin VB.OptionButton optPorPrograma 
         BackColor       =   &H00BF6624&
         Caption         =   "Por programa"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   6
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
         TabIndex        =   5
         Top             =   1275
         Width           =   1215
      End
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2925
         MaxLength       =   4
         TabIndex        =   3
         Top             =   1275
         Visible         =   0   'False
         Width           =   915
      End
      Begin MSComCtl2.DTPicker dtpFechaI 
         Height          =   315
         Left            =   2775
         TabIndex        =   4
         Top             =   870
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67174401
         CurrentDate     =   43706
      End
      Begin MSComCtl2.DTPicker dtpFechaF 
         Height          =   315
         Left            =   4575
         TabIndex        =   11
         Top             =   870
         Visible         =   0   'False
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67174401
         CurrentDate     =   43706
      End
      Begin VB.Label lblDel 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2475
         TabIndex        =   18
         Top             =   525
         Width           =   285
      End
      Begin VB.Label lblAl 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   17
         Top             =   510
         Width           =   225
      End
      Begin VB.Label lblFechaF 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   4350
         TabIndex        =   16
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
         TabIndex        =   15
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
         TabIndex        =   14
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
         TabIndex        =   13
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
         TabIndex        =   12
         Top             =   1740
         Visible         =   0   'False
         Width           =   1035
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   850
      Left            =   2250
      Picture         =   "frmImpEtiquetaPT.frx":048F
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnExportar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Exportar"
      Height          =   850
      Left            =   5625
      Picture         =   "frmImpEtiquetaPT.frx":09AA
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   525
      Visible         =   0   'False
      Width           =   810
   End
   Begin MSComDlg.CommonDialog CommonDialog 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "frmImpEtiquetaPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varColorPakar As String
Dim varItemPakar As String

Private Function DatosPakar(varProducto As Integer, varTalla As Double)
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    varColorPakar = ""
    varItemPakar = ""
    
    rs.Open "select * from CodigosPakar where producto = " & varProducto & " and talla = " & varTalla, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        varColorPakar = rs!color_pakar
        varItemPakar = rs!item_pakar
    Else
        de.cn.Execute "insert tmpProductosSinCodigoPakar values(" & varProducto & ", " & varTalla & ")"
    End If
End Function

Private Sub btnExportar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    If Val(txtDel) > Val(txtAl) Then MsgBox "El lote inicial debe ser menos o igual que el lote final.", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
    If optPorLote Or optPorPrograma Then
        If Trim(txtDel) = "" Then MsgBox "Indique el dato inicial.", vbCritical, "Mensaje": txtDel.SetFocus: Exit Sub
        If Trim(txtAl) = "" Then MsgBox "Indique el dato final.", vbCritical, "Mensaje": txtAl.SetFocus: Exit Sub
    End If
    
    If optInicioProd Then If dtpFechaI.Value > dtpFechaF.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsLotes  As ADODB.Recordset
    Dim rsBus As ADODB.Recordset
    
    Dim varFiltro As String
    Dim varPares As Double
    Dim varTalla As Double
    Dim r As Double
    Dim varContador As Double
    
    Set rs = New ADODB.Recordset
    Set rsLotes = New ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    de.cn.BeginTrans
    varTrans = True
    
    de.cn.Execute "delete tmpImpEtiquetasPT"
    de.cn.Execute "delete tmpProductosSinCodigoPakar"
    
    If optPorPrograma Then varFiltro = "where l.programa between " & Val(txtDel) & " and " & Val(txtAl)
    If optPorLote Then varFiltro = "where l.lote between " & Val(txtDel) & " and " & Val(txtAl)
    If optInicioProd Then varFiltro = "where l.fechainicioprod >= '" & FechaFormatoSQL(dtpFechaI.Value) & "' and l.fechainicioprod <= '" & FechaFormatoSQL(dtpFechaF.Value) & "'"
    If optPorSemana Then varFiltro = " where l.año = " & Val(txtAño) & " and (l.semana between " & Val(txtDel) & " and " & Val(txtAl) & ")"
    
'    rs.Open "select l.lote, vwp.Estilo, vwp.combinacion, vwp.marca, " & _
'        "isnull(sum(l.p10), 0) as p10, isnull(sum(l.p105), 0) as p105, isnull(sum(l.p11), 0) as p11, isnull(sum(l.p115), 0) as p115, isnull(sum(l.p12), 0) as p12, isnull(sum(l.p125), 0) as p125, isnull(sum(l.p13), 0) as p13, isnull(sum(l.p135), 0) as p135, isnull(sum(l.p14), 0) as p14, isnull(sum(l.p145), 0) as p145, isnull(sum(l.p15), 0) as p15, isnull(sum(l.p155), 0) as p155, " & _
'        "isnull(sum(l.p16), 0) as p16, isnull(sum(l.p165), 0) as p165, isnull(sum(l.p17), 0) as p17, isnull(sum(l.p175), 0) as p175, isnull(sum(l.p18), 0) as p18, isnull(sum(l.p185), 0) as p185, isnull(sum(l.p19), 0) as p19, isnull(sum(l.p195), 0) as p195, isnull(sum(l.p20), 0) as p20, isnull(sum(l.p205), 0) as p205, isnull(sum(l.p21), 0) as p21, isnull(sum(l.p215), 0) as p215, " & _
'        "isnull(sum(l.p22), 0) as p22, isnull(sum(l.p225), 0) as p225, isnull(sum(l.p23), 0) as p23, isnull(sum(l.p235), 0) as p235, isnull(sum(l.p24), 0) as p24, isnull(sum(l.p245), 0) as p245, isnull(sum(l.p25), 0) as p25, isnull(sum(l.p255), 0) as p255, isnull(sum(l.p26), 0) as p26, isnull(sum(l.p265), 0) as p265, isnull(sum(l.p27), 0) as p27, isnull(sum(l.p275), 0) as p275, " & _
'        "isnull(sum(l.p28), 0) as p28, isnull(sum(l.p285), 0) as p285, isnull(sum(l.p29), 0) as p29, isnull(sum(l.p295), 0) as p295, isnull(sum(l.p30), 0) as p30, isnull(sum(l.p305), 0) as p305, isnull(sum(l.p31), 0) as p31, isnull(sum(l.p315), 0) as p315, " & _
'        "isnull(cp.Color_Pakar, '') as ColorPakar, vwp.rutaboceto " & _
'        "from Lotes l " & _
'        "inner join DetPedidos d on l.pedido = d.pedido and l.renpedido = d.renglon " & _
'        "inner join vwproductos vwP on d.producto = vwp.cveproducto " & _
'        "left join CodigosPakar cp on d.producto = cp.producto " & _
'        varFiltro & _
'        "group by l.lote, vwp.Estilo, vwp.combinacion, vwp.marca, cp.ITEM_Pakar, cp.Color_Pakar, cp.ITEM_Pakar, cp.Color_Pakar, vwp.rutaboceto " & _
'        " order by l.lote", de.cn, adOpenKeyset, adLockReadOnly
'
    rs.Open "select vwp.cveproducto, l.lote, s.Material as Suela, Cli.Cliente, vwp.Corrida, Isnull(Sum(l.totprsprogramados), 0) as totprsprogramados, l.pedido, vwp.Estilo, vwp.combinacion, vwp.marca, " & _
        "isnull(sum(l.p10), 0) as p10, isnull(sum(l.p105), 0) as p105, isnull(sum(l.p11), 0) as p11, isnull(sum(l.p115), 0) as p115, isnull(sum(l.p12), 0) as p12, isnull(sum(l.p125), 0) as p125, isnull(sum(l.p13), 0) as p13, isnull(sum(l.p135), 0) as p135, isnull(sum(l.p14), 0) as p14, isnull(sum(l.p145), 0) as p145, isnull(sum(l.p15), 0) as p15, isnull(sum(l.p155), 0) as p155, " & _
        "isnull(sum(l.p16), 0) as p16, isnull(sum(l.p165), 0) as p165, isnull(sum(l.p17), 0) as p17, isnull(sum(l.p175), 0) as p175, isnull(sum(l.p18), 0) as p18, isnull(sum(l.p185), 0) as p185, isnull(sum(l.p19), 0) as p19, isnull(sum(l.p195), 0) as p195, isnull(sum(l.p20), 0) as p20, isnull(sum(l.p205), 0) as p205, isnull(sum(l.p21), 0) as p21, isnull(sum(l.p215), 0) as p215, " & _
        "isnull(sum(l.p22), 0) as p22, isnull(sum(l.p225), 0) as p225, isnull(sum(l.p23), 0) as p23, isnull(sum(l.p235), 0) as p235, isnull(sum(l.p24), 0) as p24, isnull(sum(l.p245), 0) as p245, isnull(sum(l.p25), 0) as p25, isnull(sum(l.p255), 0) as p255, isnull(sum(l.p26), 0) as p26, isnull(sum(l.p265), 0) as p265, isnull(sum(l.p27), 0) as p27, isnull(sum(l.p275), 0) as p275, " & _
        "isnull(sum(l.p28), 0) as p28, isnull(sum(l.p285), 0) as p285, isnull(sum(l.p29), 0) as p29, isnull(sum(l.p295), 0) as p295, isnull(sum(l.p30), 0) as p30, isnull(sum(l.p305), 0) as p305, isnull(sum(l.p31), 0) as p31, isnull(sum(l.p315), 0) as p315, " & _
        "vwp.rutaboceto " & _
        "from Lotes l " & _
        "inner join EncPedidos ep on l.Pedido = ep.Pedido " & _
        "inner join Clientes cli on ep.Cliente = cli.cveCliente " & _
        "inner join DetPedidos d on l.pedido = d.pedido and l.renpedido = d.renglon " & _
        "inner join vwproductos vwP on d.producto = vwp.cveproducto " & _
        "left join (Select p.cveProducto, m.Material from Productos p inner join. ConsumosXPieza c on p.cveProducto = c.Producto inner join Materiales m on c.Material = m.cveMaterial where m.Suela = 1) s on d.Producto = s.cveProducto " & _
        varFiltro & _
        " group by vwp.cveproducto, l.lote, s.Material, Cli.Cliente, vwp.Corrida, l.pedido, vwp.Estilo, vwp.combinacion, vwp.marca, vwp.rutaboceto " & _
        " order by l.lote", de.cn, adOpenKeyset, adLockReadOnly
        
    rsLotes.Open "select distinct l.lote from Lotes l " & varFiltro, de.cn, adOpenKeyset, adLockReadOnly
    ' Almacenar el historial de impresiones
    If rsLotes.RecordCount > 0 Then
        rsLotes.MoveFirst
        
        Do While Not rsLotes.EOF
            If rsBus.State = 1 Then rsBus.Close
            rsBus.Open " select * from HistorialEtiquetasPTImpresas where lote = " & rsLotes!LOTE, de.cn, adOpenKeyset, adLockReadOnly
            If rsBus.RecordCount > 0 Then
                If MsgBox("El lote   " & rsBus!LOTE & "   ya se imprimió el día   :   " & rsBus!fechareg & ". ¿Desea volver a imprimirla?", vbYesNo + vbQuestion + vbDefaultButton2, "¡¡   A D V E R T E N C I A   !!") = vbNo Then
                    MsgBox "Proceso cancelado.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            End If
            de.cn.Execute "insert HistorialEtiquetasPTImpresas values(" & rsLotes!LOTE & ", '" & FechaServidor & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
            rsLotes.MoveNext
        Loop
    End If
        
    If rs.RecordCount Then
        Do While Not rs.EOF
'            If rsDet.State = 1 Then rsDet.Close
'            rsDet.Open "select d.p10, d.p105, d.p11, d.p115, d.p12, d.p125, d.p13, d.p135, d.p14, d.p145, d.p15, d.p155, d.p16, d.p165, d.p17, d.p175, d.p18, d.p185, d.p19, d.p195 " & _
'                ", d.p20, d.p205, d.p21, d.p215, d.p22, d.p225, d.p23, d.p235, d.p24, d.p245, d.p25, d.p255, d.p26, d.p265, d.p27, d.p275, d.p28, d.p285, d.p29, d.p295 " & _
'                ", d.p30, d.p305, d.p31, d.p315 " & _
'                " from DetPedidos d " & _
'                " where d.lote = " & rs!lote, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                Dim loteActual As Long
                loteActual = rs!LOTE
                varContador = 1
                Do While Not rs.EOF
                                         'Se agrega condicion al cambio de lote (Se reinicia el contador)
                        If loteActual <> rs!LOTE Then
                            varContador = 1
                            loteActual = rs!LOTE
                        End If
                        If rs!p10 > 0 Then
                            varTalla = 10: varPares = rs!p10: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p105 > 0 Then
                            varTalla = 10.5: varPares = rs!p105: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p11 > 0 Then
                            varTalla = 11: varPares = rs!p11: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p115 > 0 Then
                            varTalla = 11.5: varPares = rs!p115: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p12 > 0 Then
                            varTalla = 12: varPares = rs!p12: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p125 > 0 Then
                            varTalla = 12.5: varPares = rs!p125: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p13 > 0 Then
                            varTalla = 13: varPares = rs!p13: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p135 > 0 Then
                            varTalla = 13.5: varPares = rs!p135: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p14 > 0 Then
                            varTalla = 14: varPares = rs!p14: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p145 > 0 Then
                            varTalla = 14.5: varPares = rs!p145: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p15 > 0 Then
                            varTalla = 15: varPares = rs!p15: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p155 > 0 Then
                            varTalla = 15.5: varPares = rs!p155: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p16 > 0 Then
                            varTalla = 16: varPares = rs!p16: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p165 > 0 Then
                            varTalla = 16.5: varPares = rs!p165: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p17 > 0 Then
                            varTalla = 17: varPares = rs!p17: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p175 > 0 Then
                            varTalla = 17.5: varPares = rs!p175: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p18 > 0 Then
                            varTalla = 18: varPares = rs!p18: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p185 > 0 Then
                            varTalla = 18.5: varPares = rs!p185: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p19 > 0 Then
                            varTalla = 19: varPares = rs!p19: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p195 > 0 Then
                            varTalla = 19.5: varPares = rs!p195: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p20 > 0 Then
                            varTalla = 20: varPares = rs!p20: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p205 > 0 Then
                            varTalla = 20.5: varPares = rs!p205: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p21 > 0 Then
                            varTalla = 21: varPares = rs!p21: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p215 > 0 Then
                            varTalla = 21.5: varPares = rs!p215: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p22 > 0 Then
                            varTalla = 22: varPares = rs!p22: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p225 > 0 Then
                            varTalla = 22.5: varPares = rs!p225: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p23 > 0 Then
                            varTalla = 23: varPares = rs!p23: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p235 > 0 Then
                            varTalla = 23.5: varPares = rs!p235: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p24 > 0 Then
                            varTalla = 24: varPares = rs!p24: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p245 > 0 Then
                            varTalla = 24.5: varPares = rs!p245: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p25 > 0 Then
                            varTalla = 25: varPares = rs!p25: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p255 > 0 Then
                            varTalla = 25.5: varPares = rs!p255: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p26 > 0 Then
                            varTalla = 26: varPares = rs!p26: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p265 > 0 Then
                            varTalla = 26.5: varPares = rs!p265: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p27 > 0 Then
                            varTalla = 27: varPares = rs!p27: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p275 > 0 Then
                            varTalla = 27.5: varPares = rs!p275: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p28 > 0 Then
                            varTalla = 28: varPares = rs!p28: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p285 > 0 Then
                            varTalla = 28.5: varPares = rs!p285: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p29 > 0 Then
                            varTalla = 29: varPares = rs!p29: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p295 > 0 Then
                            varTalla = 29.5: varPares = rs!p295: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p30 > 0 Then
                            varTalla = 30: varPares = rs!p30: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p305 > 0 Then
                            varTalla = 30.5: varPares = rs!p305: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p31 > 0 Then
                            varTalla = 31: varPares = rs!p31: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                        
                        If rs!p315 > 0 Then
                            varTalla = 31.5: varPares = rs!p315: varColorPakar = "": varItemPakar = "": If optPakar Then DatosPakar rs!Cveproducto, varTalla
                            
                            For r = 1 To varPares
                                de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", " & varContador & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', " & varTalla & ", '', 1, '" & varItemPakar & "', '" & varColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                                varContador = varContador + 1
                            Next
                        End If
                         If rs!p315 > 0 Then de.cn.Execute "insert tmpImpEtiquetasPT values (" & rs!LOTE & ", '" & rs!Estilo & "', '" & rs!Combinacion & "', '" & rs!marca & "', '31.5', '', " & rs!p315 & ", '" & rs!item_pakar & "', '" & rs!ColorPakar & "', '" & rs!rutaboceto & "',  '" & rs!cliente & "', '" & rs!pedido & "', '" & rs!Corrida & "', " & rs!TotPrsProgramados & ", '" & rs!suela & "')"
                        
                        rs.MoveNext
                Loop
            End If
        Loop
        
        de.cn.CommitTrans
        varTrans = False
        
        ' si es etiqueta de pakar, muestro en un reporte los productos que no tengan su equivalencia con el código de pakar
        If optPakar Then
            If rs.State = 1 Then rs.Close
            rs.Open "select * from tmpProductosSinCodigoPakar", de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                MsgBox "Existen productos sin código de pakar por lo que no se generó la información completa. Favor de verificarlos.", vbCritical, "Mensaje"
                
                With arProductosSinCodigoPakar
                    .adoDatos.ConnectionString = de.cn.ConnectionString
                    .adoDatos.Source = "select distinct t.producto, vwp.Estilo, vwp.Corrida, vwp.Combinacion, vwp.Marca, t.talla " & _
                        "from tmpProductosSinCodigoPakar t " & _
                        "inner join vwProductos vwp on t.producto = vwp.cveProducto"
                    
                    .PageSettings.TopMargin = 800
                    .PageSettings.LeftMargin = 800
                    .PageSettings.RightMargin = 50
                    .PageSettings.BottomMargin = 300
                    
                    .lblFechaImp = FechaYHoraNormalServidor
                    .Show 1
                End With
            Else
               ' MsgBox "Migracion de Datos Correcta Ahora se generara Archivo de Excel", vbInformation, "Mensaje"
            End If
        Else
           ' MsgBox "Migracion de Datos Correcta Ahora se generara Archivo de Excel", vbInformation, "Mensaje"
        End If
        Exit Sub
    Else
        de.cn.RollbackTrans
        MsgBox "No existen datos para exportar.", vbCritical, "Mensaje"
        Exit Sub
    End If
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Command1_Click()
Dim rsEx As ADODB.Recordset
Set rsEx = New ADODB.Recordset

btnExportar_Click

'rsEx.Open "Select * from tmpimpetiquetaspt order by lote,contador", de.cn, adOpenKeyset, adLockPessimistic
'ExportExcel rsEx
'rsEx.Close
ExportAcces
End Sub
Public Function ExisteArchivo(Archivo As String) As Boolean

Dim Nombre As String ' Temporal para la búsqueda del archivo dado.

ExisteArchivo = False ' Supone que no existe.

Nombre = Dir$(Archivo)
If Len(Nombre) > 0 Then

ExisteArchivo = True

End If

End Function
Function ExportExcel(ByVal rs As ADODB.Recordset)
Dim oExcel As Excel.Application
Dim oWBook As Excel.Workbook
Dim oSheet As Excel.Worksheet
Dim iFila As Long, iCol As Integer, i As Integer
Dim ruta As String
Dim busRuta As ADODB.Recordset
Set busRuta = New ADODB.Recordset
busRuta.Open "select isnull(rutaetiquetapt,'xx') as ruta from configuraciones", de.cn, adOpenKeyset, adLockPessimistic

If busRuta.RecordCount > 0 Then
    ruta = busRuta!ruta
Else
    ruta = "xx"
End If
'If UCase(Right(ruta, 14)) <> "ETIQUETAPT.XLS" Then
'    MsgBox "El nombre del archivo debe ser EtiquetaPT.xls.  No se logro la exportación a Excel", vbCritical, "CCalzado"
'    Exit Sub
'End If

If Not ExisteArchivo(ruta) Then
    MsgBox "Error no existe el archivo EtiquetaPT.xls en la ruta especificada por la configuracion del sistema. No se logro la importación de datos.", vbCritical, "CCalzado"
    
    Exit Function
End If

If Trim(UCase(Right(ruta, 15))) <> "ETIQUETAPT.XLS" Then
    MsgBox "El nombre del archivo debe ser EtiquetaPT.xls.  No se logro la exportación a Excel", vbCritical, "CCalzado"
    Exit Function
End If
'*****
Dim xRet As Boolean
xRet = FileAlreadyOpen(ruta)
    If xRet Then
        MsgBox "The file is open", vbInformation, "Kutools for Excel"
    Else
        MsgBox "The file is not open", vbInformation, "Kutools for Excel"
    End If

'*****



Set oExcel = New Excel.Application

 oExcel.Workbooks.Open ruta
'Set oWBook = oExcel.Workbooks.Add
Set oWBook = oExcel.Workbooks("EtiquetaPT")
If Err.Number = 0 Then

Else

End If

Set oSheet = oWBook.Worksheets(1)
oExcel.DisplayAlerts = False
oWBook.ActiveSheet.Delete
'Application.DisplayAlerts = True


oWBook.Worksheets.Add
Set oSheet = oWBook.Worksheets(1)

Screen.MousePointer = vbHourglass
iFila = 1
iCol = 1
rs.MoveFirst
For i = 0 To rs.Fields.Count - 1
    ' pone el nombre de los campos en la primera fila
    oSheet.Cells(iFila, i + 1) = rs.Fields(i).Name
Next
iFila = iFila + 1
With oSheet
    ' carga los registros del recordset
    .Cells(iFila, iCol).CopyFromRecordset rs
    .Columns.AutoFit  ' ajusta el ancho de las columnas
End With
'oExcel.Visible = True
'oWBook.SaveAs App.Path + "\libro3.xls"
oWBook.Save
oWBook.Close

Set oExcel = Nothing
Screen.MousePointer = vbDefault
MsgBox "Datos Exportados correctamente", vbInformation, "CCalzado"
End Function
Function ExportAcces()
Dim ruta As String
Dim busRuta As ADODB.Recordset
Set busRuta = New ADODB.Recordset
busRuta.Open "select isnull(rutaetiquetapt,'xx') as ruta from configuraciones", de.cn, adOpenKeyset, adLockPessimistic

If busRuta.RecordCount > 0 Then
    ruta = Trim(busRuta!ruta)
Else
    ruta = "xx"
End If
'If UCase(Right(ruta, 14)) <> "ETIQUETAPT.XLS" Then
'    MsgBox "El nombre del archivo debe ser EtiquetaPT.xls.  No se logro la exportación a Excel", vbCritical, "CCalzado"
'    Exit Sub
'End If

If Not ExisteArchivo(ruta) Then
    MsgBox "Error no existe el archivo EtiquetaPT.mdb en la ruta especificada por la configuracion del sistema. No se logro la importación de datos.", vbCritical, "CCalzado"
    
    Exit Function
End If

If Trim(UCase(Right(ruta, 14))) <> "ETIQUETAPT.MDB" Then
    MsgBox "El nombre del archivo debe ser EtiquetaPT.mdb.  No se logro la exportación a Excel", vbCritical, "CCalzado"
    Exit Function
End If

Screen.MousePointer = vbHourglass
Dim cnAcces As ADODB.Connection
Set cnAcces = New ADODB.Connection
cnAcces.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & ruta & ";Persist Security Info=False"
cnAcces.Open

cnAcces.Execute "delete * from tmpimpetiquetaspt"

Dim RSsQL As ADODB.Recordset
Set RSsQL = New ADODB.Recordset
RSsQL.Open "Select * from tmpimpetiquetaspt order by lote,contador", de.cn, adOpenKeyset, adLockPessimistic

Dim x
For x = 1 To RSsQL.RecordCount
    cnAcces.Execute "insert into tmpimpetiquetaspt values(" & RSsQL!LOTE & "," & RSsQL!contador & ",'" & RSsQL!Estilo & "','" & RSsQL!Combinacion & "','" & RSsQL!marca & "'," & RSsQL!tallamx & ",'" & RSsQL!TallaUsa & "'," & RSsQL!Cantidad & ",'" & RSsQL!CodigoPakar & "','" & RSsQL!ColorPakar & "','" & RSsQL!rutaboceto & "','" & RSsQL!cliente & "','" & RSsQL!pedido & "','" & RSsQL!Corrida & "'," & RSsQL!totalpares & ",'" & RSsQL!suela & "')"
    RSsQL.MoveNext
Next x

Screen.MousePointer = vbDefault
MsgBox "Datos Exportados correctamente", vbInformation, "CCalzado"
End Function

Function IsWorkBookOpen(Name As String) As Boolean
    Dim xWb As Workbook
    On Error Resume Next
    Set xWb = Application.Workbooks.Item(Name)
    IsWorkBookOpen = (Not xWb Is Nothing)
End Function
Public Function ArchivoEnUso(ByVal sFileName As String) As Boolean
Dim filenum As Integer, errnum As Integer

On Error Resume Next ' Turn error checking off.
filenum = FreeFile() ' Get a free file number.
' Attempt to open the file and lock it.
Open sFileName For Input Lock Read As #filenum
Close filenum ' Close the file.
errnum = Err ' Save the error number that occurred.
On Error GoTo 0 ' Turn error checking back on.

' Check to see which error occurred.
Select Case errnum

' No error occurred.
' File is NOT already open by another user.
Case 0
ArchivoEnUso = False

' Error number for «Permission Denied.»
' File is already opened by another user.
Case 70
ArchivoEnUso = True

' Another error occurred.
Case Else
Error errnum
End Select

End Function

Function FileAlreadyOpen(nomb_archivo As String) As Boolean
' returns True if FullFileName is currently in use by another process
' example:If FileAlreadyOpen("C:\Documentos\creditosbanca.xls") Then

Dim f As Integer
f = FreeFile
On Error Resume Next
Open nomb_archivo For Binary Access Read Write Lock Read Write As #f

Close #f

' If an error occurs, the document is currently open.

If Err.Number <> 0 Then
FileAlreadyOpen = True
'Err.Clear

MsgBox "Error #" & Str(Err.Number) & " - " & Err.Description

Else
FileAlreadyOpen = False

End If

On Error GoTo 0
End Function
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
        txtAl_Validate True
        If Trim(txtAl) <> "" Then
            txtAl_Validate True
            If Trim(txtAl) <> "" Then Command1.SetFocus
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

Private Sub txtAño_Change()
    txtDel = ""
    txtAl = ""
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtDel.SetFocus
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
