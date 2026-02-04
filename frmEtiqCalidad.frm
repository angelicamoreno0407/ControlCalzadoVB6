VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmEtiqCalidad 
   BackColor       =   &H8000000D&
   Caption         =   "Etiqueta de calidad"
   ClientHeight    =   4635
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5010
   LinkTopic       =   "Form1"
   ScaleHeight     =   4635
   ScaleWidth      =   5010
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprRazones 
      Height          =   3390
      Left            =   5025
      TabIndex        =   13
      Top             =   300
      Width           =   4290
      _Version        =   524288
      _ExtentX        =   7567
      _ExtentY        =   5980
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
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
      SpreadDesigner  =   "frmEtiqCalidad.frx":0000
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   770
      Left            =   225
      Picture         =   "frmEtiqCalidad.frx":04EF
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   3750
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Height          =   3540
      Left            =   150
      TabIndex        =   0
      Top             =   150
      Width           =   4740
      Begin VB.CommandButton btnRazonCli 
         BackColor       =   &H0080C0FF&
         Caption         =   "Utilizar R.S. del cliente"
         Height          =   465
         Left            =   1350
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   2850
         Visible         =   0   'False
         Width           =   2340
      End
      Begin VB.OptionButton optLote 
         BackColor       =   &H8000000D&
         Caption         =   "Por Lote"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   150
         TabIndex        =   10
         Top             =   1725
         Width           =   1590
      End
      Begin VB.OptionButton optProg 
         BackColor       =   &H8000000D&
         Caption         =   "Por Programa"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   150
         TabIndex        =   9
         Top             =   525
         Value           =   -1  'True
         Width           =   1590
      End
      Begin VB.TextBox AlLote 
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
         Left            =   3000
         TabIndex        =   7
         Top             =   2025
         Visible         =   0   'False
         Width           =   1365
      End
      Begin VB.TextBox DelLote 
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
         Left            =   750
         TabIndex        =   5
         Top             =   2025
         Visible         =   0   'False
         Width           =   1365
      End
      Begin VB.TextBox AlProg 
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
         Left            =   2925
         TabIndex        =   3
         Top             =   975
         Width           =   1365
      End
      Begin VB.TextBox DelProg 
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
         Left            =   750
         TabIndex        =   1
         Top             =   975
         Width           =   1365
      End
      Begin VB.Line Line3 
         BorderColor     =   &H80000009&
         X1              =   150
         X2              =   4650
         Y1              =   2550
         Y2              =   2550
      End
      Begin VB.Line Line2 
         BorderColor     =   &H80000009&
         X1              =   150
         X2              =   4650
         Y1              =   1575
         Y2              =   1575
      End
      Begin VB.Line Line1 
         BorderColor     =   &H80000009&
         X1              =   150
         X2              =   4650
         Y1              =   450
         Y2              =   450
      End
      Begin VB.Label Label4 
         BackColor       =   &H8000000D&
         Caption         =   "Al:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   2325
         TabIndex        =   8
         Top             =   2025
         Visible         =   0   'False
         Width           =   465
      End
      Begin VB.Label Label3 
         BackColor       =   &H8000000D&
         Caption         =   "Del:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   6
         Top             =   2025
         Visible         =   0   'False
         Width           =   465
      End
      Begin VB.Label Label2 
         BackColor       =   &H8000000D&
         Caption         =   "Al:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   2325
         TabIndex        =   4
         Top             =   975
         Width           =   465
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "Del:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   2
         Top             =   975
         Width           =   465
      End
   End
End
Attribute VB_Name = "frmEtiqCalidad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub AlLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(AlLote.Text) <> "" Then btnGuardar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub AlLote_Validate(Cancel As Boolean)
    If Trim(AlLote.Text) <> "" Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        rs.Open "Select * from lotes where lote = " & AlLote, de.cn, adOpenStatic, adLockReadOnly
        If rs.RecordCount = 0 Then MsgBox "No existe el lote ingresado", vbCritical: AlLote.Text = "": Exit Sub
    End If
End Sub

Private Sub AlProg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(AlProg.Text) <> "" Then btnGuardar.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub alProg_Validate(Cancel As Boolean)
    If Trim(AlProg.Text) <> "" Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        rs.Open "Select * from lotes where programa = " & AlProg, de.cn, adOpenStatic, adLockReadOnly
        If rs.RecordCount = 0 Then MsgBox "No existe el programa ingresado", vbCritical: AlProg.Text = "": Exit Sub
    End If
End Sub



Private Sub btnGuardar_Click()
    Dim varFiltro As String
    Dim varConsulta As String
    Dim razonesCli As String
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If optProg = True Then
        If Trim(DelProg) = "" Or Trim(AlProg) = "" Then MsgBox "Ingrese un numero de programa", vbCritical: Exit Sub
        varFiltro = "where l.programa between " & DelProg & " and " & AlProg & " "
    Else
        If Trim(DelLote) = "" Or Trim(AlLote) = "" Then MsgBox "Ingrese un numero de Lote", vbCritical: Exit Sub
        varFiltro = "where l.lote between " & DelLote & " and " & AlLote & " "
    End If
    Dim z As Integer
    Dim selected As Integer
    selected = 0
    If sprRazones.MaxRows <> 0 Then
        For z = 1 To sprRazones.MaxRows
            sprRazones.Row = z
            sprRazones.Col = 3
            If sprRazones.Value = 1 Then
                sprRazones.Col = 1
                If Trim(razonesCli) = "" Then
                    razonesCli = razonesCli & sprRazones.Text
                Else
                    razonesCli = razonesCli & ", " & sprRazones.Text
                End If
                selected = selected + 1
            End If
        Next z
    
    End If
'    If Trim(btnRazonCli.Caption) = "Utilizar R.S. de la empresa" And selected > 0 Then
'        rs.Open "(Select  l.lote, p.nomrs as cliente, p.nomrfc as rfc, p.NOMCorte as corte, p.NOMForro as forro, p.NOMSuela as suela, 'CICEG 5837' AS ciceg, 'HECHO EN MÉXICO' AS PAIS,  isnull(sum(l.p10), 0) as p10, isnull(sum(l.p105), 0) as p105, isnull(sum(l.p11), 0) as p11, isnull(sum(l.p115), 0) as p115, isnull(sum(l.p12), 0) as p12, isnull(sum(l.p125), 0) as p125, isnull(sum(l.p13), 0) as p13, isnull(sum(l.p135), 0) as p135, isnull(sum(l.p14), 0) as p14, isnull(sum(l.p145), 0) as p145, isnull(sum(l.p15), 0) as p15, isnull(sum(l.p155), 0) as p155, " & _
'        "isnull(sum(l.p16), 0) as p16, isnull(sum(l.p165), 0) as p165, isnull(sum(l.p17), 0) as p17, isnull(sum(l.p175), 0) as p175, isnull(sum(l.p18), 0) as p18, isnull(sum(l.p185), 0) as p185, isnull(sum(l.p19), 0) as p19, isnull(sum(l.p195), 0) as p195, isnull(sum(l.p20), 0) as p20, isnull(sum(l.p205), 0) as p205, isnull(sum(l.p21), 0) as p21, isnull(sum(l.p215), 0) as p215, " & _
'        "isnull(sum(l.p22), 0) as p22, isnull(sum(l.p225), 0) as p225, isnull(sum(l.p23), 0) as p23, isnull(sum(l.p235), 0) as p235, isnull(sum(l.p24), 0) as p24, isnull(sum(l.p245), 0) as p245, isnull(sum(l.p25), 0) as p25, isnull(sum(l.p255), 0) as p255, isnull(sum(l.p26), 0) as p26, isnull(sum(l.p265), 0) as p265, isnull(sum(l.p27), 0) as p27, isnull(sum(l.p275), 0) as p275, " & _
'        "isnull(sum(l.p28), 0) as p28, isnull(sum(l.p285), 0) as p285, isnull(sum(l.p29), 0) as p29, isnull(sum(l.p295), 0) as p295, isnull(sum(l.p30), 0) as p30, isnull(sum(l.p305), 0) as p305, isnull(sum(l.p31), 0) as p31, isnull(sum(l.p315), 0) as p315 " & _
'        "from lotes l " & _
'        "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
'        "inner join EncPedidos ep on l.Pedido = ep.Pedido " & _
'        "inner join Productos p on dp.Producto = p.cveProducto  " & _
'        "inner join Clientes c on ep.Cliente = c.cveCliente " & _
'        "inner join RazonesSociales rz on  ep.RazonSocial = rz.cveRazonSocial " & _
'        varFiltro & _
'        " and rz.cveRazonSocial not in ( " & razonesCli & " )" & _
'        "group by l.lote, rz.RazonSocial, rz.rfc, p.NOMCorte, p.NOMForro, p.NOMSuela )" & _
'        " UNION " & _
'        " (Select  l.lote, rz.razonsocial as cliente, rz.rfc, p.NOMCorte as corte, p.NOMForro as forro, p.NOMSuela as suela, 'CICEG 5837' AS ciceg, 'HECHO EN MÉXICO' AS PAIS,  isnull(sum(l.p10), 0) as p10, isnull(sum(l.p105), 0) as p105, isnull(sum(l.p11), 0) as p11, isnull(sum(l.p115), 0) as p115, isnull(sum(l.p12), 0) as p12, isnull(sum(l.p125), 0) as p125, isnull(sum(l.p13), 0) as p13, isnull(sum(l.p135), 0) as p135, isnull(sum(l.p14), 0) as p14, isnull(sum(l.p145), 0) as p145, isnull(sum(l.p15), 0) as p15, isnull(sum(l.p155), 0) as p155, " & _
'        "isnull(sum(l.p16), 0) as p16, isnull(sum(l.p165), 0) as p165, isnull(sum(l.p17), 0) as p17, isnull(sum(l.p175), 0) as p175, isnull(sum(l.p18), 0) as p18, isnull(sum(l.p185), 0) as p185, isnull(sum(l.p19), 0) as p19, isnull(sum(l.p195), 0) as p195, isnull(sum(l.p20), 0) as p20, isnull(sum(l.p205), 0) as p205, isnull(sum(l.p21), 0) as p21, isnull(sum(l.p215), 0) as p215, " & _
'        "isnull(sum(l.p22), 0) as p22, isnull(sum(l.p225), 0) as p225, isnull(sum(l.p23), 0) as p23, isnull(sum(l.p235), 0) as p235, isnull(sum(l.p24), 0) as p24, isnull(sum(l.p245), 0) as p245, isnull(sum(l.p25), 0) as p25, isnull(sum(l.p255), 0) as p255, isnull(sum(l.p26), 0) as p26, isnull(sum(l.p265), 0) as p265, isnull(sum(l.p27), 0) as p27, isnull(sum(l.p275), 0) as p275, " & _
'        "isnull(sum(l.p28), 0) as p28, isnull(sum(l.p285), 0) as p285, isnull(sum(l.p29), 0) as p29, isnull(sum(l.p295), 0) as p295, isnull(sum(l.p30), 0) as p30, isnull(sum(l.p305), 0) as p305, isnull(sum(l.p31), 0) as p31, isnull(sum(l.p315), 0) as p315 " & _
'        "from lotes l inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon inner join EncPedidos ep on l.Pedido = ep.Pedido inner join Productos p on dp.Producto = p.cveProducto inner join Clientes c on ep.Cliente = c.cveCliente inner join RazonesSociales rz on  ep.RazonSocial = rz.cveRazonSocial " & _
'        varFiltro & " and rz.cveRazonSocial in ( " & razonesCli & " ) group by l.lote, rz.RazonSocial, rz.rfc, p.NOMCorte, p.NOMForro, p.NOMSuela)", de.cn, adOpenStatic, adLockReadOnly
'    Else
        rs.Open "(Select  l.lote, p.nomrs as cliente, p.nomrfc as rfc, p.NOMCorte as corte, p.NOMForro as forro, p.NOMSuela as suela, p.ciceg AS ciceg, 'HECHO EN MÉXICO' AS PAIS,  isnull(sum(l.p10), 0) as p10, isnull(sum(l.p105), 0) as p105, isnull(sum(l.p11), 0) as p11, isnull(sum(l.p115), 0) as p115, isnull(sum(l.p12), 0) as p12, isnull(sum(l.p125), 0) as p125, isnull(sum(l.p13), 0) as p13, isnull(sum(l.p135), 0) as p135, isnull(sum(l.p14), 0) as p14, isnull(sum(l.p145), 0) as p145, isnull(sum(l.p15), 0) as p15, isnull(sum(l.p155), 0) as p155, " & _
        "isnull(sum(l.p16), 0) as p16, isnull(sum(l.p165), 0) as p165, isnull(sum(l.p17), 0) as p17, isnull(sum(l.p175), 0) as p175, isnull(sum(l.p18), 0) as p18, isnull(sum(l.p185), 0) as p185, isnull(sum(l.p19), 0) as p19, isnull(sum(l.p195), 0) as p195, isnull(sum(l.p20), 0) as p20, isnull(sum(l.p205), 0) as p205, isnull(sum(l.p21), 0) as p21, isnull(sum(l.p215), 0) as p215, " & _
        "isnull(sum(l.p22), 0) as p22, isnull(sum(l.p225), 0) as p225, isnull(sum(l.p23), 0) as p23, isnull(sum(l.p235), 0) as p235, isnull(sum(l.p24), 0) as p24, isnull(sum(l.p245), 0) as p245, isnull(sum(l.p25), 0) as p25, isnull(sum(l.p255), 0) as p255, isnull(sum(l.p26), 0) as p26, isnull(sum(l.p265), 0) as p265, isnull(sum(l.p27), 0) as p27, isnull(sum(l.p275), 0) as p275, " & _
        "isnull(sum(l.p28), 0) as p28, isnull(sum(l.p285), 0) as p285, isnull(sum(l.p29), 0) as p29, isnull(sum(l.p295), 0) as p295, isnull(sum(l.p30), 0) as p30, isnull(sum(l.p305), 0) as p305, isnull(sum(l.p31), 0) as p31, isnull(sum(l.p315), 0) as p315 " & _
        "from lotes l " & _
        "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
        "inner join EncPedidos ep on l.Pedido = ep.Pedido " & _
        "inner join Productos p on dp.Producto = p.cveProducto  " & _
        "inner join Clientes c on ep.Cliente = c.cveCliente " & _
        "inner join RazonesSociales rz on  ep.RazonSocial = rz.cveRazonSocial " & _
        varFiltro & _
        "group by l.lote, rz.RazonSocial, rz.rfc, p.NOMCorte, p.NOMForro, p.NOMSuela,p.nomrs,p.nomrfc,P.CICEG )" & _
        varConsulta, de.cn, adOpenStatic, adLockReadOnly
'    End If
        
        If rs.RecordCount Then
            de.cn.Execute "delete from tmpetiqcalidad"
            Do While Not rs.EOF
                If rs.RecordCount > 0 Then
                    Dim varContador As Double
                    Dim loteActual As Long
                    Dim varPares As Double
                    Dim varTalla As Double
                    Dim r As Double
                    loteActual = rs!LOTE
                    varContador = 1
                    Do While Not rs.EOF
                            'Se agrega condicion al cambio de lote (Se reinicia el contador)
                            If loteActual <> rs!LOTE Then
                                varContador = 2
                                loteActual = rs!LOTE
                            End If
                            If rs!p10 > 0 Then
                                varTalla = 10: varPares = rs!p10
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p105 > 0 Then
                                varTalla = 10.5: varPares = rs!p105
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p11 > 0 Then
                                varTalla = 11: varPares = rs!p11
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p115 > 0 Then
                                varTalla = 11.5: varPares = rs!p115
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2

                                Next
                            End If
                            
                            If rs!p12 > 0 Then
                                varTalla = 12: varPares = rs!p12
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p125 > 0 Then
                                varTalla = 12.5: varPares = rs!p125
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p13 > 0 Then
                                varTalla = 13: varPares = rs!p13
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p135 > 0 Then
                                varTalla = 13.5: varPares = rs!p135
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2

                                Next
                            End If
                            
                            If rs!p14 > 0 Then
                                varTalla = 14: varPares = rs!p14
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p145 > 0 Then
                                varTalla = 14.5: varPares = rs!p145
                                
                                For r = 1 To varPares
                                   
                                Next
                            End If
                            
                            If rs!p15 > 0 Then
                                varTalla = 15: varPares = rs!p15
                                
                                For r = 1 To varPares
                                   de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p155 > 0 Then
                                varTalla = 15.5: varPares = rs!p155
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p16 > 0 Then
                                varTalla = 16: varPares = rs!p16
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p165 > 0 Then
                                varTalla = 16.5: varPares = rs!p165
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p17 > 0 Then
                                varTalla = 17: varPares = rs!p17
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p175 > 0 Then
                                varTalla = 17.5: varPares = rs!p175
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p18 > 0 Then
                                varTalla = 18: varPares = rs!p18
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p185 > 0 Then
                                varTalla = 18.5: varPares = rs!p185
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p19 > 0 Then
                                varTalla = 19: varPares = rs!p19
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p195 > 0 Then
                                varTalla = 19.5: varPares = rs!p195
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p20 > 0 Then
                                varTalla = 20: varPares = rs!p20
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p205 > 0 Then
                                varTalla = 20.5: varPares = rs!p205
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p21 > 0 Then
                                varTalla = 21: varPares = rs!p21
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p215 > 0 Then
                                varTalla = 21.5: varPares = rs!p215
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p22 > 0 Then
                                varTalla = 22: varPares = rs!p22
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p225 > 0 Then
                                varTalla = 22.5: varPares = rs!p225
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p23 > 0 Then
                                varTalla = 23: varPares = rs!p23
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p235 > 0 Then
                                varTalla = 23.5: varPares = rs!p235
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p24 > 0 Then
                                varTalla = 24: varPares = rs!p24
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p245 > 0 Then
                                varTalla = 24.5: varPares = rs!p245
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p25 > 0 Then
                                varTalla = 25: varPares = rs!p25
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p255 > 0 Then
                                varTalla = 25.5: varPares = rs!p255
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p26 > 0 Then
                                varTalla = 26: varPares = rs!p26
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p265 > 0 Then
                                varTalla = 26.5: varPares = rs!p265
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )": varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p27 > 0 Then
                                varTalla = 27: varPares = rs!p27
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p275 > 0 Then
                                varTalla = 27.5: varPares = rs!p275
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2

                                Next
                            End If
                            
                            If rs!p28 > 0 Then
                                varTalla = 28: varPares = rs!p28
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p285 > 0 Then
                                varTalla = 28.5: varPares = rs!p285
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p29 > 0 Then
                                varTalla = 29: varPares = rs!p29
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p295 > 0 Then
                                varTalla = 29.5: varPares = rs!p295
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p30 > 0 Then
                                varTalla = 30: varPares = rs!p30
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p305 > 0 Then
                                varTalla = 30.5: varPares = rs!p305
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p31 > 0 Then
                                varTalla = 31: varPares = rs!p31
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            
                            If rs!p315 > 0 Then
                                varTalla = 31.5: varPares = rs!p315
                                
                                For r = 1 To varPares
                                    de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                                    varContador = varContador + 2
                                Next
                            End If
                            If rs!p315 > 0 Then de.cn.Execute "insert tmpEtiqCalidad values (" & rs!LOTE & ", " & varContador & ", '" & rs!cliente & "', '" & rs!rfc & "', " & varTalla & ", " & varTalla + 2 & ", '" & "CORTE " & rs!corte & "', '" & "FORRO " & rs!forro & "', '" & "SUELA " & rs!suela & "', '" & rs!ciceg & "', '" & rs!pais & "' )"
                            
                            rs.MoveNext
                    Loop
                   
                End If
            Loop
            Dim rscont As ADODB.Recordset
            Set rscont = New ADODB.Recordset
            Dim i As Integer
            rscont.Open "Select * from tmpetiqcalidad", de.cn, adOpenStatic, adLockReadOnly
            rscont.MoveFirst
            For i = 1 To rscont.RecordCount
                de.cn.Execute "insert into tmpetiqcalidad values (" & rscont!LOTE & ", " & rscont!contador + 1 & ", '" & rscont!cliente & "', '" & rscont!rfc & "', " & rscont!tallamx & ", " & rscont!tallaus & ", '" & rscont!corte & "', '" & rscont!forro & "', '" & rscont!suela & "', '" & rscont!ciceg & "', '" & rscont!pais & "')"
                rscont.MoveNext
            Next i
             MsgBox "Registros insertados con exito", vbExclamation
        End If
End Sub

Private Sub llenaDatos()
    Dim rsCliente As ADODB.Recordset
    Set rsCliente = New ADODB.Recordset
    Dim varFiltro As String
    sprRazones.MaxRows = 0
    
    If optLote Then
        If Trim(DelLote) = "" Or Trim(AlLote) = "" Then MsgBox "Ingrese un rango de lotes": Exit Sub
        varFiltro = " l.lote between " & Val(DelLote) & " and " & Val(AlLote)
    Else
        If Trim(DelProg) = "" Or Trim(AlProg) = "" Then MsgBox "Ingrese un rango de programas": Exit Sub
        varFiltro = " l.programa between " & Val(DelProg) & " and " & Val(AlProg)
    End If
    
    rsCliente.Open "Select rz.cveRazonSocial, rz.RazonSocial from lotes l " & _
                   "inner join encpedidos ep on l.pedido = ep.pedido " & _
                   "inner join RazonesSociales rz on ep.razonsocial = rz.cverazonsocial " & _
                   "where " & varFiltro & _
                   "group by  rz.cveRazonSocial, rz.RazonSocial " & _
                   "order by rz.razonsocial", de.cn, adOpenStatic, adLockReadOnly
                   
    If rsCliente.RecordCount = 0 Then MsgBox "No existen razones sociales con los datos ingresados", vbExclamation
    
    rsCliente.MoveFirst
    Do While Not rsCliente.EOF
        sprRazones.MaxRows = sprRazones.MaxRows + 1
        sprRazones.Row = sprRazones.MaxRows
        sprRazones.Col = 1
        sprRazones.Text = rsCliente!CveRazonSocial
        sprRazones.Col = 2
        sprRazones.Text = rsCliente!RazonSocial
        rsCliente.MoveNext
    Loop
End Sub

Private Sub btnRazonCli_Click()
    If Trim(btnRazonCli.Caption) = "Utilizar R.S. del cliente" Then
        If optLote Then
            If Trim(DelLote) = "" Or Trim(AlLote) = "" Then MsgBox "Ingrese un rango de lotes": Exit Sub
        Else
            If Trim(DelProg) = "" Or Trim(AlProg) = "" Then MsgBox "Ingrese un rango de programas": Exit Sub
        End If
        btnRazonCli.Caption = "Utilizar R.S. de la empresa"
        Me.Width = 9540
        llenaDatos
    Else
        sprRazones.MaxRows = 0
        btnRazonCli.Caption = "Utilizar R.S. del cliente"
        Me.Width = 5145
    End If
End Sub

Private Sub DelLote_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(DelLote.Text) <> "" Then AlLote.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub DelLote_Validate(Cancel As Boolean)
    If Trim(DelLote.Text) <> "" Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        rs.Open "Select * from lotes where Lote = " & DelLote, de.cn, adOpenStatic, adLockReadOnly
        If rs.RecordCount = 0 Then MsgBox "No existe el lote ingresado", vbCritical: DelLote.Text = "": Exit Sub
    End If
End Sub

Private Sub DelProg_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(DelProg.Text) <> "" Then AlProg.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub


Private Sub DelProg_Validate(Cancel As Boolean)
    If Trim(DelProg.Text) <> "" Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        rs.Open "Select * from lotes where programa = " & DelProg, de.cn, adOpenStatic, adLockReadOnly
        If rs.RecordCount = 0 Then MsgBox "No existe el programa ingresado", vbCritical: DelProg.Text = "": Exit Sub
    End If
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select  max(programa)as programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
DelProg.Text = rs!Programa
AlProg.Text = rs!Programa
End Sub

Private Sub optProg_Click()
    DelLote.Visible = False
    DelLote = ""
    AlLote = ""
    AlLote.Visible = False
    Label3.Visible = False
    Label4.Visible = False
    DelProg.Visible = True
    AlProg.Visible = True
    Label1.Visible = True
    Label2.Visible = True
End Sub

Private Sub optLote_Click()
    DelLote.Visible = True
    AlLote.Visible = True
    Label3.Visible = True
    Label4.Visible = True
    DelProg.Visible = False
    AlProg.Visible = False
    Label1.Visible = False
    Label2.Visible = False
    DelProg = ""
    AlProg = ""
End Sub
