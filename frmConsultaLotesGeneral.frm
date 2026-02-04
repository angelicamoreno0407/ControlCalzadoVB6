VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaLotesGeneral 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta General de Lotificado"
   ClientHeight    =   12810
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   22470
   LinkTopic       =   "Form1"
   ScaleHeight     =   12810
   ScaleWidth      =   22470
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Orden"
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
      Height          =   945
      Left            =   6075
      TabIndex        =   32
      Top             =   1575
      Width           =   3225
      Begin VB.OptionButton optOrLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   225
         TabIndex        =   34
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.OptionButton optOrFEcha 
         BackColor       =   &H00BF6624&
         Caption         =   "Fecha Programacion"
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   1200
         TabIndex        =   33
         Top             =   300
         Width           =   1875
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Producción"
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
      Height          =   945
      Left            =   150
      TabIndex        =   29
      Top             =   1575
      Width           =   5850
      Begin VB.OptionButton optConEntrada 
         BackColor       =   &H00BF6624&
         Caption         =   "Con Entrada a Almacen PT"
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   4350
         TabIndex        =   36
         Top             =   375
         Width           =   1350
      End
      Begin VB.OptionButton optsinEntrada 
         BackColor       =   &H00BF6624&
         Caption         =   "Pendientes de entrada Almacen PT"
         ForeColor       =   &H00FFFFFF&
         Height          =   645
         Left            =   2625
         TabIndex        =   35
         Top             =   225
         Width           =   1500
      End
      Begin VB.OptionButton optsinProd 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin Entrar a Produccion"
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   1200
         TabIndex        =   31
         Top             =   300
         Width           =   1350
      End
      Begin VB.OptionButton optTodos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   225
         TabIndex        =   30
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
   End
   Begin VB.Frame fraClientes 
      BackColor       =   &H00BF6624&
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
      ForeColor       =   &H00FFFFFF&
      Height          =   945
      Left            =   10125
      TabIndex        =   23
      Top             =   600
      Width           =   4800
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   27
         Top             =   210
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   26
         Top             =   225
         Width           =   1155
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   2880
         Locked          =   -1  'True
         MaxLength       =   10
         TabIndex        =   25
         Top             =   270
         Width           =   1035
      End
      Begin VB.CommandButton btnBuscaCliente 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         Height          =   330
         Left            =   4020
         Picture         =   "frmConsultaLotesGeneral.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   24
         Top             =   270
         Width           =   375
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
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
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   105
         TabIndex        =   28
         Top             =   600
         Width           =   4530
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Estilo"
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
      Height          =   945
      Left            =   150
      TabIndex        =   18
      Top             =   600
      Width           =   3225
      Begin VB.OptionButton optTodosEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   21
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.OptionButton optUnEst 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   20
         Top             =   300
         Width           =   975
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   8
         TabIndex        =   19
         Top             =   240
         Width           =   750
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   240
         TabIndex        =   22
         Top             =   600
         Visible         =   0   'False
         Width           =   2685
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Corrida"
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
      Height          =   945
      Left            =   6825
      TabIndex        =   13
      Top             =   600
      Width           =   3225
      Begin VB.TextBox txtCorrida 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   8
         TabIndex        =   16
         Top             =   240
         Width           =   750
      End
      Begin VB.OptionButton optUnaCorrida 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   15
         Top             =   300
         Width           =   975
      End
      Begin VB.OptionButton optTodasCorridas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.Label lblCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   240
         TabIndex        =   17
         Top             =   600
         Width           =   2685
      End
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Combinación"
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
      Height          =   945
      Left            =   3450
      TabIndex        =   8
      Top             =   600
      Width           =   3225
      Begin VB.OptionButton optTodasComb 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   11
         Top             =   300
         Value           =   -1  'True
         Width           =   810
      End
      Begin VB.OptionButton optUnaComb 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1200
         TabIndex        =   10
         Top             =   300
         Width           =   975
      End
      Begin VB.TextBox txtComb 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2160
         Locked          =   -1  'True
         MaxLength       =   8
         TabIndex        =   9
         Top             =   240
         Width           =   750
      End
      Begin VB.Label lblComb 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   225
         Left            =   240
         TabIndex        =   12
         Top             =   600
         Width           =   2685
      End
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Consultar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   16050
      MaskColor       =   &H80000013&
      Picture         =   "frmConsultaLotesGeneral.frx":02D0
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   750
      Width           =   760
   End
   Begin FPSpreadADO.fpSpread sprLotes 
      Height          =   9090
      Left            =   150
      TabIndex        =   0
      Top             =   2625
      Width           =   21765
      _Version        =   524288
      _ExtentX        =   38391
      _ExtentY        =   16034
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
      MaxCols         =   19
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaLotesGeneral.frx":0B9A
   End
   Begin MSComCtl2.DTPicker dtpAl 
      Height          =   315
      Left            =   3600
      TabIndex        =   4
      Top             =   0
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67567617
      CurrentDate     =   44158
   End
   Begin MSComCtl2.DTPicker dtpDel 
      Height          =   315
      Left            =   1800
      TabIndex        =   5
      Top             =   0
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67567617
      CurrentDate     =   44158
   End
   Begin VB.Label Label1 
      BackColor       =   &H00BF6624&
      Caption         =   "Fecha Prog. Del:"
      ForeColor       =   &H80000014&
      Height          =   240
      Left            =   225
      TabIndex        =   7
      Top             =   75
      Width           =   1515
   End
   Begin VB.Label Label2 
      BackColor       =   &H00BF6624&
      Caption         =   "Al:"
      ForeColor       =   &H80000014&
      Height          =   240
      Left            =   3375
      TabIndex        =   6
      Top             =   75
      Width           =   390
   End
   Begin VB.Label lblPares 
      BackColor       =   &H00BF6624&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   14400
      TabIndex        =   3
      Top             =   12000
      Width           =   1740
   End
   Begin VB.Label Label5 
      BackColor       =   &H00BF6624&
      Caption         =   "Total de Pares:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   12225
      TabIndex        =   2
      Top             =   12000
      Width           =   2040
   End
End
Attribute VB_Name = "frmConsultaLotesGeneral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
    'MsgBox "El reporte aun no existe", vbExclamation
End Sub

Private Sub btnBuscaCliente_Click()
 On Error GoTo error
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varAyudaCatalogo = "Clientes"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    txtCliente = varcveAyuda
    txtCliente_Validate True
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnSiguiente_Click()
    Dim rsLote As ADODB.Recordset
    Dim Pares As Long
    Pares = 0
    Set rsLote = New ADODB.Recordset
    Dim varFiltro, varFiltro2, varFiltro3, varOrden As String
    varFiltro = ""
    varFiltro2 = ""
    varFiltro3 = ""
    varOrden = ""
    If optUnEst Then
        If Trim(txtEstilo) = "" Then
            MsgBox "El estilo es obligatorio"
            Exit Sub
        End If
        varFiltro = " and cveestilo= " & txtEstilo & ""
    End If
    
    If optUnaComb Then
        If Trim(txtComb) = "" Then
            MsgBox "la combinacion es obligatoria"
            Exit Sub
        End If
        varFiltro = varFiltro + " and cvecombinacion= " & txtComb & ""
    End If
    
    If optUnaCorrida Then
        If Trim(txtCorrida) = "" Then
            MsgBox "la corrida es obligatoria"
            Exit Sub
        End If
        varFiltro = varFiltro + " and cvecorrida= " & txtCorrida & ""
    End If
    
    If optUnCte Then
        If Trim(txtCliente) = "" Then
            MsgBox "El cliente es obligatorio"
            Exit Sub
        End If
        varFiltro = varFiltro + " and cliente= " & txtCliente & ""
    End If
    If optsinProd Then
        varFiltro2 = " and lote not in(select distinct lote from avancesprod) "
        varFiltro3 = " and totprsRenexis>0 "
    End If
    If optsinEntrada Then
        varFiltro2 = " and fechaalmacen IS NULL "
        varFiltro3 = " and fechaalmacen IS NULL "
    End If
    If optConEntrada Then
        varFiltro2 = " and fechaalmacen IS NOT NULL "
        varFiltro3 = " and fechaalmacen IS NOT NULL "
    End If
    If optOrLote Then
        varOrden = " order by lote"
    End If
    If optorFecha Then
        varOrden = " order by fechainicioprod,lote"
    End If
    de.cn.CommandTimeout = 0
    rsLote.Open "select * from vwlotesproductoscli where fechainicioprod between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' and sinavances=0 " & varFiltro & " " & varFiltro2 & " " & _
    " Union " & _
    " select * from vwlotesproductoscli where fechainicioprod between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' and sinavances=1 " & varFiltro & " " & varFiltro3 & " " & _
    " " & varOrden & "", de.cn, adOpenKeyset, adLockReadOnly
    
    
    sprLotes.MaxRows = 0
    While Not rsLote.EOF
        sprLotes.MaxRows = sprLotes.MaxRows + 1
        sprLotes.Row = sprLotes.MaxRows
        sprLotes.Col = 1
        sprLotes.Text = rsLote!año
        sprLotes.Col = 2
        sprLotes.Text = rsLote!semana
        sprLotes.Col = 3
        sprLotes.Text = rsLote!Programa
        sprLotes.Col = 4
        sprLotes.Text = rsLote!fechainicioprod
        sprLotes.Col = 5
        sprLotes.Text = rsLote!LOTE
        sprLotes.Col = 6
        sprLotes.Text = rsLote!producto
        sprLotes.Col = 7
        sprLotes.Text = rsLote!cveestilo
        sprLotes.Col = 8
        sprLotes.Text = rsLote!Estilo
        sprLotes.Col = 9
        sprLotes.Text = rsLote!cvecorrida
        sprLotes.Col = 10
        sprLotes.Text = rsLote!Corrida
        sprLotes.Col = 11
        sprLotes.Text = rsLote!cvecombinacion
        sprLotes.Col = 12
        sprLotes.Text = rsLote!Combinacion
        sprLotes.Col = 13
        sprLotes.Text = Format(rsLote!totprsren, "###,##0")
        sprLotes.Col = 14
        sprLotes.Text = rsLote!agrupado
        sprLotes.Col = 12
        sprLotes.Text = rsLote!Combinacion
        sprLotes.Col = 15
        sprLotes.Text = rsLote!pedido
        sprLotes.Col = 16
        sprLotes.Text = rsLote!cliente
        sprLotes.Col = 17
        sprLotes.Text = rsLote!NombreCli
        sprLotes.Col = 18
        sprLotes.Text = rsLote!FEntrega
        sprLotes.Col = 19
        If IsNull(rsLote!FECHAALMACEN) Then sprLotes.Text = "" Else sprLotes.Text = rsLote!FECHAALMACEN
    rsLote.MoveNext
    Wend
    For i = 1 To sprLotes.MaxRows
         sprLotes.Row = i
        sprLotes.Col = 13
        Pares = Pares + CInt(sprLotes.Text)
    Next i
    lblPares.Caption = Format(Pares, "###,##0")
End Sub

Private Sub fpSpread1_Advance(ByVal AdvanceNext As Boolean)

End Sub

Private Sub Form_Load()
    
    dtpDel = Date
    
    
    dtpAl = Date
    
    lblPares.Caption = "0"
End Sub



Private Sub optTodasComb_Click()
txtComb.Locked = True
txtComb = ""
lblComb = ""

End Sub

Private Sub optTodasCorridas_Click()
txtCorrida = ""
txtCorrida.Locked = True
lblCorrida = ""
End Sub

Private Sub optTodosCtes_Click()
txtCliente = ""
lblCliente = ""
txtCliente.Locked = True
btnBuscaCliente.Enabled = False
End Sub

Private Sub optTodosEst_Click()
txtEstilo.Locked = True
txtEstilo = ""
lblEstilo = ""
End Sub

Private Sub optUnaComb_Click()
txtComb.Locked = False
lblComb = ""
End Sub

Private Sub optUnaCorrida_Click()
txtCorrida.Locked = False
lblCorrida = ""
End Sub

Private Sub optUnCte_Click()
txtCliente.Locked = False
lblCliente = ""
btnBuscaCliente.Enabled = True
End Sub

Private Sub optUnEst_Click()
txtEstilo.Locked = False
lblEstilo = ""
End Sub


Private Sub txtEstilo_Change()
    On Error GoTo error
    lblEstilo = ""
    sprLotes.MaxRows = 0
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
        End If
        txtEstilo_Validate True
        'If Trim(txtEstilo) <> "" Then btnBuscar.SetFocus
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
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Change()
    On Error GoTo error
    lblCorrida = ""
    sprLotes.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If
        txtCorrida_Validate True
        'If Trim(txtCorrida) <> "" Then btnBuscar.SetFocus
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
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub txtComb_Change()
    'On Error GoTo error
    lblComb = ""
    sprLotes.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_KeyPress(KeyAscii As Integer)
    'On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtComb) = "" Then
            varAyudaCatalogo = "Combinaciones"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtComb = varcveAyuda
        End If
        txtComb_Validate True
        'If Trim(txtComb) <> "" Then btnBuscar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtComb_Validate(Cancel As Boolean)
    'On Error GoTo error
    If Trim(txtComb) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from combinaciones where cvecombinacion = " & Val(txtComb), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtComb = rs!cvecombinacion
        lblComb = rs!Combinacion
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtComb = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub txtCliente_Change()
    lblCliente = ""
    sprLotes.MaxRows = 0
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" And optUnCte Then
            btnBuscaCliente.SetFocus
            btnBuscaCliente_Click
            Exit Sub
        End If
        txtCliente_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    'On Error GoTo error
    
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "Select cvecliente, cliente from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 And Not IsNull(rs!cliente) Then
        lblCliente.Caption = rs!cliente
    Else
        MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
        txtCliente = ""
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



