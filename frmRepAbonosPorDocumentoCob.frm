VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepAbonosPorDocumentoCob 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de abonos por documento"
   ClientHeight    =   6795
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5025
   LinkTopic       =   "Form1"
   ScaleHeight     =   6795
   ScaleWidth      =   5025
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Vendedores"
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
      Left            =   375
      TabIndex        =   17
      Top             =   2850
      Width           =   4140
      Begin VB.TextBox txtVendedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   20
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosVendedores 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   19
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optSoloUnVendedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   18
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblVendedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   21
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   915
      Left            =   375
      TabIndex        =   12
      Top             =   3900
      Width           =   4140
      Begin VB.OptionButton optSoloUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   15
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   13
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   16
         Top             =   600
         Visible         =   0   'False
         Width           =   3540
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Cargos"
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
      Left            =   375
      TabIndex        =   7
      Top             =   1875
      Width           =   4140
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   8
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   16646145
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2475
         TabIndex        =   9
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   16646145
         CurrentDate     =   43539
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   11
         Top             =   375
         Width           =   315
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   10
         Top             =   375
         Width           =   240
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepAbonosPorDocumentoCob.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   760
      Picture         =   "frmRepAbonosPorDocumentoCob.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo Doc."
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
      Left            =   375
      TabIndex        =   1
      Top             =   4950
      Width           =   4140
      Begin VB.OptionButton optSoloA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   4
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   2
         Top             =   300
         Width           =   990
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1185
      TabIndex        =   0
      Top             =   1275
      Width           =   1875
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Moneda:"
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
      Left            =   375
      TabIndex        =   22
      Top             =   1305
      Width           =   750
   End
End
Attribute VB_Name = "frmRepAbonosPorDocumentoCob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaMonedas()
    Dim rsMoneda As ADODB.Recordset
    Set rsMoneda = New ADODB.Recordset

    Dim i

    rsMoneda.Open "select * from monedas", de.cn, adOpenKeyset, adLockReadOnly
    cboMonedas.Clear

    With cboMonedas
        If rsMoneda.RecordCount > 0 Then
            rsMoneda.MoveFirst
            Do While Not rsMoneda.EOF
                .AddItem rsMoneda!Moneda
                .ItemData(.NewIndex) = rsMoneda!cvemoneda
                rsMoneda.MoveNext
            Loop
            cboMonedas.ListIndex = 0
        End If
    End With
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": dtpDel.SetFocus: Exit Sub
    If optSoloUnVendedor Then If Trim(txtVendedor) = "" Then MsgBox "Indique el vendedor", vbCritical, "Mensaje": txtVendedor.SetFocus: Exit Sub
    If optSoloUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    
    Dim varFiltro As String
    
    varFiltro = "where (cc.fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cc.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and cc.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    If optSoloUnVendedor Then varFiltro = varFiltro & " and cc.vendedor = " & Val(txtVendedor)
    If optSoloUnCte Then varFiltro = varFiltro & " and cc.cliente = " & Val(txtCliente)
    
    If optSoloA Then varFiltro = varFiltro & " and cc.tipodoc = 'A'"
    If optSoloB Then varFiltro = varFiltro & " and cc.tipodoc = 'B'"
    
    With arRepAbonosPorDocumentoCob
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select v.cveVendedor, v.vendedor, cte.cvecliente, cte.cliente, rz.cverazonsocial, rz.razonsocial, cc.fecha as FechaCargo, cc.FolioCargo, ConCob.Concepto as ConceptoCargo, cc.referencia, cc.monto, cc.Saldo " & _
            ", acd.FolioAbono, ac.fecha as FechaAbono, conabo.concepto as ConceptoAbono, ac.abonototal, acd.saldoanterior, acd.abonoADoc, acd.saldofinal as SaldoDepuesDeAbono " & _
            "from CargosCli cc " & _
            "left join Vendedores v on cc.vendedor = v.cvevendedor " & _
            "inner join Clientes cte on cc.Cliente = cte.cveCliente " & _
            "inner join RazonesSociales rz on cc.Cliente = rz.Cliente and cc.RazonSocial = rz.cveRazonSocial " & _
            "inner join conceptoscob ConCob on cc.conceptocargo = concob.cveconcepto " & _
            "left join AbonosCliDet acd on cc.FolioCargo = acd.foliocargo " & _
            "left join AbonosCli ac on acd.folioabono = ac.folioabono " & _
            "left join conceptoscob conAbo on ac.ConceptoAbono = conAbo.cveConcepto " & _
            varFiltro & _
            "order by v.vendedor, cte.cliente, rz.razonsocial, cc.FolioCargo, acd.FolioAbono"
            
        
        .PageSettings.TopMargin = 900
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.BottomMargin = 300
        
        .lblFecImp = FechaYHoraNormalServidor
        
        .lblParam1 = "Cargos del   " & dtpDel.Value & "   al   " & dtpAl.Value
        If optSoloUnVendedor Then .lblParam2 = "Vendedor   :   " & lblVendedor Else .lblParam2 = "Vendedores:   TODOS"
        If optSoloUnCte Then .lblParam3 = "Cliente   :   " & lblCliente Else .lblParam3 = "Clientes   :   TODOS"
        
        .lblParam4 = "Tipo de documentos  :   Todos"
        If optSoloA Then .lblParam4 = "Tipo de documentos   :  Solo  A"
        If optSoloB Then .lblParam4 = "Tipo de documentos   :  Solo  B"
        
        .lblParam5 = "Moneda   :    " & cboMonedas.Text
        
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    On Error GoTo error
    LlenaMonedas
    dtpDel.Value = Date
    dtpAl.Value = Date
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optSoloUnCte_Click()
    txtCliente.Visible = True
    txtCliente = ""
    lblCliente.Visible = True
    txtCliente.SetFocus
End Sub

Private Sub optSoloUnVendedor_Click()
    txtVendedor.Visible = True
    txtVendedor = ""
    lblVendedor.Visible = True
    txtVendedor.SetFocus
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
End Sub

Private Sub optTodosVendedores_Click()
    txtVendedor.Visible = False
    txtVendedor.Visible = False
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        btnImprimir.SetFocus: Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtVendedor_Change()
    lblVendedor = ""
End Sub

Private Sub txtVendedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtVendedor) = "" Then
            varAyudaCatalogo = "Vendedores"
            frmAyudaCatalogos.Show 1
            txtVendedor = varcveAyuda
        End If
        
        txtVendedor_Validate True
        btnImprimir.SetFocus: Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVendedor_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtVendedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from vendedores where cvevendedor = " & Val(txtVendedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVendedor = rs!cvevendedor
        lblVendedor = rs!vendedor
    Else
        MsgBox "No existe vendedor con la clave indicada", vbCritical, "Mensaje"
        txtVendedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

