VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEdoCtasCtesAlCorte 
   BackColor       =   &H00BF6624&
   Caption         =   "Estado de cuenta de clientes al corte"
   ClientHeight    =   5310
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5535
   LinkTopic       =   "Form1"
   ScaleHeight     =   5310
   ScaleWidth      =   5535
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkSoloConSaldo 
      BackColor       =   &H00BF6624&
      Caption         =   "Solo con saldo a la fecha final"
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
      Left            =   300
      TabIndex        =   19
      Top             =   4575
      Width           =   3240
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmEdoCtasCtesAlCorte.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   18
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmEdoCtasCtesAlCorte.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   0
      Width           =   735
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1200
      TabIndex        =   15
      Top             =   975
      Width           =   1875
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo"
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
      Height          =   735
      Left            =   300
      TabIndex        =   11
      Top             =   3705
      Width           =   2835
      Begin VB.OptionButton optTodos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2040
         TabIndex        =   13
         Top             =   300
         Width           =   675
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1200
         TabIndex        =   12
         Top             =   300
         Width           =   675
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
      Height          =   1095
      Left            =   300
      TabIndex        =   5
      Top             =   2445
      Width           =   4875
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   9
         Top             =   360
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   8
         Top             =   360
         Width           =   1155
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   7
         Top             =   420
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.CommandButton btnBuscaCliente 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmEdoCtasCtesAlCorte.frx":0DE5
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   420
         Visible         =   0   'False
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
         Left            =   180
         TabIndex        =   10
         Top             =   780
         Visible         =   0   'False
         Width           =   4455
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Movimientos "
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
      Left            =   300
      TabIndex        =   0
      Top             =   1365
      Width           =   4185
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   345
         Left            =   690
         TabIndex        =   1
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   609
         _Version        =   393216
         Format          =   79626241
         CurrentDate     =   41120
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   345
         Left            =   2520
         TabIndex        =   2
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   609
         _Version        =   393216
         Format          =   79626241
         CurrentDate     =   41120
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2190
         TabIndex        =   4
         Top             =   390
         Width           =   285
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   3
         Top             =   390
         Width           =   435
      End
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
      Height          =   255
      Left            =   375
      TabIndex        =   16
      Top             =   1050
      Width           =   825
   End
End
Attribute VB_Name = "frmEdoCtasCtesAlCorte"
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

Private Sub btnBuscaCliente_Click()
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varAyudaCatalogo = "Clientes"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    rsBuscar.Open "select cvecliente, cliente from clientes where cvecliente = " & varcveAyuda, de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar!cliente) Then
        txtCliente = rsBuscar!cvecliente
        lblCliente.Caption = rsBuscar!cliente
        'btnBuscar.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
        txtCliente = ""
        txtCliente.SetFocus
        Exit Sub
    End If
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varFiltroCte As String
    Dim varFiltroCteGeneral As String
    Dim varTipoDoc As String
    Dim varMoneda As String
    Dim varFiltroConSaldo As String
    
    If optUnCte Then
        txtCliente_Validate True
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        
        varFiltroCte = " and cliente = " & Val(txtCliente)
        varFiltroCteGeneral = " and cte.cvecliente = " & Val(txtCliente)
    End If
    
    If optA Then varTipoDoc = " and tipodoc = 'A'"
    If optB Then varTipoDoc = " and tipodoc = 'B'"

    varMoneda = cboMonedas.ItemData(cboMonedas.ListIndex)
    If chkSoloConSaldo Then varFiltroConSaldo = "Where saldofinal > 0 "
    
    With arEdoCtaCtesAlCorte
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select * from (" & _
            "select cte.cvecliente, cte.cliente, isnull(ci.CI, 0) as CargosI, isnull(ai.AI, 0) as AbonosI, isnull(mov.fecha, '') as Fecha, isnull(mov.foliomov, 0) as FolioMov, isnull(cc.concepto, '') as Concepto, isnull(mov.referencia, '') as Referencia, isnull(mov.cargo, 0) as Cargo, isnull(mov.abono, 0) as Abono, isnull(mov.Observaciones, '') as Observaciones, isnull(ctot.ctot, 0) - isnull(atot.atot, 0) as SaldoFinal " & _
            "from clientes cte " & _
            "left join (select cliente, sum(monto) as CI from CargosCli where fecha < '" & FechaFormatoSQL(dtpDel.Value) & "' and moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by cliente) CI on cte.cveCliente = ci.Cliente " & _
            "left join (select c.cliente, sum(AbonoADoc) as AI from AbonosCli a inner join AbonosCliDet ad on a.FolioAbono = ad.FolioAbono inner join CargosCli c on ad.FolioCargo = c.FolioCargo where a.Fecha < '" & FechaFormatoSQL(dtpDel.Value) & "' and c.moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by c.cliente) AI on cte.cveCliente = ai.cliente " & _
            "left join (select * " & _
                        "from ( " & _
                            "select cliente, foliocargo as FolioMov, fecha, conceptocargo as Concepto, referencia, monto as Cargo, 0 as Abono, tipodoc, observaciones from CargosCli where (fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and moneda =  " & varMoneda & varTipoDoc & varFiltroCte & _
                            "Union " & _
                            "select cliente, a.folioabono as FolioMov, a.fecha, a.conceptoabono as concepto, a.Referencias as  Referencia, 0 as Cargoa, abonototal as Abono, c.tipodoc, a.observaciones from AbonosCli a inner join AbonosCliDet ad on a.FolioAbono = ad.FolioAbono inner join CargosCli c on ad.FolioCargo = c.FolioCargo where (a.fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and a.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and c.moneda = " & varMoneda & varTipoDoc & varFiltroCte & _
                            ") d " & _
                        ") mov on cte.cveCliente = mov.cliente " & _
            "left join conceptoscob cc on cc.cveconcepto=    mov.concepto " & _
            "left join (select cliente, sum(monto) as CTot from CargosCli where fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by cliente) Ctot on cte.cveCliente = ctot.Cliente " & _
            "left join (select c.cliente, sum(AbonoADoc) as ATot from AbonosCli a inner join AbonosCliDet ad on a.FolioAbono = ad.FolioAbono inner join CargosCli c on ad.FolioCargo = c.FolioCargo where a.Fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and c.moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by c.cliente) ATot on cte.cveCliente = atot.cliente " & _
            "where cte.cvecliente > 0 " & varFiltroCteGeneral & _
            ") T " & _
            varFiltroConSaldo & _
            "order by cliente "
            
        .PageSettings.TopMargin = 600
        .PageSettings.LeftMargin = 700
        .PageSettings.RightMargin = 50
        .PageSettings.BottomMargin = 200
        
        .lblParam1 = "Movimientos del  " & dtpDel.Value & "   al   " & dtpAl.Value
        If optUnCte Then .lblParam2 = "Cliente  :  " & lblCliente.Caption Else .lblParam2 = "Todos los clientes"
        If optA Then .lblParam3 = "Tipo de documentos  :   A" Else If optB Then .lblParam3 = "Tipo de documentos   :   B" Else .lblParam3 = "Tipo de documentos  :   TODOS"
        
        .lblParam4 = "Moneda  :  " & cboMonedas.Text
        
        .lblFecImp = FechaYHoraNormalServidor
        .Show
    End With
    Exit Sub
        
error:
        MsgBox Err.Description, vbCritical
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    dtpDel.Value = Date
    dtpAl.Value = Date
    LlenaMonedas
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
    btnBuscaCliente.Visible = False
End Sub

Private Sub optUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    btnBuscaCliente.Visible = True
    
    txtCliente = ""
    lblCliente = ""
    txtCliente.SetFocus
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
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
    On Error GoTo error
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    
    If Trim(txtCliente) <> "" Then
        If Not IsNumeric(txtCliente) Then
            MsgBox "La clave del cliente debe ser numérica", vbExclamation, "Mensaje"
            txtCliente.SetFocus
            Exit Sub
        End If
        
        rsBuscar.Open "Select cvecliente, cliente from clientes where cvecliente = " & Trim(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar) Then
            lblCliente.Caption = rsBuscar!cliente
            'btnBuscar.SetFocus
        Else
            MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
            txtCliente = ""
            txtCliente.SetFocus
            Exit Sub
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
