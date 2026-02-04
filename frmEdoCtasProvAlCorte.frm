VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmEdoCtasProvAlCorte 
   BackColor       =   &H00BF6624&
   Caption         =   "Estado de cuenta de proveedores al corte"
   ClientHeight    =   4995
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5535
   LinkTopic       =   "Form1"
   ScaleHeight     =   4995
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
      Top             =   4425
      Width           =   3240
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmEdoCtasProvAlCorte.frx":0000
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
      Picture         =   "frmEdoCtasProvAlCorte.frx":08CA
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
      Top             =   3525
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
      Caption         =   "Proveedores"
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
      Left            =   300
      TabIndex        =   5
      Top             =   2445
      Width           =   4875
      Begin VB.OptionButton optTodosProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   9
         Top             =   210
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optUnProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   8
         Top             =   210
         Width           =   1155
      End
      Begin VB.TextBox txtProv 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   7
         Top             =   270
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.CommandButton btnBuscaProv 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmEdoCtasProvAlCorte.frx":0DE5
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   270
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Label lblProv 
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
         Top             =   630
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
         Format          =   90570753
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
         Format          =   90570753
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
Attribute VB_Name = "frmEdoCtasProvAlCorte"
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

Private Sub btnBuscaProv_Click()
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varAyudaCatalogo = "Proveedores"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    rsBuscar.Open "select cveProveedor, Proveedor from proveedores where cveProveedor = " & varcveAyuda, de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar!Proveedor) Then
        txtProv = rsBuscar!cveproveedor
        lblProv.Caption = rsBuscar!Proveedor
        'btnBuscar.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
        txtProv = ""
        txtProv.SetFocus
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
    
    If optUnProv Then
        txtProv_Validate True
        If Trim(txtProv) = "" Then MsgBox "Indique el Proveedor", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
        
        varFiltroCte = " and Proveedor = " & Val(txtProv)
        varFiltroCteGeneral = " and prov.cveProveedor = " & Val(txtProv)
    End If
    
    If optA Then varTipoDoc = " and tipodoc = 'A'"
    If optB Then varTipoDoc = " and tipodoc = 'B'"

    varMoneda = cboMonedas.ItemData(cboMonedas.ListIndex)
    
    If chkSoloConSaldo Then varFiltroConSaldo = "Where saldotot > 0 "
    
    With arEdoCtaProvAlCorte
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select * from (" & _
            "select prov.cveProveedor, prov.Proveedor, isnull(ci.CI, 0) as CargosI, isnull(ai.AI, 0) as AbonosI, isnull(mov.fecha, '') as Fecha, isnull(mov.foliomov, 0) as FolioMov, isnull(cp.concepto, '') as Concepto, isnull(mov.referencia, '') as Referencia, isnull(mov.cargo, 0) as Cargo, isnull(mov.abono, 0) as Abono, isnull(mov.Observaciones, '') as Observaciones, isnull(ctot.ctot, 0) - isnull(atot.atot, 0) as SaldoTot " & _
            "from proveedores prov " & _
            "left join (select Proveedor, sum(monto) as CI from CargosProv where fecha < '" & FechaFormatoSQL(dtpDel.Value) & "' and moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by Proveedor) CI on prov.cveProveedor = ci.Proveedor " & _
            "left join (select c.Proveedor, sum(AbonoADoc) as AI " & _
                        "from AbonosProv a inner join AbonosProvDet ad on a.FolioAbono = ad.FolioAbono inner join CargosProv c on ad.FolioCargo = c.FolioCargo where a.Fecha < '" & FechaFormatoSQL(dtpDel.Value) & "' and c.moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by c.Proveedor) AI on prov.cveProveedor = ai.Proveedor " & _
            "left join (select * " & _
                        "from ( " & _
                            "select Proveedor, foliocargo as FolioMov, fecha, conceptocargo as Concepto, referencia, monto as Cargo, 0 as Abono, tipodoc, observaciones from CargosProv where (fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and moneda =  " & varMoneda & varTipoDoc & varFiltroCte & _
                            "Union " & _
                            "select Proveedor, a.folioabono as FolioMov, a.fecha, a.conceptoabono as concepto, a.Referencias as  Referencia, 0 as Cargoa, abonototal as Abono, c.tipodoc, a.observaciones " & _
                            "from AbonosProv a inner join AbonosProvDet ad on a.FolioAbono = ad.FolioAbono inner join CargosProv c on ad.FolioCargo = c.FolioCargo where (a.fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and a.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and c.moneda = " & varMoneda & varTipoDoc & varFiltroCte & _
                            ") d " & _
                        ") mov on prov.cveProveedor = mov.Proveedor " & _
            "left join conceptosPag cp on cp.cveconcepto=    mov.concepto " & _
            "left join (select Proveedor, sum(monto) as Ctot from CargosProv where fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by Proveedor) CTot on prov.cveProveedor = cTot.Proveedor " & _
            "left join (select c.Proveedor, sum(AbonoADoc) as ATot " & _
                        "from AbonosProv a inner join AbonosProvDet ad on a.FolioAbono = ad.FolioAbono inner join CargosProv c on ad.FolioCargo = c.FolioCargo where a.Fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and c.moneda = " & varMoneda & varTipoDoc & varFiltroCte & " group by c.Proveedor) ATot on prov.cveProveedor = aTot.Proveedor " & _
            "where prov.cveProveedor > 0 " & varFiltroCteGeneral & _
            ") t " & _
            varFiltroConSaldo & " order by Proveedor "
            
        .PageSettings.TopMargin = 600
        .PageSettings.LeftMargin = 700
        .PageSettings.RightMargin = 50
        .PageSettings.BottomMargin = 200
        
        .lblParam1 = "Movimientos del  " & dtpDel.Value & "   al   " & dtpAl.Value
        If optUnProv Then .lblParam2 = "Proveedor  :  " & lblProv.Caption Else .lblParam2 = "Todos los proveedores"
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

Private Sub optTodosProv_Click()
    txtProv.Visible = False
    lblProv.Visible = False
    btnBuscaProv.Visible = False
End Sub

Private Sub optUnProv_Click()
    txtProv.Visible = True
    lblProv.Visible = True
    btnBuscaProv.Visible = True
    
    txtProv = ""
    lblProv = ""
    txtProv.SetFocus
End Sub

Private Sub txtProv_Change()
    lblProv = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            btnBuscaProv.SetFocus
            btnBuscaProv_Click
            Exit Sub
        End If
        txtProv_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProv_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    
    If Trim(txtProv) <> "" Then
        If Not IsNumeric(txtProv) Then
            MsgBox "La clave del proveedor debe ser numérica", vbExclamation, "Mensaje"
            txtProv.SetFocus
            Exit Sub
        End If
        
        rsBuscar.Open "Select cveproveedor, proveedor from proveedores where cveproveedor = " & Val(txtProv), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar) Then
            txtProv = rsBuscar!cveproveedor
            lblProv.Caption = rsBuscar!Proveedor
        Else
            MsgBox "No existe proveedor con esta clave", vbExclamation, "Mensaje"
            txtProv = ""
            txtProv.SetFocus
            Exit Sub
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
