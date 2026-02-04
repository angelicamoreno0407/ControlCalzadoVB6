VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepDocumentosAfectxAbonoPag 
   BackColor       =   &H00BF6624&
   Caption         =   "Rep. de doc. afectados por abono de prov."
   ClientHeight    =   4980
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5385
   LinkTopic       =   "Form1"
   ScaleHeight     =   4980
   ScaleWidth      =   5385
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   760
      Picture         =   "frmRepDocumentosAfectxAbonoPag.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmRepDocumentosAfectxAbonoPag.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1185
      TabIndex        =   14
      Top             =   1125
      Width           =   1875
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
      TabIndex        =   10
      Top             =   3600
      Width           =   4140
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   13
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   12
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optSoloA 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   11
         Top             =   300
         Width           =   990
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
      TabIndex        =   5
      Top             =   1575
      Width           =   4140
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   6
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   80216065
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2475
         TabIndex        =   7
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   80216065
         CurrentDate     =   43539
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   9
         Top             =   375
         Width           =   240
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   8
         Top             =   375
         Width           =   315
      End
   End
   Begin VB.Frame Frame2 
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
      Height          =   915
      Left            =   375
      TabIndex        =   0
      Top             =   2550
      Width           =   4140
      Begin VB.TextBox txtProv 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   3
         Top             =   300
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.OptionButton optSoloUnProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1650
         TabIndex        =   1
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblProv 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   4
         Top             =   630
         Visible         =   0   'False
         Width           =   3540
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
      Height          =   195
      Left            =   375
      TabIndex        =   15
      Top             =   1155
      Width           =   750
   End
End
Attribute VB_Name = "frmRepDocumentosAfectxAbonoPag"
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
    If optSoloUnProv Then If Trim(txtProv) = "" Then MsgBox "Indique el Proveedor", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
    
    Dim varFiltro As String
    
    varFiltro = "where (ap.fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and ap.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and cp.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    If optSoloUnProv Then varFiltro = varFiltro & " and cp.Proveedor = " & Val(txtProv)
    
    If optSoloA Then varFiltro = varFiltro & " and cp.tipodoc = 'A'"
    If optSoloB Then varFiltro = varFiltro & " and cp.tipodoc = 'B'"
    
    With arRepDocumentosAfectxAbonoPag
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select prov.cveProveedor, prov.Proveedor, rz.razonsocial, rz.cveRazonSocial, ap.FolioAbono, cca.cveconcepto, cca.concepto as ConceptoAbono, ap.abonototal, ap.fecha as FechaAbono, ap.observaciones as ObsAbono, cp.foliocargo, cp.fecha as FechaCargo, cp.referencia, ccp.concepto as conceptoCargo, cp.monto, apd.AbonoADoc, cp.Saldo " & _
            "from AbonosProv ap " & _
            "inner join ConceptosPag ccA on ap.ConceptoAbono = cca.cveConcepto " & _
            "inner join AbonosProvDet apd on ap.FolioAbono = apd.FolioAbono " & _
            "inner join CargosProv cp on apd.foliocargo = cp.foliocargo " & _
            "inner join ConceptosPag ccp on cp.ConceptoCargo = ccp.cveConcepto " & _
            "inner join Proveedores prov on cp.Proveedor = prov.cveProveedor " & _
            "inner join RazonesSocialesProv rz on cp.Proveedor = rz.Proveedor and cp.razonsocial = rz.cverazonsocial " & _
            varFiltro & _
            " order by rz.razonsocial, ap.FolioAbono, cp.foliocargo "
            
        .PageSettings.TopMargin = 900
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.BottomMargin = 300
        
        .lblFecImp = FechaYHoraNormalServidor
        
        .lblParam1 = "Cargos del   " & dtpDel.Value & "   al   " & dtpAl.Value
        If optSoloUnProv Then .lblParam2 = "Proveedor   :   " & lblProv Else .lblParam2 = "Proveedores   :   TODOS"
        
        .lblParam3 = "Tipo de documentos  :   Todos"
        If optSoloA Then .lblParam3 = "Tipo de documentos   :  Solo  A"
        If optSoloB Then .lblParam3 = "Tipo de documentos   :  Solo  B"
    
        .lblParam4 = "Moneda   :    " & cboMonedas.Text
        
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
    LlenaMonedas
    dtpDel.Value = Date
    dtpAl.Value = Date
End Sub

Private Sub optSoloUnProv_Click()
    txtProv.Visible = True
    txtProv = ""
    lblProv.Visible = True
    txtProv.SetFocus
End Sub

Private Sub optTodosProv_Click()
    txtProv.Visible = False
    lblProv.Visible = False
End Sub

Private Sub txtProv_Change()
    lblProv = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtProv_Validate True
        btnImprimir.SetFocus: Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProv_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProv) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from Proveedores where cvecliente = " & Val(txtProv), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cvecliente
        lblProv = rs!Proveedor
    Else
        MsgBox "No existe Proveedor con la clave indicada", vbCritical, "Mensaje"
        txtProv = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

