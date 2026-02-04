VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepcontrarecibos 
   BackColor       =   &H8000000D&
   Caption         =   "Reporte de Contra-Recibos"
   ClientHeight    =   4935
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5955
   LinkTopic       =   "Form1"
   ScaleHeight     =   4935
   ScaleWidth      =   5955
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      Height          =   495
      Left            =   1950
      TabIndex        =   15
      Top             =   3765
      Width           =   1560
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H8000000D&
      Caption         =   "Proveedor"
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
      Height          =   1170
      Left            =   750
      TabIndex        =   10
      Top             =   1095
      Width           =   3930
      Begin VB.TextBox txtProv 
         Height          =   285
         Left            =   2145
         TabIndex        =   13
         Top             =   375
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.OptionButton optTodosProv 
         BackColor       =   &H8000000D&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   345
         TabIndex        =   12
         Top             =   375
         Value           =   -1  'True
         Width           =   825
      End
      Begin VB.OptionButton optSoloUnProv 
         BackColor       =   &H8000000D&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1170
         TabIndex        =   11
         Top             =   375
         Width           =   960
      End
      Begin VB.Label lblProveedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   345
         TabIndex        =   14
         Top             =   720
         Visible         =   0   'False
         Width           =   3225
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Estatus"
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
      Height          =   810
      Left            =   240
      TabIndex        =   5
      Top             =   135
      Width           =   4980
      Begin VB.OptionButton optTodosContraRec 
         BackColor       =   &H8000000D&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   330
         TabIndex        =   9
         Top             =   360
         Value           =   -1  'True
         Width           =   825
      End
      Begin VB.OptionButton optCancelados 
         BackColor       =   &H8000000D&
         Caption         =   "Cancelados"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   3570
         TabIndex        =   8
         Top             =   360
         Width           =   1140
      End
      Begin VB.OptionButton optAplicados 
         BackColor       =   &H8000000D&
         Caption         =   "Aplicados"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2295
         TabIndex        =   7
         Top             =   360
         Width           =   1095
      End
      Begin VB.OptionButton optActivos 
         BackColor       =   &H8000000D&
         Caption         =   "Activos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1275
         TabIndex        =   6
         Top             =   360
         Width           =   825
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Generados"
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
      Height          =   900
      Left            =   765
      TabIndex        =   0
      Top             =   2430
      Width           =   3885
      Begin MSComCtl2.DTPicker dtpGenAl 
         Height          =   330
         Left            =   2370
         TabIndex        =   1
         Top             =   375
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         Format          =   66977793
         CurrentDate     =   41821
      End
      Begin MSComCtl2.DTPicker dtpGenDel 
         Height          =   330
         Left            =   630
         TabIndex        =   2
         Top             =   375
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   582
         _Version        =   393216
         Format          =   66977793
         CurrentDate     =   41821
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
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
         Left            =   2085
         TabIndex        =   4
         Top             =   435
         Width           =   255
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Del"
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
         Height          =   210
         Left            =   210
         TabIndex        =   3
         Top             =   435
         Width           =   435
      End
   End
End
Attribute VB_Name = "frmRepcontrarecibos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'Private Sub btnBusProv_Click()
'    frmBusProveedor.Show 1
'    'txtProv = BusProv
'    txtprov_Validate True
'End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim varFiltro As String
    
    If optSoloUnProv Then If Trim(txtProv) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": Exit Sub
    If dtpGenDel.Value > dtpGenAl.Value Then MsgBox "La fecha inicial debe ser menor o igual a la fecha final", vbCritical, "Mensaje": Exit Sub
    
    varFiltro = " where (e.fechagenera >= '" & FechaFormatoSQL(dtpGenDel.Value) & "' and e.fechagenera <= '" & FechaFormatoSQL(dtpGenAl.Value + 1) & "')"
    
    If optActivos Then varFiltro = varFiltro & " and e.estatus = 0"
    If optCancelados Then varFiltro = varFiltro & " and e.estatus = 2"
    If optAplicados Then varFiltro = varFiltro & " and e.estatus = 1"
    
    If optSoloUnProv Then varFiltro = varFiltro & " and pr.cveprov = '" & Trim(txtProv) & "'"
    
    With arRepContraRecibos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select pr.cveprov as num_prov, pr.proveedor as nom_prov,pr.razonsocial, e.folio, e.estatus, e.fechaapagar, e.fechagenera, sum(pr.saldo) as totContraRec " & _
            "from enccontrarecibos e " & _
            "inner join vwcontrarecibos pr on e.folio = pr.folio " & _
            varFiltro & _
            " group by pr.cveprov, pr.proveedor,pr.razonsocial, e.folio, e.estatus, e.fechaapagar, e.fechagenera " & _
            " order by pr.proveedor,pr.razonsocial, e.estatus, e.folio"
            
        .PageSettings.LeftMargin = 1500
        .PageSettings.RightMargin = 500
        .PageSettings.TopMargin = 500
        .PageSettings.BottomMargin = 300
        
        .lblFechaImlp = Date + Time
        .lblParametros1 = "Todos los Contra Recibos"
        If optActivos Then .lblParametros1 = "Solo documentos activos"
        If optAplicados Then .lblParametros1 = "Solo documentos aplicados"
        If optCancelados Then .lblParametros1 = "Solo documentos cancelados"
        
        .lblParametros2 = "Documentos generados del  " & dtpGenDel.Value & "  al  " & dtpGenAl.Value
        If optSoloUnProv Then
            .lblParametros3 = "Proveedor : " & lblProveedor
        Else
            .lblParametros3 = "Todos los proveedores"
        End If
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
    dtpGenDel.Value = Date
    dtpGenAl.Value = Date
End Sub

Private Sub optSoloUnProv_Click()
    txtProv.Visible = True
    lblProveedor.Visible = True
    'btnBusProv.Visible = True
    
    lblProveedor = ""
    txtProv = ""
    txtProv.SetFocus
End Sub

Private Sub optTodosProv_Click()
    txtProv.Visible = False
    lblProveedor.Visible = False
    'btnBusProv.Visible = False
End Sub

Private Sub txtProv_Change()
    lblProveedor = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then
'        If Trim(txtProv) = "" Then
'            btnBusProv.SetFocus
'        Else
'            txtprov_Validate True: Exit Sub
'        End If
'    End If
    
    
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtprov_Validate True
        
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub txtprov_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProv) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from proveedores where cveproveedor = " & Val(txtProv), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cveProveedor
        lblProveedor = rs!Proveedor
    Else
        MsgBox "No existe proveedor con la clave indicada", vbCritical, "Mensaje"
        txtProv = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

