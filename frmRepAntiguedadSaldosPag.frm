VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRepAntiguedadSaldosPag 
   BackColor       =   &H00BF6624&
   Caption         =   "Antigüedad de saldos de proveedores"
   ClientHeight    =   5220
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4935
   LinkTopic       =   "Form1"
   ScaleHeight     =   5220
   ScaleWidth      =   4935
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame5 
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
      Left            =   375
      TabIndex        =   18
      Top             =   1050
      Width           =   2265
      Begin VB.OptionButton optTabulado 
         BackColor       =   &H00BF6624&
         Caption         =   "Tabulado"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1125
         TabIndex        =   20
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optNormal 
         BackColor       =   &H00BF6624&
         Caption         =   "Normal"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   19
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   375
      TabIndex        =   16
      Top             =   2250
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
      TabIndex        =   12
      Top             =   3975
      Width           =   4140
      Begin VB.OptionButton optSoloB 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2250
         TabIndex        =   15
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   14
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
         TabIndex        =   13
         Top             =   300
         Width           =   990
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   760
      Picture         =   "frmRepAntiguedadSaldosPag.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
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
      Picture         =   "frmRepAntiguedadSaldosPag.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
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
      Left            =   2400
      TabIndex        =   5
      Top             =   1950
      Width           =   2115
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   1950
         TabIndex        =   6
         Top             =   150
         Visible         =   0   'False
         Width           =   390
         _ExtentX        =   688
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67043329
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   525
         TabIndex        =   7
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67043329
         CurrentDate     =   43539
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   9
         Top             =   375
         Width           =   240
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1800
         TabIndex        =   8
         Top             =   225
         Visible         =   0   'False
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
      Top             =   2925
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
      Begin VB.Label lblProveedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   4
         Top             =   600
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
      TabIndex        =   17
      Top             =   2025
      Width           =   750
   End
End
Attribute VB_Name = "frmRepAntiguedadSaldosPag"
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
    Dim varFiltro As String
    
    'If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final", vbCritical, "Mensaje": dtpDel.SetFocus: Exit Sub
    If Trim(optSoloUnProv) Then If Trim(txtProv) = "" Then MsgBox "Indique el proveedor", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
    If Trim(cboMonedas.Text) = "" Then MsgBox "Indique una moneda", vbCritical, "Mensaje": cboMonedas.SetFocus: Exit Sub
    
    
    ' consulta con rango de fechas
    'varFiltro = "where cp.saldo > 0 and (cp.fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cp.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "') and cp.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    
    ' consulta solo con una fecha de corte de los cargos
    If OptNormal Then
        varFiltro = "where cp.saldo > 0 and cp.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and cp.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    Else
        varFiltro = "where cp.fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "' and cp.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex)
    End If
    
    If optSoloUnProv Then varFiltro = varFiltro & " and cp.proveedor = " & Val(txtProv)
    If optSoloA Then varFiltro = varFiltro & " and cp.tipodoc = 'A'"
    If optSoloB Then varFiltro = varFiltro & " and cp.tipodoc = 'B'"
    
    If OptNormal Then
        With arRepAntiguedadSaldosPag
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select p.cveproveedor, p.proveedor, cP.FolioCargo, con.concepto, cp.fecha, cp.referencia, cp.monto, cp.saldo, (cp.observaciones + ' E. ' + ltrim(str(isnull(ek.FolioKardexMP,0)))) as observaciones, abs(datediff(d, GETDATE(), cp.fecha)) as Retraso " & _
                "from CargosProv cP " & _
                "left join EncKardexMP ek on ek.FolioCargo=cp.FolioCargo " & _
                "inner join proveedores p on cp.proveedor = p.cveproveedor " & _
                "inner join conceptospag con on cp.conceptocargo = con.cveconcepto " & _
                varFiltro & _
                " order by p.proveedor, cp.foliocargo"
                
        
            .PageSettings.TopMargin = 700
            .PageSettings.RightMargin = 50
            .PageSettings.LeftMargin = 400
            .PageSettings.BottomMargin = 300
            
            '.lblParam1 = "Movimientos del  " & dtpDel.Value & "  al   " & dtpAl.Value
            .lblParam1 = "Cargos al   " & dtpAl.Value
            
            If optTodosProv Then .lblParam2 = "Todos los proveedores" Else .lblParam2 = "Proveedor   :   " & lblProveedor
            
            If optTodosDoc Then .lblParam3 = "Todos los tipos de documentos"
            If optSoloA Then .lblParam3 = "Solo A"
            If optSoloB Then .lblParam3 = "Solo B"
            
            .lblParam4 = "Moneda   :    " & cboMonedas.Text
            
            .lblFecImprime = FechaYHoraNormalServidor
            
            .Show
        End With
    Else
        With arRepAntiguedadSaldosPagRangos
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select p.cveproveedor, p.proveedor, cp.FolioCargo, con.concepto, cp.fecha, cp.referencia, cp.monto, cp.Retraso1, cp.Retraso2, cp.Retraso3, cp.Retraso4, (cp.observaciones + ' E. ' + ltrim(str(isnull(ek.FolioKardexMP,0)))) as observaciones, abs(datediff(d, GETDATE(), cp.fecha)) as Retraso " & _
                "from (select foliocargo, proveedor, fecha, conceptocargo, referencia, monto, saldo as Retraso1, 0 as retraso2, 0 as retraso3, 0 as retraso4, moneda, TipoDoc, observaciones from cargosprov where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) <= 30 " & _
                    "Union " & _
                    "select foliocargo, proveedor, fecha, conceptocargo, referencia, monto, 0 as Retraso1, saldo as retraso2, 0 as retraso3, 0 as retraso4, moneda, TipoDoc, observaciones from cargosprov   where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) between 31 and 45 " & _
                    "Union " & _
                    "select foliocargo, proveedor, fecha, conceptocargo, referencia, monto, 0 as Retraso1, 0 as retraso2, saldo as retraso3, 0 as retraso4, moneda, TipoDoc, observaciones from cargosprov   where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) between 46 and 60 " & _
                    "Union " & _
                    "select foliocargo, proveedor, fecha, conceptocargo, referencia, monto, 0 as Retraso1, 0 as retraso2, 0 as retraso3, saldo as retraso4, moneda, TipoDoc, observaciones from cargosprov   where saldo > 0 and abs(datediff(d, GETDATE(), fecha)) > 60 " & _
                ") cp " & _
                "left join EncKardexMP ek on ek.FolioCargo=cp.FolioCargo " & _
                "inner join proveedores p on cp.proveedor = p.cveproveedor " & _
                "inner join conceptospag con on cp.conceptocargo = con.cveconcepto " & _
                varFiltro & _
                " order by p.proveedor, cp.foliocargo"
                            
        
            .PageSettings.TopMargin = 700
            .PageSettings.RightMargin = 50
            .PageSettings.LeftMargin = 400
            .PageSettings.BottomMargin = 300
            
            '.lblParam1 = "Movimientos del  " & dtpDel.Value & "  al   " & dtpAl.Value
            .lblParam1 = "Cargos al   " & dtpAl.Value
            
            If optTodosProv Then .lblParam2 = "Todos los proveedores" Else .lblParam2 = "Provedor   :   " & lblProveedor
            If optTodosDoc Then .lblParam3 = "Todos los tipos de documentos"
            If optSoloA Then .lblParam3 = "Solo A"
            If optSoloB Then .lblParam3 = "Solo B"
            .lblParam4 = "Moneda   :    " & cboMonedas.Text
            
            .lblFecImprime = FechaYHoraNormalServidor
            
            .Show
        End With
    End If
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

Private Sub optSoloUnProv_Click()
    txtProv.Visible = True
    lblProveedor.Visible = True
    txtProv = ""
    txtProv.SetFocus
End Sub

Private Sub optTodosProv_Click()
    txtProv.Visible = False
    lblProveedor.Visible = False
End Sub

Private Sub txtProv_Change()
    lblProveedor = ""
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            frmAyudaCatalogos.Show 1
            txtProv = varcveAyuda
        End If
        
        txtprov_Validate True
        If Trim(txtProv) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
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
