VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaEstadoDeODC 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta estado de ODC"
   ClientHeight    =   8415
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14880
   LinkTopic       =   "Form1"
   ScaleHeight     =   8415
   ScaleWidth      =   14880
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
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
      Height          =   1785
      Left            =   12150
      TabIndex        =   20
      Top             =   150
      Width           =   2310
      Begin VB.OptionButton optOrdenEntrega 
         BackColor       =   &H00BF6624&
         Caption         =   "Por fecha de entrega"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   27
         Top             =   1425
         Width           =   1950
      End
      Begin VB.OptionButton optOrdenCaptura 
         BackColor       =   &H00BF6624&
         Caption         =   "Por fecha de captura"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   26
         Top             =   1125
         Width           =   1875
      End
      Begin VB.OptionButton optOrdenExplosion 
         BackColor       =   &H00BF6624&
         Caption         =   "por explosión"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   23
         Top             =   825
         Width           =   1575
      End
      Begin VB.OptionButton optOrdenProveedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Proveedor"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   22
         Top             =   525
         Width           =   1350
      End
      Begin VB.OptionButton optOrdenFolio 
         BackColor       =   &H00BF6624&
         Caption         =   "Por folio"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   21
         Top             =   225
         Value           =   -1  'True
         Width           =   1080
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5940
      Left            =   450
      TabIndex        =   19
      Top             =   2100
      Width           =   14040
      _Version        =   524288
      _ExtentX        =   24765
      _ExtentY        =   10478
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
      SpreadDesigner  =   "frmConsultaEstadoDeODC.frx":0000
   End
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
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
      Height          =   1335
      Left            =   6000
      TabIndex        =   15
      Top             =   600
      Width           =   2535
      Begin VB.CheckBox Check1 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo por entregar"
         ForeColor       =   &H8000000E&
         Height          =   465
         Left            =   1200
         TabIndex        =   28
         Top             =   525
         Visible         =   0   'False
         Width           =   1065
      End
      Begin VB.OptionButton optTodosEstatus 
         BackColor       =   &H00BF6624&
         Caption         =   "Todas"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   18
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optCanceladas 
         BackColor       =   &H00BF6624&
         Caption         =   "Canceladas"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   17
         Top             =   900
         Width           =   1200
      End
      Begin VB.OptionButton optActivas 
         BackColor       =   &H00BF6624&
         Caption         =   "Activas"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   16
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Fechas"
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
      Height          =   1335
      Left            =   2175
      TabIndex        =   10
      Top             =   600
      Width           =   3735
      Begin VB.OptionButton optEntregadas 
         BackColor       =   &H00BF6624&
         Caption         =   "de entrega"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   25
         Top             =   750
         Width           =   1200
      End
      Begin VB.OptionButton optCapturadas 
         BackColor       =   &H00BF6624&
         Caption         =   "de captura"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   24
         Top             =   375
         Value           =   -1  'True
         Width           =   1155
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   345
         Left            =   2025
         TabIndex        =   11
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   609
         _Version        =   393216
         Format          =   17104897
         CurrentDate     =   41120
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   345
         Left            =   1995
         TabIndex        =   12
         Top             =   780
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   609
         _Version        =   393216
         Format          =   17104897
         CurrentDate     =   41120
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1680
         TabIndex        =   14
         Top             =   390
         Width           =   435
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1755
         TabIndex        =   13
         Top             =   840
         Width           =   345
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Presentación"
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
      Height          =   1035
      Left            =   525
      TabIndex        =   7
      Top             =   900
      Width           =   1560
      Begin VB.OptionButton optImpreso 
         BackColor       =   &H00BF6624&
         Caption         =   "Impreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   9
         Top             =   300
         Value           =   -1  'True
         Width           =   1080
      End
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   8
         Top             =   600
         Width           =   1050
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
      Height          =   960
      Left            =   8625
      TabIndex        =   2
      Top             =   975
      Width           =   3465
      Begin VB.OptionButton optSoloUnProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1500
         TabIndex        =   5
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   450
         TabIndex        =   4
         Top             =   300
         Value           =   -1  'True
         Width           =   990
      End
      Begin VB.TextBox txtProv 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         TabIndex        =   3
         Top             =   225
         Visible         =   0   'False
         Width           =   915
      End
      Begin VB.Label lblProveedor 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   750
         TabIndex        =   6
         Top             =   600
         Visible         =   0   'False
         Width           =   3315
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   800
      Picture         =   "frmConsultaEstadoDeODC.frx":09BE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   765
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      DisabledPicture =   "frmConsultaEstadoDeODC.frx":0ED9
      DownPicture     =   "frmConsultaEstadoDeODC.frx":17A3
      DragIcon        =   "frmConsultaEstadoDeODC.frx":206D
      Height          =   735
      Left            =   0
      MouseIcon       =   "frmConsultaEstadoDeODC.frx":2937
      Picture         =   "frmConsultaEstadoDeODC.frx":3201
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   760
   End
End
Attribute VB_Name = "frmConsultaEstadoDeODC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim varFiltro As String
    Dim varOrden As String
    Dim varCadena As String
    
    If optCapturadas Then varFiltro = " where (cast(fechacaptura as date) >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cast(fechacaptura as date) <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    If optEntregadas Then varFiltro = " where (cast(fechaentrega as date) >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cast(fechaentrega as date) <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    If optCanceladas Then varFiltro = varFiltro & " and estatus = 'C'"
    If optActivas Then
        varFiltro = varFiltro & " and estatus = 'A'"
        If Check1.Value = 1 Then varFiltro = varFiltro & " and (pedida - Isnull(recibido, 0)) > 0 "
    End If
    
    If optSoloUnProv Then
        If Trim(txtProv) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProv.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and cveproveedor = " & Val(txtProv)
    End If
    
    If optOrdenFolio Then varOrden = " order by folioodc "
    If optOrdenProveedor Then varOrden = " order by proveedor, folioodc "
    If optOrdenExplosion Then varOrden = " order by explosion, folioodc "
    If optOrdenCaptura Then varOrden = " order by fechacaptura, folioodc "
    If optOrdenEntrega Then varOrden = " order by fechaentrega, folioodc "
    
    varCadena = "select FolioODC, Explosion, cveProveedor, Proveedor, FechaCaptura, FechaEntrega, FechaCancela, Estatus, Subtotal, iva,  Total, Tipo, cveMaterial, Material, UnidadCpa, Pedida, PU, isnull(Recibido, 0) as recibida, Pedida - isnull(Recibido, 0) as Pendiente " & _
        "from ( " & _
            "SELECT e.FolioODC, e.Explosion, p.cveProveedor, p.Proveedor, e.FechaCaptura, e.FechaEntrega, e.FechaCancela, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Tipo " & _
            ", m.cveMaterial, m.material, ump.unidad as UnidadCpa, d.Cantidad as Pedida, d.PU " & _
            ", ISNULL((SELECT SUM(dk.cantidad) FROM DetKardexMP dk INNER JOIN EncKardexMP ek on dk.FolioKardexMP = ek.FolioKardexMP inner join ConceptosMovMP cmp on ek.Concepto=cmp.cveConcepto " & _
            "WHERE dk.Material = d.material And ek.Estatus <> 'C'  and ek.OC = e.FolioODC and cmp.Efecto='E' ), 0) as Recibido " & _
            "From " & _
            "EncODCProv e " & _
            "inner join Proveedores p on e.Proveedor = p.cveProveedor " & _
            "inner join detodcprov d on  e.FolioODC = d.FolioODC " & _
            "INNER JOIN materiales m ON d.material = m.cvematerial " & _
            "INNER JOIN unidadesmp ump ON m.unidadcpa = ump.cveunidad " & _
        ") d " & _
        varFiltro & varOrden
    
    sprDet.MaxRows = 0
    
    If optConsulta Then
        Dim rs As adodb.Recordset
        Set rs = New adodb.Recordset
        
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            With sprDet
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!folioodc
                    .Col = 2: .Text = rs!Explosion
                    .Col = 3: .Text = rs!cveProveedor
                    .Col = 4: .Text = rs!Proveedor
                    .Col = 5: .Text = rs!fechacaptura
                    .Col = 6: .Text = rs!FechaEntrega
                    .Col = 7: If rs!fechacancela <> "01/01/2001" Then .Text = rs!fechacancela Else .Text = ""
                    .Col = 8: If rs!Estatus = "A" Then .Text = "Activa" Else If rs!Estatus = "X" Then .Text = "Cancelada" Else If rs!Estatus = "C" Then .Text = "Concluida"
                    .Col = 9: .Text = Format(rs!subTotal, "#,##0.00")
                    .Col = 10: .Text = Format(rs!IVA, "#,##0.00")
                    .Col = 11: .Text = Format(rs!Total, "#,##0.00")
                    .Col = 12: .Text = rs!cvematerial
                    .Col = 13: .Text = rs!Material
                    .Col = 14: .Text = rs!unidadcpa
                    .Col = 15: .Text = Format(rs!PU, "#,##0.00")
                    .Col = 16: .Text = Format(rs!pedida, "#,##0.00")
                    .Col = 17: .Text = Format(rs!recibida, "#,##0.00")
                    .Col = 18: .Text = Format(rs!pendiente, "#,##0.00")
                    .Col = 19: If rs!tipo = "A" Then .Text = "Automática" Else .Text = "Manual"
                    
                    rs.MoveNext
                Loop
            End With
        Else
            MsgBox "No existen datos para mostrar.", vbCritical, "Mensaje"
        End If
    Else
        ' 2020/08/19   Definir que inforación se imprimirá, ya que en la hoja no cabe toda la información del grid Isra
        MsgBox "Reporte en proceso de diseño.", vbExclamation, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    dtpDel.Value = Date
    dtpAl.Value = Date
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Height = Me.Height - 3000
    sprDet.Width = Me.Width - 900
End Sub

Private Sub optActivas_Click()
    Check1.Visible = True
End Sub

Private Sub optCanceladas_Click()
    Check1.Visible = False
End Sub

Private Sub optSoloUnProv_Click()
    txtProv.Visible = True
    lblProveedor.Visible = True
    txtProv = ""
    txtProv.SetFocus
End Sub

Private Sub optTodosEstatus_Click()
    Check1.Visible = False
End Sub

Private Sub optTodosProv_Click()
    txtProv.Visible = False
    lblProveedor.Visible = False
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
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
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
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

