VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmExistenciasMPALCorte 
   BackColor       =   &H00BF6624&
   Caption         =   "Existencias  de MP al corte"
   ClientHeight    =   8775
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   10095
   LinkTopic       =   "Form1"
   ScaleHeight     =   8775
   ScaleWidth      =   10095
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkSoloConExistencia 
      BackColor       =   &H8000000D&
      Caption         =   "Solo con existencia"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   225
      TabIndex        =   10
      Top             =   1275
      Width           =   2190
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "FrmExistenciasMPAlCorte.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "FrmExistenciasMPAlCorte.frx":051B
      Height          =   675
      Left            =   8850
      MaskColor       =   &H8000000D&
      Picture         =   "FrmExistenciasMPAlCorte.frx":0DE5
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Imprimir"
      Top             =   825
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Almacenes"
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
      Height          =   870
      Left            =   2925
      TabIndex        =   0
      Top             =   600
      Width           =   3720
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   345
         Left            =   2565
         TabIndex        =   3
         Top             =   240
         Visible         =   0   'False
         Width           =   705
      End
      Begin VB.OptionButton optUnAlmacen 
         BackColor       =   &H8000000D&
         Caption         =   "Uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   1725
         TabIndex        =   2
         Top             =   300
         Width           =   735
      End
      Begin VB.OptionButton optTodosAlmacenes 
         BackColor       =   &H8000000D&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   300
         TabIndex        =   1
         Top             =   300
         Width           =   975
      End
      Begin VB.Label lblAlmacen 
         Alignment       =   2  'Center
         BackColor       =   &H00F9F2D5&
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   240
         Left            =   150
         TabIndex        =   9
         Top             =   600
         Width           =   3495
      End
   End
   Begin FPSpreadADO.fpSpread sprExistencias 
      Height          =   6690
      Left            =   225
      TabIndex        =   4
      Top             =   1575
      Width           =   9465
      _Version        =   524288
      _ExtentX        =   16695
      _ExtentY        =   11800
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
      MaxCols         =   6
      MaxRows         =   1
      SpreadDesigner  =   "FrmExistenciasMPAlCorte.frx":16AF
   End
   Begin MSComCtl2.DTPicker dtpDel 
      Height          =   315
      Left            =   1275
      TabIndex        =   7
      Top             =   825
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   556
      _Version        =   393216
      Format          =   79560705
      CurrentDate     =   43539
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Existencia al :"
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   225
      TabIndex        =   8
      Top             =   885
      Width           =   1080
   End
End
Attribute VB_Name = "FrmExistenciasMPALCorte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnMostrar_Click()
    On Error GoTo error
    Dim rs As ADODB.Recordset
    Dim r As Double
    Dim varFiltroAlmacen As String
    Dim varFiltro As String
    
    Set rs = New ADODB.Recordset
    
    If optUnAlmacen Then
        If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
        varFiltroAlmacen = " and e.almacen = " & Val(txtAlmacen)
    End If

    If chkSoloConExistencia.Value = 1 Then varFiltro = " where inventario <> 0"
    
    rs.Open "select * from (" & _
        "select m.cveMaterial, m.Material, u.unidad, isnull(e.Entrada, 0) as Entradas, isnull(s.Salidas, 0) as Salidas, isnull(e.Entrada, 0) - isnull(s.Salidas, 0) as Inventario " & _
        "from materiales m " & _
        "inner join UnidadesMP u on m.UnidadCpa = u.cveunidad " & _
        "left join (select d.material,  sum(d.cantidad) as Entrada from enckardexmp e inner join detkardexmp d on e.foliokardexmp = d.FolioKardexMP inner join conceptosmovmp c on e.concepto = c.cveconcepto where c.efecto = 'E' and e.Estatus = 'A' and cast(FechaMov as date) <= '" & FechaFormatoSQL(dtpDel.Value) & "' " & varFiltroAlmacen & " group by d.material) E on m.cvematerial = E.material " & _
        "left join (select d.material,  sum(d.cantidad) as Salidas from enckardexmp e inner join detkardexmp d on e.foliokardexmp = d.FolioKardexMP inner join conceptosmovmp c on e.concepto = c.cveconcepto where c.efecto = 'S' and e.Estatus = 'A' and cast(FechaMov as date) <= '" & FechaFormatoSQL(dtpDel.Value) & "' " & varFiltroAlmacen & " group by d.material) S on m.cvematerial = S.material " & _
        ") d " & _
        varFiltro, de.cn, adOpenKeyset, adLockReadOnly
            
    If rs.RecordCount > 0 Then
        With sprExistencias
            .MaxRows = rs.RecordCount
            rs.MoveFirst
            r = 1
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvematerial
                .Col = 2: .Text = rs!material
                .Col = 3: .Text = rs!unidad
                .Col = 4: .Text = Format(rs!Entradas, "#,##0")
                .Col = 5: .Text = Format(rs!Salidas, "#,##0")
                .Col = 6: .Text = Format(rs!inventario, "#,##0")
                
                rs.MoveNext
                r = r + 1
            Loop
        End With
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "ERROR"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    dtpDel = Date
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprExistencias.Height = Me.Height - 3000
    sprExistencias.Width = Me.Width - 900
End Sub

Private Sub optTodosAlmacenes_Click()
    txtAlmacen.Visible = False
    lblAlmacen = ""
End Sub

Private Sub optUnAlmacen_Click()
    txtAlmacen.Visible = True
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        dtpDel.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from Almacenes  where tipo = 'MP' and cveAlmacen = " & Val(txtAlmacen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        dtpDel.SetFocus
        
    Else
        MsgBox "No existe concepto con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

