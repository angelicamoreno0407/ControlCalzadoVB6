VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaMovMP 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de movimientos de almacén de MP"
   ClientHeight    =   9135
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   19470
   LinkTopic       =   "Form1"
   ScaleHeight     =   9135
   ScaleWidth      =   19470
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame7 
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
      Height          =   1260
      Left            =   9900
      TabIndex        =   38
      Top             =   150
      Width           =   1785
      Begin VB.OptionButton optDesglozado 
         BackColor       =   &H00BF6624&
         Caption         =   "Desglosado"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   40
         Top             =   750
         Value           =   -1  'True
         Width           =   1290
      End
      Begin VB.OptionButton optConcentrado 
         BackColor       =   &H00BF6624&
         Caption         =   "Concentrado"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   39
         Top             =   300
         Width           =   1290
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmConsultaMovMP.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaMovMP.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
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
      Left            =   6675
      TabIndex        =   32
      Top             =   225
      Width           =   1485
      Begin VB.OptionButton optActivos 
         BackColor       =   &H00BF6624&
         Caption         =   "Activos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   35
         Top             =   600
         Width           =   975
      End
      Begin VB.OptionButton optCancelados 
         BackColor       =   &H00BF6624&
         Caption         =   "Cancelados"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   34
         Top             =   900
         Width           =   1200
      End
      Begin VB.OptionButton optTodosEstatus 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   33
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Ordenar por"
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
      Height          =   1560
      Left            =   5025
      TabIndex        =   27
      Top             =   0
      Width           =   1560
      Begin VB.OptionButton optOrdenProveedor 
         BackColor       =   &H00BF6624&
         Caption         =   "Proveedor"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   31
         Top             =   1200
         Width           =   1200
      End
      Begin VB.OptionButton optOrdenTipoDoc 
         BackColor       =   &H00BF6624&
         Caption         =   "Tipo Doc."
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   30
         Top             =   600
         Width           =   1110
      End
      Begin VB.OptionButton optOrdenConcepto 
         BackColor       =   &H00BF6624&
         Caption         =   "Concepto"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   29
         Top             =   900
         Width           =   1050
      End
      Begin VB.OptionButton optOrdenFolio 
         BackColor       =   &H00BF6624&
         Caption         =   "Folio"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   28
         Top             =   300
         Value           =   -1  'True
         Width           =   780
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6090
      Left            =   300
      TabIndex        =   26
      Top             =   2625
      Width           =   18840
      _Version        =   524288
      _ExtentX        =   33232
      _ExtentY        =   10742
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
      MaxCols         =   28
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaMovMP.frx":0DE5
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
      Left            =   3375
      TabIndex        =   21
      Top             =   525
      Width           =   1560
      Begin VB.OptionButton optConsulta 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   23
         Top             =   600
         Width           =   1050
      End
      Begin VB.OptionButton optImpreso 
         BackColor       =   &H00BF6624&
         Caption         =   "Impreso"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   22
         Top             =   300
         Value           =   -1  'True
         Width           =   1080
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Conceptos"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   825
      Left            =   8850
      TabIndex        =   16
      Top             =   1650
      Width           =   5715
      Begin VB.OptionButton optSalidas 
         BackColor       =   &H00BF6624&
         Caption         =   "Salidas"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2475
         TabIndex        =   25
         Top             =   300
         Width           =   855
      End
      Begin VB.OptionButton optEntradas 
         BackColor       =   &H00BF6624&
         Caption         =   "Entradas"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1200
         TabIndex        =   24
         Top             =   300
         Width           =   1005
      End
      Begin VB.TextBox txtConcepto 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   4245
         TabIndex        =   19
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton optUnConcepto 
         BackColor       =   &H00BF6624&
         Caption         =   "Uno"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   3525
         TabIndex        =   18
         Top             =   300
         Width           =   615
      End
      Begin VB.OptionButton optTodosConceptos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   17
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.Label lblConcepto 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   375
         TabIndex        =   20
         Top             =   525
         Visible         =   0   'False
         Width           =   5145
      End
   End
   Begin VB.Frame frmProveedor 
      BackColor       =   &H00BF6624&
      Caption         =   "Proveedor"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   825
      Left            =   4575
      TabIndex        =   11
      Top             =   1650
      Width           =   4140
      Begin VB.OptionButton optTodosProvee 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   14
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optUnProv 
         BackColor       =   &H00BF6624&
         Caption         =   "Uno"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1800
         TabIndex        =   13
         Top             =   300
         Width           =   615
      End
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2520
         TabIndex        =   12
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   75
         TabIndex        =   15
         Top             =   525
         Visible         =   0   'False
         Width           =   3870
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   1410
      Left            =   8250
      TabIndex        =   6
      Top             =   150
      Width           =   1260
      Begin VB.OptionButton optTodosTipos 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   9
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   8
         Top             =   975
         Width           =   675
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   180
         TabIndex        =   7
         Top             =   650
         Width           =   675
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
      Height          =   840
      Left            =   300
      TabIndex        =   1
      Top             =   1650
      Width           =   4185
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   345
         Left            =   525
         TabIndex        =   2
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   609
         _Version        =   393216
         Format          =   69992449
         CurrentDate     =   41120
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   345
         Left            =   2370
         TabIndex        =   3
         Top             =   330
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   609
         _Version        =   393216
         Format          =   69992449
         CurrentDate     =   41120
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2190
         TabIndex        =   5
         Top             =   390
         Width           =   285
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   4
         Top             =   390
         Width           =   435
      End
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   1125
      TabIndex        =   0
      Top             =   1200
      Width           =   2175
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
      Left            =   300
      TabIndex        =   10
      Top             =   1275
      Width           =   750
   End
End
Attribute VB_Name = "frmConsultaMovMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaMonedas()
    Dim rsMoneda As ADODB.Recordset
    Set rsMoneda = New ADODB.Recordset

    Dim i As Integer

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
    
    Dim varCadena As String
    Dim varFiltro As String
    Dim varOrden As String
    
    If Trim(cboMonedas.Text) = "" Then MsgBox "Indique una moneda.", vbCritical, "Mensaje": Exit Sub
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha final.", vbCritical, "Mensaje": dtpDel.SetFocus: Exit Sub
    If optUnProv Then If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
    If optUnConcepto Then If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto.", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    
    varFiltro = " where e.moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex) & " and (e.fechamov >= '" & FechaFormatoSQL(dtpDel.Value) & "' and e.fechamov <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    If optUnProv Then
        If Trim(txtProveedor) = "" Then MsgBox "Indique el proveedor.", vbCritical, "Mensaje": txtProveedor.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and e.proveedor = " & Val(txtProveedor)
    End If
    
    If optActivos Then varFiltro = varFiltro & " and e.estatus = 'A'"
    If optCancelados Then varFiltro = varFiltro & " and e.estatus = 'C'"
    
    If optA Then varFiltro = varFiltro & " and e.tipo = 'A'"
    If optB Then varFiltro = varFiltro & " and e.tipo = 'B'"
    
    If optEntradas Then varFiltro = varFiltro & " and c.efecto = 'E'"
    If optSalidas Then varFiltro = varFiltro & " and c.efecto = 'S'"
    If optUnConcepto Then
        If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto.", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
        varFiltro = varFiltro & " and e.concepto = " & Val(txtConcepto)
    End If
    
    If optOrdenFolio Then varOrden = " order by e.foliokardexmp "
    If optOrdenTipoDoc Then varOrden = " order by e.tipo "
    If optOrdenConcepto Then varOrden = " order by c.concepto "
    If optOrdenProveedor Then varOrden = " order by p.proveedor "
    
    If optConcentrado = True Then
        varCadena = "select e.FolioKardexMP, e.Tipo, c.cveConcepto, c.Concepto, a.cveAlmacen, a.Almacen, p.cveProveedor, p.Proveedor, e.Explosion, e.OC, isnull(m.cveMaquilador, 0) as cveMaquilador, isnull(m.maquilador, '') as maquilador, isnull(bp.CveBandaProd, 0) as cveBandaProd, isnull(bp.Banda, '') as BandaProd, isnull(emp.cveEmpleado, 0) as cveCortador, isnull(emp.Empleado, '') as Cortador, e.Referencia, e.FechaMov, e.Subtotal, e.Descuento, e.IVA, e.Total, mo.cveMoneda, mo.Moneda, e.Realizo, e.Recibio, e.Autorizo, e.Observaciones, e.Estatus, e.MotivoCancelacion " & _
            "from EncKardexMP e " & _
            "inner join Proveedores p on e.Proveedor = p.cveProveedor " & _
            "inner join ConceptosMovMP C ON E.Concepto = C.cveConcepto " & _
            "inner join Almacenes a on e.Almacen = a.cveAlmacen " & _
            "left join Maquiladoras m on e.Maquila = m.cveMaquilador " & _
            "inner join DetKardexMP d on e.FolioKardexMP = d.FolioKardexMP inner join Materiales mat on d.Material = mat.cveMaterial " & _
            "left join BandasProd bp on e.Banda = bp.cveDepartamento " & _
            "left join Empleados emp on e.Cortador = emp.cveEmpleado " & _
            "inner join Monedas mo on e.Moneda = mo.cveMoneda " & _
            varFiltro & _
            " group by e.FolioKardexMP, e.Tipo, c.cveConcepto, c.Concepto, a.cveAlmacen, a.Almacen, p.cveProveedor, p.Proveedor, e.Explosion, e.OC, m.cveMaquilador, m.maquilador, bp.CveBandaProd, bp.Banda, emp.cveEmpleado, emp.Empleado, e.Referencia, e.FechaMov, e.Subtotal, e.Descuento, e.IVA, e.Total, mo.cveMoneda, mo.Moneda, e.Realizo, e.Recibio, e.Autorizo, e.Observaciones, e.Estatus, e.MotivoCancelacion" & _
            varOrden
    Else
        varCadena = "select e.FolioKardexMP, e.Tipo, d.PU, d.Cantidad, d.Importe, c.cveConcepto, c.Concepto, a.cveAlmacen, a.Almacen, p.cveProveedor, p.Proveedor, e.Explosion, e.OC, isnull(m.cveMaquilador, 0) as cveMaquilador, isnull(m.maquilador, '') as maquilador, isnull(bp.CveBandaProd, 0) as cveBandaProd, isnull(bp.Banda, '') as BandaProd, isnull(emp.cveEmpleado, 0) as cveCortador, isnull(emp.Empleado, '') as Cortador, e.Referencia, mat.cveMaterial, mat.Material, e.FechaMov, e.Subtotal, e.Descuento, e.IVA, e.Total, mo.cveMoneda, mo.Moneda, e.Realizo, e.Recibio, e.Autorizo, e.Observaciones, e.Estatus, e.MotivoCancelacion " & _
        "from EncKardexMP e " & _
        "inner join Proveedores p on e.Proveedor = p.cveProveedor " & _
        "inner join ConceptosMovMP C ON E.Concepto = C.cveConcepto " & _
        "inner join Almacenes a on e.Almacen = a.cveAlmacen " & _
        "left join Maquiladoras m on e.Maquila = m.cveMaquilador " & _
        "inner join DetKardexMP d on e.FolioKardexMP = d.FolioKardexMP inner join Materiales mat on d.Material = mat.cveMaterial " & _
        "left join BandasProd bp on e.Banda = bp.cveDepartamento " & _
        "left join Empleados emp on e.Cortador = emp.cveEmpleado " & _
        "inner join Monedas mo on e.Moneda = mo.cveMoneda " & _
        varFiltro & varOrden
    End If
    
    sprDet.MaxRows = 0
    
    If optConsulta Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
    
        rs.Open varCadena, de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
                
            With sprDet
            If optDesglozado = True Then
                Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!foliokardexmp
                    .Col = 2: .Text = rs!tipo
                    .Col = 3: .Text = rs!Concepto
                    .Col = 4: .Text = rs!Almacen
                    .Col = 5: .Text = rs!Proveedor
                    .Col = 6: .Text = rs!explosion
                    .Col = 7: .Text = rs!oc
                    .Col = 8: .Text = rs!maquilador
                    .Col = 9: .Text = rs!bandaprod
                    .Col = 10: .Text = rs!cortador
                    .Col = 11: .Text = rs!cvematerial
                    .Col = 12: .Text = rs!Material
                    .Col = 13: .Text = rs!referencia
                    .Col = 14: .Text = rs!fechamov
                    .Col = 15: .Text = Format(rs!subTotal, "#,##0.00")
                    .Col = 16: .Text = Format(rs!descuento, "#,##0.00")
                    .Col = 17: .Text = Format(rs!IVA, "#,##0.00")
                    .Col = 18: .Text = Format(rs!Total, "#,##0.00")
                    .Col = 19: .Text = rs!Moneda
                    .Col = 20: .Text = rs!realizo
                    .Col = 21: .Text = rs!recibio
                    .Col = 22: .Text = rs!autorizo
                    .Col = 23: .Text = rs!OBServaciones
                    .Col = 24: If rs!Estatus = "A" Then .Text = "ACTIVA" Else .Text = "CANCELADA"
                    .Col = 25: .Text = rs!motivocancelacion
                    .Col = 26: .Text = Format(rs!PU, "#,##0.00")
                    .Col = 27: .Text = Format(rs!Cantidad, "#,##0.00")
                    .Col = 28: .Text = Format(rs!Importe, "#,##0.00")
                    
                    rs.MoveNext
                Loop
                Else
                    Do While Not rs.EOF
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                    .Col = 1: .Text = rs!foliokardexmp
                    .Col = 2: .Text = rs!tipo
                    .Col = 3: .Text = rs!Concepto
                    .Col = 4: .Text = rs!Almacen
                    .Col = 5: .Text = rs!Proveedor
                    .Col = 6: .Text = rs!explosion
                    .Col = 7: .Text = rs!oc
                    .Col = 8: .Text = rs!maquilador
                    .Col = 9: .Text = rs!bandaprod
                    .Col = 10: .Text = rs!cortador
                    .Col = 11: '.Text = rs!cvematerial'
                    .Col = 12: '.Text = rs!material
                    .Col = 13: .Text = rs!referencia
                    .Col = 14: .Text = rs!fechamov
                    .Col = 15: .Text = Format(rs!subTotal, "#,##0.00")
                    .Col = 16: .Text = Format(rs!descuento, "#,##0.00")
                    .Col = 17: .Text = Format(rs!IVA, "#,##0.00")
                    .Col = 18: .Text = Format(rs!Total, "#,##0.00")
                    .Col = 19: .Text = rs!Moneda
                    .Col = 20: .Text = rs!realizo
                    .Col = 21: .Text = rs!recibio
                    .Col = 22: .Text = rs!autorizo
                    .Col = 23: .Text = rs!OBServaciones
                    .Col = 24: If rs!Estatus = "A" Then .Text = "ACTIVA" Else .Text = "CANCELADA"
                    .Col = 25: .Text = rs!motivocancelacion
                    
                    rs.MoveNext
                Loop
                End If
                
            End With
        End If
    Else
        If optConcentrado = True Then
            With arConsultaMovMP
                .adoDatos.ConnectionString = de.cn.ConnectionString
                .adoDatos.Source = varCadena
                
                .PageSettings.TopMargin = 800
                .PageSettings.LeftMargin = 400
                .PageSettings.RightMargin = 10
                .PageSettings.BottomMargin = 300
                
                .lblParam1 = "Movimientos del  " & dtpDel.Value & "  al  " & dtpAl.Value
                If optUnProv Then .lblParam2 = "Proveedor  :  " & lblProveedor Else .lblParam2 = "Proveedor  :  TODOS"
                
                If optTodosEstatus Then .lblParam3 = "Todos los estatus"
                If optActivos Then .lblParam3 = "Solo ACTIVOS"
                If optCancelados Then .lblParam3 = "Solo CANCELADOS"
                
                If optTodosTipos Then .lblParam4 = "Tipo de documentos :  TODOS"
                If optA Then .lblParam4 = "Tipo de documentos :  SOLO  A"
                If optB Then .lblParam4 = "Tipo de documentos :  SOLO  B"
                
                If optTodosConceptos Then .lblParam5 = "Todos los conceptos"
                If optEntradas Then .lblParam5 = "Solo conceptos de entradas"
                If optSalidas Then .lblParam5 = "Solo conceptos de salidas"
                
                If optUnConcepto Then .lblParam5 = "Solo el concepto  " & lblConcepto
                
                .lblFecImp = FechaYHoraNormalServidor
                .Show
            End With
        Else
            With arComprasDetalladas
                If optUnConcepto = True Then
                    .fConcepto = lblConcepto.Caption
                ElseIf optTodosConceptos = True Then
                    .fConcepto = "Todos los conceptos"
                ElseIf optEntradas = True Then
                    .fConcepto = "Solo Entradas"
                ElseIf optSalidas = True Then
                    .fConcepto = "Solo Salidas"
                End If
                .fDel = "Desde " & dtpDel.Value
                .fAl = "Hasta " & dtpAl.Value
                If optA Then .fTipo = "SOLO  A"
                If optB Then .fTipo = "SOLO  B"
                If optTodosTipos Then .fTipo = "Todos los tipos"
                .DControl.ConnectionString = de.cn.ConnectionString
                .DControl.Source = varCadena
                .Show
            End With
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub


'''Private Sub Command1_Click()
'''
'''    With arComprasDetalladas
'''        Dim varFiltro, Consulta As String
'''        If optADet = True Then
'''            varFiltro = " and tipo = 'A' "
'''            .fTipo = "A"
'''
'''        ElseIf optBDet = True Then
'''            varFiltro = " and tipo = 'B' "
'''            .fTipo = "B"
'''        Else
'''            varFiltro = ""
'''            .fTipo = "A y B"
'''        End If
'''
'''        If chkUnoDet.Value = 1 Then
'''            varFiltro = varFiltro & " And cveProveedor = " & txtProv.Text
'''        End If
'''
'''        Consulta = "Select ek.fechamov, ek.FolioKardexMP, ek.Tipo, ek.referencia, dk.PU, dk.Cantidad, dk.importe, ek.Concepto, cm.Concepto, p.cveProveedor, p.Proveedor, m.Material  from EncKardexMP ek inner join ConceptosMovMP cm on ek.Concepto = cm.cveConcepto inner join Proveedores p on ek.Proveedor = p.cveProveedor " & _
'''                   "inner join DetKardexMP dk on ek.FolioKardexMP = dk.FolioKardexMP inner join Materiales M on dk.Material = m.cveMaterial where ek.fechamov between '" & FechaFormatoSQL(dtpDelDet.Value) & "' and '" & FechaFormatoSQL(dtpAlDet.Value) & "' And ek.Concepto = 6 " & varFiltro & " order by ek.FechaMov, ek.FolioKardexMP, ek.tipo, ek.proveedor"
'''
'''        .DControl.ConnectionString = de.cn.ConnectionString
'''        .DControl.Source = Consulta
'''        .PageSettings.TopMargin = 800
'''        .PageSettings.LeftMargin = 400
'''        .PageSettings.RightMargin = 10
'''        .PageSettings.BottomMargin = 300
'''        .fDel = "Del " & dtpDelDet.Value
'''        .fAl = "Al " & dtpAlDet.Value
'''        .Show
'''    End With
'''End Sub

Private Sub Form_Load()
    On Error GoTo error
    dtpDel.Value = Date
    dtpAl.Value = Date
    LlenaMonedas
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Height = Me.Height - 4000
    sprDet.Width = Me.Width - 900
End Sub



Private Sub optEntradas_Click()
    txtConcepto.Visible = False
    lblConcepto.Visible = False
End Sub

Private Sub optSalidas_Click()
    txtConcepto.Visible = False
    lblConcepto.Visible = False
End Sub

Private Sub optTodosConceptos_Click()
    txtConcepto.Visible = False
    lblConcepto.Visible = False
End Sub

Private Sub optTodosProvee_Click()
    txtProveedor.Visible = False
    lblProveedor = ""
End Sub

Private Sub optUnProvee_Click()
    txtProveedor.Visible = True
    lblProveedor.Visible = True
End Sub

Private Sub optUnConcepto_Click()
    txtConcepto.Visible = True
    lblConcepto.Visible = True
    
    txtConcepto = ""
    txtConcepto.SetFocus
End Sub

Private Sub optUnProv_Click()
    txtProveedor.Visible = True
    lblProveedor.Visible = True
    
    lblProveedor = ""
    txtProveedor.SetFocus
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtConcepto_Change()
    lblConcepto = ""
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtConcepto) = "" Then
            varcveAyuda = ""
            varAyudaCatalogo = "ConceptosMP"
            frmAyudaCatalogos.Show 1
            txtConcepto = varcveAyuda
        End If
        
        txtConcepto_Validate True
        If Trim(txtConcepto) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtConcepto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from conceptosmovmp where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
    Else
        MsgBox "No existe concepto con la clave indicada.", vbCritical, "Mensaje"
        txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_Change()
     lblProveedor = ""
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error

    If KeyAscii = 13 Then
        If Trim(txtProveedor) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1

            txtProveedor = varcveAyuda
        End If

        txtProveedor_Validate True
        If Trim(txtProveedor) <> "" Then btnImprimir.SetFocus
        Exit Sub
    End If

    ValidaSoloNumero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProveedor_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProveedor) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from proveedores  where cveProveedor = " & Val(txtProveedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProveedor = rs!cveProveedor
        lblProveedor = rs!Proveedor
        btnImprimir.SetFocus
    Else
        MsgBox "No existe proveedor con esta clave", vbCritical, "Mensaje"
        txtProveedor = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

