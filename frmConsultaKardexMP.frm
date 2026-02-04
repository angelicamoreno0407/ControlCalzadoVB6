VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaKardexMp 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de kardex MP"
   ClientHeight    =   9330
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9330
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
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
      Height          =   885
      Left            =   10875
      TabIndex        =   40
      Top             =   675
      Width           =   4110
      Begin VB.CheckBox chkCancela 
         BackColor       =   &H00BF6624&
         Caption         =   "No mostrar Cancelaciones"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   300
         TabIndex        =   41
         Top             =   300
         Width           =   3240
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Almacén"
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
      Left            =   6900
      TabIndex        =   35
      Top             =   675
      Width           =   3615
      Begin VB.OptionButton optTodosAlmacenes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   225
         TabIndex        =   38
         Top             =   300
         Value           =   -1  'True
         Width           =   1065
      End
      Begin VB.OptionButton optUnAlmacen 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   200
         Left            =   1350
         TabIndex        =   37
         Top             =   300
         Width           =   1065
      End
      Begin VB.TextBox txtAlmacen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         TabIndex        =   36
         Top             =   225
         Visible         =   0   'False
         Width           =   765
      End
      Begin VB.Label lblAlmacen 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   39
         Top             =   525
         Width           =   3315
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmConsultaKardexMP.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmConsultaKardexMP.frx":051B
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaKardexMP.frx":0DE5
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4545
      TabIndex        =   22
      Top             =   1695
      Width           =   6330
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   900
         TabIndex        =   23
         Top             =   180
         Width           =   1215
      End
      Begin VB.Label lblMaterial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2175
         TabIndex        =   25
         Top             =   225
         Width           =   4080
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Material:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   240
         Width           =   855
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
      Height          =   675
      Left            =   345
      TabIndex        =   13
      Top             =   2415
      Width           =   10215
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1920
         TabIndex        =   16
         Top             =   240
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.OptionButton optUnProvee 
         BackColor       =   &H00BF6624&
         Caption         =   "Uno"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1200
         TabIndex        =   15
         Top             =   300
         Width           =   615
      End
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
      Begin VB.Label lblProveedor 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   3240
         TabIndex        =   17
         Top             =   300
         Visible         =   0   'False
         Width           =   6495
      End
   End
   Begin VB.Frame frmTipo 
      BackColor       =   &H00BF6624&
      Caption         =   "Tipo"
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
      Height          =   675
      Left            =   4305
      TabIndex        =   9
      Top             =   915
      Visible         =   0   'False
      Width           =   2475
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1740
         TabIndex        =   12
         Top             =   300
         Width           =   435
      End
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1020
         TabIndex        =   11
         Top             =   300
         Width           =   615
      End
      Begin VB.OptionButton optTodasEntradas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todas"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   300
         Value           =   -1  'True
         Width           =   855
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   345
      TabIndex        =   4
      Top             =   1695
      Width           =   4155
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   495
         TabIndex        =   5
         Top             =   180
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   67502081
         CurrentDate     =   43116
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2430
         TabIndex        =   6
         Top             =   195
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   67502081
         CurrentDate     =   43297
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Del:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   270
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "al:"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2145
         TabIndex        =   7
         Top             =   255
         Width           =   195
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Consulta"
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
      Height          =   675
      Left            =   345
      TabIndex        =   0
      Top             =   915
      Width           =   3855
      Begin VB.OptionButton optEntradasySalidas 
         BackColor       =   &H00BF6624&
         Caption         =   "Ambos"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optSalidas 
         BackColor       =   &H00BF6624&
         Caption         =   "Salidas"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2640
         TabIndex        =   2
         Top             =   300
         Width           =   855
      End
      Begin VB.OptionButton optEntradas 
         BackColor       =   &H00BF6624&
         Caption         =   "Entradas"
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1380
         TabIndex        =   1
         Top             =   300
         Width           =   975
      End
   End
   Begin FPSpreadADO.fpSpread sprEntradasYSalidas 
      Height          =   5475
      Left            =   285
      TabIndex        =   18
      Top             =   3675
      Width           =   19905
      _Version        =   524288
      _ExtentX        =   35110
      _ExtentY        =   9657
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
      MaxCols         =   16
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaKardexMP.frx":16AF
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Existencia inicial al:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   300
      TabIndex        =   34
      Top             =   3300
      Width           =   2280
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Existencia al corte:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   11895
      TabIndex        =   33
      Top             =   3300
      Width           =   1935
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Salidas:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   9405
      TabIndex        =   32
      Top             =   3300
      Width           =   975
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Entradas:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   6795
      TabIndex        =   31
      Top             =   3300
      Width           =   1155
   End
   Begin VB.Label lblTEntrada 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00F9F2D5&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   7905
      TabIndex        =   28
      Top             =   3270
      Width           =   1320
   End
   Begin VB.Label lblTExistencia 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00F9F2D5&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   13875
      TabIndex        =   27
      Top             =   3270
      Width           =   1410
   End
   Begin VB.Label lblTSalida 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00F9F2D5&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   10425
      TabIndex        =   26
      Top             =   3270
      Width           =   1320
   End
   Begin VB.Label lblFecha 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   315
      Left            =   2700
      TabIndex        =   21
      Top             =   3270
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000E&
      BackStyle       =   0  'Transparent
      Caption         =   "="
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   4155
      TabIndex        =   20
      Top             =   3270
      Width           =   195
   End
   Begin VB.Label lblExistencia 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   4500
      TabIndex        =   19
      Top             =   3270
      Width           =   1695
   End
End
Attribute VB_Name = "frmConsultaKardexMp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Existencia()
    Dim varEntradas As Double
    Dim Varsalidas As Double
    Dim varExistencia As Double
    Dim varExistenciaES As Double
    Dim varExistenciaTotal As Double
    
    Dim r As Double
    
    varExistenciaTotal = Val(Format(lblExistencia.Caption, "#0.00"))
    
'    varExisteciaInicial = lblExistencia
    If sprEntradasYSalidas.MaxRows > 0 Then
        With sprEntradasYSalidas
            For r = 1 To .MaxRows
                .Row = r
                .Col = 11: varEntradas = Val(.Text)
                .Col = 12: Varsalidas = Val(.Text)
                
                ' acumulo para obtener el total de existencia al final
                varExistenciaTotal = (varExistenciaTotal + varEntradas) - Varsalidas
                
                If .Row = 1 Then
                    varExistenciaES = (lblExistencia + varEntradas - Varsalidas)
                    .Col = 15: .Text = Format((varExistenciaES), "#,#0.00")
                Else
                    .Row = r - 1
                    .Col = 15: varExistencia = Val(.Text)
                    .Row = r
                    varExistenciaES = (varExistencia + varEntradas - Varsalidas)
                    .Col = 15:  .Text = Format((varExistenciaES), "#,#0.00")

                End If
            Next
            
            lblTExistencia = Format(varExistenciaTotal, "#,##0.00")
        End With
    End If
End Sub


Private Sub ExistenciaInicial()
    Dim varFiltro As String
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim varInvIni As Double
    
    If optUnAlmacen Then varFiltro = " and ek.almacen = " & Val(txtAlmacen)
    
    '' lleno mi existencia inicial
    If rs.State = 1 Then rs.Close
    rs.Open "select k.Material, sum(k.entrada) as entrada, sum(k.salida) as salida " & _
        "from ( " & _
            "select  ek.FolioKardexMP, ek.fechamov, material, dk.Cantidad as entrada, 0 as salida " & _
            "from enckardexmp ek " & _
            "inner join DetKardexMP dk on ek.FolioKardexMP = dk.foliokardexmp  " & _
            "inner join conceptosmovmp c on ek.concepto = c.cveconcepto " & _
            "where c.efecto = 'E' and ek.estatus = 'A' " & varFiltro & _
            "Union " & _
            "select  ek.FolioKardexMP, ek.FechaMov, material, 0 as entrada, dk.Cantidad as Salida " & _
            "from enckardexmp ek " & _
            "inner join DetKardexMP dk on ek.FolioKardexMP = dk.foliokardexmp " & _
            "inner join conceptosmovmp c on ek.concepto = c.cveconcepto " & _
            "where c.efecto = 'S' and ek.estatus = 'A' " & varFiltro & _
            ") K " & _
            "where cast(k.FechaMov as date)  <  '" & FechaFormatoSQL(dtpDel.Value) & "'  and  k.material = " & Val(txtMaterial) & _
            "group by  k.Material ", de.cn, adOpenKeyset, adLockReadOnly
            
    If rs.RecordCount > 0 Then
        lblExistencia = Format((rs!Entrada - rs!Salida), "#,#0.00")
        varInvIni = rs!Entrada - rs!Salida
    Else
        lblExistencia = 0
        varInvIni = 0
    End If
    
    ''lleno etiquetas de totales finales
    If rs.State = 1 Then rs.Close
    rs.Open "select  k.Material, sum(k.entrada) as entrada, sum(k.salida) as salida from " & _
            "( " & _
            "   select ek.fechamov, material, dk.Cantidad as entrada, 0 as salida,dk.FolioKardexMP,dk.Renglon from enckardexmp ek " & _
            "   inner join DetKardexMP dk on ek.FolioKardexMP = dk.foliokardexmp  " & _
            "   inner join conceptosmovmp c on ek.concepto = c.cveconcepto " & _
            "   where c.efecto = 'E'" & varFiltro & _
            "Union " & _
            "    select ek.FechaMov, material, 0 as entrada, dk.Cantidad as Salida,dk.FolioKardexMP,dk.Renglon from enckardexmp ek " & _
            "    inner join DetKardexMP dk on ek.FolioKardexMP = dk.foliokardexmp " & _
            "    inner join conceptosmovmp c on ek.concepto = c.cveconcepto " & _
            "    where c.efecto = 'S' " & varFiltro & _
            ") K " & _
            "where  cast (k.FechaMov as date)  > = '" & FechaFormatoSQL(dtpDel.Value) & "' and  cast (k.FechaMov as date)  < = '" & FechaFormatoSQL(dtpAl.Value) & "'  and  k.material = " & Val(txtMaterial) & " " & _
            "group by  k.Material ", de.cn, adOpenKeyset, adLockReadOnly
            
    If rs.RecordCount > 0 Then
        lblTEntrada = Format((rs!Entrada), "#,#0.00")
        lblTSalida = Format((rs!Salida), "#,#0.00")
        lblTExistencia = Format((varInvIni + (rs!Entrada - rs!Salida)), "#,#0.00")
    End If
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    Dim rs As ADODB.Recordset
    Dim varFiltro As String
    Dim r As Double
    
    Set rs = New ADODB.Recordset
    
    txtMaterial_Validate True
    
    sprEntradasYSalidas.MaxRows = 0
    sprEntradasYSalidas.MaxRows = 1
    If Trim(txtMaterial) = "" Then MsgBox "Indique el material", vbCritical, "Mensaje": txtMaterial.SetFocus: Exit Sub
    
    varFiltro = "where (  dk.material = '" & Trim(txtMaterial) & "' and cast(ek.fechamov as date) >= '" & FechaFormatoSQL(dtpDel.Value) & "' and cast(ek.fechamov as date)  <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
   
    If optUnAlmacen Then
        If Trim(txtAlmacen) = "" Then MsgBox "Indique el almacén.", vbCritical, "Mensaje": txtAlmacen.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and ek.almacen = " & Val(txtAlmacen)
    End If
    
    If optEntradasySalidas = True Then '' lleno mi existencia inicial, lo puse como función
        If optEntradasySalidas = True Then ExistenciaInicial
        lblFecha = dtpDel
    End If
    
    If optUnProvee = True Then varFiltro = varFiltro & " and eK.Proveedor = '" & Trim(txtProveedor) & "'"
    If optA Then varFiltro = varFiltro & " and ek.Tipo = 'A'"
    If optB Then varFiltro = varFiltro & " and ek.tipo = 'B'"
    If optEntradas = True Then varFiltro = varFiltro & " and c.efecto = 'E'"
    If optSalidas = True Then varFiltro = varFiltro & " and c.efecto = 'S'"
    If chkCancela = 1 Then varFiltro = varFiltro & " and ek.estatus = 'A' and ek.concepto<>7 "
    varFiltro = varFiltro & " and dk.cantidad<>0 "
    rs.Open "select  ek.estatus,ek.oc,ek.fechamov, ek.explosion, ek.concepto as cveConcepto, c.concepto, ek.tipo, ek.FolioKardexMP, ek.referencia, ek.proveedor as cveProveedor, " & _
        " p.proveedor, dk.material as cveMaterial, m.material,  c.efecto,dk.cantidad, u.unidad, dk.pu ,ek.estatus " & _
        "from enckardexmp ek " & _
        "inner join DetKardexMP  dk on  ek.FolioKardexMP = dk.FolioKardexMP " & _
        "inner join materiales m  on dk.Material = m.cveMaterial " & _
        "inner join unidadesmp u on m.UnidadCpa = u.cveUnidad " & _
        "inner join proveedores p on ek.proveedor = p.cveproveedor " & _
        "inner join conceptosmovmp c on ek.concepto = c.cveconcepto " & _
        varFiltro & _
        "order by ek.foliokardexmp ", de.cn, adOpenKeyset, adLockReadOnly
    
     If rs.RecordCount > 0 Then
        With sprEntradasYSalidas
            .MaxRows = rs.RecordCount
            rs.MoveFirst
            r = 1
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!Fechamov
                .Col = 2: .Text = rs!Explosion
                .Col = 3: .Text = rs!Concepto
                .Col = 4: .Text = rs!tipo
                .Col = 5: .Text = rs!foliokardexmp
                .Col = 6: .Text = rs!referencia
                .Col = 7: .Text = rs!Proveedor
                .Col = 8: .Text = rs!oc
                .Col = 9: .Text = rs!cvematerial
                .Col = 10: .Text = rs!Material
                .Col = 16: .Text = rs!Estatus
                If rs!Efecto = "S" Then
                    .Col = 12: .Text = Format(rs!Cantidad, "#,#0.00")
                Else
                    .Col = 11: .Text = Format(rs!Cantidad, "#,#0.00")
                End If
    
                .Col = 13: .Text = rs!unidad
               
                .Col = 14: .Text = Format(rs!PU, "#,##0.00")
                
                rs.MoveNext
                r = r + 1
            Loop
        End With
    End If
    
    '' Calculo existencias
    If optEntradasySalidas = True Then Existencia
    ''
   
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub dtpAl_Click()
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
    sprEntradasYSalidas.MaxRows = 0
End Sub

Private Sub dtpDel_Click()
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
    sprEntradasYSalidas.MaxRows = 0
End Sub

Private Sub Form_Load()
    dtpDel = Date
    dtpAl = Date
End Sub

Private Sub Form_Resize()
'    On Error Resume Next
'    sprEntradasYSalidas.Height = Me.Height - 5000
'    sprEntradasYSalidas.Width = Me.Width - 900
End Sub

Private Sub optA_Click()
    sprEntradasYSalidas.MaxRows = 0
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
End Sub

Private Sub optB_Click()
    sprEntradasYSalidas.MaxRows = 0
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
End Sub

Private Sub optEntradas_Click()
    sprEntradasYSalidas.MaxRows = 0
    lblExistencia = ""
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
    frmProveedor.Visible = True
    frmTipo.Visible = True
End Sub

Private Sub optEntradasySalidas_Click()
     sprEntradasYSalidas.MaxRows = 0
    lblExistencia = ""
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
    frmProveedor.Visible = False
    frmTipo.Visible = False
End Sub

Private Sub optSalidas_Click()
    sprEntradasYSalidas.MaxRows = 0
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
    frmProveedor.Visible = False
    frmTipo.Visible = False
End Sub

Private Sub optTodasEntradas_Click()
    sprEntradasYSalidas.MaxRows = 0
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
End Sub

Private Sub optTodosAlmacenes_Click()
    txtAlmacen.Visible = False
End Sub

Private Sub optTodosProvee_Click()
    txtProveedor.Visible = False
    lblProveedor = ""
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    sprEntradasYSalidas.MaxRows = 0
End Sub

Private Sub optUnAlmacen_Click()
    txtAlmacen.Visible = True
    txtAlmacen.SetFocus
End Sub

Private Sub optUnProvee_Click()
    txtProveedor.Visible = True
    lblProveedor.Visible = True
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    sprEntradasYSalidas.MaxRows = 0
End Sub

Private Sub txtAlmacen_Change()
    lblAlmacen = ""
    sprEntradasYSalidas.MaxRows = 0
    lblTEntrada = ""
    lblTSalida = ""
End Sub

Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    'If lblIndica <> "NUEVO" Then MsgBox "No se permite editar movimientos. ", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    If KeyAscii = 13 Then
        If Trim(txtAlmacen) = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtAlmacen = varcveAyuda
        End If
        
        txtAlmacen_Validate True
        If Trim(txtAlmacen) <> "" Then btnMostrar.SetFocus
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
    Else
        MsgBox "No existe concepto con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtMaterial_Change()
    lblMaterial = ""
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
    sprEntradasYSalidas.MaxRows = 0
End Sub
Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            varAyudaCatalogo = "Materiales"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtMaterial = varcveAyuda
        End If
        
        txtMaterial_Validate True
        'txtCantidad.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsExi As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Set rsExi = New ADODB.Recordset
    
    
    rs.Open "select * from materiales  Where cveMaterial = " & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMaterial = rs!cvematerial
        lblMaterial = rs!Material
    Else
        MsgBox "No existe material con esta clave", vbCritical, "Mensaje"
        'txtConcepto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub txtProveedor_Change()
    lblProveedor = ""
    lblTEntrada = ""
    lblTSalida = ""
    lblTExistencia = ""
    lblExistencia = ""
    sprEntradasYSalidas.MaxRows = 0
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
        'txtConcepto.SetFocus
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
        btnMostrar.SetFocus
        
    Else
        MsgBox "No existe proveedor con esta clave", vbCritical, "Mensaje"
        txtProveedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



