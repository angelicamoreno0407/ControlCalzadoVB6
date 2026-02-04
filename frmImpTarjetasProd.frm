VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmImpTarjetasProd 
   BackColor       =   &H00BF6624&
   Caption         =   "Impresión de tarjetas de producción"
   ClientHeight    =   8580
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15495
   LinkTopic       =   "Form1"
   ScaleHeight     =   8580
   ScaleWidth      =   15495
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ninguno"
      Height          =   260
      Left            =   6900
      Style           =   1  'Graphical
      TabIndex        =   37
      Top             =   6225
      Width           =   990
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Todos"
      Height          =   260
      Left            =   6900
      Style           =   1  'Graphical
      TabIndex        =   36
      Top             =   5925
      Width           =   990
   End
   Begin VB.CommandButton btnTodosLotes 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Todos"
      Height          =   260
      Left            =   10950
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   900
      Width           =   990
   End
   Begin VB.CommandButton btnNingunLote 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ninguno"
      Height          =   260
      Left            =   10950
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   1275
      Width           =   990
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
      ForeColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   375
      TabIndex        =   22
      Top             =   5025
      Width           =   10590
      Begin VB.OptionButton optSinConsumos 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin Complementos y consumos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   7500
         TabIndex        =   35
         Top             =   225
         Value           =   -1  'True
         Width           =   3015
      End
      Begin VB.OptionButton optComplementos 
         BackColor       =   &H00BF6624&
         Caption         =   "Incluir Solo Complementos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   4350
         TabIndex        =   34
         Top             =   225
         Width           =   3015
      End
      Begin VB.OptionButton optResumido 
         BackColor       =   &H00BF6624&
         Caption         =   "Incluir Materiales, Consumos, Complementos"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   33
         Top             =   225
         Width           =   3915
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin encabezado de departamento"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   -2400
         TabIndex        =   23
         Top             =   150
         Width           =   2415
      End
   End
   Begin VB.CheckBox chkSinEncabezado 
      BackColor       =   &H00BF6624&
      Caption         =   "Sin encabezado de departamento"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   375
      TabIndex        =   21
      Top             =   1950
      Width           =   4065
   End
   Begin VB.Frame frmReporte 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   690
      Left            =   375
      TabIndex        =   17
      Top             =   4350
      Width           =   6465
      Begin VB.OptionButton optTodosRep 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos los reportes"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   20
         Top             =   300
         Value           =   -1  'True
         Width           =   1665
      End
      Begin VB.OptionButton optTarjetaProd 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo tarjeta de prod."
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1875
         TabIndex        =   19
         Top             =   300
         Width           =   1890
      End
      Begin VB.OptionButton optTarjetaSuela 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo tarjeta de suela"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3900
         TabIndex        =   18
         Top             =   300
         Width           =   2415
      End
   End
   Begin FPSpreadADO.fpSpread sprProv 
      Height          =   2415
      Left            =   375
      TabIndex        =   16
      Top             =   5625
      Visible         =   0   'False
      Width           =   6465
      _Version        =   524288
      _ExtentX        =   11404
      _ExtentY        =   4260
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
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmImpTarjetasProd.frx":0000
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Mostrar en tarjeta"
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
      TabIndex        =   12
      Top             =   975
      Width           =   5715
      Begin VB.OptionButton optDescCorta 
         BackColor       =   &H00BF6624&
         Caption         =   "Descripción corta"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3900
         TabIndex        =   15
         Top             =   300
         Width           =   1665
      End
      Begin VB.OptionButton optSinNombre 
         BackColor       =   &H00BF6624&
         Caption         =   "Sin nombre de cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1875
         TabIndex        =   14
         Top             =   300
         Width           =   1890
      End
      Begin VB.OptionButton optConNombre 
         BackColor       =   &H00BF6624&
         Caption         =   "Nombre de cliente"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   13
         Top             =   300
         Value           =   -1  'True
         Width           =   1665
      End
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      Height          =   735
      Left            =   750
      Picture         =   "frmImpTarjetasProd.frx":04BB
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtro"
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
      Height          =   2040
      Left            =   375
      TabIndex        =   7
      Top             =   2325
      Width           =   6465
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1725
         TabIndex        =   31
         Top             =   1575
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.CheckBox Check2 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo un estilo"
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   225
         TabIndex        =   30
         Top             =   1575
         Width           =   1290
      End
      Begin VB.TextBox txtProgramaAl 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   4350
         TabIndex        =   27
         Top             =   225
         Width           =   1440
      End
      Begin VB.TextBox txtProgramaDel 
         Alignment       =   2  'Center
         Height          =   320
         Left            =   2250
         TabIndex        =   0
         Top             =   225
         Width           =   1440
      End
      Begin VB.Frame fraLotes 
         BackColor       =   &H00BF6624&
         Caption         =   "Lotes"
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
         Left            =   1650
         TabIndex        =   8
         Top             =   600
         Visible         =   0   'False
         Width           =   4515
         Begin VB.TextBox txtLoteI 
            Alignment       =   2  'Center
            Height          =   320
            Left            =   525
            TabIndex        =   1
            Top             =   255
            Width           =   1665
         End
         Begin VB.TextBox txtLoteF 
            Alignment       =   2  'Center
            Height          =   320
            Left            =   2610
            TabIndex        =   2
            Top             =   255
            Width           =   1665
         End
         Begin VB.Label Label1 
            BackStyle       =   0  'Transparent
            Caption         =   "del"
            ForeColor       =   &H8000000E&
            Height          =   195
            Left            =   150
            TabIndex        =   10
            Top             =   310
            Width           =   360
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "al"
            ForeColor       =   &H8000000E&
            Height          =   195
            Left            =   2325
            TabIndex        =   9
            Top             =   310
            Width           =   210
         End
      End
      Begin VB.OptionButton optPorPrograma 
         BackColor       =   &H00BF6624&
         Caption         =   "Por programa"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   5
         Top             =   300
         Value           =   -1  'True
         Width           =   1290
      End
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   6
         Top             =   825
         Width           =   915
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2925
         TabIndex        =   32
         Top             =   1575
         Visible         =   0   'False
         Width           =   3540
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   3975
         TabIndex        =   29
         Top             =   300
         Width           =   210
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   1800
         TabIndex        =   28
         Top             =   300
         Width           =   360
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmImpTarjetasProd.frx":0918
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1500
      Picture         =   "frmImpTarjetasProd.frx":11E2
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprLotes 
      Height          =   4440
      Left            =   7050
      TabIndex        =   26
      Top             =   600
      Width           =   3840
      _Version        =   524288
      _ExtentX        =   6773
      _ExtentY        =   7832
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
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmImpTarjetasProd.frx":16FD
   End
End
Attribute VB_Name = "frmImpTarjetasProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaProv()
    If optPorLote Then
        If Trim(txtLoteI) = "" Then Exit Sub
        If Trim(txtLoteF) = "" Then Exit Sub
        
        If Val(txtLoteI) <= 0 Then MsgBox "Indique el lote inicial.", vbCritical, "Mensaje": txtLoteI.SetFocus: Exit Sub
        If Val(txtLoteF) <= 0 Then MsgBox "Indique el lote final.", vbCritical, "Mensaje": txtLoteF.SetFocus: Exit Sub
        If Val(txtLoteI) > Val(txtLoteF) Then MsgBox "El lote inicial debe ser menor o igual que el lote final.", vbCritical, "Mensaje": txtLoteI.SetFocus: Exit Sub
    End If
    
    If optPorPrograma Then
        If Trim(txtProgramaAl) = "" Or Trim(txtProgramaDel) = "" Then Exit Sub
        If Val(txtProgramaAl) <= 0 Or Val(txtProgramaDel) <= 0 Then MsgBox "Indique un programa válido.", vbCritical, "Mensaje": txtProgramaDel.SetFocus: Exit Sub
    End If
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varFiltro As String
    
    If optPorLote Then varFiltro = " where l.lote between " & Val(txtLoteI) & " and " & Val(txtLoteF)
    If optPorPrograma Then varFiltro = " where l.programa between " & Val(txtProgramaDel) & " and " & Val(txtProgramaAl)
    
    sprProv.MaxRows = 0
    
    rs.Open "select distinct cveProveedor, proveedor " & _
        "from ( " & _
            "select p.cveproveedor, p.proveedor " & _
            "from Lotes l " & _
            "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
            "inner join ConsumosXPieza c on dp.producto = c.producto " & _
            "inner join (select * from Materiales where suela = 1) m on c.material = m.cvematerial " & _
            "inner join Proveedores p on m.proveedor = p.cveproveedor " & _
            varFiltro & _
        ") d " & _
        "order by proveedor", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprProv
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!cveProveedor
                .Col = 2: .Text = rs!Proveedor
                .Col = 3: .Value = 1
                
                rs.MoveNext
            Loop
        End With
    End If
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    frmConsultaProgramasGenerados.Show
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim RSCONFIG As ADODB.Recordset
    Set RSCONFIG = New ADODB.Recordset
    RSCONFIG.Open "select * from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If RSCONFIG.RecordCount = 0 Then
        MsgBox "NO TIENE CONFIGURACIONES DEL SISTEMA ASIGANDAS. REVISE!!!", vbInformation, "REVISE"
        Exit Sub
    End If
    If RSCONFIG!etiquetanom20 = 1 Then varEtiquetaNom20 = 1 Else varEtiquetaNom20 = 0
    If optConNombre.Value = False And optSinNombre.Value = False And optDescCorta.Value = False Then MsgBox "Indique si se muestra el nombre, descripción corta o no se muestra información.", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim varProv As String
    Dim varEstilo As String
    Dim varPedido As Double
    Dim varAgrupados As Boolean
    varAgrupados = False
    Dim varDescLotes As String
    Dim varFiltro As String
    Dim varCadena As String
    Dim varDepto As String
    Dim r As Double
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If optPorPrograma Then
        With sprLotes
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                
                If .Value = 1 Then
                    .Col = 2
                    
                    If Trim(varFiltro) = "" Then
                        varFiltro = " where l.lote in(" & Val(.Text)
                        varDescLotes = "Lotes : (" & Val(.Text)
                    Else
                        varFiltro = varFiltro & ", " & Val(.Text)
                        varDescLotes = varDescLotes & ", " & Val(.Text)
                    End If
                End If
            Next
            
            If Trim(varFiltro) <> "" Then varFiltro = varFiltro & ")": varDescLotes = varDescLotes & ")" Else MsgBox "Indique por lo menos un lotes", vbCritical, "Mensaje": Exit Sub
        End With
    Else
        If Trim(txtLoteI) = "" Then MsgBox "Indique el lote inicial", vbCritical, "Mensaje": txtLoteI.SetFocus: Exit Sub
        If Trim(txtLoteF) = "" Then MsgBox "Indique el lote final", vbCritical, "Mensaje": txtLoteF.SetFocus: Exit Sub
        If Val(txtLoteI) > Val(txtLoteF) Then MsgBox "El lote inicial debe ser menor o igual que el lote final", vbCritical, "Mensaje": txtLoteI.SetFocus: Exit Sub
        
        varFiltro = " where l.lote between " & Val(txtLoteI) & " and " & Val(txtLoteF)
    End If
    If Check2.Value = 1 Then
        varEstilo = " and vwp.cveEstilo = " & txtEstilo
    End If
    
    
    de.cn.BeginTrans
    varTrans = True
    
    de.cn.Execute "delete tmpConsumosTarjeta"
    
    '   inicio de complementos  *************************************************************
    
    rs.Open "select distinct 'COMPLEMENTOS' as TipoCons, dp.producto, isnull(c.cveComplemento, 0) as cveComplemento, isnull(c.complemento, '') as Complemento, isnull(c.cveUnidad, 0) as cveunidad, isnull(c.Unidad, '') as unidad, isnull(c.Consumo, 0) as consumo, l.año, l.semana, l.programa,isnull(c.Pieza,'') as Pieza " & _
        "from lotes l " & _
        "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
        "left join ( " & _
            "select producto,  cvecomplemento , cp.complemento, ump.cveUnidad, ump.Unidad, cantidad as Consumo,pz.Pieza " & _
            "from ConsumoComplementosProd ccp " & _
            "inner join ComplementosProductos cp on ccp.Complemento = cp.cveComplemento " & _
            "inner join unidadesmp ump on cp.Unidad = ump.cveUnidad " & _
            "inner join PiezasConsumos pz on ccp.Pieza= pz.cvePieza " & _
            ") c on dp.Producto = c.Producto " & _
        varFiltro & _
        "order by dp.producto, complemento", de.cn, adOpenKeyset, adLockReadOnly
    Dim rs2 As ADODB.Recordset
    Set rs2 = New ADODB.Recordset
    rs2.Open "select distinct dp.producto " & _
        "from lotes l " & _
        "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
        "left join ( " & _
            "select producto,  cvecomplemento , cp.complemento, ump.cveUnidad, ump.Unidad, cantidad as Consumo " & _
            "from ConsumoComplementosProd ccp " & _
            "inner join ComplementosProductos cp on ccp.Complemento = cp.cveComplemento " & _
            "inner join unidadesmp ump on cp.Unidad = ump.cveUnidad " & _
            ") c on dp.Producto = c.Producto " & _
        varFiltro & _
        "order by dp.producto", de.cn, adOpenKeyset, adLockReadOnly
If rs2.RecordCount > 0 Then
Do While Not rs2.EOF
    rs.Filter = adFilterNone
    rs.Filter = "producto=" & rs2!producto & ""
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        Do While Not rs.EOF
            If RSCONFIG!formatotarjeta <> 3 Then
                For r = 1 To 2
                    If Not rs.EOF Then
                        If r = 1 Then
                            
                            varCadena = rs!producto & ", '" & rs!tipocons & "', '', '" & rs!pieza & "', '" & rs!complemento & "', '" & rs!unidad & "', " & rs!consumo
                        Else
                            varCadena = varCadena & ", '" & rs!pieza & "', '" & rs!complemento & "', '" & rs!unidad & "', " & rs!consumo
                        End If
                    Else
                        If r = 2 Then varCadena = varCadena & ", '', '', '', 0"
                    End If
                    
                    If r = 2 Then de.cn.Execute "insert tmpConsumosTarjeta values (" & varCadena & ")": varCadena = ""
                    If Not rs.EOF Then rs.MoveNext
                Next
            Else
                If Not rs.EOF Then
                    varCadena = rs!producto & ", '" & rs!tipocons & "', '', '" & rs!pieza & "', '" & rs!complemento & "', '" & rs!unidad & "', " & rs!consumo
                    varCadena = varCadena & ", '', '', '', 0"
                    de.cn.Execute "insert tmpConsumosTarjeta values (" & varCadena & ")": varCadena = ""
                    rs.MoveNext
                End If
            End If
         
        Loop
        
       
        
    Else
        'MsgBox "No existen consumos para los productos contenidos en la consulta", vbExclamation, "Mensaje"
    End If
    '   fin de complementos *****************************************
    rs2.MoveNext
Loop
End If
  rs.Filter = adFilterNone
    '  ----Consumos -----------------------------
    If rs.State = 1 Then rs.Close
    rs.Open "select distinct dp.producto, c.tipocons, c.Departamento, c.cvePieza, c.Pieza, c.cveMaterial, c.Material, c.cveUnidad, c.Unidad,c.cveunidad2,c.unidad2, c.Consumo, c.EquivalenciaUCosteo, c.EquivalenciaUCpa, ((c.consumo * c.EquivalenciaUCpa) / c.EquivalenciaUCosteo) as Consumo2 " & _
        "from lotes l " & _
        "inner join detpedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
        "left join ( " & _
            "select cxp.producto, 'CONSUMO' AS TipoCons, dpto.departamento, pc.cvepieza, pc.pieza, m.cvematerial, m.material, ump.cveunidad, ump.unidad,ump2.cveunidad as cveunidad2, ump2.unidad as unidad2, cxp.consumo, m.equivalenciaucosteo, m.equivalenciaucpa " & _
            "from (select * from consumosxpieza where imprimir = 1) cxp " & _
            "inner join piezasconsumos pc on cxp.pieza = pc.cvepieza " & _
            "inner join materiales m on cxp.material = m.cvematerial " & _
            "inner join UnidadesMP ump on m.UnidadCosteo = ump.cveUnidad " & _
            "inner join UnidadesMP ump2 on m.Unidadcpa = ump2.cveUnidad " & _
            "inner join DeptosProd dpto on cxp.departamento = dpto.cvedepartamento " & _
            ") c on dp.Producto = c.Producto " & _
        varFiltro & _
        "group by dp.producto, c.tipocons, c.Departamento, c.cvePieza, c.Pieza, c.cveMaterial, c.Material, c.cveUnidad, c.Unidad, c.Consumo,c.cveunidad2,c.unidad2, c.EquivalenciaUCosteo, c.EquivalenciaUCpa " & _
        "order by dp.producto, tipocons, departamento, pieza,  material", de.cn, adOpenKeyset, adLockReadOnly


    If rs.RecordCount > 0 Then
        rs.MoveFirst
'************* SI NO ESTA MARCADO CONSUMOS
If optResumido Or optComplementos Then
        Do While Not rs.EOF
            If IsNull(rs!Departamento) Then
                MsgBox "Los consumos no tienen activa la funcion de imprimir. NO SE IMPRIMIRAN TARJETAS CON CONSUMOS", vbCritical, "V E R I F I Q U E "
                de.cn.RollbackTrans
                Exit Sub
            End If
            varDepto = rs!Departamento
            If RSCONFIG!formatotarjeta <> 3 Then
            
            For r = 1 To 2
                If Not rs.EOF Then
                    
                    If RSCONFIG!unidadtarjetaprod = "Costeo" Then
                        If rs!Departamento = varDepto Then
                            If r = 1 Then
                                varCadena = rs!producto & ", '" & rs!tipocons & "', '" & rs!Departamento & "', '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad & "', " & rs!consumo
                            Else
                                varCadena = varCadena & ", '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad & "', " & rs!consumo
                            End If
                        Else
                            If r = 2 Then
                                varCadena = varCadena & ", '', '', '', 0"
                                de.cn.Execute "insert tmpConsumosTarjeta values (" & varCadena & ")"
    
                                varCadena = rs!producto & ", '" & rs!tipocons & "', '" & rs!Departamento & "', '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad & "', " & rs!consumo
                                varDepto = rs!Departamento
                                r = 1
                            End If
                        End If
                    Else
                        If rs!Departamento = varDepto Then
                            If r = 1 Then
                                varCadena = rs!producto & ", '" & rs!tipocons & "', '" & rs!Departamento & "', '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad2 & "', " & rs!consumo2
                            Else
                                varCadena = varCadena & ", '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad2 & "', " & rs!consumo2
                            End If
                        Else
                            If r = 2 Then
                                varCadena = varCadena & ", '', '', '', 0"
                                de.cn.Execute "insert tmpConsumosTarjeta values (" & varCadena & ")"
    
                                varCadena = rs!producto & ", '" & rs!tipocons & "', '" & rs!Departamento & "', '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad2 & "', " & rs!consumo2
                                varDepto = rs!Departamento
                                r = 1
                            End If
                        End If
                    End If
                    
                Else
                    If r = 2 Then
                        varCadena = varCadena & ", '', '', '', 0"
                    End If
                End If

                If r = 2 Then de.cn.Execute "insert tmpConsumosTarjeta values (" & varCadena & ")": varCadena = ""
                If Not rs.EOF Then rs.MoveNext
            Next
            Else 'si si es el formato 3
                If RSCONFIG!unidadtarjetaprod = "Costeo" Then
                        
                    varCadena = rs!producto & ", '" & rs!tipocons & "', '" & rs!Departamento & "', '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad & "', " & rs!consumo
                    varCadena = varCadena & ", '', '', '', 0"
                    de.cn.Execute "insert tmpConsumosTarjeta values (" & varCadena & ")"
                Else
                    varCadena = rs!producto & ", '" & rs!tipocons & "', '" & rs!Departamento & "', '" & rs!pieza & "', '" & rs!Material & "', '" & rs!unidad2 & "', " & rs!consumo2
                    varCadena = varCadena & ", '', '', '', 0"
                    de.cn.Execute "insert tmpConsumosTarjeta values (" & varCadena & ")"
                End If
                rs.MoveNext
                                        
            
            End If
        Loop
        '**********FIN SI NO ESTA MARCADO CONSUMOS
        If optComplementos Then
            de.cn.Execute "delete from tmpConsumosTarjeta where tipocons='CONSUMO'"
        End If
    End If
    Else
        MsgBox "No existen consumos para los productos contenidos en la consulta", vbExclamation, "Mensaje"
    End If
    
    If varAgrupados Then MsgBox "Se detectaron pedidos agrupados en un solo lote, por lo que los reportes se imprimirán sin cliente.", vbExclamation, "Advertencia"
    
    If optTarjetaSuela Then
        With sprProv
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value = 1 Then
                    .Col = 1
                    If Trim(varProv) = "" Then
                        varProv = " and m.cveproveedor in(" & Val(.Text)
                    Else
                        varProv = varProv & ", " & Val(.Text)
                    End If
                End If
            Next
            
            If Trim(varProv) <> "" Then
                varProv = varProv & ")"
            Else
                MsgBox "Debe seleccionar por lo menos un proveedor.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            End If
        End With
    End If
    'aqui a ver que pasa si borro complementos
        de.cn.Execute "delete from tmpConsumosTarjeta where tipocons='COMPLEMENTOS' and consumo1=0"
    
    
    'fin de a ver que pasa
   
  If RSCONFIG!formatotarjeta = 1 Then
               '***************************************************************************************formato artarjeta1*********************************************************
                If optTarjetaSuela.Value = False Then
              
                    With arTarjetaProd2
                        
                        If RSCONFIG!tamañofuente10tp Then
                            .Field60.Font.Size = 8
                            .Field61.Font.Size = 8
                            .Field62.Font.Size = 8
                            .Field63.Font.Size = 8
                            .Field69.Font.Size = 8
                            .Field70.Font.Size = 8
                            .Field71.Font.Size = 8
                            .Field72.Font.Size = 8
                        End If
                        
                        If RSCONFIG!mostrarcantconsumotp Then
                            .Field71.Visible = True
                            .Field72.Visible = True
                            .Field62.Visible = True
                            .Field63.Visible = True
                            
                        End If
                        If RSCONFIG!nomostrarcantconsumotp Then
                            .Field71.Visible = False
                            .Field72.Visible = False
                            .Field62.Visible = False
                            .Field63.Visible = False
                            
                        End If
                        RSCONFIG.Close
                        .adoDatos.ConnectionString = de.cn.ConnectionString
                            .adoDatos.Source = "select distinct l.lote, l.año, l.semana, l.programa, CASE WHEN  L.Agrupado='SI' then ' ' else dp.obsren end as obsren," & _
                            "CASE WHEN  L.Agrupado='SI' and (select  count(lt.pedido) from (select distinct pedido from lotes where lote=l.Lote) lt)>1  THEN 0 ELSE  ep.pedido end AS pedido," & _
            "CASE WHEN L.Agrupado='SI' and (select count(lc.pedcte) from ( select  distinct x.pedcte from  lotes ls inner join DetPedidos x on x.Pedido=ls.Pedido and x.Renglon=ls.RenPedido where ls.lote=l.Lote) as lc)>1 THEN 'VARIOS' else dp.PedCte end as LoteCliente,case when  L.Agrupado='SI' and (select count(rf.referenciacte) from ( select distinct eps.referenciacte from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 then '0' else  ep.ReferenciaCte end as ReferenciaCte , " & _
             "CASE WHEN L.Agrupado='SI' and (select count(rf.Cliente) from ( select distinct eps.Cliente from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN 0 else cte.cvecliente end as cveCliente, " & _
              "CASE WHEN L.Agrupado='SI' and (select count(rf.Cliente) from ( select distinct eps.Cliente from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1  THEN 'Varios Clientes' else cte.Cliente end as Cliente, " & _
             "CASE WHEN L.Agrupado='SI' and (select count(rf.RazonSocial) from ( select distinct eps.RazonSocial from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN 0 else rz.cverazonsocial end as cverazonsocial, " & _
              "CASE WHEN L.Agrupado='SI' and (select count(rf.RazonSocial) from ( select distinct eps.RazonSocial from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1  THEN 'Varias R. S' else rz.RazonSocial end as RazonSocial, " & _
               "CASE WHEN L.Agrupado='SI' and (select count(rf.fpedido) from ( select distinct eps.FPedido from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.lote) as rf)>1 THEN '' else  ep.fPedido end as fpedido, CASE WHEN L.Agrupado='SI' and (select count(rf.FEntrega) from ( select distinct eps.fentrega from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN '' else ep.FEntrega end as FEntrega, " & _
                           " vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion, vwp.marca, vwp.horma, " & _
                                "isnull(dl.p10, 0) as p10, isnull(dl.p105, 0) as p105, isnull(dl.p11, 0) as p11, isnull(dl.p115, 0) as p115, isnull(dl.p12, 0) as p12, isnull(dl.p125, 0) as p125, isnull(dl.p13, 0) as p13, isnull(dl.p135, 0) as p135, isnull(dl.p14, 0) as p14, isnull(dl.p145, 0) as p145, isnull(dl.p15, 0) as p15, isnull(dl.p155, 0) as p155, isnull(dl.p16, 0) as p16, isnull(dl.p165, 0) as p165, isnull(dl.p17, 0) as p17, isnull(dl.p175, 0) as p175, isnull(dl.p18, 0) as p18, isnull(dl.p185, 0) as p185, isnull(dl.p19, 0) as p19,isnull(dl.p195, 0) as p195, " & _
                                "isnull(dl.p20, 0) as p20, isnull(dl.p205, 0) as p205, isnull(dl.p21, 0) as p21, isnull(dl.p215, 0) as p215, isnull(dl.p22, 0) as p22, isnull(dl.p225, 0) as p225, isnull(dl.p23, 0) as p23, isnull(dl.p235, 0) as p235, isnull(dl.p24, 0) as p24, isnull(dl.p245, 0) as p245, " & _
                                "isnull(dl.p25, 0) as p25, isnull(dl.p255, 0) as p255, isnull(dl.p26, 0) as p26, isnull(dl.p265, 0) as p265, isnull(dl.p27, 0) as p27, isnull(dl.p275, 0) as p275, isnull(dl.p28, 0) as p28, isnull(dl.p285, 0) as p285, isnull(dl.p29, 0) as p29, isnull(dl.p295, 0) as p295, isnull(dl.p30, 0) as p30, isnull(dl.p305, 0) as p305, isnull(dl.p31, 0) as p31, isnull(dl.p315, 0) as p315, " & _
                                "isnull(dl.totprslote, 0) as totprslote , cons.tipoCons,cons.departamento, cons.departamento, cons.pieza1, cons.material1, cons.unidad1, cons.consumo1, (cons.consumo1 * dl.totprslote) as TotalConsumo1, cons.pieza2, cons.material2, cons.unidad2, cons.consumo2, (cons.consumo2 * dl.totprslote) as TotalConsumo2, p.rutafoto, vwp.Observaciones as ObsProducto, l.fechalotificacion, l.fechainicioprod, CASE WHEN L.Agrupado='SI' THEN ' ' ELSE ep.observaciones end as obsPedido, L.AGRUPADO,dep.Orden " & _
                                "from lotes l Inner Join ( select lote, sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12) as p12, sum(p125) as p125, sum(p13) as p13, sum(p135) as p135, sum(p14) as p14, sum(p145) as p145, sum(p15) as p15, sum(p155) as p155, sum(p16) as p16, sum(p165) as p165, sum(p17) as p17, sum(p175) as p175, sum(p18) as p18, sum(p185) as p185, sum(p19) as p19, sum(p195) as p195, " & _
                                    "sum(p20) as p20, sum(p205) as p205, sum(p21) as p21, sum(p215) as p215, sum(p22) as p22, sum(p225) as p225, sum(p23) as p23, sum(p235) as p235, sum(p24) as p24, sum(p245) as p245, " & _
                                    "sum(p25) as p25, sum(p255) as p255, sum(p26) as p26,sum(p265) as p265, sum(p27) as p27, sum(p275) as p275, sum(p28) as p28, sum(p285) as p285, sum(p29) as p29, sum(p295) as p295, sum(p30) as p30, sum(p305) as p305, sum(P31) as p31, sum(P315) as p315, sum(totprsprogramados) as totprslote " & _
                                    "From lotes group by  lote ) dl on l.Lote = dl.Lote inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                                "inner join encpedidos ep on dp.pedido = ep.pedido inner join Clientes cte on ep.Cliente = cte.cveCliente left join razonessociales rz on ep.cliente = rz.cliente and ep.RazonSocial = rz.cveRazonSocial " & _
                                "inner join productos p on dp.producto = p.cveproducto inner join vwProductos vwP on dp.Producto = vwP.cveProducto " & _
                                "LEFT JOIN tmpConsumosTarjeta Cons on dp.producto = cons.producto left join DeptosProd dep on cons.departamento=dep.Departamento  " & varFiltro & " " & varEstilo & _
                                " group by dp.pedcte,l.lote, l.año, l.semana, l.programa,dep.Orden, " & _
                                "ep.pedido,ep.ReferenciaCte,cte.cvecliente ,cte.Cliente, rz.cverazonsocial,rz.RazonSocial,ep.fPedido  ,ep.FEntrega , vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion, vwp.marca, vwp.horma, cons.tipoCons, cons.departamento, cons.pieza1, cons.material1, cons.unidad1, cons.consumo1 , cons.pieza2, cons.material2, cons.unidad2, cons.consumo2, p.rutafoto, vwp.Observaciones, dp.totprsren, l.fechalotificacion, " & _
                                "isnull(dl.p10, 0), isnull(dl.p105, 0), isnull(dl.p11, 0), isnull(dl.p115, 0), isnull(dl.p12, 0), isnull(dl.p125, 0), isnull(dl.p13, 0), isnull(dl.p135, 0), isnull(dl.p14, 0), isnull(dl.p145, 0), isnull(dl.p15, 0), isnull(dl.p155, 0), isnull(dl.p16, 0), isnull(dl.p165, 0), isnull(dl.p17, 0), isnull(dl.p175, 0), isnull(dl.p18, 0), isnull(dl.p185, 0), isnull(dl.p19, 0), isnull(dl.p195, 0), " & _
                                "isnull(dl.p20, 0), isnull(dl.p205, 0), isnull(dl.p21, 0), isnull(dl.p215, 0), isnull(dl.p22, 0), isnull(dl.p225, 0), isnull(dl.p23, 0), isnull(dl.p235, 0), isnull(dl.p24, 0), isnull(dl.p245, 0), isnull(dl.p25, 0), isnull(dl.p255, 0), isnull(dl.p26, 0), isnull(dl.p265, 0), isnull(dl.p27, 0), isnull(dl.p275, 0), isnull(dl.p28, 0), isnull(dl.p285, 0), isnull(dl.p29, 0), isnull(dl.p295, 0), isnull(dl.p30, 0), isnull(dl.p305, 0), isnull(dl.p31, 0), isnull(dl.p315, 0), isnull(dl.totprslote, 0), l.fechalotificacion, CASE WHEN L.Agrupado='SI' THEN ' ' ELSE ep.observaciones end , dp.obsren, L.AGRUPADO, l.fechainicioprod, (cons.consumo1 * dl.totprslote), (cons.consumo2 * dl.totprslote)" & _
                                "order by l.lote, cons.tipocons, dep.Orden,cons.departamento,cons.material1"
                        If (optResumido = False And optComplementos = False) Then .GroupHeader3.Visible = False: .Detail.Visible = False: .GroupHeader4.Visible = False
                        .PageSettings.TopMargin = 150
                        .PageSettings.LeftMargin = 300
                        .PageSettings.RightMargin = 50
                        .PageSettings.BottomMargin = 10
                        
                        If optSinNombre Then
                            .txtCliente.Visible = False
                            .txtRazonSocial.Visible = False
                        ElseIf optDescCorta Then
                            .txtRazonSocial.Visible = False
                            .txtcveRazonSocial.Visible = False
                        End If
                        
                        If chkSinEncabezado.Value = 1 Then
                            .txtDepto.DataField = ""
                            .txtDepto.Height = 0
                            .GroupHeader4.Height = 0
                        End If
                        
                        .Show
                    End With
                End If
                '*************************************************************fin tarjetaprod2
                
                
    Else
            If RSCONFIG!formatotarjeta = 2 Then
    
            '***************************************************************************************formato artarjeta2 *********************************************************
                
                If optTarjetaSuela.Value = False Then
              
                    With arTarjetaProd2Formato2
                        If RSCONFIG!tamañofuente10tp Then
                            .Field60.Font.Size = 8
                            .Field61.Font.Size = 8
                            .Field62.Font.Size = 8
                            .Field63.Font.Size = 8
                            .Field69.Font.Size = 8
                            .Field70.Font.Size = 8
                            .Field71.Font.Size = 8
                            .Field72.Font.Size = 8
                        End If
                        
                        If RSCONFIG!mostrarcantconsumotp Then
                            
                            .Field71.Visible = True
                            .Field72.Visible = True
                            .Field62.Visible = True
                            .Field63.Visible = True
                            
                        End If
                        If RSCONFIG!nomostrarcantconsumotp Then
                            .Field71.Visible = False
                            .Field72.Visible = False
                            .Field62.Visible = False
                            .Field63.Visible = False
                            
                        End If
                        RSCONFIG.Close
                        .adoDatos.ConnectionString = de.cn.ConnectionString
                            .adoDatos.Source = "select distinct l.lote, l.año, l.semana, l.programa," & _
                            "CASE WHEN  L.Agrupado='SI' and (select  count(lt.pedido) from (select distinct pedido from lotes where lote=l.Lote) lt)>1  THEN 0 ELSE  ep.pedido end AS pedido, CASE WHEN  L.Agrupado='SI' then ' ' else dp.obsren end as obsren," & _
            "CASE WHEN L.Agrupado='SI' and (select count(lc.pedcte) from ( select  distinct x.pedcte from  lotes ls inner join DetPedidos x on x.Pedido=ls.Pedido and x.Renglon=ls.RenPedido where ls.lote=l.Lote) as lc)>1 THEN 'VARIOS' else dp.PedCte end as LoteCliente,case when  L.Agrupado='SI' and (select count(rf.referenciacte) from ( select distinct eps.referenciacte from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 then '0' else  ep.ReferenciaCte end as ReferenciaCte , " & _
             "CASE WHEN L.Agrupado='SI' and (select count(rf.Cliente) from ( select distinct eps.Cliente from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN 0 else cte.cvecliente end as cveCliente, " & _
              "CASE WHEN L.Agrupado='SI' and (select count(rf.Cliente) from ( select distinct eps.Cliente from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1  THEN 'Varios Clientes' else cte.Cliente end as Cliente, " & _
             "CASE WHEN L.Agrupado='SI' and (select count(rf.RazonSocial) from ( select distinct eps.RazonSocial from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN 0 else rz.cverazonsocial end as cverazonsocial, " & _
              "CASE WHEN L.Agrupado='SI' and (select count(rf.RazonSocial) from ( select distinct eps.RazonSocial from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1  THEN 'Varias R. S' else rz.RazonSocial end as RazonSocial, " & _
               "CASE WHEN L.Agrupado='SI' and (select count(rf.fpedido) from ( select distinct eps.FPedido from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.lote) as rf)>1 THEN '' else  ep.fPedido end as fpedido, CASE WHEN L.Agrupado='SI' and (select count(rf.FEntrega) from ( select distinct eps.fentrega from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN '' else ep.FEntrega end as FEntrega, " & _
                           " vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion, vwp.marca, vwp.horma, " & _
                                "isnull(dl.p10, 0) as p10, isnull(dl.p105, 0) as p105, isnull(dl.p11, 0) as p11, isnull(dl.p115, 0) as p115, isnull(dl.p12, 0) as p12, isnull(dl.p125, 0) as p125, isnull(dl.p13, 0) as p13, isnull(dl.p135, 0) as p135, isnull(dl.p14, 0) as p14, isnull(dl.p145, 0) as p145, isnull(dl.p15, 0) as p15, isnull(dl.p155, 0) as p155, isnull(dl.p16, 0) as p16, isnull(dl.p165, 0) as p165, isnull(dl.p17, 0) as p17, isnull(dl.p175, 0) as p175, isnull(dl.p18, 0) as p18, isnull(dl.p185, 0) as p185, isnull(dl.p19, 0) as p19,isnull(dl.p195, 0) as p195, " & _
                                "isnull(dl.p20, 0) as p20, isnull(dl.p205, 0) as p205, isnull(dl.p21, 0) as p21, isnull(dl.p215, 0) as p215, isnull(dl.p22, 0) as p22, isnull(dl.p225, 0) as p225, isnull(dl.p23, 0) as p23, isnull(dl.p235, 0) as p235, isnull(dl.p24, 0) as p24, isnull(dl.p245, 0) as p245, " & _
                                "isnull(dl.p25, 0) as p25, isnull(dl.p255, 0) as p255, isnull(dl.p26, 0) as p26, isnull(dl.p265, 0) as p265, isnull(dl.p27, 0) as p27, isnull(dl.p275, 0) as p275, isnull(dl.p28, 0) as p28, isnull(dl.p285, 0) as p285, isnull(dl.p29, 0) as p29, isnull(dl.p295, 0) as p295, isnull(dl.p30, 0) as p30, isnull(dl.p305, 0) as p305, isnull(dl.p31, 0) as p31, isnull(dl.p315, 0) as p315, " & _
                                "isnull(dl.totprslote, 0) as totprslote , cons.tipoCons,cons.departamento, cons.departamento, cons.pieza1, cons.material1, cons.unidad1, cons.consumo1, (cons.consumo1 * dl.totprslote) as TotalConsumo1, cons.pieza2, cons.material2, cons.unidad2, cons.consumo2, (cons.consumo2 * dl.totprslote) as TotalConsumo2, p.rutafoto, vwp.Observaciones as ObsProducto, l.fechalotificacion, l.fechainicioprod, CASE WHEN L.Agrupado='SI' THEN ' ' ELSE ep.observaciones end as obsPedido, L.AGRUPADO,dep.Orden " & _
                                "from lotes l Inner Join ( select lote, sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12) as p12, sum(p125) as p125, sum(p13) as p13, sum(p135) as p135, sum(p14) as p14, sum(p145) as p145, sum(p15) as p15, sum(p155) as p155, sum(p16) as p16, sum(p165) as p165, sum(p17) as p17, sum(p175) as p175, sum(p18) as p18, sum(p185) as p185, sum(p19) as p19, sum(p195) as p195, " & _
                                    "sum(p20) as p20, sum(p205) as p205, sum(p21) as p21, sum(p215) as p215, sum(p22) as p22, sum(p225) as p225, sum(p23) as p23, sum(p235) as p235, sum(p24) as p24, sum(p245) as p245, " & _
                                    "sum(p25) as p25, sum(p255) as p255, sum(p26) as p26,sum(p265) as p265, sum(p27) as p27, sum(p275) as p275, sum(p28) as p28, sum(p285) as p285, sum(p29) as p29, sum(p295) as p295, sum(p30) as p30, sum(p305) as p305, sum(P31) as p31, sum(P315) as p315, sum(totprsprogramados) as totprslote " & _
                                    "From lotes group by  lote ) dl on l.Lote = dl.Lote inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                                "inner join encpedidos ep on dp.pedido = ep.pedido inner join Clientes cte on ep.Cliente = cte.cveCliente left join razonessociales rz on ep.cliente = rz.cliente and ep.RazonSocial = rz.cveRazonSocial " & _
                                "inner join productos p on dp.producto = p.cveproducto inner join vwProductos vwP on dp.Producto = vwP.cveProducto " & _
                                "LEFT JOIN tmpConsumosTarjeta Cons on dp.producto = cons.producto left join DeptosProd dep on cons.departamento=dep.Departamento " & varFiltro & " " & varEstilo & _
                                "  group by dp.pedcte,l.lote, l.año, l.semana, l.programa,dep.Orden, " & _
                                "ep.pedido,ep.ReferenciaCte,cte.cvecliente ,cte.Cliente, rz.cverazonsocial,rz.RazonSocial,ep.fPedido  ,ep.FEntrega , vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion, vwp.marca, vwp.horma, cons.tipoCons, cons.departamento, cons.pieza1, cons.material1, cons.unidad1, cons.consumo1 , cons.pieza2, cons.material2, cons.unidad2, cons.consumo2, p.rutafoto, vwp.Observaciones, dp.totprsren, l.fechalotificacion, " & _
                                "isnull(dl.p10, 0), isnull(dl.p105, 0), isnull(dl.p11, 0), isnull(dl.p115, 0), isnull(dl.p12, 0), isnull(dl.p125, 0), isnull(dl.p13, 0), isnull(dl.p135, 0), isnull(dl.p14, 0), isnull(dl.p145, 0), isnull(dl.p15, 0), isnull(dl.p155, 0), isnull(dl.p16, 0), isnull(dl.p165, 0), isnull(dl.p17, 0), isnull(dl.p175, 0), isnull(dl.p18, 0), isnull(dl.p185, 0), isnull(dl.p19, 0), isnull(dl.p195, 0), " & _
                                "isnull(dl.p20, 0), isnull(dl.p205, 0), isnull(dl.p21, 0), isnull(dl.p215, 0), isnull(dl.p22, 0), isnull(dl.p225, 0), isnull(dl.p23, 0), isnull(dl.p235, 0), isnull(dl.p24, 0), isnull(dl.p245, 0), isnull(dl.p25, 0), isnull(dl.p255, 0), isnull(dl.p26, 0), isnull(dl.p265, 0), isnull(dl.p27, 0), isnull(dl.p275, 0), isnull(dl.p28, 0), isnull(dl.p285, 0), isnull(dl.p29, 0), isnull(dl.p295, 0), isnull(dl.p30, 0), isnull(dl.p305, 0), isnull(dl.p31, 0), isnull(dl.p315, 0), isnull(dl.totprslote, 0), l.fechalotificacion, CASE WHEN L.Agrupado='SI' THEN ' ' ELSE ep.observaciones end , dp.obsren, L.AGRUPADO, l.fechainicioprod, (cons.consumo1 * dl.totprslote), (cons.consumo2 * dl.totprslote)" & _
                                " order by l.lote, cons.tipocons,dep.Orden,cons.departamento,cons.material1"
                        If (optResumido = False And optComplementos = False) Then .GroupHeader3.Visible = False: .Detail.Visible = False: .GroupHeader4.Visible = False
                        .PageSettings.TopMargin = 150
                        .PageSettings.LeftMargin = 300
                        .PageSettings.RightMargin = 50
                        .PageSettings.BottomMargin = 10
                        
                        If optSinNombre Then
                            .txtCliente.Visible = False
                            .txtRazonSocial.Visible = False
                        ElseIf optDescCorta Then
                            .txtRazonSocial.Visible = False
                            .txtcveRazonSocial.Visible = False
                        End If
                        
                        If chkSinEncabezado.Value = 1 Then
                            .txtDepto.DataField = ""
                            .txtDepto.Height = 0
                            .GroupHeader4.Height = 0
                        End If
                      
                        .Show
                    End With
                End If
                '*************************************************************fin tarjetaprod2
                Else
                '***************************************************************************************formato artarjeta3 *********************************************************
                
                If optTarjetaSuela.Value = False Then
              
                    With arTarjetaProd2Formato3
'                        If RSCONFIG!tamañofuente10tp Then
'                            .Field60.Font.Size = 8
'                            .Field61.Font.Size = 8
'                            .Field62.Font.Size = 8
'                            .Field63.Font.Size = 8
'                            .Field69.Font.Size = 8
'                            .Field70.Font.Size = 8
'                            .Field71.Font.Size = 8
'                            .Field72.Font.Size = 8
'                        End If
                        
                        If RSCONFIG!mostrarcantconsumotp Then
                            
                            .Field163.Visible = True
                            '.Field72.Visible = True
                            .Field62.Visible = True
                            .Field63.Visible = True
                            
                        End If
                        If RSCONFIG!nomostrarcantconsumotp Then
                            .Field163.Visible = False
                            '.Field72.Visible = False
                            .Field62.Visible = False
                            .Field63.Visible = False
                            
                        End If
                        RSCONFIG.Close
                        .adoDatos.ConnectionString = de.cn.ConnectionString
                            .adoDatos.Source = "select distinct l.lote, l.año, l.semana, l.programa," & _
                            "CASE WHEN  L.Agrupado='SI' and (select  count(lt.pedido) from (select distinct pedido from lotes where lote=l.Lote) lt)>1  THEN 0 ELSE  ep.pedido end AS pedido, CASE WHEN  L.Agrupado='SI' then ' ' else dp.obsren end as obsren," & _
            "CASE WHEN L.Agrupado='SI' and (select count(lc.pedcte) from ( select  distinct x.pedcte from  lotes ls inner join DetPedidos x on x.Pedido=ls.Pedido and x.Renglon=ls.RenPedido where ls.lote=l.Lote) as lc)>1 THEN 'VARIOS' else dp.PedCte end as LoteCliente,case when  L.Agrupado='SI' and (select count(rf.referenciacte) from ( select distinct eps.referenciacte from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 then '0' else  ep.ReferenciaCte end as ReferenciaCte , " & _
             "CASE WHEN L.Agrupado='SI' and (select count(rf.Cliente) from ( select distinct eps.Cliente from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN 0 else cte.cvecliente end as cveCliente, " & _
              "CASE WHEN L.Agrupado='SI' and (select count(rf.Cliente) from ( select distinct eps.Cliente from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1  THEN 'Varios Clientes' else cte.Cliente end as Cliente, " & _
             "CASE WHEN L.Agrupado='SI' and (select count(rf.RazonSocial) from ( select distinct eps.RazonSocial from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN 0 else rz.cverazonsocial end as cverazonsocial, " & _
              "CASE WHEN L.Agrupado='SI' and (select count(rf.RazonSocial) from ( select distinct eps.RazonSocial from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1  THEN 'Varias R. S' else rz.RazonSocial end as RazonSocial, " & _
               "CASE WHEN L.Agrupado='SI' and (select count(rf.fpedido) from ( select distinct eps.FPedido from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.lote) as rf)>1 THEN '' else  ep.fPedido end as fpedido, CASE WHEN L.Agrupado='SI' and (select count(rf.FEntrega) from ( select distinct eps.fentrega from  EncPedidos eps inner join lotes ls on eps.Pedido=ls.pedido where ls.lote=l.Lote) as rf)>1 THEN '' else ep.FEntrega end as FEntrega, " & _
                           " vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion, vwp.marca, vwp.horma, " & _
                                "isnull(dl.p10, 0) as p10, isnull(dl.p105, 0) as p105, isnull(dl.p11, 0) as p11, isnull(dl.p115, 0) as p115, isnull(dl.p12, 0) as p12, isnull(dl.p125, 0) as p125, isnull(dl.p13, 0) as p13, isnull(dl.p135, 0) as p135, isnull(dl.p14, 0) as p14, isnull(dl.p145, 0) as p145, isnull(dl.p15, 0) as p15, isnull(dl.p155, 0) as p155, isnull(dl.p16, 0) as p16, isnull(dl.p165, 0) as p165, isnull(dl.p17, 0) as p17, isnull(dl.p175, 0) as p175, isnull(dl.p18, 0) as p18, isnull(dl.p185, 0) as p185, isnull(dl.p19, 0) as p19,isnull(dl.p195, 0) as p195, " & _
                                "isnull(dl.p20, 0) as p20, isnull(dl.p205, 0) as p205, isnull(dl.p21, 0) as p21, isnull(dl.p215, 0) as p215, isnull(dl.p22, 0) as p22, isnull(dl.p225, 0) as p225, isnull(dl.p23, 0) as p23, isnull(dl.p235, 0) as p235, isnull(dl.p24, 0) as p24, isnull(dl.p245, 0) as p245, " & _
                                "isnull(dl.p25, 0) as p25, isnull(dl.p255, 0) as p255, isnull(dl.p26, 0) as p26, isnull(dl.p265, 0) as p265, isnull(dl.p27, 0) as p27, isnull(dl.p275, 0) as p275, isnull(dl.p28, 0) as p28, isnull(dl.p285, 0) as p285, isnull(dl.p29, 0) as p29, isnull(dl.p295, 0) as p295, isnull(dl.p30, 0) as p30, isnull(dl.p305, 0) as p305, isnull(dl.p31, 0) as p31, isnull(dl.p315, 0) as p315, " & _
                                "isnull(dl.totprslote, 0) as totprslote , cons.tipoCons,cons.departamento, cons.departamento, cons.pieza1, cons.material1, cons.unidad1, cons.consumo1, (cons.consumo1 * dl.totprslote) as TotalConsumo1, cons.pieza2, cons.material2, cons.unidad2, cons.consumo2, (cons.consumo2 * dl.totprslote) as TotalConsumo2, p.rutafoto, vwp.Observaciones as ObsProducto, l.fechalotificacion, l.fechainicioprod, CASE WHEN L.Agrupado='SI' THEN ' ' ELSE ep.observaciones end as obsPedido, L.AGRUPADO,dep.Orden " & _
                                "from lotes l Inner Join ( select lote, sum(p10) as p10, sum(p105) as p105, sum(p11) as p11, sum(p115) as p115, sum(p12) as p12, sum(p125) as p125, sum(p13) as p13, sum(p135) as p135, sum(p14) as p14, sum(p145) as p145, sum(p15) as p15, sum(p155) as p155, sum(p16) as p16, sum(p165) as p165, sum(p17) as p17, sum(p175) as p175, sum(p18) as p18, sum(p185) as p185, sum(p19) as p19, sum(p195) as p195, " & _
                                    "sum(p20) as p20, sum(p205) as p205, sum(p21) as p21, sum(p215) as p215, sum(p22) as p22, sum(p225) as p225, sum(p23) as p23, sum(p235) as p235, sum(p24) as p24, sum(p245) as p245, " & _
                                    "sum(p25) as p25, sum(p255) as p255, sum(p26) as p26,sum(p265) as p265, sum(p27) as p27, sum(p275) as p275, sum(p28) as p28, sum(p285) as p285, sum(p29) as p29, sum(p295) as p295, sum(p30) as p30, sum(p305) as p305, sum(P31) as p31, sum(P315) as p315, sum(totprsprogramados) as totprslote " & _
                                    "From lotes group by  lote ) dl on l.Lote = dl.Lote inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                                "inner join encpedidos ep on dp.pedido = ep.pedido inner join Clientes cte on ep.Cliente = cte.cveCliente left join razonessociales rz on ep.cliente = rz.cliente and ep.RazonSocial = rz.cveRazonSocial " & _
                                "inner join productos p on dp.producto = p.cveproducto inner join vwProductos vwP on dp.Producto = vwP.cveProducto " & _
                                "LEFT JOIN tmpConsumosTarjeta Cons on dp.producto = cons.producto left join DeptosProd dep on cons.departamento=dep.Departamento " & varFiltro & " " & varEstilo & _
                                "  group by dp.pedcte,l.lote, l.año, l.semana, l.programa,dep.Orden, " & _
                                "ep.pedido,ep.ReferenciaCte,cte.cvecliente ,cte.Cliente, rz.cverazonsocial,rz.RazonSocial,ep.fPedido  ,ep.FEntrega , vwp.cveproducto, vwp.cveestilo, vwp.estilo, vwP.Corrida, vwp.cvecombinacion, vwp.Combinacion, vwp.marca, vwp.horma, cons.tipoCons, cons.departamento, cons.pieza1, cons.material1, cons.unidad1, cons.consumo1 , cons.pieza2, cons.material2, cons.unidad2, cons.consumo2, p.rutafoto, vwp.Observaciones, dp.totprsren, l.fechalotificacion, " & _
                                "isnull(dl.p10, 0), isnull(dl.p105, 0), isnull(dl.p11, 0), isnull(dl.p115, 0), isnull(dl.p12, 0), isnull(dl.p125, 0), isnull(dl.p13, 0), isnull(dl.p135, 0), isnull(dl.p14, 0), isnull(dl.p145, 0), isnull(dl.p15, 0), isnull(dl.p155, 0), isnull(dl.p16, 0), isnull(dl.p165, 0), isnull(dl.p17, 0), isnull(dl.p175, 0), isnull(dl.p18, 0), isnull(dl.p185, 0), isnull(dl.p19, 0), isnull(dl.p195, 0), " & _
                                "isnull(dl.p20, 0), isnull(dl.p205, 0), isnull(dl.p21, 0), isnull(dl.p215, 0), isnull(dl.p22, 0), isnull(dl.p225, 0), isnull(dl.p23, 0), isnull(dl.p235, 0), isnull(dl.p24, 0), isnull(dl.p245, 0), isnull(dl.p25, 0), isnull(dl.p255, 0), isnull(dl.p26, 0), isnull(dl.p265, 0), isnull(dl.p27, 0), isnull(dl.p275, 0), isnull(dl.p28, 0), isnull(dl.p285, 0), isnull(dl.p29, 0), isnull(dl.p295, 0), isnull(dl.p30, 0), isnull(dl.p305, 0), isnull(dl.p31, 0), isnull(dl.p315, 0), isnull(dl.totprslote, 0), l.fechalotificacion, CASE WHEN L.Agrupado='SI' THEN ' ' ELSE ep.observaciones end , dp.obsren, L.AGRUPADO, l.fechainicioprod, (cons.consumo1 * dl.totprslote), (cons.consumo2 * dl.totprslote)" & _
                                " order by l.lote, cons.tipocons,dep.Orden,cons.departamento,cons.material1"
                        If (optResumido = False And optComplementos = False) Then .GroupHeader3.Visible = False: .Detail.Visible = False: .GroupHeader4.Visible = False
                        .PageSettings.TopMargin = 150
                        .PageSettings.LeftMargin = 300
                        .PageSettings.RightMargin = 50
                        .PageSettings.BottomMargin = 10
                        
                        If optSinNombre Then
                            .txtCliente.Visible = False
                            .txtRazonSocial.Visible = False
                        ElseIf optDescCorta Then
                            .txtRazonSocial.Visible = False
                            .txtcveRazonSocial.Visible = False
                        End If
                        
                        If chkSinEncabezado.Value = 1 Then
                            .txtDepto.DataField = ""
                            .txtDepto.Height = 0
                            .GroupHeader4.Height = 0
                        End If
                        
                        .Show
                    End With
                End If
                '*************************************************************fin tarjetaprod3
                
                
                
    
                End If
    
    End If
    
    
    
    
    If optTarjetaProd = False Then
        With arTalonesTArjetaSuela
            .adoDatos.ConnectionString = de.cn.ConnectionString
                
                .adoDatos.Source = "select distinct l.lote, l.año, l.semana, l.programa, l.fechainicioprod, cte.cliente, cte.desccorta, vwp.cveproducto, vwp.estilo, vwP.Corrida, vwp.Combinacion, vwp.marca, vwp.horma, isnull(m.cveproveedor, 0) as cveproveedor, isnull(m.proveedor, '') as proveedor, isnull(m.cvematerial, 0) as cvematerial, isnull(m.material, '') as material " & _
                    ", isnull(dl.p10, 0) as p10, isnull(dl.p11, 0) as p11, isnull(dl.p12, 0) as p12, isnull(dl.p13, 0) as p13, isnull(dl.p14, 0) as p14, isnull(dl.p15, 0) as p15, isnull(dl.p16, 0) as p16, isnull(dl.p17, 0) as p17, isnull(dl.p18, 0) as p18, isnull(dl.p19, 0) as p19, isnull(dl.p20, 0) as p20, isnull(dl.p21, 0) as p21, isnull(dl.p22, 0) as p22, isnull(dl.p23, 0) as p23, isnull(dl.p24, 0) as p24, isnull(dl.p25, 0) as p25, isnull(dl.p26, 0) as p26, isnull(dl.p27, 0) as p27, isnull(dl.p28, 0) as p28, isnull(dl.p29, 0) as p29, isnull(dl.p30, 0) as p30, isnull(dl.p31, 0) as p31, isnull(dl.totprslote, 0) as totprslote, L.AGRUPADO " & _
                    "from lotes l " & _
                    "Inner Join (select lote, sum(p10 + p105) as p10, sum(p11 + p115) as p11, sum(p12 + p125) as p12, sum(p13 + p135) as p13, sum(p14 + p145) as p14, sum(p15 + p155) as p15, sum(p16 + p165) as p16, sum(p17 + p175) as p17, sum(p18 + p185) as p18, sum(p19 + p195) as p19, sum(p20 + P205) as p20, sum(p21 + p215) as p21, sum(p22 + p225) as p22, sum(p23 + p235) as p23, sum(p24 + p245) as p24, sum(p25 + p255) as p25, sum(p26 + p265) as p26, sum(p27 + p275) as p27, sum(p28 + p285) as p28, sum(p29 + p295) as p29, sum(p30 + P305) as p30, sum(P31 + P315) as p31, sum(totprsprogramados) as totprslote From lotes  where agrupado = 'NO' group by  lote ) dl on l.Lote = dl.Lote " & _
                    "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                    "inner join encpedidos ep on dp.pedido = ep.pedido " & _
                    "inner join Clientes cte on ep.Cliente = cte.cveCliente " & _
                    "inner join productos p on dp.producto = p.cveproducto " & _
                    "inner join vwProductos vwP on dp.Producto = vwP.cveProducto " & _
                    "left join(select cp.producto, p.cveProveedor, p.Proveedor, m.cveMaterial, m.Material from ConsumosXPieza cp inner join (select * from Materiales where Suela = 1) m on cp.Material = m.cveMaterial inner join Proveedores p on m.Proveedor = p.cveProveedor) m on vwp.cveProducto = m.Producto " & _
                    varFiltro & varProv & " " & varEstilo & _
                    " group by l.lote, l.año, l.semana, l.programa, l.fechainicioprod, cte.cliente, cte.desccorta, vwp.cveproducto, vwp.estilo, vwP.Corrida, vwp.Combinacion, vwp.marca, vwp.horma, isnull(dl.p10, 0), isnull(dl.p11, 0), isnull(dl.p12, 0), isnull(dl.p13, 0), isnull(dl.p14, 0), isnull(dl.p15, 0), isnull(dl.p16, 0), isnull(dl.p17, 0), isnull(dl.p18, 0), isnull(dl.p19, 0), isnull(dl.p20, 0), isnull(dl.p21, 0), isnull(dl.p22, 0), isnull(dl.p23, 0), isnull(dl.p24, 0), isnull(dl.p25, 0), isnull(dl.p26, 0), isnull(dl.p27, 0), isnull(dl.p28, 0), isnull(dl.p29, 0), isnull(dl.p30, 0), isnull(dl.p31, 0), isnull(dl.totprslote, 0), L.AGRUPADO, m.cveproveedor, m.proveedor, m.cvematerial, m.material " & _
                    "Union " & _
                    "select distinct l.lote, l.año, l.semana, l.programa, l.fechainicioprod, 'AGRUPADO' AS cliente, '' as desccorta, vwp.cveproducto, vwp.estilo, vwP.Corrida, vwp.Combinacion, vwp.marca, vwp.horma, isnull(m.cveproveedor, 0) as cveproveedor, isnull(m.proveedor, '') as proveedor, isnull(m.cvematerial, 0) as cvematerial, isnull(m.material, '') as material " & _
                    ", isnull(dl.p10, 0) as p10, isnull(dl.p11, 0) as p11, isnull(dl.p12, 0) as p12, isnull(dl.p13, 0) as p13, isnull(dl.p14, 0) as p14, isnull(dl.p15, 0) as p15, isnull(dl.p16, 0) as p16, isnull(dl.p17, 0) as p17, isnull(dl.p18, 0) as p18, isnull(dl.p19, 0) as p19, isnull(dl.p20, 0) as p20, isnull(dl.p21, 0) as p21, isnull(dl.p22, 0) as p22, isnull(dl.p23, 0) as p23, isnull(dl.p24, 0) as p24, isnull(dl.p25, 0) as p25, isnull(dl.p26, 0) as p26, isnull(dl.p27, 0) as p27, isnull(dl.p28, 0) as p28, isnull(dl.p29, 0) as p29, isnull(dl.p30, 0) as p30, isnull(dl.p31, 0) as p31, isnull(dl.totprslote, 0) as totprslote, L.AGRUPADO " & _
                    "from lotes l " & _
                    "Inner Join (select lote, sum(p10 + p105) as p10, sum(p11 + p115) as p11, sum(p12 + p125) as p12, sum(p13 + p135) as p13, sum(p14 + p145) as p14, sum(p15 + p155) as p15, sum(p16 + p165) as p16, sum(p17 + p175) as p17, sum(p18 + p185) as p18, sum(p19 + p195) as p19, sum(p20 + P205) as p20, sum(p21 + p215) as p21, sum(p22 + p225) as p22, sum(p23 + p235) as p23, sum(p24 + p245) as p24, sum(p25 + p255) as p25, sum(p26 + p265) as p26, sum(p27 + p275) as p27, sum(p28 + p285) as p28, sum(p29 + p295) as p29, sum(p30 + P305) as p30, sum(P31 + P315) as p31, sum(totprsprogramados) as totprslote From lotes where agrupado = 'SI' group by  lote ) dl on l.Lote = dl.Lote " & _
                    "inner join DetPedidos dp on l.pedido = dp.pedido and l.renpedido = dp.renglon " & _
                    "inner join encpedidos ep on dp.pedido = ep.pedido " & _
                    "inner join Clientes cte on ep.Cliente = cte.cveCliente " & _
                    "inner join productos p on dp.producto = p.cveproducto " & _
                    "inner join vwProductos vwP on dp.Producto = vwP.cveProducto " & _
                    "left join(select cp.producto, p.cveProveedor, p.Proveedor, m.cveMaterial, m.Material from ConsumosXPieza cp inner join (select * from Materiales where Suela = 1) m on cp.Material = m.cveMaterial inner join Proveedores p on m.Proveedor = p.cveProveedor) m on vwp.cveProducto = m.Producto " & _
                    varFiltro & varProv & varEstilo
    
            .PageSettings.TopMargin = 250
            .PageSettings.LeftMargin = 250
            .PageSettings.RightMargin = 50
            .PageSettings.BottomMargin = 50
              
            .Show
        End With
    End If
    'de.cn.Execute "delete from tmpConsumosTarjeta where consumo1=0 and consumo2=0"
    de.cn.CommitTrans
    varTrans = False
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNingunLote_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprLotes
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: .Value = 0
            Next
        End If
    End With
    'sprMateriales.MaxRows = 0
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTodosLotes_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprLotes
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: .Value = 1
            Next
        End If
    End With
    
    'sprMateriales.MaxRows = 0
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub Check2_Click()
    If Check2.Value = 1 Then txtEstilo.Visible = True: lblEstilo.Visible = True Else txtEstilo = "": lblEstilo = "": txtEstilo.Visible = False: lblEstilo.Visible = True
End Sub

Private Sub Command1_Click()
On Error GoTo error
    Dim r As Integer
    
    With sprProv
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: .Value = 1
            Next
        End If
    End With
    
    
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub Command2_Click()
 On Error GoTo error
    Dim r As Integer
    
    With sprProv
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 3: .Value = 0
            Next
        End If
    End With
    
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "error"
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select  max(programa)as programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
txtProgramaDel.Text = rs!Programa
txtProgramaAl.Text = rs!Programa
rs.Close
Dim RSCONFIG As ADODB.Recordset
Set RSCONFIG = New ADODB.Recordset
RSCONFIG.Open "Select ImagenTarjetaProd from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
varImgBct = RSCONFIG!imagentarjetaprod
RSCONFIG.Close

LlenaLotes

End Sub

Private Sub optPorLote_Click()
    txtProgramaDel.Visible = False
    fraLotes.Visible = True
    txtLoteI.SetFocus
    sprLotes.Visible = False
    sprLotes.MaxRows = 0
    txtProgramaDel = ""
    txtProgramaAl = ""
    btnTodosLotes.Visible = False
    btnNingunLote.Visible = False
    txtProgramaAl.Visible = False
End Sub

Private Sub optPorPrograma_Click()
    txtProgramaDel.Visible = True
    fraLotes.Visible = False
    txtProgramaDel.SetFocus
    sprLotes.Visible = True
    btnTodosLotes.Visible = True
    btnNingunLote.Visible = True
    txtProgramaAl.Visible = True
End Sub

Private Sub optTarjetaProd_Click()
    sprProv.Visible = False
    Me.Height = 6100
End Sub

Private Sub optTarjetaSuela_Click()
    sprProv.Visible = True
    Me.Height = 8500
    LlenaProv
End Sub

Private Sub optTodosRep_Click()
    sprProv.Visible = False
    Me.Height = 6100
End Sub



Private Sub txtEstilo_Change()
On Error GoTo error
    lblEstilo = ""
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
    Else
        MsgBox "No existe estilo con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If
        
        txtEstilo_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtLoteF_Change()
    sprProv.MaxRows = 0
End Sub

Private Sub txtLoteF_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then LlenaProv: btnImprimir.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtLoteI_Change()
    txtLoteF = ""
    sprProv.MaxRows = 0
End Sub

Private Sub txtLoteI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLoteF.SetFocus: LlenaProv: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtPrograma_Change()
    sprProv.MaxRows = 0
End Sub

Private Sub txtProgramaAl_Change()
sprLotes.MaxRows = 0
sprProv.MaxRows = 0
End Sub

Private Sub txtProgramaAl_Validate(Cancel As Boolean)
If optPorPrograma Then
    If txtProgramaAl.Text = "" Or txtProgramaDel.Text = "" Then
        Cancel = True
        Exit Sub
    End If
    LlenaLotes
End If
End Sub

Private Sub txtProgramaDel_Change()
sprLotes.MaxRows = 0
sprProv.MaxRows = 0
End Sub

Private Sub txtProgramaDel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtProgramaDel) <> "" Then txtProgramaAl.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub
Private Sub LlenaLotes()
    If Trim(txtProgramaDel) = "" Then txtProgramaAl.SetFocus: Exit Sub
    If Trim(txtProgramaAl) = "" Then txtProgramaAl.SetFocus: Exit Sub
    If Val(txtProgramaDel) > Val(txtProgramaAl) Then
    MsgBox "El lote inicial deb ser menor o igual que el lote final.", vbCritical, "Mensaje":
    sprLotes.MaxRows = 0
    txtProgramaDel = ""
    txtProgramaAl = ""
    txtProgramaDel.SetFocus
    Exit Sub
    End If
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprLotes.MaxRows = 0
    
    rs.Open "select distinct programa, lote from lotes where programa between " & Val(txtProgramaDel) & " and " & Val(txtProgramaAl) & " order by lote", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprLotes
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!Programa
                .Col = 2: .Text = rs!LOTE
                .Col = 3: .Value = 1
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen lotes para mostrar.", vbExclamation, "Mensaje"
    End If
End Sub
Private Sub txtProgramaAl_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 And Trim(txtProgramaAl) <> "" Then
        
        If optPorPrograma Then LlenaLotes
        LlenaProv
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

