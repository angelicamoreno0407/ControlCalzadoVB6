VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmImprimeHojaDeCostos 
   BackColor       =   &H00BF6624&
   Caption         =   "Reporte de consumos"
   ClientHeight    =   5655
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14505
   LinkTopic       =   "Form1"
   ScaleHeight     =   5655
   ScaleWidth      =   14505
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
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
      Height          =   1440
      Left            =   375
      TabIndex        =   14
      Top             =   1800
      Width           =   5115
      Begin VB.OptionButton optFormato1 
         BackColor       =   &H00BF6624&
         Caption         =   "Con Precios y unidades de costeo"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   300
         TabIndex        =   16
         Top             =   225
         Value           =   -1  'True
         Width           =   3540
      End
      Begin VB.OptionButton optFormato2 
         BackColor       =   &H00BF6624&
         Caption         =   "Incluir Proveedores, precios y unidades de compra"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   300
         TabIndex        =   15
         Top             =   825
         Width           =   4515
      End
   End
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   615
      Left            =   13425
      Picture         =   "frmImprimeHojaDeCostos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   2400
      Width           =   645
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   13425
      Picture         =   "frmImprimeHojaDeCostos.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   450
      Width           =   660
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   13425
      Picture         =   "frmImprimeHojaDeCostos.frx":082C
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   1425
      Width           =   660
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Costo"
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
      TabIndex        =   5
      Top             =   900
      Width           =   5115
      Begin VB.OptionButton optDiferenciaCosto 
         BackColor       =   &H00BF6624&
         Caption         =   "Diferencia de costos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   3150
         TabIndex        =   9
         Top             =   300
         Width           =   1890
      End
      Begin VB.OptionButton optUltCosto 
         BackColor       =   &H00BF6624&
         Caption         =   "Último autorizado"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1350
         TabIndex        =   7
         Top             =   300
         Width           =   1665
      End
      Begin VB.OptionButton optActual 
         BackColor       =   &H00BF6624&
         Caption         =   "Actual"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   6
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
   End
   Begin VB.TextBox txtProducto 
      Alignment       =   2  'Center
      Height          =   375
      Left            =   2385
      TabIndex        =   0
      Top             =   4020
      Width           =   1275
   End
   Begin VB.CommandButton btnBuscaProd 
      BackColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   3705
      Picture         =   "frmImprimeHojaDeCostos.frx":0C04
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4050
      Width           =   495
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      MaskColor       =   &H8000000D&
      Picture         =   "frmImprimeHojaDeCostos.frx":0ED4
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmImprimeHojaDeCostos.frx":179E
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprCon 
      Height          =   5115
      Left            =   5625
      TabIndex        =   13
      Top             =   225
      Width           =   7665
      _Version        =   524288
      _ExtentX        =   13520
      _ExtentY        =   9022
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   4
      SpreadDesigner  =   "frmImprimeHojaDeCostos.frx":1CB9
   End
   Begin VB.Label lblProducto 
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
      Height          =   720
      Left            =   75
      TabIndex        =   8
      Top             =   4500
      Width           =   5550
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Producto :"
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
      Height          =   195
      Left            =   1305
      TabIndex        =   4
      Top             =   4140
      Width           =   975
   End
End
Attribute VB_Name = "frmImprimeHojaDeCostos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim arrActual(4) As String
Dim arrAnterior(4) As String

Private Sub btnBuscaProd_Click()
    varAyudaCatalogo = "Productos"
    varcveAyuda = ""
    'frmAyudaCatalogos.Show 1
    frmAyudaProductos.Show 1
    If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
    txtProducto_Validate True
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    Dim RSOR As adodb.Recordset
    Dim orden
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    Dim varComplementos As Double
    Dim varMaterialesInd, varMobra, varMatDire, varGasInd, varMobraInd, varGastDir, varDepMaq, varCostoPrimo  As Double
    If optFormato1 Then
    If optDiferenciaCosto = True Then
        arDifCostos.DataControl1.ConnectionString = de.cn.ConnectionString
        arDifCostos.DataControl1.Source = "Select x.Producto, vp.Estilo, vp.Corrida, vp.Combinacion, " & _
        "(SUM(x.costo) + (select isnull(sum(Importe), 0) as importe from GastosCosteoPT))  as costocons, " & _
        "(SUM(costomat) +  (select isnull(sum(Importe), 0) as importe from GastosCosteoPT)) as costomat, " & _
        "((Sum(costomat) + (SELECT Isnull(Sum(importe), 0) AS importe FROM   gastoscosteopt)-(Sum(x.costo) + (SELECT Isnull(Sum(importe), 0) AS importe FROM   gastoscosteopt)))) as diferencia " & _
        "from( " & _
        "(Select PIEZA,Producto, (Consumo * Precio) as costo, 0 as costomat from ConsumosXPieza " & _
        "Union " & _
        "Select PIEZA,Producto, (Cantidad * Costo) as costo, 0 as costomat from ConsumoComplementosProd " & _
        "Union " & _
        "Select 0 as pieza,Producto, Costo, 0 as costomat from MObra) " & _
        "Union " & _
        "(Select cp.Pieza,cp.Producto, 0 as costo, (cp.consumo * (m.CostoA/m.EquivalenciaUCosteo)) as costomat from ConsumosXPieza cp inner join materiales m on cp.material = m.cvematerial " & _
        " Union " & _
        " Select PIEZA,Producto,  0 as costo, (Cantidad * Costo) as costomat from ConsumoComplementosProd " & _
         "Union " & _
         "Select 0 AS Pieza,Producto, 0 as costo, Costo as costomat from MObra) " & _
         ")x " & _
        "inner join vwProductos vp on x.Producto = vp.cveProducto " & _
        "inner join productos p on x.producto = p.cveproducto " & _
        "Where p.descontinuado = 0 " & _
        "group by x.Producto, vp.Estilo, vp.Corrida, vp.Combinacion " & _
        "order by diferencia"
        arDifCostos.Show
        Exit Sub
    End If
    If Trim(txtProducto) = "" Then MsgBox "Indique el producto", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    'de.cn.Execute "CREATE TABLE #ResumenHojaCostos([Concepto] [varchar](50) NULL,[Cantiad] [decimal](18, 2) NULL,[orden] [int] NULL)"
    de.cn.Execute "truncate table resumenhojacostos"
    With arReportedeHojaDeCostos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        
        If optActual Then
            ' TOMA EL PRECIO DIRECTAMENTE DE LOS MATERIALES PARA QUE SEA EL PRECIO ACTUAL DE ESTOS
            .adoDatos.Source = "select  apartado,vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, vwp.marca, vwp.cliente,vwp.cvehorma,vwp.horma, x.apartado, x.cveDepartamento, x.Departamento, x.cvedato1, x.dato1, x.cveUnidad, x.unidad, x.cvematerial, x.material, x.consumo, x.precio, (x.consumo * x.precio) as Costo " & _
            "from ( " & _
                "select c.producto, 'Consumos' as Apartado, d.cveDepartamento, d.Departamento, pc.cvepieza as cveDato1, pc.pieza as Dato1, u.cveUnidad, u.unidad, m.cvematerial, m.Material, c.consumo, m.costoa / m.equivalenciaucosteo as precio " & _
                "from ConsumosXPieza c " & _
                "inner join DeptosProd d on c.Departamento = d.cveDepartamento " & _
                "inner join PiezasConsumos pc on c.Pieza = pc.cvePieza " & _
                "inner join materiales m on c.material = m.cvematerial " & _
                "inner join  UnidadesMP u on m.UnidadCosteo = u.cveUnidad " & _
                "where c.Producto =  " & Val(txtProducto) & " " & _
                "union " & _
                "select m.producto, 'Mano de obra' as Apartado, d.cveDepartamento, d.Departamento, f.cvefraccion as cvedato1, f.fraccion as Dato1,  0 as cveUnidad, '' as unidad, 0 as cvematerial,  '' as material, 1 as consumo, m.costo as precio " & _
                "from mobra m " & _
                "inner join DeptosProd d on m.Departamento = d.cvedepartamento " & _
                "inner join fracciones f on m.fraccion = f.cvefraccion " & _
                "where m.Producto = " & Val(txtProducto) & " " & _
                "union " & _
                "select c.producto, 'Complementos' as apartado, 0 as cvedepartamento, '' as departamento, pc.cvepieza as cvedato1, pc.pieza as dato1, u.cveunidad, u.unidad, cp.cvecomplemento as cvematerial, cp.complemento as material, c.cantidad as consumo, cp.costo as Precio " & _
                "from ConsumoComplementosProd c " & _
                "inner join complementosproductos cp on c.Complemento = cp.cvecomplemento " & _
                "inner join piezasconsumos pc on c.pieza = pc.cvepieza " & _
                "inner join unidadesmp u on cp.unidad = u.cveunidad " & _
                "where c.producto = " & Val(txtProducto) & _
                ") x " & _
            "inner join vwproductos vwp on x.producto = vwp.cveproducto " & _
            "order by vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, x.apartado, x.cveDepartamento, x.material "
            
            '  OBTENGO LOS MATERIALES DIRECTOS
            'rs.Open "select sum(consumo) as materialesdirectos from consumosxpieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            'rs.Open "select isnull(sum(Consumo * precio), 0) as CostoMatDir from ConsumosXPieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            rs.Open "select isnull(sum(consumo * (costoa / EquivalenciaUCosteo)), 0) as costomatdir " & _
                "from ConsumosXPieza cp " & _
                "inner join materiales m on cp.material = m.cvematerial " & _
                "Where cp.producto = " & Val(txtProducto), de.cn, adOpenKeyset
                
            'varMatDire = rs!materialesdirectos
            varMatDire = rs!costomatdir
            '.lblMaterialDir = Format(varMatDire, "#,##0.00")
            Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=900", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
            If RSOR!mostrar = 1 Then
                de.cn.Execute "insert into resumenhojacostos values ('MATERIALES DIRECTOS'," & CCur(varMatDire) & "," & orden & ")"
            End If
            RSOR.Close
            rs.Close
            
        Else
            ' TOMA EL PRECIO DE LOS MATERIALES DE LOS CONSUMOS, ES EL PRECIO QUE COSTABA EL MATERIAL EN EL MOMENTO EN QUE SE CAPTURÓ EL COSTO
            .adoDatos.Source = "select  apartado,vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, vwp.marca, vwp.cliente, vwp.cvehorma,vwp.horma,x.apartado, x.cveDepartamento, x.Departamento, x.cvedato1, x.dato1, x.cveUnidad, x.unidad, x.cvematerial, x.material, x.consumo, x.precio, (x.consumo * x.precio) as Costo " & _
            "from ( " & _
                "select c.producto, 'Consumos' as Apartado, d.cveDepartamento, d.Departamento, pc.cvepieza as cveDato1, pc.pieza as Dato1, u.cveUnidad, u.unidad, m.cvematerial, m.Material, c.consumo, C.PRECIO  " & _
                "from ConsumosXPieza c " & _
                "inner join DeptosProd d on c.Departamento = d.cveDepartamento " & _
                "inner join PiezasConsumos pc on c.Pieza = pc.cvePieza " & _
                "inner join materiales m on c.material = m.cvematerial " & _
                "inner join  UnidadesMP u on m.UnidadCosteo = u.cveUnidad " & _
                "where c.Producto =  " & Val(txtProducto) & " " & _
                "union " & _
                "select m.producto, 'Mano de obra' as Apartado, d.cveDepartamento, d.Departamento, f.cvefraccion as cvedato1, f.fraccion as Dato1,  0 as cveUnidad, '' as unidad, 0 as cvematerial,  '' as material, 1 as consumo, m.costo as precio " & _
                "from mobra m " & _
                "inner join DeptosProd d on m.Departamento = d.cvedepartamento " & _
                "inner join fracciones f on m.fraccion = f.cvefraccion " & _
                "where m.Producto = " & Val(txtProducto) & " " & _
                "union " & _
                "select c.producto, 'Complementos' as apartado, 0 as cvedepartamento, '' as departamento, 0 as cvedato1, '' as dato1, u.cveunidad, u.unidad, cp.cvecomplemento as cvematerial, cp.complemento as material, c.cantidad as consumo, c.costo as Precio " & _
                "from ConsumoComplementosProd c " & _
                "inner join complementosproductos cp on c.Complemento = cp.cvecomplemento " & _
                "inner join unidadesmp u on cp.unidad = u.cveunidad " & _
                "where c.producto = " & Val(txtProducto) & _
                ") x " & _
            "inner join vwproductos vwp on x.producto = vwp.cveproducto " & _
            "order by vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, x.apartado,  x.cveDepartamento, x.material "
            
            '  OBTENGO LOS MATERIALES DIRECTOS
            'rs.Open "select sum(consumo) as materialesdirectos from consumosxpieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            rs.Open "select isnull(sum(Consumo * precio), 0) as CostoMatDir from ConsumosXPieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            'varMatDire = rs!materialesdirectos
            varMatDire = rs!costomatdir
            '.lblMaterialDir = Format(varMatDire, "#,##0.00")
            'MATERIALES DIRECTOS CLAVE 900
            'BUSCO EL ORDEN DE MATERIALES DIRECTOS
            
            Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=900", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
            If RSOR!mostrar = 1 Then
                de.cn.Execute "insert into resumenhojacostos values ('MATERIALES DIRECTOS'," & CCur(varMatDire) & "," & orden & ")"
            End If
            RSOR.Close
            rs.Close
        
        End If

        
        
        '  OBTENGO LA MANO DE OBRA DIRECTA
        rs.Open "select isnull(sum(Costo), 0) as importe from mobra  where producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        varMobra = rs!Importe
        '.lblMObraDir = Format(varMobra, "#,##0.00")
        Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=902", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
        If RSOR!mostrar = 1 Then
            de.cn.Execute "insert into resumenhojacostos values ('MANO DE OBRA DIRECTA'," & CCur(varMobra) & ", " & orden & ")"
        End If
        RSOR.Close
        rs.Close
        
        
        '  OBTENGO LOS GASTOS DE los complementos.  toma el costo actual
        
        rs.Open "select isnull(sum(cc.cantidad * c.costo), 0) as ComplementosTot " & _
            "from ConsumoComplementosProd cc " & _
            "inner join complementosproductos c on cc.complemento = c.cvecomplemento " & _
            "Where cc.producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        varComplementos = rs!complementostot
        
        Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=901", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
        '.lblComplementos = Format(varComplementos, "#,##0.00")
        If RSOR!mostrar = 1 Then
            de.cn.Execute "insert into resumenhojacostos values ('COMPLEMENTOS'," & CCur(varComplementos) & ", " & orden & ")"
        End If
        RSOR.Close
        rs.Close
        
        '    coto total
'        varCostoPrimo = Format((varMaterialesInd + varMobra + varMatDire + varGasInd + varMobraInd + varGastDir + varDepMaq + varCostoPrimo + varComplementos), "#,##0.00")
'        .lblPrimo = Format(varCostoPrimo, "#,##0.00")
        
        
        '  OBTENGO LOS GASTOS
        Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT * FROM TIPOSDEGASTOS WHERE CVETIPOGASTO<900", de.cn, adOpenKeyset, adLockReadOnly
            Dim G
            For G = 1 To RSOR.RecordCount
                orden = RSOR!orden
                rs.Open "select isnull(sum(Importe), 0) as importe from GastosCosteoPT  where TipodeGasto = " & RSOR!cvetipogasto & " "
                varMaterialesInd = rs!Importe
                '.lblMaterialesInd = Format(varMaterialesInd, "#,##0.00")
                If RSOR!mostrar = 1 Then
                    de.cn.Execute "insert into resumenhojacostos values ('" & RSOR!tipogasto & "'," & CCur(varMaterialesInd) & ", " & orden & ")"
                End If
                rs.Close
                RSOR.MoveNext
            Next G
            RSOR.Close
        
'
                If optActual Then
            .lblParam1 = "Impresión al costo actual de materiales"
        ElseIf optUltCosto Then
            .lblParam1 = "Impresión al último costo autorizado"
        End If
        
        
        
        
        .PageSettings.PaperSize = 1
        .PageSettings.LeftMargin = 400
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1000
        .PageSettings.BottomMargin = 200
        
        .lblFechaImp = FechaYHoraNormalServidor
        
        
        
        .Show
        
    End With
    End If
    If optFormato2 Then
        If Trim(txtProducto) = "" Then MsgBox "Indique el producto", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    'de.cn.Execute "CREATE TABLE #ResumenHojaCostos([Concepto] [varchar](50) NULL,[Cantiad] [decimal](18, 2) NULL,[orden] [int] NULL)"
    de.cn.Execute "truncate table resumenhojacostos"
    With arReportedeHojaDeCostos2
        .adoDatos.ConnectionString = de.cn.ConnectionString
        
        If optActual Then
            ' TOMA EL PRECIO DIRECTAMENTE DE LOS MATERIALES PARA QUE SEA EL PRECIO ACTUAL DE ESTOS
            .adoDatos.Source = "select  apartado,vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, vwp.marca, vwp.cliente,vwp.cvehorma,vwp.horma, x.apartado, x.cveDepartamento, x.Departamento, x.cvedato1, x.dato1, x.cveUnidad, x.unidad, x.cvematerial, x.material, x.consumo, x.precio, (x.consumo * x.precio) as Costo,x.cveproveedor,x.nomprov,x.unidadcpa,x.unidad2,x.equivalenciaucpa,x.costoa  " & _
            "from ( " & _
                "select c.producto, 'Consumos' as Apartado, d.cveDepartamento, d.Departamento, pc.cvepieza as cveDato1, pc.pieza as Dato1, u.cveUnidad, u.unidad, m.cvematerial, m.Material, c.consumo, m.costoa / m.equivalenciaucosteo as precio " & _
                ",pv.cveproveedor,pv.proveedor as nomprov, m.unidadcpa,u2.unidad as unidad2, m.equivalenciaucpa,m.costoa from ConsumosXPieza c " & _
                " inner join DeptosProd d on c.Departamento = d.cveDepartamento " & _
                "inner join PiezasConsumos pc on c.Pieza = pc.cvePieza " & _
                "inner join materiales m on c.material = m.cvematerial inner join proveedores pv on m.proveedor=pv.cveproveedor " & _
                "inner join  UnidadesMP u on m.UnidadCosteo = u.cveUnidad  inner join UnidadesMP u2 on m.unidadcpa=u2.cveunidad " & _
                "where c.Producto =  " & Val(txtProducto) & " " & _
                "union " & _
                "select m.producto, 'Mano de obra' as Apartado, d.cveDepartamento, d.Departamento, f.cvefraccion as cvedato1, f.fraccion as Dato1,  0 as cveUnidad, '' as unidad, 0 as cvematerial,  '' as material, 1 as consumo, m.costo as precio " & _
                ",0 as cveproveedor,' ' as nomprov, 0 as unidadcpa,' ' as unidad2,1 as equivalenciaucpa,0 as costoa from mobra m " & _
                "inner join DeptosProd d on m.Departamento = d.cvedepartamento " & _
                "inner join fracciones f on m.fraccion = f.cvefraccion " & _
                "where m.Producto = " & Val(txtProducto) & " " & _
                "union " & _
                "select c.producto, 'Complementos' as apartado, 0 as cvedepartamento, '' as departamento, pc.cvepieza as cvedato1, pc.pieza as dato1, u.cveunidad, u.unidad, cp.cvecomplemento as cvematerial, cp.complemento as material, c.cantidad as consumo, cp.costo as Precio " & _
                ",0 as cveproveedor,' ' as nomprov, 0 as unidadcpa,' ' as unidad2,1 as equivalenciaucpa,0 as costoa from ConsumoComplementosProd c " & _
                "inner join complementosproductos cp on c.Complemento = cp.cvecomplemento " & _
                "inner join piezasconsumos pc on c.pieza = pc.cvepieza " & _
                "inner join unidadesmp u on cp.unidad = u.cveunidad " & _
                "where c.producto = " & Val(txtProducto) & _
                ") x " & _
            "inner join vwproductos vwp on x.producto = vwp.cveproducto " & _
            "order by vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, x.apartado, x.cveDepartamento, x.material "
            
            '  OBTENGO LOS MATERIALES DIRECTOS
            'rs.Open "select sum(consumo) as materialesdirectos from consumosxpieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            'rs.Open "select isnull(sum(Consumo * precio), 0) as CostoMatDir from ConsumosXPieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            rs.Open "select isnull(sum(consumo * (costoa / EquivalenciaUCosteo)), 0) as costomatdir " & _
                "from ConsumosXPieza cp " & _
                "inner join materiales m on cp.material = m.cvematerial " & _
                "Where cp.producto = " & Val(txtProducto), de.cn, adOpenKeyset
                
            'varMatDire = rs!materialesdirectos
            varMatDire = rs!costomatdir
            '.lblMaterialDir = Format(varMatDire, "#,##0.00")
            Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=900", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
            If RSOR!mostrar = 1 Then
                de.cn.Execute "insert into resumenhojacostos values ('MATERIALES DIRECTOS'," & CCur(varMatDire) & "," & orden & ")"
            End If
            RSOR.Close
            rs.Close
            
        Else
            ' TOMA EL PRECIO DE LOS MATERIALES DE LOS CONSUMOS, ES EL PRECIO QUE COSTABA EL MATERIAL EN EL MOMENTO EN QUE SE CAPTURÓ EL COSTO
            .adoDatos.Source = "select  apartado,vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, vwp.marca, vwp.cliente, vwp.cvehorma,vwp.horma,x.apartado, x.cveDepartamento, x.Departamento, x.cvedato1, x.dato1, x.cveUnidad, x.unidad, x.cvematerial, x.material, x.consumo, x.precio, (x.consumo * x.precio) as Costo, " & _
            "x.cveproveedor,x.nomprov,x.unidadcpa,x.unidad2,x.equivalenciaucpa,x.costoa  " & _
            "from ( " & _
                "select c.producto, 'Consumos' as Apartado, d.cveDepartamento, d.Departamento, pc.cvepieza as cveDato1, pc.pieza as Dato1, u.cveUnidad, u.unidad, m.cvematerial, m.Material, c.consumo, C.PRECIO  " & _
                ",pv.cveproveedor,pv.proveedor as nomprov, m.unidadcpa,u2.unidad as unidad2, m.equivalenciaucpa,C.PRECIO*m.equivalenciaucosteo as costoa from ConsumosXPieza c " & _
                "inner join DeptosProd d on c.Departamento = d.cveDepartamento " & _
                "inner join PiezasConsumos pc on c.Pieza = pc.cvePieza " & _
                "inner join materiales m on c.material = m.cvematerial  inner join proveedores pv on m.proveedor=pv.cveproveedor  " & _
                "inner join  UnidadesMP u on m.UnidadCosteo = u.cveUnidad   inner join UnidadesMP u2 on m.unidadcpa=u2.cveunidad  " & _
                "where c.Producto =  " & Val(txtProducto) & " " & _
                "union " & _
                "select m.producto, 'Mano de obra' as Apartado, d.cveDepartamento, d.Departamento, f.cvefraccion as cvedato1, f.fraccion as Dato1,  0 as cveUnidad, '' as unidad, 0 as cvematerial,  '' as material, 1 as consumo, m.costo as precio " & _
                ",0 as cveproveedor,' ' as nomprov, 0 as unidadcpa,' ' as unidad2,1 as equivalenciaucpa,0 as costoa from mobra m " & _
                "inner join DeptosProd d on m.Departamento = d.cvedepartamento " & _
                "inner join fracciones f on m.fraccion = f.cvefraccion " & _
                "where m.Producto = " & Val(txtProducto) & " " & _
                "union " & _
                "select c.producto, 'Complementos' as apartado, 0 as cvedepartamento, '' as departamento, 0 as cvedato1, '' as dato1, u.cveunidad, u.unidad, cp.cvecomplemento as cvematerial, cp.complemento as material, c.cantidad as consumo, c.costo as Precio " & _
                ",0 as cveproveedor,' ' as nomprov, 0 as unidadcpa,' ' as unidad2,1 as equivalenciaucpa,0 as costoa from ConsumoComplementosProd c " & _
                "inner join complementosproductos cp on c.Complemento = cp.cvecomplemento " & _
                "inner join unidadesmp u on cp.unidad = u.cveunidad " & _
                "where c.producto = " & Val(txtProducto) & _
                ") x " & _
            "inner join vwproductos vwp on x.producto = vwp.cveproducto " & _
            "order by vwp.cveProducto, vwp.Estilo, vwp.Corrida, vwp.combinacion, x.apartado,  x.cveDepartamento, x.material "
            
            '  OBTENGO LOS MATERIALES DIRECTOS
            'rs.Open "select sum(consumo) as materialesdirectos from consumosxpieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            rs.Open "select isnull(sum(Consumo * precio), 0) as CostoMatDir from ConsumosXPieza where Producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            'varMatDire = rs!materialesdirectos
            varMatDire = rs!costomatdir
            '.lblMaterialDir = Format(varMatDire, "#,##0.00")
            'MATERIALES DIRECTOS CLAVE 900
            'BUSCO EL ORDEN DE MATERIALES DIRECTOS
            
            Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=900", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
            If RSOR!mostrar = 1 Then
                de.cn.Execute "insert into resumenhojacostos values ('MATERIALES DIRECTOS'," & CCur(varMatDire) & "," & orden & ")"
            End If
            RSOR.Close
            rs.Close
        
        End If

        
        
        '  OBTENGO LA MANO DE OBRA DIRECTA
        rs.Open "select isnull(sum(Costo), 0) as importe from mobra  where producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        varMobra = rs!Importe
        '.lblMObraDir = Format(varMobra, "#,##0.00")
        Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=902", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
        If RSOR!mostrar = 1 Then
            de.cn.Execute "insert into resumenhojacostos values ('MANO DE OBRA DIRECTA'," & CCur(varMobra) & ", " & orden & ")"
        End If
        RSOR.Close
        rs.Close
        
        
        '  OBTENGO LOS GASTOS DE los complementos.  toma el costo actual
        
        rs.Open "select isnull(sum(cc.cantidad * c.costo), 0) as ComplementosTot " & _
            "from ConsumoComplementosProd cc " & _
            "inner join complementosproductos c on cc.complemento = c.cvecomplemento " & _
            "Where cc.producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        varComplementos = rs!complementostot
        
        Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT ORDEN,Mostrar FROM TIPOSDEGASTOS WHERE CVETIPOGASTO=901", de.cn, adOpenKeyset, adLockReadOnly
            If RSOR.RecordCount > 0 Then
                orden = RSOR!orden
            End If
        '.lblComplementos = Format(varComplementos, "#,##0.00")
        If RSOR!mostrar = 1 Then
            de.cn.Execute "insert into resumenhojacostos values ('COMPLEMENTOS'," & CCur(varComplementos) & ", " & orden & ")"
        End If
        RSOR.Close
        rs.Close
        
        '    coto total
'        varCostoPrimo = Format((varMaterialesInd + varMobra + varMatDire + varGasInd + varMobraInd + varGastDir + varDepMaq + varCostoPrimo + varComplementos), "#,##0.00")
'        .lblPrimo = Format(varCostoPrimo, "#,##0.00")
        
        
        '  OBTENGO LOS GASTOS
        Set RSOR = New adodb.Recordset
            orden = 0
            RSOR.Open "SELECT * FROM TIPOSDEGASTOS WHERE CVETIPOGASTO<900", de.cn, adOpenKeyset, adLockReadOnly
            Dim G2
            For G2 = 1 To RSOR.RecordCount
                orden = RSOR!orden
                rs.Open "select isnull(sum(Importe), 0) as importe from GastosCosteoPT  where TipodeGasto = " & RSOR!cvetipogasto & " "
                varMaterialesInd = rs!Importe
                '.lblMaterialesInd = Format(varMaterialesInd, "#,##0.00")
                If RSOR!mostrar = 1 Then
                    de.cn.Execute "insert into resumenhojacostos values ('" & RSOR!tipogasto & "'," & CCur(varMaterialesInd) & ", " & orden & ")"
                End If
                rs.Close
                RSOR.MoveNext
            Next G2
            RSOR.Close
        
'
                If optActual Then
            .lblParam1 = "Impresión al costo actual de materiales"
        ElseIf optUltCosto Then
            .lblParam1 = "Impresión al último costo autorizado"
        End If
        
        
        
        
        .PageSettings.PaperSize = 1
        .PageSettings.LeftMargin = 400
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1000
        .PageSettings.BottomMargin = 200
        
        .lblFechaImp = FechaYHoraNormalServidor
        
        
        
        .Show
        
    End With
    
    End If
    
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnPrimero_Click()
    With sprCon
        .Row = .ActiveRow
        If .Row = 1 Then Exit Sub
        .Row = .ActiveRow - 1
        Dim i As Integer
        .Col = 1
        arrAnterior(1) = .Text
        .Col = 2
        arrAnterior(2) = .Text
        .Col = 3
        arrAnterior(3) = .Text
        .Col = 4
        arrAnterior(4) = .Value
        
        .Col = 1
        .Text = arrActual(1)
        .Col = 4
        .Value = arrActual(4)
        .Col = 2
        .Text = arrActual(2)
        .Col = 3
        .Text = .ActiveRow - 1
        .Row = .ActiveRow
        .Col = 1
        .Text = arrAnterior(1)
        .Col = 4
        .Value = arrAnterior(4)
        .Col = 2
        .Text = arrAnterior(2)
        
        .Col = 3
        If arrAnterior(3) < .ActiveRow - 1 Then
        
        .Text = arrAnterior(3)
        Else
        .Text = .ActiveRow
        End If
        .SetActiveCell 2, .ActiveRow - 1
        For i = 1 To sprCon.MaxRows
            sprCon.Row = i
            If sprCon.Row = sprCon.ActiveRow Then
                sprCon.Col = 1
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 2
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 3
                sprCon.BackColor = &H80C0FF
            Else
                sprCon.Col = 1
                sprCon.BackColor = &H80000005
                sprCon.Col = 2
                sprCon.BackColor = &H80000005
                sprCon.Col = 3
                sprCon.BackColor = &H80000005
            End If
        Next i
    End With
End Sub

Private Sub btnUltimo_Click()
    With sprCon
        .Row = .ActiveRow
        If .Row = .MaxRows Then Exit Sub
        .Row = .ActiveRow + 1
        Dim i As Integer
        .Col = 1
        arrAnterior(1) = .Text
        .Col = 2
        arrAnterior(2) = .Text
        .Col = 3
        arrAnterior(3) = .Text
        .Col = 4
        arrAnterior(4) = .Value
        
        .Col = 1
        .Text = arrActual(1)
        .Col = 4
        .Value = arrActual(4)
        .Col = 2
        .Text = arrActual(2)
        .Col = 3
        .Text = .ActiveRow + 1
        
        
        .Row = .ActiveRow
        .Col = 1
        .Text = arrAnterior(1)
        .Col = 4
        .Value = arrAnterior(4)
        .Col = 2
        .Text = arrAnterior(2)
        .Col = 3
        If arrAnterior(3) > .ActiveRow + 1 Then
        
        .Text = arrAnterior(3)
        Else
        .Text = .ActiveRow
        End If
        .SetActiveCell 2, .ActiveRow + 1
        For i = 1 To sprCon.MaxRows
            sprCon.Row = i
            If sprCon.Row = sprCon.ActiveRow Then
                sprCon.Col = 1
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 2
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 3
                sprCon.BackColor = &H80C0FF
            Else
                sprCon.Col = 1
                sprCon.BackColor = &H80000005
                sprCon.Col = 2
                sprCon.BackColor = &H80000005
                sprCon.Col = 3
                sprCon.BackColor = &H80000005
            End If
        Next i
    End With
End Sub

Private Sub cmdGraba_Click()
    Dim Clave, orden As Integer, i, mostrar
    
    varProceso = "OrdenHojaCostos"


    varAutorizado = ""
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then
        MsgBox "Usuario no autorizado para este procecso", vbCritical, "Mensaje"
        Exit Sub
    End If
    For i = 1 To sprCon.MaxRows
        sprCon.Row = i
        sprCon.Col = 1
        Clave = Val(sprCon.Text)
        sprCon.Col = 3
        orden = Val(sprCon.Text)
        sprCon.Col = 4
        If sprCon.Value = 1 Then mostrar = 1 Else mostrar = 0
        de.cn.Execute "update tiposdegastos set Orden = " & orden & ",mostrar=" & mostrar & " where cvetipogasto = " & Clave
    Next i
    MsgBox "El órden de los gastos se ha actualizado correctamente", vbInformation
End Sub



Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Option1_Click()

End Sub

Private Sub Form_Activate()
Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    sprCon.MaxRows = 0
    rs.Open "Select * from tiposdegastos order by orden", de.cn, adOpenStatic, adLockReadOnly
    rs.MoveFirst
    Do While Not rs.EOF
        With sprCon
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            .Col = 1
            .Text = rs!cvetipogasto
            .Col = 2
            .Text = rs!tipogasto
            .Col = 3
            .Text = rs!orden
            .Col = 4
                If rs!mostrar = 1 Then .Value = 1 Else .Value = 0
            rs.MoveNext
        End With
    Loop
End Sub

Private Sub Form_Load()
Dim rsBuscar As adodb.Recordset
Set rsBuscar = New adodb.Recordset

rsBuscar.Open "select * from TiposdeGastos WHERE CVETIPOGASTO>=900", de.cn, adOpenKeyset, adLockReadOnly
If rsBuscar.RecordCount = 0 Then
    MsgBox "Se agregaran los gastos fijos al Catalogo", vbInformation, "CCalzado"
    de.cn.Execute "insert TiposdeGastos values (900, 'Materiales Directos',0,'" & FechaYHoraServidor & "',0,'" & FechaYHoraServidor & "',0,1)"
    de.cn.Execute "insert TiposdeGastos values (901, 'Complementos',0,'" & FechaYHoraServidor & "',0,'" & FechaYHoraServidor & "',0,1)"
    de.cn.Execute "insert TiposdeGastos values (902, 'Mano de Obra Directa',0,'" & FechaYHoraServidor & "',0,'" & FechaYHoraServidor & "',0,1)"
End If
rsBuscar.Close
        
End Sub

Private Sub optActual_Click()
    Label10.Visible = True
    txtProducto.Visible = True
    btnBuscaProd.Visible = True
End Sub

Private Sub optDiferenciaCosto_Click()
    Label10.Visible = False
    txtProducto.Visible = False
    btnBuscaProd.Visible = False
End Sub

Private Sub optUltCosto_Click()
    Label10.Visible = True
    txtProducto.Visible = True
    btnBuscaProd.Visible = True
End Sub

Private Sub sprCon_Click(ByVal Col As Long, ByVal Row As Long)
sprCon.Row = sprCon.ActiveRow
    sprCon.Col = 1
    arrActual(1) = sprCon.Text
    sprCon.Col = 2
    arrActual(2) = sprCon.Text
    sprCon.Col = 4
    arrActual(4) = sprCon.Value
    
    Dim i As Integer
    For i = 1 To sprCon.MaxRows
        sprCon.Row = i
        If sprCon.Row = sprCon.ActiveRow Then
            sprCon.Col = 1
            sprCon.BackColor = &H80C0FF
            sprCon.Col = 2
            sprCon.BackColor = &H80C0FF
            sprCon.Col = 3
            sprCon.BackColor = &H80C0FF
        Else
            sprCon.Col = 1
            sprCon.BackColor = &H80000005
            sprCon.Col = 2
            sprCon.BackColor = &H80000005
            sprCon.Col = 3
            sprCon.BackColor = &H80000005
        End If
    Next i

End Sub

Private Sub txtProducto_Change()
    lblProducto = ""
End Sub

Private Sub txtProducto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtProducto) = "" Then
            varAyudaCatalogo = "Productos"
            varcveAyuda = ""
            'frmAyudaCatalogos.Show 1
            frmAyudaProductos.Show 1
            If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
        End If
    
        txtProducto_Validate True
        btnImprimir.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProducto_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtProducto) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    If rs.State = 1 Then rs.Close
        
    'rs.Open "select * from vwproductos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    rs.Open "select p.cveProducto, vwp.estilo + ', ' + vwp.corrida + ', ' + vwp.combinacion + ', ' + vwp.marca + ', ' + vwp.horma + ', ' + isnull(suela.suela, '** Sin suela **')  + ' ' + vwp.cliente as descripcion " & _
        "from productos p " & _
        "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
        "left join (select producto, m.material as suela " & _
                    "from ConsumosXPieza cp " & _
                    "inner join materiales m on cp.material = m.cvematerial " & _
                    "where m.suela = 1) suela on p.cveproducto = suela.producto" & _
        " where p.cveproducto = " & Val(txtProducto) & _
        " order by vwP.Estilo, vwP.Corrida, vwP.Combinacion, vwP.Marca, vwP.Horma, vwP.cliente", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtProducto.Text = rs!Cveproducto
        lblProducto = rs!Descripcion
    Else
        MsgBox "No existe el producto con esta clave", vbCritical, "Mensaje"
        txtProducto = ""
        txtProducto.SetFocus
        
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

