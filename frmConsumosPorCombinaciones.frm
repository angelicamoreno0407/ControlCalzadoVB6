VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmConsumosPorCombinaciones 
   BackColor       =   &H00BF6624&
   Caption         =   "Catálogo de consumos por combinación. "
   ClientHeight    =   11430
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   22395
   LinkTopic       =   "Form1"
   ScaleHeight     =   11430
   ScaleWidth      =   22395
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkImprime 
      BackColor       =   &H00BF6624&
      Caption         =   "Imprimir en tarjeta"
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
      Left            =   375
      TabIndex        =   50
      Top             =   4050
      Value           =   1  'Checked
      Width           =   2190
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Consumos a Actualizar o Agregar"
      CausesValidation=   0   'False
      DragIcon        =   "frmConsumosPorCombinaciones.frx":0000
      Height          =   735
      Left            =   300
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsumosPorCombinaciones.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   41
      ToolTipText     =   "Imprimir"
      Top             =   5250
      Width           =   1710
   End
   Begin VB.CommandButton btnBusMaterial 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2145
      Picture         =   "frmConsumosPorCombinaciones.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   35
      Top             =   2850
      Width           =   495
   End
   Begin VB.CommandButton btnBusPieza 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2145
      Picture         =   "frmConsumosPorCombinaciones.frx":1464
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   2490
      Width           =   495
   End
   Begin VB.CommandButton btnBusDepartamento 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2145
      Picture         =   "frmConsumosPorCombinaciones.frx":1734
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   2130
      Width           =   495
   End
   Begin VB.CommandButton btnBusMarca 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2145
      Picture         =   "frmConsumosPorCombinaciones.frx":1A04
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   1770
      Width           =   495
   End
   Begin VB.CommandButton btnBusCorrida 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2145
      Picture         =   "frmConsumosPorCombinaciones.frx":1CD4
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   1410
      Width           =   495
   End
   Begin VB.CommandButton btnBusEstilo 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2145
      Picture         =   "frmConsumosPorCombinaciones.frx":1FA4
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   1050
      Width           =   495
   End
   Begin VB.TextBox txtDepartamento 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1305
      TabIndex        =   27
      Top             =   2145
      Width           =   800
   End
   Begin VB.TextBox txtMarca 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1305
      TabIndex        =   24
      Top             =   1770
      Width           =   800
   End
   Begin VB.Frame frmCombinaciones 
      BackColor       =   &H00BF6624&
      Caption         =   "Combinaciones"
      ForeColor       =   &H8000000E&
      Height          =   3615
      Left            =   225
      TabIndex        =   20
      Top             =   6600
      Width           =   6195
      Begin VB.CommandButton btnNingunaCombinación 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Ninguno"
         Height          =   330
         Left            =   5340
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   960
         Width           =   720
      End
      Begin VB.CommandButton btnTodasLasCombinaciones 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Todos"
         Height          =   330
         Left            =   5340
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   540
         Width           =   720
      End
      Begin FPSpreadADO.fpSpread sprComb 
         Height          =   3180
         Left            =   60
         TabIndex        =   23
         Top             =   240
         Width           =   5175
         _Version        =   524288
         _ExtentX        =   9128
         _ExtentY        =   5609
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
         SpreadDesigner  =   "frmConsumosPorCombinaciones.frx":2274
      End
   End
   Begin VB.CommandButton btnMuestraComb 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Combinaciones"
      Height          =   375
      Left            =   345
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   4650
      Width           =   1575
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2925
      Picture         =   "frmConsumosPorCombinaciones.frx":278F
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   -15
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmConsumosPorCombinaciones.frx":2CAA
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   -15
      Picture         =   "frmConsumosPorCombinaciones.frx":3295
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar "
      CausesValidation=   0   'False
      DragIcon        =   "frmConsumosPorCombinaciones.frx":3B5F
      Height          =   735
      Left            =   2175
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsumosPorCombinaciones.frx":4429
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Imprimir"
      Top             =   -15
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1425
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsumosPorCombinaciones.frx":4CF3
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtConsumo 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1305
      TabIndex        =   4
      Top             =   3600
      Width           =   1275
   End
   Begin VB.TextBox txtCorrida 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1305
      TabIndex        =   3
      Top             =   1410
      Width           =   800
   End
   Begin VB.TextBox txtMaterial 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1305
      TabIndex        =   2
      Top             =   2880
      Width           =   800
   End
   Begin VB.TextBox txtPieza 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1305
      TabIndex        =   1
      Top             =   2520
      Width           =   800
   End
   Begin VB.TextBox txtEstilo 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1305
      TabIndex        =   0
      Top             =   1050
      Width           =   800
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4110
      Left            =   6645
      TabIndex        =   40
      Top             =   1335
      Width           =   15405
      _Version        =   524288
      _ExtentX        =   27173
      _ExtentY        =   7250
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
      MaxCols         =   20
      MaxRows         =   1
      SpreadDesigner  =   "frmConsumosPorCombinaciones.frx":55BD
   End
   Begin FPSpreadADO.fpSpread SprDet2 
      Height          =   4260
      Left            =   6675
      TabIndex        =   42
      Top             =   6000
      Width           =   15405
      _Version        =   524288
      _ExtentX        =   27173
      _ExtentY        =   7514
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
      MaxCols         =   18
      MaxRows         =   1
      SpreadDesigner  =   "frmConsumosPorCombinaciones.frx":5EA7
   End
   Begin VB.Label Label16 
      BackColor       =   &H00FFFFFF&
      Caption         =   "No Revisado y No liberado"
      Height          =   240
      Left            =   7050
      TabIndex        =   49
      Top             =   675
      Width           =   1965
   End
   Begin VB.Label Label15 
      BackColor       =   &H0039A657&
      Caption         =   "Liberado"
      Height          =   240
      Left            =   7050
      TabIndex        =   48
      Top             =   375
      Width           =   1965
   End
   Begin VB.Label Label14 
      BackColor       =   &H0033D0F5&
      Caption         =   "Revisado"
      Height          =   240
      Left            =   7050
      TabIndex        =   47
      Top             =   75
      Width           =   1965
   End
   Begin VB.Label Label13 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   240
      Left            =   16800
      TabIndex        =   46
      Top             =   1050
      Width           =   1890
   End
   Begin VB.Label Label12 
      BackColor       =   &H00FFFF00&
      Caption         =   "Actualización"
      Height          =   240
      Left            =   15000
      TabIndex        =   45
      Top             =   1050
      Width           =   1515
   End
   Begin VB.Label Label11 
      Caption         =   "CONSUMO A ACTUALIZAR O A AGREGAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   6675
      TabIndex        =   44
      Top             =   1050
      Width           =   8190
   End
   Begin VB.Label Label9 
      Caption         =   "CONSULTA DE  CONSUMOS EXISTENTES POR ESTILO, CORRIDA, MARCA SELECCIONADOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   6675
      TabIndex        =   43
      Top             =   5700
      Width           =   8265
   End
   Begin VB.Label lblUnidad 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   225
      Left            =   1305
      TabIndex        =   39
      Top             =   3330
      Width           =   1335
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Unidad:"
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
      Height          =   225
      Left            =   345
      TabIndex        =   38
      Top             =   3330
      Width           =   975
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Precio:"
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
      Height          =   225
      Left            =   2985
      TabIndex        =   37
      Top             =   3330
      Width           =   795
   End
   Begin VB.Label lblPrecio 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   3900
      TabIndex        =   36
      Top             =   3330
      Width           =   1395
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Departamento:"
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
      Left            =   345
      TabIndex        =   29
      Top             =   2205
      Width           =   675
   End
   Begin VB.Label lblDepartamento 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2745
      TabIndex        =   28
      Top             =   2130
      Width           =   3435
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Marca:"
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
      Left            =   345
      TabIndex        =   26
      Top             =   1830
      Width           =   735
   End
   Begin VB.Label lblMarca 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2745
      TabIndex        =   25
      Top             =   1830
      Width           =   3435
   End
   Begin VB.Label lblEstilo 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2745
      TabIndex        =   18
      Top             =   1050
      Width           =   3435
   End
   Begin VB.Label lblMaterial 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2745
      TabIndex        =   17
      Top             =   2850
      Width           =   3435
   End
   Begin VB.Label lblPieza 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2745
      TabIndex        =   16
      Top             =   2490
      Width           =   3495
   End
   Begin VB.Label lblCorrida 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2745
      TabIndex        =   15
      Top             =   1410
      Width           =   3435
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Consumo:"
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
      Left            =   345
      TabIndex        =   9
      Top             =   3660
      Width           =   795
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Corrida:"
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
      Left            =   345
      TabIndex        =   8
      Top             =   1470
      Width           =   735
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Material:"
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
      Left            =   345
      TabIndex        =   7
      Top             =   2940
      Width           =   795
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Pieza:"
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
      Left            =   345
      TabIndex        =   6
      Top             =   2580
      Width           =   675
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Estilo:"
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
      Left            =   345
      TabIndex        =   5
      Top             =   1110
      Width           =   615
   End
End
Attribute VB_Name = "frmConsumosPorCombinaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean

Private Sub limpiaObjetos()
    txtEstilo.Text = ""
    txtPieza.Text = ""
    txtCorrida.Text = ""
    txtMarca.Text = ""
    txtDepartamento = ""
    txtMaterial.Text = ""
    lblUnidad = ""
    lblPrecio = ""
    txtConsumo.Text = ""
    sprComb.MaxRows = 0
    chkImprime = 1
    'sprDet.MaxRows = 0
End Sub

Private Sub LlenaGrid()
Dim color
    If Trim(txtEstilo.Text) = "" Then Exit Sub
    If Trim(txtCorrida.Text) = "" Then Exit Sub
    If Trim(txtMarca.Text) = "" Then Exit Sub
    If Trim(txtDepartamento.Text) = "" Then Exit Sub
    If Trim(txtMaterial.Text) = "" Then Exit Sub
    If Trim(txtConsumo.Text) = "" Then Exit Sub
    If Trim(txtPieza.Text) = "" Then Exit Sub
    
    'AQUI VOY A SACAR LAS CLAVES DE LAS COMBINACIONES SELECCIONADAS
    If sprComb.MaxRows = 0 Then
        MsgBox "NO HAY COMBINACIONES PARA ESTE PRODUCTO"
        Exit Sub
    End If
    
    Dim FiltroComb, x
    FiltroComb = ""
    For x = 1 To sprComb.MaxRows
        sprComb.Row = x
        sprComb.Col = 3
        If sprComb.Value = 1 Then
            sprComb.Col = 1
            FiltroComb = FiltroComb + "," + sprComb.Text
        End If
    
    Next x
    'quito la primer,
    FiltroComb = Mid(FiltroComb, 2, Len(FiltroComb))
    If Trim(FiltroComb) = "" Then
        MsgBox "Debe seleccionar una combinacion", vbCritical, "Error"
        Exit Sub
    End If
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    'Dim rsProducto As ADODB.Recordset
    'Set rsProducto = New ADODB.Recordset
    Dim r As Double
    
    'rsProducto.Open "select * from productos   where Estilo = " & Val(txtEstilo) & " and Corrida = " & Val(txtCorrida) & "  and marca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
    
    rs.Open "select cp.producto as cveProducto, p.Estilo as cveEstilo, e.Estilo, p.Corrida as cveCorrida, c.Corrida, " & _
        "p.Combinacion as cveCombinacion, cb.Combinacion, p.marca as cveMarca, mc.marca, cp.departamento as cveDepartamento, " & _
        " deptosprod.departamento,cp.Pieza as cvePieza, pz.Pieza, cp.Material as cveMaterial, m.Material, cp.Consumo, ump.unidad, cp.precio,p.consumosrevisados,p.consumosliberados  " & _
        "from Productos p " & _
        "inner join estilos e on p.Estilo = e.cveEstilo " & _
        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
        "inner join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "inner join consumosxpieza cp on p.cveProducto = cp.producto " & _
        "inner join marcas mc on p.Marca = mc.cveMarca " & _
        "left join PiezasConsumos pz on cp.Pieza = pz.cvePieza " & _
        "inner join Materiales m on cp.Material = m.cveMaterial " & _
        "inner join unidadesmp ump on m.unidadcosteo = ump.cveunidad " & _
        " INNER JOIN DeptosProd ON cp.Departamento = DeptosProd.cveDepartamento " & _
        "Where p.Estilo = " & Val(txtEstilo) & " And p.corrida = " & Val(txtCorrida) & " And p.Marca = " & Val(txtMarca) & " and cp.departamento = " & Val(txtDepartamento) & " and cp.Pieza = " & Val(txtPieza) & " and cp.Material = " & Val(txtMaterial) & " " & _
        " and p.Combinacion in(" & FiltroComb & ") " & _
        " order by e.estilo, c.corrida, cb.combinacion, mc.marca, cp.departamento, pz.pieza ", de.cn, adOpenKeyset, adLockReadOnly
  
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                color = &HFFFFFF
                .Col = 1: .Text = rs!Cveproducto
                If rs!consumosrevisados Then
                    color = RGB(245, 208, 51)
                End If
                If rs!consumosliberados Then
                    color = RGB(87, 166, 57)
                
                    
                End If
                
                .Col = 1: .Text = rs!Cveproducto
                .BackColor = color
                .Col = 2: .Text = rs!cveestilo
                .BackColor = color
                .Col = 3: .Text = rs!Estilo
                .BackColor = color
                .Col = 4: .Text = rs!cvecorrida
                .BackColor = color
                .Col = 5: .Text = rs!Corrida
                .BackColor = color
                .Col = 6: .Text = rs!cvecombinacion
                .BackColor = color
                .Col = 7: .Text = rs!Combinacion
                .BackColor = color
                .Col = 8: .Text = rs!cvemarca
                .BackColor = color
                .Col = 9: .Text = rs!marca
                .BackColor = color
                
                
                
                .Col = 10: .Text = rs!cvedepartamento
                .BackColor = &HFFFF00
                .Col = 11: .Text = rs!Departamento
                .BackColor = &HFFFF00
                
                .Col = 12: .Text = rs!cvepieza
                .BackColor = &HFFFF00
                .Col = 13: .Text = rs!pieza
                .BackColor = &HFFFF00
                .Col = 14: .Text = rs!cvematerial
                .BackColor = &HFFFF00
                .Col = 15: .Text = rs!Material
                .BackColor = &HFFFF00
                .Col = 16: .Text = Format(txtConsumo, "#,##0.0000")
                .BackColor = &HFFFF00
                .Col = 17: .Text = rs!unidad
                .BackColor = &HFFFF00
                .Col = 18: .Text = Format(lblPrecio, "#,##0.00")
                .BackColor = &HFFFF00
                .Col = 19:
                .BackColor = &HFFFF00
                If chkImprime.Value = 1 Then .Value = 1 Else .Value = 0
                
                
                r = r + 1
                rs.MoveNext
            Loop
            
                      
        End With
    End If
    
    
    'AHORA VOY A PONER LOS QUE NO EXISTEN
For x = 1 To sprComb.MaxRows
    sprComb.Row = x
    sprComb.Col = 3
    'BUSCO LOS PRODUCTOS CON ESA COMBINACION
    If sprComb.Value = 1 Then
        Dim rsProducto As ADODB.Recordset
        Set rsProducto = New ADODB.Recordset
        
        sprComb.Col = 1
        rsProducto.Open "select pd.CVEPRODUCTO, pd.Combinacion as cveCombinacion, cb.Combinacion as Descripcion ,pd.consumosrevisados,pd.consumosliberados " & _
        "from productos pd " & _
        "inner join  Combinaciones cb on pd.Combinacion = cb.cvecombinacion  " & _
        "where  pd.estilo = " & Trim(txtEstilo) & " and pd.corrida = " & Val(txtCorrida) & " and pd.marca = " & Val(txtMarca) & " and  pd.Combinacion = " & sprComb.Text, de.cn, adOpenKeyset, adLockReadOnly
        Dim Y
        For Y = 1 To rsProducto.RecordCount
            'LO BUSCO EN CONSUMOS
            rs.Filter = adFilterNone
            rs.Filter = "CVEPRODUCTO= " & rsProducto!Cveproducto & " "
            'SI NO EXISTE ENTONCES LO PONE EN EL GRID PARA INSERTAR
            If rs.RecordCount = 0 Then
                
                With sprDet
                    .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    '***************color
                    color = &HFFFFFF
                    
                    If rsProducto!consumosrevisados Then
                        color = RGB(245, 208, 51)
                    End If
                    If rsProducto!consumosliberados Then
                        color = RGB(87, 166, 57)
                
                    
                    End If
                    '***********fin color
                    .Col = 1: .Text = rsProducto!Cveproducto
                    .BackColor = color
                    .Col = 2: .Text = txtEstilo
                    .BackColor = color
                    .Col = 3: .Text = lblEstilo
                    .BackColor = color
                    .Col = 4: .Text = txtCorrida
                    .BackColor = color
                    .Col = 5: .Text = lblCorrida
                    .BackColor = color
                    .Col = 6: .Text = rsProducto!cvecombinacion
                    .BackColor = color
                    .Col = 7: .Text = rsProducto!Descripcion
                    .BackColor = color
                    .Col = 8: .Text = txtMarca
                    .BackColor = color
                    .Col = 9: .Text = lblMarca
                    .BackColor = color
                    
                    
                    .Col = 10: .Text = txtDepartamento
                    .Col = 11: .Text = lblDepartamento
                    
                    .Col = 12: .Text = txtPieza
                    .Col = 13: .Text = lblPieza
                    .Col = 14: .Text = txtMaterial
                    .Col = 15: .Text = lblMaterial
                    .Col = 16: .Text = Format(txtConsumo, "#,##0.0000")
                    .Col = 17: .Text = lblUnidad
                    .Col = 18: .Text = Format(lblPrecio, "#,##0.00")
                    .Col = 19:
                    If chkImprime.Value = 1 Then .Value = 1 Else .Value = 0
                End With
                
                
            End If
            
          rsProducto.MoveNext
        Next Y
    End If
Next x

End Sub

Private Sub MuestraCombinaciones()
    Dim varTrans As Boolean
    Dim varEnUso As Boolean
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    If Trim(txtEstilo.Text) = "" Then Exit Sub
    If Trim(txtCorrida.Text) = "" Then Exit Sub
    If Trim(txtMarca.Text) = "" Then Exit Sub
    
    rs.Open "select distinct pd.Combinacion as cveCombinacion, cb.Combinacion as Descripcion " & _
        "from productos pd " & _
        "inner join  Combinaciones cb on pd.Combinacion = cb.cveCombinacion  " & _
        "where  pd.estilo = " & Trim(txtEstilo) & " and pd.corrida = " & Val(txtCorrida) & " and pd.marca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
        
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
            With sprComb
                .MaxRows = rs.RecordCount
                r = 1
                Do While Not rs.EOF
                    .Row = r
                    
                    .Col = 1: .Text = rs!cvecombinacion
                    .Col = 2: .Text = rs!Descripcion
                    .Col = 3: .Value = 1
                    
                    rs.MoveNext
                    
                    r = r + 1
                Loop
            End With
    End If
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error
    
    Dim varResp As Integer
    Dim rsProducto As ADODB.Recordset
    Set rsProducto = New ADODB.Recordset
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    varResp = MsgBox("Confirme que desea eliminar el consumo", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
    
    rsProducto.Open "select cveproducto from Productos where estilo = " & txtEstilo & " and corrida = " & txtCorrida & " and Combinacion = " & txtCorrida, de.cn, adOpenKeyset, adLockReadOnly
    rs.Open "Select * from ConsumosXPieza  where producto = " & rsProducto!Cveproducto & " and estilo = " & txtEstilo & " and corrida = " & txtCorrida, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount = 0 Then
        MsgBox " No hay registro para eliminar ", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    ''checar que no se este utilisando en destajos
    
    de.cn.Execute "delete cveproducto where producto = " & rsProducto!Cveproducto & " and estilo = " & txtEstilo & " and corrida = " & txtCorrida
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    
    rsNavega.Requery
    LlenaGrid
    btnNuevo_Click
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    
    LlenaGrid
    txtEstilo.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBusDepartamento_Click()
    On Error GoTo error
    
    varAyudaCatalogo = "DeptosProd"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtDepartamento = varcveAyuda
    txtDepartamento_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBusCorrida_Click()
    On Error GoTo error

    varAyudaCatalogo = "Corridas"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtCorrida = varcveAyuda
    txtCorrida_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBusEstilo_Click()
    On Error GoTo error

    varAyudaCatalogo = "Estilos"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtEstilo = varcveAyuda
    txtEstilo_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub


Private Sub btnBusMarca_Click()
    On Error GoTo error

    varAyudaCatalogo = "Marcas"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtMarca = varcveAyuda
    txtMarca_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBusMaterial_Click()
    On Error GoTo error

    varAyudaCatalogo = "Materiales"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtMaterial = varcveAyuda
    txtMaterial_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBusPieza_Click()
    On Error GoTo error

    varAyudaCatalogo = "PiezasConsumos"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtPieza = varcveAyuda
    txtPieza_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub



Private Sub btnGuardar_Click()
    On Error GoTo error
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim permLiberar, permREvisar, VARLIBERADO, VARREVISADO, varImp
    permLiberar = 0
    permREvisar = 0
    VARLIBERADO = "NO"
    VARREVISADO = "NO"
    
    
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados <> 1 Then
            permREvisar = 0
            'MsgBox "Usuario sin permisos para autorizar la revisión de los consumos. Proceso cancelado", vbCritical, "Mensaje"
            
            'Exit Sub
            MsgBox "A D V E R T E N C I A!!. Usted no tiene permiso de Revision de productos por lo que si existen productos Revisados no podra ser actualizado", vbInformation, "CCalzado"
        Else
            permREvisar = 1
        End If
        permLiberar = rs!consumosliberados
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    
    If permLiberar <> 1 Then
        MsgBox "A D V E R T E N C I A!!. Usted no tiene permiso de liberación de productos por lo que si existen productos liberados no podra ser actualizado", vbInformation, "CCalzado"
    End If
    
    Dim varTrans As Boolean
    Dim varEnUso As Boolean
    Dim r As Double
    'Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsPrecio As ADODB.Recordset
    Set rsPrecio = New ADODB.Recordset
    Dim rsProducto As ADODB.Recordset
    Set rsProducto = New ADODB.Recordset
    Dim varCveCombinacion As Double
    Dim varResp As Integer
    
    varTrans = False
    varEnUso = False
    If sprDet.MaxRows = 0 Then Exit Sub
    Dim s
    s = vbNo
    s = MsgBox("Esta seguro de Realizar la insercion o actualizacion de consumos?? ", vbYesNo, "CCalzado")
    If s = vbNo Then
        Exit Sub
    End If
    de.cn.BeginTrans
    varTrans = True
    
    Dim x, Cveproducto, cvedepartamento, cvepieza, cvematerial, cons, Precio
For x = 1 To sprDet.MaxRows
    'PRIMERO BUSCA SI EL PRODUCTO,DEPARTAMENTO,PIEZA,MATERIA EXISTEN EN CONSUMOS
    sprDet.Row = x
    sprDet.Col = 1
    If sprDet.BackColor = 3778135 Then
        VARLIBERADO = "SI"
         VARREVISADO = "SI"
    Else
        VARLIBERADO = "NO"
    End If
    If sprDet.BackColor = 3395829 Then
        VARREVISADO = "SI"
    
    End If
    
    
    Cveproducto = sprDet.Text
    sprDet.Col = 10
    cvedepartamento = sprDet.Text
    sprDet.Col = 12
    cvepieza = sprDet.Text
    sprDet.Col = 14
    cvematerial = sprDet.Text
    sprDet.Col = 16
    cons = sprDet.Text
    sprDet.Col = 18
    Precio = sprDet.Text
    sprDet.Col = 19
    varImp = sprDet.Value
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    rsBus.Open " select * from consumosxpieza where producto= " & Cveproducto & " and departamento= " & cvedepartamento & " and  " & _
    "pieza = " & cvepieza & " and material= " & cvematerial & " ", de.cn, adOpenKeyset, adLockPessimistic
        
        
        
        
        '*************************
        If VARLIBERADO = "NO" And VARREVISADO = "NO" Then
            If rsBus.RecordCount > 0 Then
                     
                de.cn.Execute "update  ConsumosXPieza  set  consumo = " & cons & " ,precio=" & CCur(Precio) & ", usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',imprimir= " & varImp & " where producto= " & Cveproducto & " and departamento= " & cvedepartamento & " and  " & _
                "pieza = " & cvepieza & " and material= " & cvematerial & " "
            Else
                de.cn.Execute "insert consumosxpieza values ( " & Val(Cveproducto) & ", " & Val(cvedepartamento) & " ," & Val(cvepieza) & ", " & Val(cvematerial) & ", " & Format(Val(cons), "#0.00") & ", " & Format(Val(Precio), "#0.00") & "," & varImp & " ," & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
            End If
                    
                    
                    
        Else
            If VARLIBERADO = "SI" Then
                If permLiberar = 1 And permREvisar = 1 Then
                    If rsBus.RecordCount > 0 Then
                         
                        de.cn.Execute "update  ConsumosXPieza  set  consumo = " & cons & " ,precio=" & CCur(Precio) & ", usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',imprimir= " & varImp & "  where producto= " & Cveproducto & " and departamento= " & cvedepartamento & " and  " & _
                        "pieza = " & cvepieza & " and material= " & cvematerial & " "
                    Else
                        de.cn.Execute "insert consumosxpieza values ( " & Val(Cveproducto) & ", " & Val(cvedepartamento) & " ," & Val(cvepieza) & ", " & Val(cvematerial) & ", " & Format(Val(cons), "#0.00") & ", " & Format(Val(Precio), "#0.00") & "," & varImp & "," & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
                    End If
                
                    de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & Val(Cveproducto) & ""
                    de.cn.Execute "update productos set usuarioconslibera= " & varUsuario & ", fecconsliberado= '" & FechaYHoraServidor & "' where cveproducto = " & Val(Cveproducto) & ""
                    
                
                
                End If
            Else
                If VARLIBERADO = "NO" And VARREVISADO = "SI" Then
                    If permREvisar = 1 Then
                        If rsBus.RecordCount > 0 Then
                         
                            de.cn.Execute "update  ConsumosXPieza  set  consumo = " & cons & " ,precio=" & CCur(Precio) & ", usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "',imprimir= " & varImp & "  where producto= " & Cveproducto & " and departamento= " & cvedepartamento & " and  " & _
                            "pieza = " & cvepieza & " and material= " & cvematerial & " "
                        Else
                            de.cn.Execute "insert consumosxpieza values ( " & Val(Cveproducto) & ", " & Val(cvedepartamento) & " ," & Val(cvepieza) & ", " & Val(cvematerial) & ", " & Format(Val(cons), "#0.00") & ", " & Format(Val(Precio), "#0.00") & "," & varImp & "," & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
                        End If
                
                        de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & Val(Cveproducto) & ""
                    

                    End If
                End If
        
        
        End If
        
     End If
        '************************
        
        
        
        
Next x
        de.cn.CommitTrans
    MsgBox "Consumo insertado con exito", vbInformation, "Control Calzado"
    

    varTrans = False

    'LlenaGrid
    btnNuevo_Click
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    LlenaGrid
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMuestraComb_Click()
    On Error GoTo error
    
    If Trim(txtEstilo.Text) = "" Then MsgBox "Debe capturar el estilo", vbExclamation, "Mensaje": txtEstilo.SetFocus: Exit Sub
    If Trim(txtCorrida.Text) = "" Then MsgBox "Debe capturar la corrida", vbExclamation, "Mensaje": txtCorrida.SetFocus: Exit Sub
    If Trim(txtMarca.Text) = "" Then MsgBox "Debe capturar la marca", vbExclamation, "Mensaje": txtMarca.SetFocus: Exit Sub
    
    MuestraCombinaciones
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNingunaCombinación_Click()
    Dim r As Double
    
    With sprComb
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = 0
            Next
        End If
    End With
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error
    
    limpiaObjetos
    sprComb.MaxRows = 0
    txtEstilo.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTodasLasCombinaciones_Click()
    Dim r As Double
    
    With sprComb
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = 1
            Next
        End If
    End With
End Sub

Private Sub Command1_Click()
LlenaGrid
End Sub

Private Sub sprDet_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
    If Col = 20 Then
    sprDet.DeleteRows Row, 1
     sprDet.MaxRows = sprDet.MaxRows - 1
     End If
End Sub

'Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
'    On Error GoTo error
'
'    With sprDet
'        If Col = .MaxCols Then
'            Dim varProducto As Double
'            Dim varEstilo As Double
'            Dim varCorrida As Double
'            Dim varComb As Double
'            Dim varPieza As Double
'            Dim varMaterial As Double
'            Dim varMarca As Double
'            Dim varDepartamento As Double
'
'            Dim rs As ADODB.Recordset
'            Set rs = New ADODB.Recordset
'
'            .Row = Row
'            .Col = 1: varProducto = Val(.Text)
'            .Col = 2: varEstilo = Val(.Text)
'            .Col = 4: varCorrida = Val(.Text)
'            .Col = 6: varComb = Val(.Text)
'            .Col = 8: varMarca = Val(.Text)
'            .Col = 10: varDepartamento = Val(.Text)
'            .Col = 12: varPieza = Val(.Text)
'            .Col = 14: varMaterial = Val(.Text)
'
'            '' Checar en consumos
'            ''If rs.RecordCount > 0 Then MsgBox "Pieza utilizada actualmente en los destajos. No se permite eliminarla de los consumos. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
'
'            If MsgBox("Desea eliminar el consumo del producto :  " & varProducto & "  estilo  :  " & varEstilo & "   Combinación  :  " & varComb & "  Material :  " & varMaterial & "  :  Pieza : " & varPieza, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
'            de.cn.Execute "Delete ConsumosXPieza  where  producto = " & Val(varProducto) & "   and combinacion = " & varComb & " and estilo  = " & varEstilo & "  And material = " & varMaterial & " And pieza = " & varPieza & " and marca " & varMarca
'
'           .DeleteRows Row, 1
'            .MaxRows = .MaxRows - 1
'            sprDet.SetFocus
'        End If
'    End With
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub

Private Sub Text2_Change()

End Sub

Private Sub txtConsumo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        Command1.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Change()
    lblCorrida = ""
    sprComb.MaxRows = 0
    sprDet.MaxRows = 0
    sprDet2.MaxRows = 0
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If
        
        txtCorrida_Validate True
        txtMarca.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtCorrida) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvecorrida as clave, Corrida as descripcion from CORRIDAS where cvecorrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorrida = rs!Clave
        lblCorrida = rs!Descripcion
        
        MuestraCombinaciones
        LlenaGrid2
    Else
        MsgBox "No existe corrida con esta clave", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDepartamento_Change()
    lblDepartamento = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtDepartamento_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtDepartamento) = "" Then
            varAyudaCatalogo = "DeptosProd"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtDepartamento = varcveAyuda
        End If
        
        txtDepartamento_Validate True
        txtPieza.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDepartamento_Validate(Cancel As Boolean)
     On Error GoTo error
    
    If Trim(txtDepartamento) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvedepartamento as clave, departamento as descripcion from DeptosProd  where cvedepartamento = " & Val(txtDepartamento), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtDepartamento = rs!Clave
        lblDepartamento = rs!Descripcion
    Else
        MsgBox "No existe departamento con esta clave", vbCritical, "Mensaje"
        txtDepartamento = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
    lblEstilo = ""
    sprComb.MaxRows = 0
    sprDet.MaxRows = 0
    sprDet2.MaxRows = 0
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If
        
        txtEstilo_Validate True
        txtCorrida.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
     On Error GoTo error
    
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveestilo as clave, estilo as descripcion from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!Clave
        lblEstilo = rs!Descripcion
    
        MuestraCombinaciones
        LlenaGrid2
    Else
        MsgBox "No existe estilo con esta clave", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Change()
    lblMarca = ""
    sprComb.MaxRows = 0
    sprDet.MaxRows = 0
    sprDet2.MaxRows = 0
End Sub

Private Sub txtMarca_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMarca) = "" Then
            varAyudaCatalogo = "Marcas"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtMarca = varcveAyuda
        End If
        
        txtMarca_Validate True
        txtDepartamento.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMarca_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtMarca) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvemarca as clave, marca as descripcion from marcas where cvemarca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMarca = rs!Clave
        lblMarca = rs!Descripcion
        
        MuestraCombinaciones
        LlenaGrid2
    Else
        MsgBox "No existe marca con esta clave", vbCritical, "Mensaje"
        txtMarca = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub LlenaGrid2()
    If Trim(txtEstilo.Text) = "" Then Exit Sub
    If Trim(txtCorrida.Text) = "" Then Exit Sub
    If Trim(txtMarca.Text) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    'Dim rsProducto As ADODB.Recordset
    'Set rsProducto = New ADODB.Recordset
    Dim r As Double
    
    'rsProducto.Open "select * from productos   where Estilo = " & Val(txtEstilo) & " and Corrida = " & Val(txtCorrida) & "  and marca = " & Val(txtMarca), de.cn, adOpenKeyset, adLockReadOnly
    
    rs.Open "select cp.producto as cveProducto, p.Estilo as cveEstilo, e.Estilo, p.Corrida as cveCorrida, c.Corrida, " & _
        "p.Combinacion as cveCombinacion, cb.Combinacion, p.marca as cveMarca, mc.marca, cp.departamento as cveDepartamento, " & _
        "DeptosProd.Departamento, cp.Pieza as cvePieza, pz.Pieza, cp.Material as cveMaterial, m.Material, cp.Consumo, ump.unidad, cp.precio " & _
        "from Productos p " & _
        "inner join estilos e on p.Estilo = e.cveEstilo " & _
        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
        "inner join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "inner join consumosxpieza cp on p.cveProducto = cp.producto " & _
        "inner join marcas mc on p.Marca = mc.cveMarca " & _
        "left join PiezasConsumos pz on cp.Pieza = pz.cvePieza " & _
        "inner join Materiales m on cp.Material = m.cveMaterial " & _
        "inner join unidadesmp ump on m.unidadcosteo = ump.cveunidad " & _
        " INNER JOIN DeptosProd ON cp.Departamento = DeptosProd.cveDepartamento " & _
        "Where p.Estilo = " & Val(txtEstilo) & " And p.corrida = " & Val(txtCorrida) & " And p.Marca = " & Val(txtMarca) & " " & _
        " order by e.estilo, c.corrida, cb.combinacion, mc.marca, cp.departamento, pz.pieza ", de.cn, adOpenKeyset, adLockReadOnly
  
    
    sprDet2.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet2
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Cveproducto
                .Col = 2: .Text = rs!cveestilo
                .Col = 3: .Text = rs!Estilo
                .Col = 4: .Text = rs!cvecorrida
                .Col = 5: .Text = rs!Corrida
                .Col = 6: .Text = rs!cvecombinacion
                .Col = 7: .Text = rs!Combinacion
                .Col = 8: .Text = rs!cvemarca
                .Col = 9: .Text = rs!marca
                .Col = 10: .Text = rs!cvedepartamento
                .Col = 11: .Text = rs!Departamento
                
                .Col = 12: .Text = rs!cvepieza
                .Col = 13: .Text = rs!pieza
                .Col = 14: .Text = rs!cvematerial
                .Col = 15: .Text = rs!Material
                .Col = 16: .Text = Format(rs!consumo, "#,##0.0000")
                .Col = 17: .Text = rs!unidad
                .Col = 18: .Text = Format(rs!Precio, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
End Sub

Private Sub txtMaterial_Change()
    lblMaterial = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            varAyudaCatalogo = "Materiales"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtMaterial = varcveAyuda
        End If
        
        txtMaterial_Validate True
        txtConsumo.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtMaterial) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "SELECT m.cveMaterial  as clave, m.Material as descripcion, ump.unidad, m.EquivalenciaUCosteo, m.costoA,m.clasemat,descontinuado " & _
        "from materiales m " & _
        "inner join unidadesMP ump on m.unidadcosteo = ump.cveunidad " & _
        "where cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly

    
    If rs.RecordCount > 0 Then
        If rs!descontinuado = 1 Then
            MsgBox " No puede elegir materiales descontinuados ", vbInformation, "Error"
            txtMaterial = ""
            lblMaterial = ""
            Exit Sub
        End If
            
        
        If rs!clasemat <> 1 Then
            MsgBox "El Material no es directo. NO PUEDE SER UTILIZADO PARA CONSUMOS.", vbInformation, "CCalzado"
            txtMaterial = ""
            lblMaterial = ""
            Exit Sub
        End If
        txtMaterial = rs!Clave
        lblMaterial = rs!Descripcion
        
        If rs!equivalenciaucosteo > 0 Then
            lblPrecio = Format(rs!costoA / rs!equivalenciaucosteo, "#,##0.00")
        Else
            MsgBox "Material sin precio de costos en el catálogo. No se puede calcular el precio para el costeo", vbCritical, "Mensaje"
            lblPrecio = "0.00"
        End If
        
        lblUnidad = rs!unidad
        txtConsumo.SetFocus
        
    Else
        MsgBox "No existe material con esta clave", vbCritical, "Mensaje"
        txtMaterial = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPieza_Change()
    lblPieza = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtPieza_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtPieza) = "" Then
            varAyudaCatalogo = "PiezasConsumos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtPieza = varcveAyuda
        End If
        
        txtPieza_Validate True
        txtMaterial.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPieza_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtPieza) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvepieza as clave, pieza as descripcion from PiezasConsumos  where cvepieza = " & Val(txtPieza), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPieza = rs!Clave
        lblPieza = rs!Descripcion
        txtMaterial.SetFocus
    Else
        MsgBox "No existe pieza con esta clave", vbCritical, "Mensaje"
        txtPieza = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

'Private Sub txtProductoFoto_KeyPress(KeyAscii As Integer)
'     On Error GoTo error
'    If KeyAscii = 13 Then
'        If Trim(txtProductoFoto) = "" Then
'            varAyudaCatalogo = "Productos"
'            varcveAyuda = ""
'            frmAyudaCatalogos.Show 1
'            txtProductoFoto = varcveAyuda
'        End If
'
'        txtProductoFoto_Validate True
'        btnFoto.SetFocus
'        Exit Sub
'    End If
'
'    ValidaSoloEntero KeyAscii
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
'
'Private Sub txtProductoFoto_Validate(Cancel As Boolean)
'    If Trim(txtProductoFoto) = "" Then Exit Sub
'
'    Exit Sub
'error:
'    MsgBox Err.Description, vbCritical, "Error"
'End Sub
