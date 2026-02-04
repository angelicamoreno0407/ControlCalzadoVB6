VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmConsumosXProducto 
   BackColor       =   &H00BF6624&
   ClientHeight    =   9345
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   18150
   LinkTopic       =   "Form1"
   ScaleHeight     =   9345
   ScaleWidth      =   18150
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnComplementos 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ver complementos"
      Height          =   585
      Left            =   9600
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   47
      Top             =   75
      Width           =   1215
   End
   Begin VB.CommandButton btnConsLiberado 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Liberado"
      Height          =   300
      Left            =   4275
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   45
      Top             =   375
      Width           =   1965
   End
   Begin VB.CommandButton btnConsRevisado 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Revisado"
      Height          =   300
      Left            =   4275
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   43
      Top             =   75
      Width           =   1965
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmConsumosXProducto.frx":0000
      Height          =   585
      Left            =   16050
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsumosXProducto.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   42
      ToolTipText     =   "Imprimir"
      Top             =   75
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmConsumosXProducto.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame frame1 
      BackColor       =   &H00BF6624&
      Height          =   2835
      Left            =   150
      TabIndex        =   17
      Top             =   825
      Width           =   16665
      Begin VB.CommandButton btnActualizaImprime 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Actualiza Imprimir"
         Height          =   525
         Left            =   15075
         Style           =   1  'Graphical
         TabIndex        =   49
         Top             =   2250
         Width           =   1380
      End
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
         Left            =   8250
         TabIndex        =   48
         Top             =   2100
         Value           =   1  'Checked
         Width           =   2190
      End
      Begin VB.CommandButton btnAgregaRen 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Agregar Renglón"
         Height          =   900
         Left            =   15075
         Picture         =   "frmConsumosXProducto.frx":1A5E
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1350
         Width           =   1380
      End
      Begin VB.CommandButton btnBuscaProd 
         BackColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   1650
         Picture         =   "frmConsumosXProducto.frx":226E
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   450
         Width           =   495
      End
      Begin VB.CommandButton btnBusMaterial 
         BackColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   9870
         Picture         =   "frmConsumosXProducto.frx":253E
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   930
         Width           =   495
      End
      Begin VB.CommandButton btnBusPieza 
         BackColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   9870
         Picture         =   "frmConsumosXProducto.frx":280E
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   570
         Width           =   495
      End
      Begin VB.CommandButton btnBusDepartamento 
         BackColor       =   &H00FFFFFF&
         Height          =   345
         Left            =   9870
         Picture         =   "frmConsumosXProducto.frx":2ADE
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   210
         Width           =   495
      End
      Begin VB.TextBox txtPieza 
         Alignment       =   2  'Center
         Height          =   345
         Left            =   9000
         TabIndex        =   4
         Top             =   570
         Width           =   855
      End
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         Height          =   345
         Left            =   9000
         TabIndex        =   6
         Top             =   930
         Width           =   855
      End
      Begin VB.TextBox txtConsumo 
         Alignment       =   2  'Center
         Height          =   345
         Left            =   9075
         TabIndex        =   8
         Top             =   2415
         Width           =   1275
      End
      Begin VB.TextBox txtProducto 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   150
         TabIndex        =   0
         Top             =   420
         Width           =   1425
      End
      Begin VB.TextBox txtDepartamento 
         Alignment       =   2  'Center
         Height          =   345
         Left            =   9000
         TabIndex        =   2
         Top             =   210
         Width           =   855
      End
      Begin VB.Label lblruta 
         Height          =   240
         Left            =   4275
         TabIndex        =   50
         Top             =   2250
         Width           =   3840
      End
      Begin VB.Image imgMaterial 
         BorderStyle     =   1  'Fixed Single
         Height          =   1395
         Left            =   11325
         Stretch         =   -1  'True
         Top             =   1350
         Width           =   3255
      End
      Begin VB.Image imgFoto 
         BorderStyle     =   1  'Fixed Single
         Height          =   1995
         Left            =   4275
         Stretch         =   -1  'True
         Top             =   225
         Width           =   3855
      End
      Begin VB.Label lblUnidad 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   9000
         TabIndex        =   41
         Top             =   1350
         Width           =   1545
      End
      Begin VB.Label Label4 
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
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   8200
         TabIndex        =   40
         Top             =   1350
         Width           =   645
      End
      Begin VB.Label lblPrecio 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   9000
         TabIndex        =   39
         Top             =   1680
         Width           =   1260
      End
      Begin VB.Label lblCveMarca 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   38
         Top             =   1815
         Width           =   795
      End
      Begin VB.Label lblCveCombinacion 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   37
         Top             =   1515
         Width           =   795
      End
      Begin VB.Label lblCveCorrida 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   36
         Top             =   1215
         Width           =   795
      End
      Begin VB.Label lblCveEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   870
         TabIndex        =   35
         Top             =   915
         Width           =   795
      End
      Begin VB.Label lblMarca 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   34
         Top             =   1815
         Width           =   2500
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   33
         Top             =   915
         Width           =   2500
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   32
         Top             =   915
         Width           =   615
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
         Left            =   8200
         TabIndex        =   31
         Top             =   645
         Width           =   615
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
         Height          =   255
         Left            =   8200
         TabIndex        =   30
         Top             =   990
         Width           =   795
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
         Height          =   225
         Left            =   8205
         TabIndex        =   29
         Top             =   2475
         Width           =   855
      End
      Begin VB.Label Label7 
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
         Left            =   8200
         TabIndex        =   28
         Top             =   1680
         Width           =   615
      End
      Begin VB.Label lblMaterial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   10425
         TabIndex        =   27
         Top             =   975
         Width           =   5370
      End
      Begin VB.Label lblPieza 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   10425
         TabIndex        =   26
         Top             =   600
         Width           =   4830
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
         Left            =   165
         TabIndex        =   25
         Top             =   180
         Width           =   975
      End
      Begin VB.Label lblCorrida 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   24
         Top             =   1215
         Width           =   2500
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Corrida :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   23
         Top             =   1215
         Width           =   735
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Comb. :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   22
         Top             =   1515
         Width           =   735
      End
      Begin VB.Label lblCombinacion 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   1680
         TabIndex        =   21
         Top             =   1515
         Width           =   2500
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Depto :"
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
         Height          =   255
         Left            =   8200
         TabIndex        =   20
         Top             =   270
         Width           =   735
      End
      Begin VB.Label lblDepartamento 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   10425
         TabIndex        =   19
         Top             =   225
         Width           =   3750
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Marca :"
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
         Height          =   285
         Left            =   150
         TabIndex        =   18
         Top             =   1815
         Width           =   735
      End
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2190
      Picture         =   "frmConsumosXProducto.frx":2DAE
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3300
      Picture         =   "frmConsumosXProducto.frx":3237
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   585
      Left            =   15150
      Picture         =   "frmConsumosXProducto.frx":3752
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   75
      Visible         =   0   'False
      Width           =   585
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   735
      Picture         =   "frmConsumosXProducto.frx":3D3D
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1455
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsumosXProducto.frx":419A
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5175
      Left            =   165
      TabIndex        =   10
      Top             =   3795
      Width           =   16650
      _Version        =   524288
      _ExtentX        =   29369
      _ExtentY        =   9128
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
      SpreadDesigner  =   "frmConsumosXProducto.frx":4A64
   End
   Begin VB.Label lblConsLiberado 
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
      ForeColor       =   &H0000FF00&
      Height          =   255
      Left            =   6375
      TabIndex        =   46
      Top             =   375
      Width           =   2340
   End
   Begin VB.Label lblConsRevisado 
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
      ForeColor       =   &H0000FF00&
      Height          =   255
      Left            =   6375
      TabIndex        =   44
      Top             =   75
      Width           =   2340
   End
End
Attribute VB_Name = "frmConsumosXProducto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean
Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Private Sub OcultaColumnas()
    Dim r As Integer
    
    With sprDet
        For r = 2 To 9
            .ColWidth(r) = 0.5
        Next
    End With
End Sub

Private Sub LimpiaCampos()
    lblCveEstilo = ""
    lblEstilo = ""
    
    lblCorrida = ""
    lblCveCorrida = ""
    
    lblCveCombinacion = ""
    lblCombinacion = ""
    
    lblCveMarca = ""
    lblMarca = ""
    
    txtDepartamento = ""
    txtMaterial.Text = ""
    
    txtPieza = ""
    txtConsumo.Text = ""
    lblPrecio = ""
    imgFoto.Picture = LoadPicture("")
    lblruta = ""
    sprDet.MaxRows = 0
 
End Sub

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    rs.Open "select p.cveProducto, p.cveEstilo, p.Estilo, p.cveCorrida, p.Corrida, p.cveCombinacion, p.Combinacion, p.cveMarca, p.marca, " & _
        "dp.cveDepartamento, dp.departamento, pz.cvePieza, pz.Pieza, m.cveMaterial, m.Material, cp.Consumo, ump.unidad, cp.precio, cp.imprimir " & _
        "from ConsumosXPieza  cp " & _
        "inner join vwProductos p on cp.producto = p.cveproducto " & _
        "inner join PiezasConsumos pz on cp.pieza = pz.cvePieza " & _
        "inner join Materiales m on cp.Material = m.cveMaterial " & _
        "inner join unidadesmp ump on m.unidadcosteo = ump.cveunidad " & _
        "inner join DeptosProd dp on cp.Departamento = dp.cveDepartamento " & _
        "where producto = " & Val(txtProducto) & _
        " order by p.cveproducto, dp.departamento, pz.pieza", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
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
                .Col = 19: .Value = rs!imprimir
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
End Sub

Private Sub btnActualizaImprime_Click()
    On Error GoTo error
    
    If Trim(txtProducto) = "" Then MsgBox "Indique el producto.", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    If Val(txtProducto) = 0 Then MsgBox "Indique un producto válido.", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados = 1 Then
            MsgBox "Consumos ya revisados, no se permite su modificacón. Si es necesaria la modificación, solicite la liberación del producto.", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "Error al validar el producto, Proceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        Dim varTrans As Boolean
        varTrans = False
        
        Dim r As Double
        Dim varProducto As Double
        Dim varDepartamento As Integer
        Dim varPieza As Double
        Dim varMaterial As Double
        
        de.cn.BeginTrans
        varTrans = True
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 1: varProducto = Val(.Text)
            .Col = 10: varDepartamento = Val(.Text)
            .Col = 12: varPieza = Val(.Text)
            .Col = 14: varMaterial = Val(.Text)
            .Col = .MaxCols - 1
            
            de.cn.Execute "update consumosxpieza set imprimir = " & .Value & " where producto = " & varProducto & " and departamento = " & varDepartamento & " and pieza = " & varPieza & " and material = " & varMaterial
        Next
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Datos actualizados con éxito.", vbInformation, "Mensaje"
        LlenaGrid
    End With
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Dim rsSuela As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsSuela = New ADODB.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados = 1 Then
            MsgBox "Consumos ya revisados, no se permite su modificacón. Si es necesaria la modificación, solicite la liberación del producto.", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "Error al validar el producto, Proceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    Dim varTrans As Boolean
    Dim varEnUso As Boolean
    Dim r As Double
    
'    Dim rsPrecio As ADODB.Recordset
'    Set rsPrecio = New ADODB.Recordset
    Dim rsP As ADODB.Recordset
    Set rsP = New ADODB.Recordset
    Dim varCveCombinacion As Double
    Dim varResp As Integer
    
    varTrans = False
    varEnUso = False
    
    If Val(txtProducto) = 0 Then MsgBox "Indique un producto válido", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    If Val(txtDepartamento) = 0 Then MsgBox "Indique un departamento válido", vbCritical, "Mensaje": txtDepartamento.SetFocus: Exit Sub
    If Val(txtPieza) = 0 Then MsgBox "Indique una pieza válida", vbCritical, "Mensaje": txtPieza.SetFocus: Exit Sub
    If Val(txtMaterial) = 0 Then MsgBox "Indique un material válido", vbCritical, "Mensaje": txtMaterial.SetFocus: Exit Sub
    If Trim(txtConsumo) = "" Then MsgBox "Indique el consumo", vbCritical, "Mensaje": txtConsumo.SetFocus: Exit Sub
    If Val(Format(txtConsumo, "#0.0000")) <= 0 Then MsgBox "Indique un consumo válido", vbCritical, "Mensaje": txtConsumo.SetFocus: Exit Sub
    
    
'    If rsP.State = 1 Then rs.Close
'    rsP.Open "select  cveProducto, Estilo, Corrida, combinacion, Marca from Productos where cveProducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
'    If rsPrecio.State = 1 Then rsPrecio.Close
'    rsPrecio.Open "select EquivalenciaUCosteo as precio from materiales where cveMaterial =" & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    
    de.cn.BeginTrans
    varTrans = True
    
    ' valido que no se pueda agregar dos registros con el mismo producto, departamento, pieza y diferente material
    If rs.State = 1 Then rs.Close
    rs.Open "select c.*, m.material as DescMaterial " & _
        "from consumosxpieza c " & _
        "inner join materiales m on c.material = m.cvematerial " & _
        "where producto = " & Val(txtProducto) & " and departamento = " & Val(txtDepartamento) & " And pieza = " & Val(txtPieza) & " and c.material <> " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If MsgBox("Ya existe un consumo con el mismo producto, departamento y pieza, con el material  :   " & rs!descmaterial & vbCr & "¿ Desea eliminarlo ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I O N  !!") = vbNo Then de.cn.RollbackTrans: Exit Sub
        de.cn.Execute "delete consumosxpieza where producto = " & Val(txtProducto) & " and departamento = " & Val(txtDepartamento) & " And pieza = " & Val(txtPieza) & " and material <> " & Val(txtMaterial)
    End If
    
    
    '  SI EL MATERIAL A AGREGAR ES UNA SUELA, VALIDO SI EL PRODUCTO YA TIENE SUELE, SI YA LA TIENE NO PERMITIR AGREGAR EL MATERIAL
    If rsSuela.State = 1 Then rsSuela.Close
    rsSuela.Open "select * from materiales where cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    If rsSuela.RecordCount > 0 Then
        If rsSuela!suela = 1 Then
            If rs.State = 1 Then rs.Close
            rs.Open "select * " & _
                "from consumosxpieza c " & _
                "inner join materiales m on c.Material = m.cveMaterial " & _
                "where c.Producto = " & Val(txtProducto) & " and m.Suela = 1", de.cn, adOpenKeyset, adLockReadOnly
                
            If rs.RecordCount > 0 Then
                MsgBox "Producto ya cuenta con suela. Material: " & rs!Material & " . Proceso cancelado", vbCritical, "Mensaje"
                de.cn.RollbackTrans
                txtMaterial = ""
                txtMaterial.SetFocus
                Exit Sub
            End If
        End If
    Else
        MsgBox "Error al tratar de validad el material. Proceso cancelado", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        txtMaterial = ""
        txtMaterial.SetFocus
        Exit Sub
    End If
    
    
    
    If rs.State = 1 Then rs.Close
    rs.Open "select * from consumosxpieza where producto = " & Val(txtProducto) & " and departamento = " & Val(txtDepartamento) & " And pieza = " & Val(txtPieza) & " and material = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    
'    If rsPrecio.State = 1 Then rsPrecio.Close
'    rsPrecio.Open "select EquivalenciaUCosteo as precio from materiales where cveMaterial =" & txtMaterial, de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        If MsgBox("Confirme que desea modificar el consumo", vbYesNo, "¡ Advertencia !!") = vbNo Then
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        de.cn.Execute "update  ConsumosXPieza  set  consumo = " & txtConsumo & ", imprimir = " & chkImprime.Value & ", usuariomod = " & varUsuario & ", fechamod = '" & FechaYHoraServidor & "' where Producto = " & Val(txtProducto) & " and departamento = " & Val(txtDepartamento) & " and pieza = " & Val(txtPieza) & " And material = " & Val(txtMaterial)
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro MODIFICADO con éxito", vbInformation, "Mensaje"
    Else
        de.cn.Execute "insert consumosxpieza values ( " & Val(txtProducto) & ", " & Val(txtDepartamento) & " ," & Val(txtPieza) & ", " & Val(txtMaterial) & ", " & Val(Format(txtConsumo, "#0.0000")) & ", " & Val(Format(lblPrecio, "#0.0000")) & ", " & chkImprime.Value & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101')"
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    End If
    
    txtMaterial = ""
    LlenaGrid
    'txtMaterial.SetFocus
    txtPieza.SetFocus
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error

    If MsgBox("Confirme que desea eliminar los consumos del producto  " & txtProducto & "  el registro", vbYesNo, "¡ Advertencia !!") = vbNo Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados = 1 Then
            MsgBox "Consumos ya revisados, no se permite su eliminación. Si es necesaria la eliminación, se solicite la liberación del producto.", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "Error al validar el producto, Proceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    rs.Open "select * from detpedidos where producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then If MsgBox("Producto utilizado en pedido, ¿desea aliminar el consumo", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  A D V E R T E N C I A  !!") = vbNo Then Exit Sub
    
    de.cn.Execute "delete consumosxpieza where producto = " & Val(txtProducto)
    MsgBox "Consumos eliminados correctamente", vbInformation, "Mensaje"
    LlenaGrid
    
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnBuscaProd_Click()
    varAyudaCatalogo = "Productos"
    varcveAyuda = ""
    'frmAyudaCatalogos.Show 1
    frmAyudaProductos.Show 1
    If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
    txtProducto_Validate True
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    
    varAyudaCatalogo = "Productos"
    varcveAyuda = ""
    'frmAyudaCatalogos.Show 1
    frmAyudaProductos.Show 1
    If varProductoAyuda > 0 Then txtProducto = varProductoAyuda Else txtProducto = ""
    txtProducto_Validate True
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

Private Sub btnComplementos_Click()
    On Error GoTo error
        If Trim(txtProducto) = "" Then MsgBox "Indique un producto válido", vbExclamation, "Mensaje": Exit Sub
        
        With frmCapComplementosProductos
            .Show
            .txtProducto = txtProducto
            .LlenaComplementos
        End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnConsLiberado_Click()
    On Error GoTo error
    
    If Val(txtProducto) = 0 Then MsgBox "Indique un producto válido. Proceso cancelado", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    
    ' valido sl permiso para autorizar la revisión de los consumos
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados <> 1 Then
            MsgBox "Consumos no revisados, no se permite su liberación", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "No se localiza producto para validar. Proceso cancelado", vbCritical, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!ConsumosLiberados <> 1 Then
            MsgBox "Usuario sin permisos para autorizar la liberación de los consumos. Proceso cancelado", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    
    rs.Close
    'rs.Open "Select * from consumosxpieza where producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    'If rs.RecordCount <= 0 Then MsgBox "Producto sin consumos registrados, no se permite su liberación.", vbCritical, "Mensaje": Exit Sub
    
    
    If btnConsLiberado.Caption = "Liberar" Then
        'aqui checo la configuracion de la empresa, si preciosliberacion esta en 1 entonces le pregunta si quiere abrir el precio
        de.cn.Execute "update productos set consumosliberados = 1, usuarioconslibera = " & varUsuario & ", fecconsliberado = '" & FechaYHoraServidor & "' where cveproducto = " & Val(txtProducto)
        Dim rsPL As ADODB.Recordset
        Set rsPL = New ADODB.Recordset
        rsPL.Open "Select preciosliberacion from configuraciones ", de.cn, adOpenKeyset, adLockReadOnly
        If rsPL!preciosliberacion Then
            Dim rsBusPV As ADODB.Recordset
            Set rsBusPV = New ADODB.Recordset
            rsBusPV.Open "select producto from ListaPreciosPTPorCte where producto=" & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
            If rsBusPV.RecordCount = 0 Then
            Dim resppl
                resppl = MsgBox("No hay ningun precio establecido para este producto, Desea agregarlo ahora?", vbYesNo, "Ccalzado")
                If resppl = vbYes Then
                    
                    frmListaPreciosPT.SSTab1.TabIndex = 2
                    'necesito saber de que cliente es
                    Dim rsC As ADODB.Recordset
                    Set rsC = New ADODB.Recordset
                    rsC.Open "Select cliente from productos where cveproducto= " & txtProducto & "", de.cn, adOpenKeyset, adLockReadOnly
                    If rsC!cliente = 0 Then
                        frmListaPreciosPT.optGeneral.Value = True
                    Else
                        frmListaPreciosPT.optPorCte.Value = True
                        frmListaPreciosPT.txtCteAgregar = rsC!cliente
                        frmListaPreciosPT.txtCteAgregar_Validate True
                    End If
                    rsC.Close
                    frmListaPreciosPT.txtEstiloAgregar = lblCveEstilo
                    frmListaPreciosPT.txtEstiloAgregar_Validate True
                    frmListaPreciosPT.txtCorridaAgregar = lblCveCorrida
                    frmListaPreciosPT.txtCorridaAgregar_Validate True
                    frmListaPreciosPT.Show 1
                    'frmListaPreciosPT.txtPrecioA.SetFocus
                End If
            End If
            rsBusPV.Close
        
        End If
        rsPL.Close
    Else
        de.cn.Execute "update productos set consumosliberados = 0, usuarioconslibera = " & varUsuario & " where cveproducto = " & Val(txtProducto)
    End If
    
    txtProducto_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnConsRevisado_Click()
    On Error GoTo error
    
    If Val(txtProducto) = 0 Then MsgBox "Indique un producto válido. Proceso cancelado", vbCritical, "Mensaje": txtProducto.SetFocus: Exit Sub
    
    ' valido sl permiso para autorizar la revisión de los consumos
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!consumosrevisados <> 1 Then
            MsgBox "Usuario sin permisos para autorizar la revisión de los consumos. Proceso cancelado", vbCritical, "Mensaje"
            Exit Sub
        End If
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    
    rs.Close
    'rs.Open "Select * from consumosxpieza where producto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    'If rs.RecordCount <= 0 Then MsgBox "Producto sin consumos registrados, no se permite este proceso.", vbCritical, "Mensaje": Exit Sub
    
    
    If btnConsRevisado.Caption = "Revisado" Then
        de.cn.Execute "update productos set consumosrevisados = 1, usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto = " & Val(txtProducto)
    Else
        If MsgBox("Confirme que desea cancelar la autorización de consumos revisados", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡   C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
        de.cn.Execute "update productos set consumosrevisados = 0, consumosliberados = 0, usuarioconsrevisa = " & varUsuario & ", fecconsrevisado = '" & FechaYHoraServidor & "' where cveproducto = " & Val(txtProducto)
    End If
    
    txtProducto_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    frmImprimeHojaDeCostos.txtProducto = Val(txtProducto)
    frmImprimeHojaDeCostos.Show
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    LimpiaCampos
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    OcultaColumnas
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Width = Me.Width - 800
    sprDet.Height = Me.Height - 4900
End Sub

Private Sub imgFoto_DblClick()
Dim ret As Long
ret = ShellExecute(Me.hwnd, "Open", lblruta.Caption, "", "", 1)
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    If Col = sprDet.MaxCols Then    ' si se desea borrar el renglòn
        ' valido que no estén revisados los consumos, de ser asi, no se permite modificar los consumos
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        
        rs.Open "select * from productos where cveproducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If rs!consumosrevisados = 1 Then
                MsgBox "Consumos ya revisados, no se permite su modificacón. Si es necesaria la modificación, se necesita la liberación del producto.", vbCritical, "Mensaje"
                Exit Sub
            End If
        Else
            MsgBox "Error al validar el producto, Proceso cancelado", vbCritical, "Mensaje"
            Exit Sub
        End If
        
        Dim varProd As Double
        Dim varDepto As Double
        Dim varPieza As Double
        Dim varMaterial As Double
        
        Dim varDProd As String
        Dim varDDepto As String
        Dim varDPieza As String
        Dim varDMaterial As String
        
        With sprDet
            .Row = Row
            If .MaxRows > 0 Then
                .Col = 1: varProd = Val(.Text)
                .Col = 10: varDepto = Val(.Text)
                .Col = 11: varDDepto = Trim(.Text)
                .Col = 12: varPieza = Val(.Text)
                .Col = 13: varDPieza = Trim(.Text)
                .Col = 14: varMaterial = Val(.Text)
                .Col = 15: varDMaterial = Trim(.Text)
                
                If MsgBox("Confirme que desea eliminar el registro con los siguientes datos  :" & vbCr & vbCr & "Producto  :  " & varProd & vbCr & "Ddepartamento  :  " & varDepto & "   " & varDDepto & vbCr & "Pieza  :  " & varPieza & "   " & varDPieza & vbCr & "Material  :  " & varMaterial & "   " & varDMaterial, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I O N  !!") = vbNo Then txtConsumo.SetFocus: Exit Sub
                
                de.cn.Execute "delete consumosxpieza where producto = " & varProd & " and departamento = " & varDepto & " and pieza = " & varPieza & " and material = " & varMaterial
                MsgBox "Consumo eliminado correctamente", vbInformation, "Mensaje"
                LlenaGrid
            End If
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    Dim varNum As Double
    Dim varDesc As String
    With sprDet
        .Row = Row
        
        .Col = 10: varNum = Val(.Text): txtDepartamento = varNum
        .Col = 11: varDesc = Trim(.Text): lblDepartamento = varDesc
        .Col = 12: varNum = Val(.Text): txtPieza = varNum
        .Col = 13: varDesc = Trim(.Text): lblPieza = varDesc
        .Col = 14: varNum = Val(.Text): txtMaterial = varNum: txtMaterial_Validate True
        '.Col = 15: varDesc = Trim(.Text): lblMaterial = varDesc
        .Col = 16: varNum = Val(Format(.Text, "#0.0000")): txtConsumo = varNum
        
        txtConsumo.SetFocus
    End With
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
''    If sprDet.ActiveCol = 14 Then
''        If KeyAscii = 13 Then
''            Dim rs As ADODB.Recordset
''            Set rs = New ADODB.Recordset
''
''            With sprDet
''                .Col = .ActiveCol
''                .Row = .ActiveRow
''
''                If Trim(.Text) = "" Then
''                    varAyudaCatalogo = "Materiales"
''                    frmAyudaCatalogos.Show 1
''                    .Text = varcveAyuda
''                End If
''
''                rs.Open "select * from materiales where cvematerial = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
''                If rs.RecordCount > 0 Then
''                    .Col = 14: .Text = rs!cvematerial
''                    .Col = 15: .Text = rs!material
''                Else
''                    MsgBox "No existe material con la clave indicada.", vbCritical, "Mensaje"
''                    .Text = ""
''                    .Col = .ActiveCol + 1
''                    .Text = ""
''                End If
''            End With
''        Else
''            sprDet.Col = 15: sprDet.Text = ""
''        End If
''    End If
End Sub

Private Sub txtConsumo_GotFocus()
    SeleccionaTexto txtConsumo
End Sub

Private Sub txtConsumo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtDepartamento_Change()
    lblDepartamento = ""
End Sub

Private Sub txtDepartamento_GotFocus()
    SeleccionaTexto txtDepartamento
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
        If Trim(txtDepartamento) <> "" Then txtPieza.SetFocus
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

Private Sub txtMaterial_Change()
    lblMaterial = ""
    lblPrecio = ""
    'txtConsumo = ""
    lblUnidad = ""
    imgMaterial = LoadPicture("")
End Sub

Private Sub txtMaterial_GotFocus()
    SeleccionaTexto txtMaterial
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
        If Trim(txtMaterial) <> "" Then txtConsumo.SetFocus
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
    
    rs.Open "select m.cvematerial, m.material, ump.unidad, m.EquivalenciaUCosteo, m.costoA, m.rutafoto,m.clasemat,descontinuado " & _
        "from materiales m " & _
        "inner join unidadesMP ump on m.unidadcosteo = ump.cveunidad " & _
        "where m.cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    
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
        txtMaterial = rs!cvematerial
        lblMaterial = rs!Material
        
        If rs!equivalenciaucosteo > 0 Then
            lblPrecio = Format(rs!costoA / rs!equivalenciaucosteo, "#,##0.0000")
        Else
            MsgBox "Material si precio de costo en el catálogo. No se puede calcular el precio para el costeo", vbCritical, "Mensaje"
            lblPrecio = "0.00"
        End If
        
        lblUnidad = rs!unidad
        imgMaterial.Picture = LoadPicture(Trim(rs!rutafoto))
        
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
End Sub

Private Sub txtPieza_GotFocus()
    SeleccionaTexto txtPieza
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
        If Trim(txtPieza) <> "" Then txtMaterial.SetFocus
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

Private Sub txtProducto_Change()
    LimpiaCampos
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
        txtDepartamento.SetFocus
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
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select p.cveProducto as clave, p.Estilo as cveEstilo, e.Estilo, p.Corrida as cveCorrida, p.consumosrevisados, p.fecconsrevisado, p.consumosliberados, p.fecconsliberado, " & _
    "c.Corrida, p.combinacion as cveCombinacion, cb.Combinacion ,  p.Marca as cveMarca, m.Marca, p.rutafoto " & _
    "from Productos  p " & _
    "inner join estilos  e on p.Estilo = e.cveEstilo " & _
    "inner join Corridas c on p.Corrida = c.cveCorrida  " & _
    "inner join Combinaciones cb on p.Combinacion = cb.cveCombinacion  " & _
    "inner join Marcas m on p.marca = m.cvemarca " & _
    "Where cveProducto = " & Val(txtProducto), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        txtProducto = rs!Clave
        lblCveEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        lblCveCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        lblCveCombinacion = rs!cvecombinacion
        lblCombinacion = rs!Combinacion
        lblCveMarca = rs!cvemarca
        lblMarca = rs!marca
        
        If rs!consumosrevisados Then
            btnConsRevisado.Caption = "Quitar revisado"
            lblConsRevisado = rs!fecconsrevisado
        Else
            btnConsRevisado.Caption = "Revisado"
            lblConsRevisado = ""
        End If
        
        If rs!ConsumosLiberados = 1 Then
            btnConsLiberado.Caption = "Quitar liberado"
            lblConsLiberado = rs!fecconsliberado
        Else
            btnConsLiberado.Caption = "Liberar"
            lblConsLiberado = ""
        End If
        
        LlenaGrid
        
        imgFoto.Picture = LoadPicture(Trim(rs!rutafoto))
        lblruta = rs!rutafoto
        
        
    Else
        MsgBox "No existen consumos para este producto : " & Val(txtProducto) & " indicado ", vbCritical, "Mensaje"
        txtProducto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

