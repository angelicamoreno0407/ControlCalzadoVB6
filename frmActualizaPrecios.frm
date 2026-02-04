VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmActualizacionMateriales 
   BackColor       =   &H8000000D&
   Caption         =   "Actualización masiva de precios"
   ClientHeight    =   7500
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   9225
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   8100
      Picture         =   "frmActualizaPrecios.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   6675
      Width           =   735
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Aumento de precios"
      ForeColor       =   &H8000000E&
      Height          =   1665
      Left            =   4050
      TabIndex        =   6
      Top             =   300
      Width           =   4815
      Begin VB.CommandButton btnBorrar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Deshacer"
         Height          =   660
         Left            =   3825
         Picture         =   "frmActualizaPrecios.frx":05EB
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   900
         Width           =   855
      End
      Begin VB.CommandButton btnActualizar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Actualizar"
         CausesValidation=   0   'False
         Height          =   660
         Left            =   3825
         Picture         =   "frmActualizaPrecios.frx":0A74
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   150
         Width           =   885
      End
      Begin VB.OptionButton optPorcentaje 
         BackColor       =   &H8000000D&
         Caption         =   "Por Porcentaje(%)"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   1725
         TabIndex        =   9
         Top             =   525
         Width           =   1740
      End
      Begin VB.TextBox txtAumento 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1050
         TabIndex        =   8
         Top             =   975
         Width           =   1140
      End
      Begin VB.OptionButton optCantidad 
         BackColor       =   &H8000000D&
         Caption         =   "Por Cantidad($)"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   150
         TabIndex        =   7
         Top             =   525
         Value           =   -1  'True
         Width           =   1515
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Buscar"
      ForeColor       =   &H8000000E&
      Height          =   1665
      Left            =   375
      TabIndex        =   1
      Top             =   300
      Width           =   3540
      Begin VB.CommandButton btnMostrar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Mostrar"
         CausesValidation=   0   'False
         Height          =   735
         Left            =   2550
         Picture         =   "frmActualizaPrecios.frx":133E
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   450
         Width           =   885
      End
      Begin VB.TextBox txtProveedor 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         TabIndex        =   3
         Top             =   225
         Width           =   1140
      End
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1200
         TabIndex        =   2
         Top             =   900
         Width           =   1140
      End
      Begin VB.Label lblMaterial 
         BackColor       =   &H8000000D&
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   13
         Top             =   1275
         Width           =   3240
      End
      Begin VB.Label lblProveedor 
         BackColor       =   &H8000000D&
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   12
         Top             =   525
         Width           =   2265
      End
      Begin VB.Label Label2 
         BackColor       =   &H8000000D&
         Caption         =   "Material:"
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   5
         Top             =   900
         Width           =   840
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "Proveedor:"
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   4
         Top             =   225
         Width           =   840
      End
   End
   Begin FPSpreadADO.fpSpread sprMaterial 
      Height          =   4515
      Left            =   375
      TabIndex        =   0
      Top             =   2100
      Width           =   8490
      _Version        =   524288
      _ExtentX        =   14975
      _ExtentY        =   7964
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
      SpreadDesigner  =   "frmActualizaPrecios.frx":179B
   End
End
Attribute VB_Name = "frmActualizacionMateriales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rsMat As ADODB.Recordset

Private Sub btnActualizar_Click()
    If Trim(txtAumento) = "" Then MsgBox "Ingrese una cantidad o porcentaje", vbCritical: Exit Sub
    If sprMaterial.MaxRows = 0 Then MsgBox "No se encontraron materiales por actualizar", vbExclamation: Exit Sub
    btnActualizar.Enabled = False
    Dim i As Integer
    If optCantidad = True Then
        For i = 1 To sprMaterial.MaxRows
            sprMaterial.Row = i
            sprMaterial.Col = 3
            If Val(sprMaterial.Text) <> 0 Then sprMaterial.Text = Val(sprMaterial.Text) + Val(txtAumento.Text)
            sprMaterial.Col = 4
            If Val(sprMaterial.Text) <> 0 Then sprMaterial.Text = Val(sprMaterial.Text) + Val(txtAumento.Text)
        Next i
    Else
        Dim porcentaje As Double

        For i = 1 To sprMaterial.MaxRows
            sprMaterial.Row = i
            sprMaterial.Col = 3
            If Val(sprMaterial.Text) <> 0 Then
            porcentaje = 0
            porcentaje = (Val(sprMaterial.Text) / 100) * txtAumento
            sprMaterial.Text = Val(sprMaterial.Text) + porcentaje
            End If
            sprMaterial.Col = 4
            If Val(sprMaterial.Text) <> 0 Then
            porcentaje = 0
            porcentaje = (Val(sprMaterial.Text) / 100) * txtAumento
            sprMaterial.Text = Val(sprMaterial.Text) + porcentaje
            End If
        Next i
    End If
End Sub

Private Sub btnBorrar_Click()
If sprMaterial.MaxRows = 0 Then Exit Sub
btnActualizar.Enabled = True
    If Trim(txtMaterial.Text) = "" And Trim(txtProveedor.Text) = "" Then MsgBox "Ingrese la clave de algun material o proveedor", vbExclamation: Exit Sub
    sprMaterial.MaxRows = 0
    Dim i As Integer
    Set rsMat = New ADODB.Recordset
    Dim varFiltro As String
    If Trim(txtProveedor.Text) <> "" Then varFiltro = "Where proveedor = " & txtProveedor.Text & ""
    If Trim(txtMaterial.Text) <> "" Then varFiltro = "Where cveMaterial = " & txtMaterial.Text & ""
    rsMat.Open "Select cveMaterial, Material, isnull(CostoA, 0) as CostoA, isnull(CostoB, 0) as CostoB from materiales " & varFiltro, de.cn, adOpenStatic, adLockReadOnly
    rsMat.MoveFirst
    sprMaterial.MaxRows = rsMat.RecordCount
    For i = 1 To rsMat.RecordCount
        sprMaterial.Row = i
        sprMaterial.Col = 1
        sprMaterial.Text = rsMat!cvematerial
        sprMaterial.Col = 2
        sprMaterial.Text = rsMat!material
        sprMaterial.Col = 3
        sprMaterial.Text = Val(rsMat!costoA)
        sprMaterial.Col = 4
        sprMaterial.Text = Val(rsMat!costoB)
        rsMat.MoveNext
    Next i
End Sub

Private Sub btnGuardar_Click()
    If sprMaterial.MaxRows = 0 Then MsgBox "No se consultó ningun material, no se actualizó ningun costo.", vbCritical: Exit Sub
    btnActualizar.Enabled = True
    Dim i As Integer, material, costoA, costoB
    For i = 0 To sprMaterial.MaxRows
        sprMaterial.Row = i
        sprMaterial.Col = 1
        material = Val(sprMaterial.Text)
        sprMaterial.Col = 3
        costoA = Val(sprMaterial.Text)
        sprMaterial.Col = 4
        costoB = Val(sprMaterial.Text)
        de.cn.Execute "Update materiales set costoA = " & costoA & ", costoB = " & costoB & "where cveMaterial = " & material
    Next i
    sprMaterial.MaxRows = 0
    txtMaterial.Text = ""
    lblMaterial.Caption = ""
    txtProveedor.Text = ""
    lblProveedor.Caption = ""
    txtAumento.Text = ""
    MsgBox "Registros Actualizados con Exito", vbInformation
End Sub

Private Sub btnMostrar_Click()
    If Trim(txtMaterial.Text) = "" And Trim(txtProveedor.Text) = "" Then MsgBox "Ingrese la clave de algun material o proveedor", vbExclamation: Exit Sub
    sprMaterial.MaxRows = 0
    Dim i As Integer
    Set rsMat = New ADODB.Recordset
    Dim varFiltro As String
    If Trim(txtProveedor.Text) <> "" Then varFiltro = "Where proveedor = " & txtProveedor.Text & ""
    If Trim(txtMaterial.Text) <> "" Then varFiltro = "Where cveMaterial = " & txtMaterial.Text & ""
    rsMat.Open "Select cveMaterial, Material, isnull(CostoA, 0) as CostoA, isnull(CostoB, 0) as CostoB from materiales " & varFiltro, de.cn, adOpenStatic, adLockReadOnly
    If rsMat.RecordCount = 0 Then MsgBox "No se tienen materiales capturados con los parametros ingresados", vbExclamation: Exit Sub
    rsMat.MoveFirst
    sprMaterial.MaxRows = rsMat.RecordCount
    For i = 1 To rsMat.RecordCount
        sprMaterial.Row = i
        sprMaterial.Col = 1
        sprMaterial.Text = rsMat!cvematerial
        sprMaterial.Col = 2
        sprMaterial.Text = rsMat!material
        sprMaterial.Col = 3
        sprMaterial.Text = Val(rsMat!costoA)
        sprMaterial.Col = 4
        sprMaterial.Text = Val(rsMat!costoB)
        rsMat.MoveNext
    Next i
    btnActualizar.Enabled = True
End Sub

Private Sub Form_Load()
    sprMaterial.MaxRows = 0
End Sub

Private Sub optCantidad_Click()
        btnActualizar.Enabled = True
End Sub

Private Sub optPorcentaje_Click()
        btnActualizar.Enabled = True
End Sub

Private Sub txtAumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtAumento.Text) <> 0 Then btnActualizar.SetFocus: Exit Sub
    ValidaSoloNumero KeyAscii
End Sub

Private Sub txtMaterial_Change()
    sprMaterial.MaxRows = 0
    lblMaterial.Caption = ""
    btnActualizar.Enabled = True
End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtMaterial.Text) = "" Then
        varAyudaCatalogo = "Materiales"
        varcveAyuda = ""
        frmAyudaCatalogos.Show 1
        txtMaterial.Text = varcveAyuda
        lblMaterial.Caption = varDescAyuda
    End If
    ValidaSoloEntero KeyAscii
    txtProveedor.Text = ""
    lblProveedor.Caption = ""
End Sub

Private Sub txtMaterial_LostFocus()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If txtMaterial.Text <> "" Then
    rs.Open "Select Material from Materiales where cveMaterial = " & txtMaterial.Text & "", de.cn, adOpenStatic, adLockReadOnly
    lblMaterial.Caption = rs!material
    End If
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If txtMaterial.Text <> "" Then
    rs.Open "Select Material from Materiales where cveMaterial = " & txtMaterial.Text & "", de.cn, adOpenStatic, adLockReadOnly
    lblMaterial.Caption = rs!material
    End If
End Sub

Private Sub txtProveedor_Change()
    sprMaterial.MaxRows = 0
    lblProveedor.Caption = ""
    btnActualizar.Enabled = True
End Sub

Private Sub txtProveedor_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtProveedor.Text) <> "" Then
        btnMostrar.SetFocus
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtProveedor.Text) = "" Then
        varAyudaCatalogo = "Proveedores"
        varcveAyuda = ""
        frmAyudaCatalogos.Show 1
        txtProveedor.Text = varcveAyuda
        lblProveedor.Caption = varDescAyuda
        btnMostrar.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
    txtMaterial.Text = ""
    lblMaterial.Caption = ""
End Sub

Private Sub txtProveedor_LostFocus()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If Trim(txtProveedor.Text) <> "" Then
    rs.Open "Select cveProveedor, Proveedor from proveedores where cveProveedor = " & txtProveedor.Text & "", de.cn, adOpenStatic, adLockReadOnly
    lblProveedor.Caption = rs!Proveedor
    End If
End Sub

Private Sub txtProveedor_Validate(Cancel As Boolean)
 Dim rs As ADODB.Recordset
 Set rs = New ADODB.Recordset
 If Trim(txtProveedor.Text) <> "" Then
 rs.Open "Select cveProveedor, Proveedor from proveedores where cveProveedor = " & txtProveedor.Text & "", de.cn, adOpenStatic, adLockReadOnly
 lblProveedor.Caption = rs!Proveedor
 End If
End Sub
