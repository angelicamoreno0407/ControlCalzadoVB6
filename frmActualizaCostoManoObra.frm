VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmActualizaCostoManoObra 
   BackColor       =   &H00BF6624&
   Caption         =   "Actualización de costos de M.O."
   ClientHeight    =   9360
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   15330
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleWidth      =   15330
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmActualizaCostoManoObra.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnActualizar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Actualizar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   12975
      Picture         =   "frmActualizaCostoManoObra.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   1350
      Width           =   885
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   12975
      Picture         =   "frmActualizaCostoManoObra.frx":0DE5
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   600
      Width           =   885
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmActualizaCostoManoObra.frx":1242
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtPrecio 
      Height          =   315
      Left            =   11100
      TabIndex        =   9
      Top             =   1725
      Width           =   1515
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6915
      Left            =   150
      TabIndex        =   8
      Top             =   2175
      Width           =   14790
      _Version        =   524288
      _ExtentX        =   26088
      _ExtentY        =   12197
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
      MaxCols         =   10
      MaxRows         =   1
      SpreadDesigner  =   "frmActualizaCostoManoObra.frx":182D
   End
   Begin VB.TextBox txtFraccion 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1200
      TabIndex        =   6
      Top             =   1725
      Width           =   690
   End
   Begin VB.TextBox txtCorrida 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1125
      TabIndex        =   3
      Top             =   1350
      Width           =   615
   End
   Begin VB.TextBox txtEstilo 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   900
      TabIndex        =   2
      Top             =   975
      Width           =   915
   End
   Begin VB.Label lblEstilo 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1875
      TabIndex        =   14
      Top             =   1050
      Width           =   3165
   End
   Begin VB.Label Label4 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   10200
      TabIndex        =   10
      Top             =   1800
      Width           =   765
   End
   Begin VB.Label lblFraccion 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1950
      TabIndex        =   7
      Top             =   1800
      Width           =   3465
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fracción:"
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
      Left            =   300
      TabIndex        =   5
      Top             =   1800
      Width           =   915
   End
   Begin VB.Label lblCorrida 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1800
      TabIndex        =   4
      Top             =   1425
      Width           =   1290
   End
   Begin VB.Label Label2 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   300
      TabIndex        =   1
      Top             =   1425
      Width           =   765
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
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   300
      TabIndex        =   0
      Top             =   1050
      Width           =   540
   End
End
Attribute VB_Name = "frmActualizaCostoManoObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaGrid()
    If Trim(txtEstilo) = "" Then Exit Sub
    If Trim(txtCorrida) = "" Then Exit Sub
    If Trim(txtFraccion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    Dim varFiltro As String
    
    sprDet.MaxRows = 0
    
    varFiltro = " where vwp.cveestilo = " & Trim(txtEstilo) & " and vwp.cvecorrida = " & Val(txtCorrida) & " and f.cvefraccion = " & Val(txtFraccion)
    
    rs.Open "select vwp.cveProducto, vwp.estilo, vwp.corrida, vwp.combinacion, f.cveFraccion, f.Fraccion, m.costo, vwp.marca, vwp.cliente " & _
        "from MOBRA m " & _
        "inner join vwProductos vwp on m.producto = vwp.cveproducto " & _
        "inner join fracciones f on m.fraccion = f.cvefraccion " & _
        varFiltro & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        With sprDet
            .MaxRows = rs.RecordCount
            r = 1
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!Cveproducto
                .Col = 2: .Text = rs!Estilo
                .Col = 3: .Text = rs!Corrida
                .Col = 4: .Text = rs!Combinacion
                .Col = 5: .Text = rs!marca
                .Col = 6: .Text = rs!cliente
                .Col = 7: .Text = rs!cveFraccion
                .Col = 8: .Text = rs!fraccion
                .Col = 9: .Text = Format(rs!Costo, "#0.00")
                .Col = 10: .Text = ""
                
                rs.MoveNext
                r = r + 1
            Loop
        End With
    End If
End Sub

Private Sub btnActualizar_Click()
    On Error GoTo error
    If Val(Format(txtPrecio, "#0.00")) <= 0 Then MsgBox "Indique un precio válido", vbCritical, "Mensaje": Exit Sub
    
    Dim r As Double
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = .MaxCols: .Text = Val(Format(txtPrecio, "#0.00"))
            Next
        Else
            MsgBox "No existen datos para actualizar", vbCritical, "Mensaje"
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim r As Double
    Dim varProducto As String
    Dim varFrac As Double
    Dim varCosto As Double
    
    de.cn.BeginTrans
    varTrans = True
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 1: varProducto = Trim(.Text)
                .Col = 7: varFrac = Val(.Text)
                .Col = 10: varCosto = Val(Format(.Text, "#0.00"))
                
                de.cn.Execute "update mobra set costo = " & varCosto & " where producto = " & varProducto & " and fraccion = " & varFrac
            Next
            
            de.cn.CommitTrans
            varTrans = False
            
            MsgBox "Datos actualizados correctamente", vbInformation, "Mensaje"
            txtEstilo = ""
        Else
            de.cn.RollbackTrans
            MsgBox "No existen registros por actualizar", vbCritical, "Mensaje"
            Exit Sub
        End If
    End With
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    If Trim(txtEstilo) = "" Then MsgBox "Indique el estilo", vbCritical, "Mensaje": Exit Sub
    If Trim(txtCorrida) = "" Then MsgBox "Indique la corrida", vbCritical, "Mensaje": Exit Sub
    If Trim(txtFraccion) = "" Then MsgBox "Indique la fracción", vbCritical, "Mensaje": Exit Sub
    
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub txtCorrida_Change()
    lblCorrida = ""
    txtFraccion = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtCorrida_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCorrida) = "" Then
            varAyudaCatalogo = "Corridas"
            frmAyudaCatalogos.Show 1
            txtCorrida = varcveAyuda
        End If

        txtCorrida_Validate True
        txtFraccion.SetFocus
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCorrida_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCorrida) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from corridas where cvecorrida = " & Val(txtCorrida), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCorrida = rs!cvecorrida
        lblCorrida = rs!Corrida
        LlenaGrid
    Else
        MsgBox "No existe registro con la clave indicada", vbCritical, "Mensaje"
        txtCorrida = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
    lblEstilo = ""
    txtCorrida = ""
    txtFraccion = ""
    txtPrecio = ""
    sprDet.MaxRows = 0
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
        txtCorrida.SetFocus
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEstilo) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from estilos where cveestilo = " & Trim(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        LlenaGrid
    Else
        MsgBox "No existe estilo con la descripción indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFraccion_Change()
    lblFraccion = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtFraccion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtFraccion) = "" Then
            varAyudaCatalogo = "Fracciones"
            frmAyudaCatalogos.Show 1
            txtFraccion = varcveAyuda
        End If

        txtFraccion_Validate True
        txtPrecio.SetFocus
        Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFraccion_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtFraccion) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from fracciones where cvefraccion = " & Val(txtFraccion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtFraccion = rs!cveFraccion
        lblFraccion = rs!fraccion
        LlenaGrid
    Else
        MsgBox "No existe fracción con la clave indicada", vbCritical, "Mensaje"
        txtFraccion = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
