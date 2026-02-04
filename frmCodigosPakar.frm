VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCodigosPakar 
   BackColor       =   &H00BF6624&
   Caption         =   "Códigos Pakar"
   ClientHeight    =   8910
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16275
   LinkTopic       =   "Form1"
   ScaleHeight     =   8910
   ScaleWidth      =   16275
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1500
      Picture         =   "frmCodigosPakar.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtCombinacion 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1635
      TabIndex        =   7
      Top             =   1650
      Width           =   825
   End
   Begin VB.TextBox txtCorrida 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1200
      TabIndex        =   6
      Top             =   1275
      Width           =   825
   End
   Begin VB.TextBox txtEstilo 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1125
      TabIndex        =   5
      Top             =   900
      Width           =   825
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar equivalencias"
      CausesValidation=   0   'False
      Height          =   885
      Left            =   14100
      Picture         =   "frmCodigosPakar.frx":045D
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1275
      Width           =   1185
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6165
      Left            =   375
      TabIndex        =   3
      Top             =   2250
      Width           =   15390
      _Version        =   524288
      _ExtentX        =   27146
      _ExtentY        =   10874
      _StockProps     =   64
      EditModeReplace =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   11
      MaxRows         =   5000
      SpreadDesigner  =   "frmCodigosPakar.frx":08BA
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2625
      Picture         =   "frmCodigosPakar.frx":1155
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmCodigosPakar.frx":1670
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmCodigosPakar.frx":1C5B
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
   Begin VB.Label lblCombinacion 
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
      Height          =   255
      Left            =   2610
      TabIndex        =   13
      Top             =   1725
      Width           =   5040
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Combinación:"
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
      Left            =   375
      TabIndex        =   12
      Top             =   1725
      Width           =   1140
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
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2085
      TabIndex        =   11
      Top             =   1350
      Width           =   3990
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
      Height          =   255
      Left            =   375
      TabIndex        =   10
      Top             =   1350
      Width           =   765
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
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2100
      TabIndex        =   9
      Top             =   975
      Width           =   3990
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
      Height          =   255
      Left            =   390
      TabIndex        =   8
      Top             =   975
      Width           =   615
   End
End
Attribute VB_Name = "frmCodigosPakar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaGrid()
    Dim varFiltro As String
    Dim rs As ADODB.Recordset
    Dim r As Double
    
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    varFiltro = " where cp.producto > 0"
    
    If Trim(txtEstilo) <> "" Then varFiltro = varFiltro & " and vwp.cveestilo = " & Val(txtEstilo)
    If Trim(txtCorrida) <> "" Then varFiltro = varFiltro & " and vwp.cvecorrida = " & Val(txtCorrida)
    If Trim(txtCombinacion) <> "" Then varFiltro = varFiltro & " and vwp.cvecombinacion = " & Val(txtCombinacion)
    
    rs.Open "select cp.Producto, cp.Talla, cp.ITEM_Pakar, cp.Marca_Pakar, cp.Modelo_Pakar, cp.Color_Pakar, vwp.Estilo, vwp.Corrida, vwp.Combinacion, vwp.Marca, vwp.Cliente " & _
        "from CodigosPakar cp " & _
        "inner join vwProductos vwp on cp.Producto = vwp.cveProducto " & _
        varFiltro & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            .MaxRows = rs.RecordCount
            r = 1
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!item_pakar
                .Col = 2: .Text = rs!marca_pakar
                .Col = 3: .Text = rs!modelo_pakar
                .Col = 4: .Text = rs!color_pakar
                .Col = 5: .Text = rs!talla
                .Col = 6: .Text = rs!producto
                .Col = 7: .Text = rs!estilo
                .Col = 8: .Text = rs!corrida
                .Col = 9: .Text = rs!combinacion
                .Col = 10: .Text = rs!marca
                .Col = 11: .Text = rs!cliente
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    Dim r As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 1
                If Trim(.Text) <> "" Then
                    If rs.State = 1 Then rs.Close
                    rs.Open "select vwp.cveproducto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente " & _
                    "from codigospakar c " & _
                    "inner join vwProductos vwp on c.producto = vwp.cveproducto " & _
                    "where item_pakar = '" & Trim(.Text) & "'", de.cn, adOpenKeyset, adLockReadOnly
                    
                    If rs.RecordCount > 0 Then
                        .Col = 6: .Text = rs!cveproducto
                        .Col = 7: .Text = rs!estilo
                        .Col = 8: .Text = rs!corrida
                        .Col = 9: .Text = rs!combinacion
                        .Col = 10: .Text = rs!marca
                        .Col = 11: .Text = rs!cliente
                    End If
                End If
            Next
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

    Dim varCodigoPakar As String
    Dim varMarcaPakar As String
    Dim varEstiloPakar As String
    Dim varCombPakar As String
    Dim varTalla As Double
    Dim varProducto As Double

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset


    With sprDet
        If .MaxRows > 0 Then
            ' valido los datos antes de guardarlos
            For r = 1 To .MaxRows
                .Row = r
                .Col = 1: varCodigoPakar = Trim(.Text)
                .Col = 6: varProducto = Val(.Text)

                If Trim(varCodigoPakar) <> "" Then
                    If Trim(varProducto) = "" Then MsgBox "Indique un producto para el código de pakar  " & varCodigoPakar & "  del renglón  :  " & r, vbCritical, "Mensaje": Exit Sub
                End If
            Next
            
            de.cn.BeginTrans
            varTrans = True
            
            For r = 1 To .MaxRows
                .Row = r
                .Col = 1
                If Trim(.Text) <> "" Then
                    .Col = 6
                    If Trim(.Text) <> "" Then
                        .Col = 1: varCodigoPakar = Trim(.Text)
                        .Col = 2: varMarcaPakar = Trim(.Text)
                        .Col = 3: varEstiloPakar = Trim(.Text)
                        .Col = 4: varCombPakar = Trim(.Text)
                        .Col = 5: varTalla = Val(Format(.Text, "00.0"))
                        .Col = 6: varProducto = Val(.Text)

                        If rs.State = 1 Then rs.Close
                        rs.Open "select * from codigospakar where producto = " & varProducto & " and talla = " & varTalla, de.cn, adOpenKeyset, adLockReadOnly
                        If rs.RecordCount > 0 Then
                            de.cn.Execute "update codigospakar set item_pakar = '" & varCodigoPakar & "', marca_pakar = '" & varMarcaPakar & "', Modelo_pakar = '" & varEstiloPakar & "', Color_Pakar = '" & varCombPakar & "' where producto = " & varProducto & " and talla = " & varTalla
                        Else
                            de.cn.Execute "insert codigospakar values (" & varProducto & ", " & varTalla & ", '" & varCodigoPakar & "', '" & varMarcaPakar & "', '" & varEstiloPakar & "', '" & varCombPakar & "')"
                        End If
                    End If
                End If
            Next
            
            de.cn.CommitTrans
            varTrans = False
            
            MsgBox "Datos almacenados correctamente.", vbInformation, "Mensaje"
        End If
    End With
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    sprDet.MaxRows = 0
    sprDet.MaxRows = 5000
    
    txtEstilo = ""
    txtCorrida = ""
    txtCombinacion = ""
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub sprDet_EditChange(ByVal Col As Long, ByVal Row As Long)
    With sprDet
        .Row = Row

        .Col = 7: .Text = ""
        .Col = 8: .Text = ""
        .Col = 9: .Text = ""
        .Col = 10: .Text = ""
        .Col = 11: .Text = ""
    End With
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    Dim varRen As Double
    Dim varCol As Integer

    Dim rs As ADODB.Recordset
    Dim rsCorrida As ADODB.Recordset

    Set rs = New ADODB.Recordset
    Set rsCorrida = New ADODB.Recordset

    varRen = sprDet.ActiveRow
    varCol = sprDet.ActiveCol

    With sprDet
        If varCol <> 6 Then KeyAscii = 0: Exit Sub

        If KeyAscii = 13 Then
            If varCol = 6 Then

                .Col = varCol
                .Row = varRen

                If Trim(.Text) = "" Then
                    frmAyudaProductos.Show 1
                    If varProductoAyuda > 0 Then
                        .Text = varProductoAyuda
                    End If
                End If

                rs.Open "select * from vwproductos where cveproducto = " & Val(.Text), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    rsCorrida.Open "select * from corridas where cvecorrida = " & rs!cvecorrida, de.cn, adOpenKeyset, adLockReadOnly
                    If rsCorrida.RecordCount > 0 Then
                        .Col = 5
                        If Val(.Text) < rsCorrida!puntoi Or Val(.Text) > rsCorrida!puntof + 0.5 Then MsgBox "La talla de Pakar no corresponde a la corrida del producto seleccionado. Proceso cancelado.", vbCritical, "Mensaje": .Col = 6: .Text = "": Exit Sub
                    End If

                    .Col = 7: .Text = rs!estilo
                    .Col = 8: .Text = rs!corrida
                    .Col = 9: .Text = rs!combinacion
                    .Col = 10: .Text = rs!marca
                    .Col = 11: .Text = rs!cliente

                    .Col = 6
                    If varRen < .MaxRows Then .SetActiveCell varCol, varRen + 1
                Else
                    MsgBox "No existe producto con la clave indicada.", vbCritical, "Mensaje"
                    .Col = 7: .Text = ""
                    .Col = 8: .Text = ""
                    .Col = 9: .Text = ""
                    .Col = 10: .Text = ""
                    .Col = 11: .Text = ""

                    .SetActiveCell varCol, varRen
                End If

            End If
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_Change()
    On Error GoTo error
    lblCombinacion = ""
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCombinacion) = "" Then
            varAyudaCatalogo = "Combinaciones"
            frmAyudaCatalogos.Show 1
            txtCombinacion = varcveAyuda
        End If
        
        txtCombinacion_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCombinacion_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCombinacion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from combinaciones where cvecombinacion = " & Val(txtCombinacion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCombinacion = rs!cvecombinacion
        lblCombinacion = rs!combinacion
        LlenaGrid
    Else
        MsgBox "No existe combinación con la clave indicada", vbCritical, "Mensaje"
        txtCombinacion = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtCorrida_Change()
    On Error GoTo error
    lblCorrida = ""
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
        txtCombinacion.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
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
        lblCorrida = rs!corrida
        LlenaGrid
    Else
        MsgBox "No existe corrida con la clave indicada", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
    On Error GoTo error
    lblEstilo = ""
    LlenaGrid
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
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!estilo
        LlenaGrid
    Else
        MsgBox "No existe estilo con la clave indicada", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

