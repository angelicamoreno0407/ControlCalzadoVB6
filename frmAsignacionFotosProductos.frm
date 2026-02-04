VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmAsignacionFotosProductos 
   BackColor       =   &H00BF6624&
   Caption         =   "Asignación de fotos"
   ClientHeight    =   8775
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   17010
   LinkTopic       =   "Form1"
   ScaleHeight     =   8775
   ScaleWidth      =   17010
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnActualizaBoceto 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   16125
      Picture         =   "frmAsignacionFotosProductos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   30
      Top             =   1575
      Width           =   510
   End
   Begin VB.CommandButton btnActualizaFoto 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   16125
      Picture         =   "frmAsignacionFotosProductos.frx":0610
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   1050
      Width           =   510
   End
   Begin VB.CommandButton btnActualizaFicha 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   16125
      Picture         =   "frmAsignacionFotosProductos.frx":0C20
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   2100
      Width           =   510
   End
   Begin VB.TextBox txtRutaFoto 
      Height          =   320
      Left            =   7050
      MaxLength       =   1000
      TabIndex        =   24
      Top             =   1200
      Width           =   8340
   End
   Begin VB.CommandButton btnFoto 
      BackColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   15525
      Picture         =   "frmAsignacionFotosProductos.frx":1230
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   1050
      Width           =   555
   End
   Begin VB.TextBox txtRutaFicha 
      Height          =   320
      Left            =   7125
      MaxLength       =   1000
      TabIndex        =   22
      Top             =   2250
      Width           =   8265
   End
   Begin VB.CommandButton btnFichaTecnica 
      BackColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   15525
      Picture         =   "frmAsignacionFotosProductos.frx":1AFA
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   2100
      Width           =   555
   End
   Begin VB.CommandButton btnBoceto 
      BackColor       =   &H00FFFFFF&
      Height          =   540
      Left            =   15525
      Picture         =   "frmAsignacionFotosProductos.frx":214A
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   1575
      Width           =   555
   End
   Begin VB.TextBox txtRutaBoceto 
      Height          =   320
      Left            =   7275
      MaxLength       =   1000
      TabIndex        =   19
      Top             =   1725
      Width           =   8115
   End
   Begin VB.TextBox txtEstilo 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1275
      TabIndex        =   8
      Top             =   1125
      Width           =   825
   End
   Begin VB.TextBox txtCorrida 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1350
      TabIndex        =   7
      Top             =   1500
      Width           =   825
   End
   Begin VB.TextBox txtCombinacion 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1785
      TabIndex        =   6
      Top             =   1875
      Width           =   825
   End
   Begin VB.TextBox txtCliente 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   1260
      TabIndex        =   5
      Top             =   2250
      Width           =   825
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmAsignacionFotosProductos.frx":2A14
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2250
      Picture         =   "frmAsignacionFotosProductos.frx":2FFF
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1470
      Picture         =   "frmAsignacionFotosProductos.frx":351A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmAsignacionFotosProductos.frx":3977
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5565
      Left            =   450
      TabIndex        =   0
      Top             =   2700
      Width           =   13065
      _Version        =   524288
      _ExtentX        =   23045
      _ExtentY        =   9816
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
      MaxCols         =   12
      MaxRows         =   1
      SpreadDesigner  =   "frmAsignacionFotosProductos.frx":4241
   End
   Begin MSComDlg.CommonDialog CommonDialog 
      Left            =   3900
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Foto:"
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
      Left            =   6525
      TabIndex        =   27
      Top             =   1275
      Width           =   510
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Ficha:"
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
      Left            =   6525
      TabIndex        =   26
      Top             =   2325
      Width           =   510
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Boceto:"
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
      Left            =   6525
      TabIndex        =   25
      Top             =   1800
      Width           =   630
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Foto"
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
      Left            =   13650
      TabIndex        =   18
      Top             =   2925
      Width           =   1140
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Boceto"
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
      Left            =   13650
      TabIndex        =   17
      Top             =   5625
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
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   540
      TabIndex        =   16
      Top             =   1200
      Width           =   615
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
      Left            =   2250
      TabIndex        =   15
      Top             =   1200
      Width           =   3315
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
      Left            =   525
      TabIndex        =   14
      Top             =   1575
      Width           =   765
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
      Left            =   2235
      TabIndex        =   13
      Top             =   1575
      Width           =   2490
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
      Left            =   525
      TabIndex        =   12
      Top             =   1950
      Width           =   1140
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
      Left            =   2760
      TabIndex        =   11
      Top             =   1950
      Width           =   3615
   End
   Begin VB.Label lblCliente 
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
      Left            =   2235
      TabIndex        =   10
      Top             =   2325
      Width           =   4140
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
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
      Left            =   525
      TabIndex        =   9
      Top             =   2325
      Width           =   690
   End
   Begin VB.Image imgBoceto 
      BorderStyle     =   1  'Fixed Single
      Height          =   2265
      Left            =   13650
      Stretch         =   -1  'True
      Top             =   5925
      Width           =   3015
   End
   Begin VB.Image imgFoto 
      BorderStyle     =   1  'Fixed Single
      Height          =   2265
      Left            =   13650
      Stretch         =   -1  'True
      Top             =   3225
      Width           =   3015
   End
End
Attribute VB_Name = "frmAsignacionFotosProductos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    sprDet.MaxRows = 0
    
    varFiltro = "where p.cveproducto > 0 "
    If Trim(txtEstilo) <> "" Then varFiltro = varFiltro & " and p.estilo = " & Val(txtEstilo)
    If Trim(txtCorrida) <> "" Then varFiltro = varFiltro & " and p.corrida = " & Val(txtCorrida)
    If Trim(txtCombinacion) <> "" Then varFiltro = varFiltro & " and p.combinacion = " & Val(txtCombinacion)
    If Trim(txtCliente) <> "" Then varFiltro = varFiltro & " and p.cliente = " & Val(txtCliente)
    
    rs.Open "select vwp.cveproducto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente, vwp.rutafoto, vwp.rutaboceto, vwp.rutafichatecnica " & _
        "from productos p " & _
        "inner join vwProductos vwP on p.cveproducto = vwp.cveproducto " & _
        varFiltro & _
        "order by vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            .MaxRows = rs.RecordCount
            r = 1
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cveproducto
                .Col = 2: .Text = rs!estilo
                .Col = 3: .Text = rs!corrida
                .Col = 4: .Text = rs!combinacion
                .Col = 5: .Text = rs!marca
                .Col = 6: .Text = rs!cliente
                .Col = 8: .Text = rs!rutafoto
                .Col = 10: .Text = rs!rutaboceto
                .Col = 12: .Text = rs!rutafichatecnica
                
                rs.MoveNext
                r = r + 1
            Loop
        End With
    End If
End Sub

Private Sub btnActualizaBoceto_Click()
    Dim r As Double
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 10: .Text = Trim(txtRutaBoceto)
            Next
        End If
    End With
End Sub

Private Sub btnActualizaFicha_Click()
    Dim r As Double
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 12: .Text = Trim(txtRutaFicha)
            Next
        End If
    End With
End Sub

Private Sub btnActualizaFoto_Click()
    Dim r As Double
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 8: .Text = Trim(txtRutaFoto)
            Next
        End If
    End With
End Sub

Private Sub btnBoceto_Click()
    On Error Resume Next
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaBoceto = CommonDialog.FileName
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnFichaTecnica_Click()
    On Error Resume Next
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaFicha = CommonDialog.FileName
End Sub

Private Sub btnFoto_Click()
    On Error Resume Next
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtRutaFoto = CommonDialog.FileName
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim r As Double
    Dim varProd As Double
    Dim varFoto As String
    Dim varBoceto As String
    Dim varFicha As String
    
    de.cn.BeginTrans
    
    With sprDet
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                
                .Col = 1: varProd = Val(.Text)
                .Col = 8: varFoto = Trim(.Text)
                .Col = 10: varBoceto = Trim(.Text)
                .Col = 12: varFicha = Trim(.Text)
                
                de.cn.Execute "update productos set rutafoto = '" & varFoto & "', rutafichatecnica = '" & varFicha & "', rutaboceto = '" & varBoceto & "' where cveproducto = " & varProd
                
            Next
        Else
            MsgBox "No existen datos para actualizar", vbCritical, "Mensaje"
        End If
    End With
    
    de.cn.CommitTrans
    
    MsgBox "Datos actualizados con éxito.", vbCritical, "Mensaje"
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    sprDet.MaxRows = 0
    imgFoto.Picture = LoadPicture("")
    imgBoceto.Picture = LoadPicture("")
    
    txtEstilo = ""
    txtCorrida = ""
    txtCombinacion = ""
    txtCliente = ""
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Width = Me.Width - 4000
    sprDet.Height = Me.Height - 3700
    imgFoto.Left = sprDet.Left + sprDet.Width + 100
    imgBoceto.Left = sprDet.Left + sprDet.Width + 100
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    On Error Resume Next
    
    imgFoto.Picture = LoadPicture("")
    imgBoceto.Picture = LoadPicture("")
            
    With sprDet
        .Row = Row
        
        If Col = 7 Then ' foto
            .Col = Col
            CommonDialog.ShowOpen
            If CommonDialog.FileName <> Empty Then .Col = 8: .Text = CommonDialog.FileName: imgFoto.Picture = LoadPicture(Trim(.Text))
            .Col = 10: If Trim(.Text) <> "" Then imgBoceto.Picture = LoadPicture(Trim(.Text))
        ElseIf Col = 9 Then ' boceto
            .Col = Col
            CommonDialog.ShowOpen
            If CommonDialog.FileName <> Empty Then .Col = 10: .Text = CommonDialog.FileName: imgBoceto.Picture = LoadPicture(Trim(.Text))
            .Col = 8: If Trim(.Text) <> "" Then imgFoto.Picture = LoadPicture(Trim(.Text))
        ElseIf Col = 11 Then    ' ficha técnica
            .Col = Col
            CommonDialog.ShowOpen
            If CommonDialog.FileName <> Empty Then .Col = 12: .Text = CommonDialog.FileName
        Else
            .Col = 8: imgFoto.Picture = LoadPicture(Trim(.Text))
            .Col = 10: imgBoceto.Picture = LoadPicture(Trim(.Text))
        End If
    End With
    
End Sub

Private Sub txtCliente_Change()
    On Error GoTo error
    lblCliente = ""
    
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada.", vbCritical, "Mensaje"
        txtCliente = ""
        Exit Sub
    End If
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

