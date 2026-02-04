VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmExportarPlantilla 
   BackColor       =   &H8000000D&
   Caption         =   "Exportar datos para la tarjeta de plantilla"
   ClientHeight    =   4635
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8265
   LinkTopic       =   "Form1"
   ScaleHeight     =   4635
   ScaleWidth      =   8265
   StartUpPosition =   3  'Windows Default
   Begin VB.OptionButton Option2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000D&
      Caption         =   "Seleccionar todos"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   4650
      TabIndex        =   13
      Top             =   225
      Value           =   -1  'True
      Width           =   1590
   End
   Begin VB.OptionButton Option1 
      Alignment       =   1  'Right Justify
      BackColor       =   &H8000000D&
      Caption         =   "Seleccionar manual"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   6375
      TabIndex        =   12
      Top             =   225
      Width           =   1740
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   850
      Left            =   2475
      Picture         =   "frmExportarPlantilla.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   3600
      Width           =   735
   End
   Begin VB.CommandButton btnExportar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Exportar"
      Height          =   850
      Left            =   1425
      Picture         =   "frmExportarPlantilla.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   3600
      Width           =   810
   End
   Begin FPSpreadADO.fpSpread sprLote 
      Height          =   3840
      Left            =   4650
      TabIndex        =   1
      Top             =   600
      Width           =   3465
      _Version        =   524288
      _ExtentX        =   6112
      _ExtentY        =   6773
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
      MaxCols         =   3
      ScrollBars      =   2
      SpreadDesigner  =   "frmExportarPlantilla.frx":0C1A
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Filtros"
      ForeColor       =   &H8000000E&
      Height          =   2940
      Left            =   150
      TabIndex        =   0
      Top             =   225
      Width           =   4290
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   750
         TabIndex        =   9
         Top             =   1950
         Visible         =   0   'False
         Width           =   1290
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H8000000D&
         Caption         =   "Un solo estilo"
         ForeColor       =   &H8000000E&
         Height          =   390
         Left            =   300
         TabIndex        =   8
         Top             =   1500
         Width           =   1740
      End
      Begin VB.TextBox txtAl 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2775
         TabIndex        =   5
         Top             =   825
         Width           =   1290
      End
      Begin VB.TextBox txtDel 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   750
         TabIndex        =   4
         Top             =   825
         Width           =   1290
      End
      Begin VB.OptionButton optLote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000D&
         Caption         =   "Rango de lotes"
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   2250
         TabIndex        =   3
         Top             =   300
         Width           =   1815
      End
      Begin VB.OptionButton optPrograma 
         Alignment       =   1  'Right Justify
         BackColor       =   &H8000000D&
         Caption         =   "Rango de Programas"
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   225
         TabIndex        =   2
         Top             =   300
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.Label lblEstilo 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   14
         Top             =   2025
         Width           =   1890
      End
      Begin VB.Label Label2 
         BackColor       =   &H8000000D&
         Caption         =   "Al:"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   2325
         TabIndex        =   7
         Top             =   825
         Width           =   465
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         Caption         =   "Del:"
         ForeColor       =   &H8000000E&
         Height          =   240
         Left            =   225
         TabIndex        =   6
         Top             =   825
         Width           =   465
      End
   End
End
Attribute VB_Name = "frmExportarPlantilla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rsCor As ADODB.Recordset
Private Sub btnExportar_Click()
    If Trim(txtDel) = "" Or Trim(txtAl) = "" Then MsgBox "Ingrese un rango de lotes o programas", vbExclamation: Exit Sub
    If Check1 = 1 And Trim(txtEstilo) = "" Then MsgBox "Ingrese la clave del estilo", vbExclamation: Exit Sub
    Dim varFiltro As String
    Dim punto As Double
    Dim varCadena, varpuntos, consulta As String
    Dim i, rango, contador As Integer
    Dim j As Integer
    Dim rsLote As ADODB.Recordset
    Set rsLote = New ADODB.Recordset
    If Option1.Value Then
    For i = 1 To sprLote.MaxRows
        With sprLote
            .Row = i
            .Col = 3
            If .Value = 1 Then contador = contador + 1
        End With
    Next i
    If contador = 0 Then MsgBox "No se ha seleccionado ningun lote para exportar", vbExclamation: Exit Sub
        With sprLote
            For i = 1 To .MaxRows
                .Row = i
                .Col = 3
                If .Value = 1 Then
                    .Col = 2
                    If Trim(varFiltro) = "" Then
                        varFiltro = "where lote in (" & .Text
                    Else
                        varFiltro = varFiltro & ", " & .Text
                    End If
                End If
            Next i
            varFiltro = varFiltro & ")"
        End With
    Else
        If optPrograma Then
            varFiltro = " where l.programa between " & txtDel & " and " & txtAl
        Else
            varFiltro = " where l.lote between " & txtDel & " and " & txtAl
        End If
    End If
    If Check1 = 1 Then varFiltro = varFiltro & " and p.estilo = " & txtEstilo
    rsLote.Open "Select l.lote, p.corrida from lotes l inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
            "inner join productos p on dp.Producto = p.cveProducto " & varFiltro, de.cn, adOpenStatic, adLockReadOnly
    rsLote.MoveFirst
    j = 0
    de.cn.Execute "delete from tmptarjetaPlantilla"
    Do While Not rsLote.EOF
        j = j + 1
        With rsCor
            .Filter = adFilterNone
            .Filter = "cveCorrida = " & rsLote!Corrida & ""
            rango = ((!puntoF - !puntoI) * 2) + 1
            punto = !puntoI
            varCadena = "l.p" & !puntoI
            For i = 1 To rango
                punto = punto + 0.5
                If ((punto) * 10) Mod 10 = 0 Then
                    varCadena = varCadena & ", l.p" & punto
                Else
                    varCadena = varCadena & ", l.p" & CStr(punto * 10)
                End If
            Next i
            If rango > 16 Then MsgBox "La corrida es demasiado larga para el formato de la tarjeta de plantillas, consulte con su departamento de sistemas", vbCritical: Exit Sub
            If rango < 16 Then
                For i = rango + 1 To 15
                    varCadena = varCadena & ", ' ' as P" & i
                Next i
            End If
            punto = !puntoI
            varpuntos = "" & !puntoI & " as V0"
            For i = 1 To rango
                punto = punto + 0.5
                varpuntos = varpuntos & ", '" & punto & "' as V" & i
            Next i
            If rango < 16 Then
                For i = rango + 1 To 15
                    varpuntos = varpuntos & ", ' ' as V" & i
                Next i
            End If
        End With
        varConsulta = "Select l.lote, " & j & ", es.estilo, cor.corrida, com.combinacion, m.marca, l.programa, cli.cliente, " & varCadena & ", " & varpuntos & ", l.totprsprogramados  from lotes l " & _
                        "inner join EncPedidos ep on l.Pedido = ep.Pedido " & _
                        "inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon " & _
                        "inner join productos p on dp.Producto = p.cveProducto " & _
                        "INNER JOIN Estilos es on p.Estilo = es.cveEstilo " & _
                        "inner join Corridas cor on p.Corrida = cor.cveCorrida " & _
                        "inner join Combinaciones com  on p.Combinacion = com.cveCombinacion " & _
                        "inner join Marcas m on p.Marca = m.cveMarca " & _
                        "inner join Clientes cli on ep.Cliente = cli.cveCliente where l.lote = " & rsLote!LOTE
       
        de.cn.Execute "Insert into tmptarjetaPlantilla " & varConsulta
        rsLote.MoveNext
    Loop
End Sub

Private Sub Check1_Click()
    If Check1 = 1 Then
        txtEstilo.Visible = True
        txtEstilo = ""
        sprLote.MaxRows = 0
    Else
        txtEstilo.Visible = False
        txtEstilo = ""
        sprLote.MaxRows = 0
    End If
End Sub

Private Sub Form_Load()
    Set rsCor = New ADODB.Recordset
    rsCor.Open "Select * from corridas", de.cn, adOpenStatic, adLockReadOnly
    sprLote.MaxRows = 0
    Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select  max(programa)as programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
txtDel.Text = rs!Programa
txtAl.Text = rs!Programa
txtAl_Validate False

End Sub

Private Sub Option1_Click()
    Dim i As Integer
    For i = 1 To sprLote.MaxRows
        sprLote.Row = i
        sprLote.Col = 3
        sprLote.Value = 0
    Next i
End Sub

Private Sub Option2_Click()
    Dim i As Integer
    For i = 1 To sprLote.MaxRows
        sprLote.Row = i
        sprLote.Col = 3
        sprLote.Value = 1
    Next i
End Sub

Private Sub txtAl_Change()
    sprLote.MaxRows = 0
End Sub

Private Sub txtAl_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtAl_Validate True: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtAl_Validate(Cancel As Boolean)
    sprLote.MaxRows = 0
    If Trim(txtDel) = "" Or Trim(txtAl) = "" Then Exit Sub
    Dim rsValida As ADODB.Recordset
    Set rsValida = New ADODB.Recordset
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varFiltro As String
    If optPrograma Then
        rsValida.Open "Select * from lotes where programa = " & txtDel, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El programa inicial del rango es inválido", vbExclamation, "Error": txtDel = "": txtDel.SetFocus: Exit Sub
        rsValida.Close
        rsValida.Open "Select * from lotes where programa = " & txtAl, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El lote final del rango es inválido", vbExclamation, "Error": txtAl = "": txtAl.SetFocus: Exit Sub
        varFiltro = "where programa between " & txtDel & " And " & txtAl
    Else
        rsValida.Open "Select * from lotes where lote = " & txtDel, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El programa inicial del rango es inválido", vbExclamation, "Error": txtDel = "": txtDel.SetFocus: Exit Sub
        rsValida.Close
        rsValida.Open "Select * from lotes where lote = " & txtAl, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El lote final del rango es inválido", vbExclamation, "Error": txtAl = "": txtAl.SetFocus: Exit Sub
        varFiltro = "where lote between " & txtDel & " And " & txtAl
    End If
    rs.Open "Select programa, lote from lotes " & varFiltro, de.cn, adOpenStatic, adLockReadOnly
    rs.MoveFirst
    Do While Not rs.EOF
        sprLote.MaxRows = sprLote.MaxRows + 1
        sprLote.Row = sprLote.MaxRows
        sprLote.Col = 1
        sprLote.Text = rs!Programa
        sprLote.Col = 2
        sprLote.Text = rs!LOTE
        If Option2 Then
            sprLote.Col = 3
            sprLote.Value = 1
        Else
            sprLote.Col = 3
            sprLote.Value = 0
        End If
        rs.MoveNext
    Loop
End Sub


Private Sub txtDel_Change()
    sprLote.MaxRows = 0
End Sub

Private Sub txtDel_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtAl.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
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
        Exit Sub
    End If
    sprLote.MaxRows = 0
    'Vuelvo a mostrar los lotes porque se selecciono un filtro por estilo
    If Trim(txtDel) = "" Or Trim(txtAl) = "" Then Exit Sub
    Dim rsValida As ADODB.Recordset
    Set rsValida = New ADODB.Recordset
    Dim rsLote As ADODB.Recordset
    Set rsLote = New ADODB.Recordset
    Dim varFiltro As String
    If optPrograma Then
        rsValida.Open "Select * from lotes where programa = " & txtDel, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El programa inicial del rango es inválido", vbExclamation, "Error": txtDel = "": txtDel.SetFocus: Exit Sub
        rsValida.Close
        rsValida.Open "Select * from lotes where programa = " & txtAl, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El lote final del rango es inválido", vbExclamation, "Error": txtAl = "": txtAl.SetFocus: Exit Sub
        varFiltro = "where programa between " & txtDel & " And " & txtAl
    Else
        rsValida.Open "Select * from lotes where lote = " & txtDel, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El programa inicial del rango es inválido", vbExclamation, "Error": txtDel = "": txtDel.SetFocus: Exit Sub
        rsValida.Close
        rsValida.Open "Select * from lotes where lote = " & txtAl, de.cn, adOpenStatic, adLockReadOnly
        If rsValida.RecordCount = 0 Then MsgBox "El lote final del rango es inválido", vbExclamation, "Error": txtAl = "": txtAl.SetFocus: Exit Sub
        varFiltro = "where lote between " & txtDel & " And " & txtAl
    End If
    rsLote.Open "Select * from lotes l inner join DetPedidos dp on l.Pedido = dp.Pedido and l.RenPedido = dp.Renglon inner join productos p on dp.Producto = p.cveProducto " & varFiltro & " and p.estilo = " & txtEstilo, de.cn, adOpenStatic, adLockReadOnly
    If rsLote.RecordCount = 0 Then MsgBox "No existen lotes con el estilo ingresado", vbExclamation: Exit Sub
    rsLote.MoveFirst
    Do While Not rsLote.EOF
        sprLote.MaxRows = sprLote.MaxRows + 1
        sprLote.Row = sprLote.MaxRows
        sprLote.Col = 1
        sprLote.Text = rsLote!Programa
        sprLote.Col = 2
        sprLote.Text = rsLote!LOTE
        If Option2 Then
            sprLote.Col = 3
            sprLote.Value = 1
        Else
            sprLote.Col = 3
            sprLote.Value = 0
        End If
        rsLote.MoveNext
    Loop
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

