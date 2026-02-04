VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmListaPreciosMaq 
   BackColor       =   &H00BF6624&
   Caption         =   "Lista Precios Maquilador"
   ClientHeight    =   7665
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13425
   LinkTopic       =   "Form1"
   ScaleHeight     =   7665
   ScaleWidth      =   13425
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   12450
      Picture         =   "frmListaPreciosMaq.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   75
      Width           =   735
   End
   Begin VB.TextBox txtPrecio 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   6675
      TabIndex        =   8
      Top             =   1500
      Width           =   915
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Agregar Renglón"
      Height          =   900
      Left            =   7725
      Picture         =   "frmListaPreciosMaq.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1125
      Width           =   1380
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   4740
      Left            =   225
      TabIndex        =   6
      Top             =   2550
      Width           =   12690
      _Version        =   524288
      _ExtentX        =   22384
      _ExtentY        =   8361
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
      MaxCols         =   6
      MaxRows         =   1
      SpreadDesigner  =   "frmListaPreciosMaq.frx":0D2B
   End
   Begin VB.CommandButton btnConsultaExistente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar y Filtrar Precios"
      CausesValidation=   0   'False
      Height          =   900
      Left            =   11325
      Picture         =   "frmListaPreciosMaq.frx":12D8
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1125
      Width           =   1335
   End
   Begin VB.TextBox txtEstiloAgregar 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   900
      TabIndex        =   2
      Top             =   1500
      Width           =   915
   End
   Begin VB.ComboBox cboProcesos 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   900
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   1050
      Width           =   4575
   End
   Begin VB.Line Line6 
      X1              =   13200
      X2              =   13200
      Y1              =   825
      Y2              =   2175
   End
   Begin VB.Line Line5 
      X1              =   75
      X2              =   75
      Y1              =   825
      Y2              =   2175
   End
   Begin VB.Line Line4 
      BorderColor     =   &H00FFFFFF&
      X1              =   75
      X2              =   13200
      Y1              =   900
      Y2              =   900
   End
   Begin VB.Line Line3 
      X1              =   75
      X2              =   13200
      Y1              =   825
      Y2              =   825
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Precio :"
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
      Height          =   195
      Left            =   5775
      TabIndex        =   9
      Top             =   1575
      Width           =   900
   End
   Begin VB.Line Line2 
      X1              =   75
      X2              =   13200
      Y1              =   2175
      Y2              =   2175
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   75
      X2              =   13200
      Y1              =   2100
      Y2              =   2100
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
      Height          =   315
      Left            =   150
      TabIndex        =   4
      Top             =   1575
      Width           =   855
   End
   Begin VB.Label lblEstiloAgregar 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1875
      TabIndex        =   3
      Top             =   1575
      Width           =   3615
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso:"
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
      Height          =   315
      Left            =   150
      TabIndex        =   1
      Top             =   1125
      Width           =   1155
   End
End
Attribute VB_Name = "frmListaPreciosMaq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub llenaProcesos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "select * from procesosProd where tipo='S' order by cveproceso ", de.cn, adOpenKeyset, adLockReadOnly
    cboProcesos.Clear
   
    With cboProcesos
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                If Not IsNull(rs!proceso) Then .AddItem rs!proceso Else .AddItem " "
                .ItemData(.NewIndex) = rs!cveproceso
                rs.MoveNext
            Loop
            
            cboProcesos.ListIndex = 0
        End If
    End With
End Sub

Private Sub btnAgregaRen_Click()
If Trim(txtEstiloAgregar) = "" Or Trim(txtPrecio) = "" Then
    MsgBox "El estilo y el precio son obligatorios ", vbInformation, "CCalzado"
    Exit Sub
End If
If CDbl(txtPrecio) = 0 Then
    MsgBox "El precio no es valido ", vbInformation, "CCalzado"
    Exit Sub
End If

'valida que no haya sido agregada
Dim ret
'ret = -1
ret = sprDet.SearchCol(1, 0, sprDet.MaxRows, Trim(txtEstiloAgregar), SearchFlagsNone)

' Move cell with search text into upper left, if found
If ret <> -1 Then
  sprDet.ShowCell 1, ret, PositionUpperLeft
    MsgBox "El estilo ya fue agregado", vbInformation, "CCalzado"
    Exit Sub
    
End If




'valida que el estilo no este ya en la lista de precios
Dim rsValida As ADODB.Recordset
Set rsValida = New ADODB.Recordset
rsValida.Open "Select * from listapreciosmaq where cveestilo= " & txtEstiloAgregar & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " ", de.cn, adOpenKeyset, adLockReadOnly
If rsValida.RecordCount > 0 Then
    Dim respMod
   respMod = MsgBox("La Lista de precios ya tiene ese estilo y proceso asignados desea Modificarlo?", vbYesNo, "CCalzado")
   If respMod = vbYes Then
       de.cn.Execute "update listapreciosmaq set precio= " & CCur(txtPrecio) & ",usuariomod=" & varUsuario & ", fechamod='" & FechaYHoraServidor & "' where cveestilo= " & txtEstiloAgregar & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & ""
   
    Else
        txtEstiloAgregar.Text = ""
        lblEstiloAgregar = ""
        txtPrecio = ""
        btnConsultaExistente_Click
        Exit Sub
   
   End If
Else
    de.cn.Execute "insert into listapreciosmaq values(" & Trim(txtEstiloAgregar) & "," & cboProcesos.ItemData(cboProcesos.ListIndex) & "," & CCur(txtPrecio) & ", " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101')"
End If






sprDet.MaxRows = sprDet.MaxRows + 1
sprDet.Row = sprDet.MaxRows
sprDet.Col = 1
sprDet.Text = Trim(txtEstiloAgregar)
sprDet.Col = 2
sprDet.Text = lblEstiloAgregar
sprDet.Col = 3
sprDet.Text = cboProcesos.ItemData(cboProcesos.ListIndex)
sprDet.Col = 4
sprDet.Text = cboProcesos.Text
sprDet.Col = 5
sprDet.Text = Format(txtPrecio, "###,##0.00")

txtEstiloAgregar = ""
lblEstiloAgregar = ""
btnConsultaExistente_Click
sprDet.Enabled = True
txtEstiloAgregar.SetFocus



End Sub

Private Sub btnConsultaExistente_Click()
Dim fil
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
sprDet.Enabled = True
If Trim(txtEstiloAgregar) = "" Then
    fil = ""
Else
    fil = " and lp.cveestilo= " & txtEstiloAgregar & " "
End If
rs.Open "Select lp.cveEstilo,e.estilo,lp.cveproceso,p.proceso,lp.precio from listapreciosmaq lp " & _
"inner join estilos e on e.cveestilo=lp.cveestilo inner join procesosprod p on p.cveproceso=lp.cveproceso " & _
" where lp.cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " " & fil & " order by e.estilo", de.cn, adOpenKeyset, adLockReadOnly

Dim i
sprDet.MaxRows = 0
sprDet.MaxRows = rs.RecordCount
For i = 1 To rs.RecordCount
    sprDet.Row = i
    sprDet.Col = 1
    sprDet.Text = rs!cveestilo
    sprDet.Col = 2
    sprDet.Text = rs!Estilo
    sprDet.Col = 3
    sprDet.Text = rs!cveproceso
    sprDet.Col = 4
    sprDet.Text = rs!proceso
    sprDet.Col = 5
    sprDet.TypeHAlign = TypeHAlignRight
    sprDet.Text = Format(rs!Precio, "###,###.00")
    rs.MoveNext
Next i

End Sub

Private Sub btnGuardar_Click()
On Error GoTo errores
Dim resp
resp = MsgBox("Esta seguro?", vbYesNo, "CCalzado")
Dim i, varcveEstilo, varCveProceso, varPrecio
Dim rsBus As ADODB.Recordset
Set rsBus = New ADODB.Recordset
If resp = vbYes Then
de.cn.BeginTrans
    For i = 1 To sprDet.MaxRows
        sprDet.Row = i
        sprDet.Col = 1
        varcveEstilo = sprDet.Text
        sprDet.Col = 3
        varCveProceso = sprDet.Text
        sprDet.Col = 5
        varPrecio = CCur(sprDet.Text)
        
        'primero lo busco para ver si es modificacion o insersion
         
        rsBus.Open "Select * from listapreciosmaq where cveestilo= " & varcveEstilo & " and cveproceso=" & varCveProceso & "", de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
        'actualiza
            de.cn.Execute "update listapreciosmaq set precio= " & varPrecio & " where cveestilo= " & varcveEstilo & " and cveproceso=" & varCveProceso & ""
        
        Else
            de.cn.Execute "insert into listapreciosmaq values(" & varcveEstilo & "," & varCveProceso & "," & varPrecio & ")"
        End If
         rsBus.Close
    Next i
de.cn.CommitTrans
MsgBox "Actualizado correctamente", vbInformation, "CCalzado"

End If
Exit Sub
errores:
de.cn.RollbackTrans
MsgBox Err.Description, vbCritical, "CCalzado"


End Sub

Private Sub btnSalir_Click()
Unload Me
End Sub

Private Sub cboProcesos_Click()
txtEstiloAgregar = ""
lblEstiloAgregar = ""
txtPrecio = ""
btnConsultaExistente_Click
End Sub

Private Sub Form_Load()
llenaProcesos
sprDet.MaxRows = 0
cboProcesos.ListIndex = 0
btnConsultaExistente_Click

End Sub



Private Sub sprDet_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
If Col = 6 Then
Dim resp
Dim varEstilo, varProceso
sprDet.Row = Row
sprDet.Col = 1
varEstilo = sprDet.Text
sprDet.Col = 3
varProceso = sprDet.Text

resp = MsgBox("Esta seguro de eliminar el precio?", vbYesNo, "CCalzado")
If resp = vbYes Then
    de.cn.Execute "delete from listapreciosmaq where cveestilo=" & varEstilo & " and cveproceso= " & varProceso & ""
    
    btnConsultaExistente_Click
End If
    
End If
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
sprDet.Row = Row
sprDet.Col = 1
txtEstiloAgregar.Text = sprDet.Text
sprDet.Col = 2
lblEstiloAgregar = sprDet.Text
sprDet.Col = 5
txtPrecio = Format(sprDet.Text, "###,##0.00")
sprDet.DeleteRows Row, 1
sprDet.MaxRows = sprDet.MaxRows - 1
sprDet.Enabled = False
txtPrecio.SetFocus

End Sub

Private Sub txtEstiloAgregar_Change()
    lblEstiloAgregar = ""
    
End Sub

Private Sub txtEstiloAgregar_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEstiloAgregar) = "" Then
            varAyudaCatalogo = "Estilos"
            frmAyudaCatalogos.Show 1
            txtEstiloAgregar = varcveAyuda
        End If

        txtEstiloAgregar_Validate True
        If Trim(txtEstiloAgregar) <> "" Then txtPrecio.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstiloAgregar_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtEstiloAgregar) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estilos where cveestilo = " & Val(txtEstiloAgregar), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstiloAgregar = rs!cveestilo
        lblEstiloAgregar = rs!Estilo
    Else
        MsgBox "No existe estilo con la clave indicada", vbCritical, "Mensaje"
        txtEstiloAgregar = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPrecio_GotFocus()
SeleccionaTexto txtPrecio
End Sub

Private Sub txtPrecio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtPrecio, KeyAscii
End Sub
