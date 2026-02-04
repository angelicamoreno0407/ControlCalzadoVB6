VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAsigProdPlantilla 
   BackColor       =   &H8000000D&
   Caption         =   "Asignacion de productos a Plantillas"
   ClientHeight    =   7725
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form2"
   ScaleHeight     =   7725
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chktodos2 
      Caption         =   "Marcar Todos"
      Height          =   195
      Left            =   18600
      TabIndex        =   18
      Top             =   1650
      Width           =   1440
   End
   Begin VB.CheckBox chktodos 
      Caption         =   "Marcar Todos"
      Height          =   195
      Left            =   7950
      TabIndex        =   17
      Top             =   1725
      Width           =   1440
   End
   Begin VB.Frame Frame1 
      Caption         =   "Filtro:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   300
      TabIndex        =   12
      Top             =   1200
      Width           =   7590
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFFFFF&
         CausesValidation=   0   'False
         Height          =   330
         Left            =   1875
         Picture         =   "frmAsigProdPlantilla.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   375
         Width           =   495
      End
      Begin VB.TextBox txtEstilo 
         Height          =   390
         Left            =   900
         TabIndex        =   13
         Top             =   300
         Width           =   840
      End
      Begin VB.Label lblEstilo 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   3600
         TabIndex        =   15
         Top             =   300
         Width           =   3090
      End
      Begin VB.Label Label5 
         Caption         =   "Estilo:"
         Height          =   315
         Left            =   225
         TabIndex        =   14
         Top             =   375
         Width           =   540
      End
   End
   Begin VB.CommandButton cmdAct 
      Caption         =   "Actualizar"
      Height          =   270
      Left            =   7950
      TabIndex        =   10
      Top             =   1275
      Width           =   1365
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   9675
      MaskColor       =   &H80000013&
      Picture         =   "frmAsigProdPlantilla.frx":02D0
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3525
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Liberar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   9675
      Picture         =   "frmAsigProdPlantilla.frx":0B9A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4650
      Width           =   760
   End
   Begin FPSpreadADO.fpSpread spr1 
      Height          =   5265
      Left            =   300
      TabIndex        =   3
      Top             =   2325
      Width           =   9165
      _Version        =   524288
      _ExtentX        =   16166
      _ExtentY        =   9287
      _StockProps     =   64
      ColsFrozen      =   7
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
      SpreadDesigner  =   "frmAsigProdPlantilla.frx":1464
   End
   Begin VB.CommandButton btnBuscaProducto 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   330
      Left            =   1950
      Picture         =   "frmAsigProdPlantilla.frx":1AD9
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   375
      Width           =   495
   End
   Begin VB.TextBox txtClave 
      Alignment       =   2  'Center
      Height          =   320
      Left            =   975
      TabIndex        =   0
      Top             =   390
      Width           =   900
   End
   Begin VB.TextBox txtDescripcion 
      Height          =   315
      Left            =   1275
      Locked          =   -1  'True
      TabIndex        =   2
      Top             =   765
      Width           =   5415
   End
   Begin FPSpreadADO.fpSpread spr2 
      Height          =   5415
      Left            =   10650
      TabIndex        =   11
      Top             =   2175
      Width           =   9465
      _Version        =   524288
      _ExtentX        =   16695
      _ExtentY        =   9551
      _StockProps     =   64
      ColsFrozen      =   7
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
      SpreadDesigner  =   "frmAsigProdPlantilla.frx":1DA9
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Productos Asignados"
      Height          =   240
      Left            =   10650
      TabIndex        =   9
      Top             =   1950
      Width           =   9390
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Productos sin asignar"
      Height          =   240
      Left            =   300
      TabIndex        =   8
      Top             =   2100
      Width           =   9090
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Plantilla:"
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
      Left            =   165
      TabIndex        =   7
      Top             =   435
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripcion:"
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
      Left            =   150
      TabIndex        =   6
      Top             =   840
      Width           =   1110
   End
End
Attribute VB_Name = "frmAsigProdPlantilla"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnAnterior_Click()
Dim x
Dim prod
For x = 1 To spr2.MaxRows
    spr2.Row = x
    spr2.Col = 1
    prod = CInt(spr2.Text)
    spr2.Col = 10
    If spr2.Value = 1 Then
        'AQUI LA VALIDACION DE QUE NO ESTEN PRODUCTOS CON ESTA PLANTILLA A MEDIAS
        Dim RsValidaPlantilla As ADODB.Recordset
        Set RsValidaPlantilla = New ADODB.Recordset
        RsValidaPlantilla.Open "select * from vwLotesNoFinalizados where PRODUCTO= " & prod & "", de.cn, adOpenKeyset, adLockReadOnly
        If RsValidaPlantilla.RecordCount > 0 Then
            MsgBox "Existen " & RsValidaPlantilla.RecordCount & " Lotes sin finalizar en produccion del producto con CLAVE:  " & prod & ". No puede modificar la Plantilla ASIGNADA AL PRODUCTO", vbCritical, "Error"
        Else
            
            de.cn.Execute "delete plantillasproductos where cveproducto = " & prod & ""
        
        End If
        RsValidaPlantilla.Close

        
        
        
        
        
        
        
    End If
Next x
cmdAct_Click
muestradatosplan
End Sub

Private Sub btnBuscaProducto_Click()
On Error GoTo error

    varAyudaCatalogo = "Plantillas"

    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = 0 Then Exit Sub
    txtClave = varcveAyuda
    'muestradatosplan
     txtClave_Validate True
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
 
 Private Sub muestradatosplan()
 Dim rsasignacion As ADODB.Recordset
 Set rsasignacion = New ADODB.Recordset
 
chktodos2.Value = 0
 If Trim(txtClave) = "" Then Exit Sub
  rsasignacion.Open "select * from encplantilladeasignacionprocesosprod where cveplantilla= " & txtClave & " ", de.cn, adOpenKeyset, adLockReadOnly

    If rsasignacion.RecordCount > 0 Then
        txtClave = rsasignacion!cveplantilla
        txtDescripcion = rsasignacion!Descripcion
        Dim rsSA As ADODB.Recordset

        Dim rsAsig As ADODB.Recordset
        Set rsAsig = New ADODB.Recordset
        rsAsig.Open "select * from VWpRODUCTOS where CVEPRODUCTO  in (select cveproducto from PlantillasProductos where cveplantilla= " & txtClave & ") order by ESTILO,CORRIDA,COMBINACION", de.cn, adOpenKeyset, adLockReadOnly
        
        spr2.MaxRows = 0
        
        If rsAsig.RecordCount > 0 Then
            Dim x
            spr2.MaxRows = rsAsig.RecordCount
            For x = 1 To rsAsig.RecordCount
               
                spr2.Row = x
                spr2.Col = 1
                spr2.Text = Str(rsAsig!Cveproducto)
                spr2.Col = 2
                spr2.Text = (rsAsig!cveestilo)
                spr2.Col = 3
                spr2.Text = (rsAsig!Estilo)
                spr2.Col = 4
                spr2.Text = (rsAsig!cvecorrida)
                spr2.Col = 5
                spr2.Text = (rsAsig!Corrida)
                spr2.Col = 6
                spr2.Text = (rsAsig!cvecombinacion)
                spr2.Col = 7
                spr2.Text = (rsAsig!Combinacion)
                spr2.Col = 8
                spr2.Text = (rsAsig!marca)
                spr2.Col = 9
                spr2.Text = (rsAsig!cliente)
                rsAsig.MoveNext
                spr2.Col = 10
                spr2.Value = 0
            Next x
            
        
        End If

        spr1.SetFocus
        
    Else
        MsgBox "Plantilla no encontrada", vbCritical, "Error"
        txtClave = ""
        spr2.MaxRows = 0
        txtClave.SetFocus
        Exit Sub
    End If
 End Sub

Private Sub btnSiguiente_Click()
Dim x
Dim prod
For x = 1 To spr1.MaxRows
    spr1.Row = x
    spr1.Col = 1
    prod = CInt(spr1.Text)
    spr1.Col = 10
    If spr1.Value = 1 Then
        'AQUI LA VALIDACION DE QUE NO ESTEN PRODUCTOS CON ESTA PLANTILLA A MEDIAS
        Dim RsValidaPlantilla As ADODB.Recordset
        Set RsValidaPlantilla = New ADODB.Recordset
        RsValidaPlantilla.Open "select * from vwLotesNoFinalizados where PRODUCTO= " & prod & "", de.cn, adOpenKeyset, adLockReadOnly
        If RsValidaPlantilla.RecordCount > 0 Then
            MsgBox "Existen " & RsValidaPlantilla.RecordCount & " Lotes sin finalizar en produccion del producto con CLAVE:  " & prod & ". No puede modificar la Plantilla ASIGNADA AL PRODUCTO", vbCritical, "Error"
        Else
            
            de.cn.Execute "insert into plantillasproductos values ( " & prod & "," & txtClave & ",'" & varUsuario & "','" & FechaYHoraServidor & "','','" & FechaYHoraServidor & "')"
        
        End If
        RsValidaPlantilla.Close
        
        
        
    End If
Next x
txtEstilo = ""
lblEstilo = ""
cmdAct_Click
muestradatosplan
End Sub



Private Sub chktodos_Click()
If chktodos.Value = 0 Then
    For x = 1 To spr1.MaxRows
        spr1.Row = x
        spr1.Col = 10
        spr1.Value = 0
    Next x
Else
    For x = 1 To spr1.MaxRows
        spr1.Row = x
        spr1.Col = 10
        spr1.Value = 1
    Next x
End If
End Sub

Private Sub chktodos2_Click()
If chktodos2.Value = 0 Then
    For x = 1 To spr2.MaxRows
        spr2.Row = x
        spr2.Col = 10
        spr2.Value = 0
    Next x
Else
    For x = 1 To spr2.MaxRows
        spr2.Row = x
        spr2.Col = 10
        spr2.Value = 1
    Next x
End If
End Sub

Private Sub cmdAct_Click()
Dim rsSA As ADODB.Recordset
Set rsSA = New ADODB.Recordset
If Trim(txtEstilo) <> "" Then
    rsSA.Open "select * from VWPRODUCTOS where cveestilo=" & txtEstilo & " and CVEPRODUCTO not in (select cveproducto from PlantillasProductos) order by ESTILO,CORRIDA,COMBINACION", de.cn, adOpenKeyset, adLockReadOnly
Else
    rsSA.Open "select * from VWPRODUCTOS where CVEPRODUCTO not in (select cveproducto from PlantillasProductos) order by ESTILO,CORRIDA,COMBINACION", de.cn, adOpenKeyset, adLockReadOnly
End If
spr1.MaxRows = 0
spr2.MaxRows = 0
chktodos.Value = 0
chktodos2.Value = 0
If rsSA.RecordCount > 0 Then
    Dim x
    spr1.MaxRows = rsSA.RecordCount
    For x = 1 To rsSA.RecordCount
        spr1.Row = x
        spr1.Col = 1
        spr1.Text = Str(rsSA!Cveproducto)
        spr1.Col = 2
        spr1.Text = (rsSA!cveestilo)
        spr1.Col = 3
        spr1.Text = (rsSA!Estilo)
        spr1.Col = 4
        spr1.Text = (rsSA!cvecorrida)
        spr1.Col = 5
        spr1.Text = (rsSA!Corrida)
        spr1.Col = 6
        spr1.Text = (rsSA!cvecombinacion)
        spr1.Col = 7
        spr1.Text = (rsSA!Combinacion)
        spr1.Col = 8
        spr1.Text = (rsSA!marca)
        spr1.Col = 9
        spr1.Text = (rsSA!cliente)
        rsSA.MoveNext
    Next x
    

End If

muestradatosplan

End Sub

Private Sub Command1_Click()
varAyudaCatalogo = "Estilos"
varcveAyuda = ""
frmAyudaCatalogos.Show 1
txtEstilo = varcveAyuda
txtEstilo_Validate False
End Sub

Private Sub Form_Load()
Dim rsSA As ADODB.Recordset
Set rsSA = New ADODB.Recordset
rsSA.Open "select * from VWPRODUCTOS where CVEPRODUCTO not in (select cveproducto from PlantillasProductos) order by ESTILO,CORRIDA,COMBINACION", de.cn, adOpenKeyset, adLockReadOnly

spr1.MaxRows = 0
spr2.MaxRows = 0

If rsSA.RecordCount > 0 Then
    Dim x
    spr1.MaxRows = rsSA.RecordCount
    For x = 1 To rsSA.RecordCount
        spr1.Row = x
        spr1.Col = 1
        spr1.Text = Str(rsSA!Cveproducto)
        spr1.Col = 2
        spr1.Text = (rsSA!cveestilo)
        spr1.Col = 3
        spr1.Text = (rsSA!Estilo)
        spr1.Col = 4
        spr1.Text = (rsSA!cvecorrida)
        spr1.Col = 5
        spr1.Text = (rsSA!Corrida)
        spr1.Col = 6
        spr1.Text = (rsSA!cvecombinacion)
        spr1.Col = 7
        spr1.Text = (rsSA!Combinacion)
        spr1.Col = 8
        spr1.Text = (rsSA!marca)
        spr1.Col = 9
        spr1.Text = (rsSA!cliente)
        rsSA.MoveNext
    Next x
    

End If
End Sub

Private Sub txtClave_Change()
spr2.MaxRows = 0
chktodos.Value = 0
chktodos2.Value = 0
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtClave_Validate True
End If
End Sub

Private Sub txtClave_Validate(Cancel As Boolean)

If txtClave = "" Then
    MsgBox "Plantilla no valida", vbCritical, "Error"
    
    spr1.MaxRows = 0
    spr2.MaxRows = 0
    txtEstilo = ""
    lblEstilo = ""
    chktodos.Value = 0
    chktodos2.Value = 0
    Cancel = True
Else
    cmdAct_Click
    'muestradatosplan
End If

End Sub

Private Sub txtEstilo_Change()
'    lblEstilo = ""
'    spr1.MaxRows = 0
    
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
        lblEstilo = rs!Estilo
        cmdAct_Click
        muestradatosplan
        
    Else
        MsgBox "No existe estilo con la clave indicada.", vbCritical, "Mensaje"
        txtEstilo = ""
        spr1.MaxRows = 0
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

