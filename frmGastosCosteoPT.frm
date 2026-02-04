VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmGastosCosteoPT 
   BackColor       =   &H00BF6624&
   Caption         =   "Gastos para costeo de PT"
   ClientHeight    =   4635
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   13755
   LinkTopic       =   "Form1"
   ScaleHeight     =   4635
   ScaleWidth      =   13755
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2970
      MaskColor       =   &H80000013&
      Picture         =   "frmGastosCosteoPT.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   3375
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   675
      Picture         =   "frmGastosCosteoPT.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   3375
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmGastosCosteoPT.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   3375
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2205
      MaskColor       =   &H80000013&
      Picture         =   "frmGastosCosteoPT.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   3375
      Width           =   760
   End
   Begin VB.TextBox txtTipoDeGasto 
      Height          =   320
      Left            =   1575
      TabIndex        =   16
      Top             =   1800
      Width           =   540
   End
   Begin VB.TextBox txtImporte 
      Height          =   320
      Left            =   1455
      TabIndex        =   14
      Top             =   2700
      Width           =   1140
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2925
      MaskColor       =   &H8000000D&
      Picture         =   "frmGastosCosteoPT.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmGastosCosteoPT.frx":2BF2
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmGastosCosteoPT.frx":34BC
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmGastosCosteoPT.frx":3D86
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmGastosCosteoPT.frx":4650
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmGastosCosteoPT.frx":4AAD
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmGastosCosteoPT.frx":5098
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmGastosCosteoPT.frx":55B3
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtClave 
      Height          =   320
      Left            =   885
      TabIndex        =   1
      Top             =   1380
      Width           =   840
   End
   Begin VB.TextBox txtConcepto 
      Height          =   320
      Left            =   1455
      TabIndex        =   0
      Top             =   2280
      Width           =   3600
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2955
      Left            =   5250
      TabIndex        =   2
      Top             =   1140
      Width           =   8370
      _Version        =   524288
      _ExtentX        =   14764
      _ExtentY        =   5212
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
      MaxCols         =   5
      MaxRows         =   1
      SpreadDesigner  =   "frmGastosCosteoPT.frx":5A3C
   End
   Begin VB.Label lblTipoDeGasto 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2190
      TabIndex        =   17
      Top             =   1875
      Width           =   2865
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Importe:"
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
      Left            =   225
      TabIndex        =   15
      Top             =   2760
      Width           =   975
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "NUEVO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   2055
      TabIndex        =   6
      Top             =   1380
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de gasto:"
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
      Left            =   225
      TabIndex        =   5
      Top             =   1860
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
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
      Left            =   225
      TabIndex        =   4
      Top             =   1425
      Width           =   585
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Concepto:"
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
      Left            =   225
      TabIndex        =   3
      Top             =   2340
      Width           =   975
   End
End
Attribute VB_Name = "frmGastosCosteoPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvegasto as clave, t.cveTipoGasto , t.TipoGasto , Concepto, Importe " & _
    "from GastosCosteoPT  c " & _
    "inner join TiposdeGastos t on  c.TipodeGasto = t.cveTipoGasto  where cveGasto = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        
        txtClave.Text = rs!clave
        txtTipoDeGasto.Text = rs!cvetipogasto
        lblTipoDeGasto = rs!tipogasto
        txtConcepto.Text = rs!concepto
        txtImporte.Text = rs!importe
        
        rsNavega.Requery
        If rsNavega.RecordCount > 0 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
End Sub

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    If varFiltraGrid Then If Trim(txtConcepto) <> "" Then varFiltro = "where concepto like'%" & Trim(txtConcepto) & "%'"
    rs.Open "select cveGasto as clave, t.cveTipoGasto, t.TipoGasto, g.Concepto, g.Importe " & _
    "from Gastoscosteopt g " & _
    "inner join  TiposdeGastos t on g.TipodeGasto = t.cvetipogasto " & varFiltro & " order by concepto", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!clave
                .Col = 2: .Text = rs!cvetipogasto
                .Col = 3: .Text = rs!tipogasto
                .Col = 4: .Text = rs!concepto
                .Col = 5: .Text = Format(rs!importe, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub LimpiaObjetos()
    txtTipoDeGasto.Text = ""
    lblTipoDeGasto = ""
    txtConcepto = ""
    txtImporte = ""
    lblIndica.Caption = "NUEVO"
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error
    
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtClave) = 0 Then MsgBox "La clave cero es reservada para el sistema, no se permite eliminarla. Proceso cancelado": Exit Sub
    
    Dim varResp As Integer
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    rsBuscar.Open "Select * from GastosCosteoPT where cveGasto = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rsBuscar.Close
    
    
    de.cn.Execute "delete GastosCosteoPT where cveGasto = " & Val(Trim(txtClave))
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

    'varAyudaCatalogo = "GastosCosteoPT"
    'varcveAyuda = ""
    'frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    'If varcveAyuda = "" Then Exit Sub
    'txtClave = varcveAyuda
    varAyudaCatalogo = "GastosCosteoPT"
    varcveAyuda = ""
    varProductoAyuda = 0
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    'If varProductoAyuda = "" Then Exit Sub
    txtClave = varcveAyuda
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    Dim varTrans As Boolean
    'Dim varClaveCap As Double
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varTrans = False

    If Trim(txtTipoDeGasto.Text) = "" Then MsgBox "Debe seleccionar el tipo de gasto", vbExclamation, "Mensaje": txtTipoDeGasto.SetFocus: Exit Sub
    If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    If Trim(txtImporte) = "" Then MsgBox "Indique el importe", vbCritical, "Mensaje": txtImporte.SetFocus: Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rsBuscar.Open "select cveGasto as clave, TipodeGasto, Concepto  as descripcion from GastosCosteoPT  where upper(concepto) = '" & UCase(Trim(txtConcepto)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rsBuscar.Close
        
        rsBuscar.Open "select isnull(max(cveGasto), 0) + 1 as claveNueva from  GastosCosteoPT ", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert  GastosCosteoPT  values (" & rsBuscar!clavenueva & ", " & Val(txtTipoDeGasto) & ", '" & Trim(txtConcepto) & "', " & Val(txtImporte) & " , " & varUsuario & ", '" & FechaYHoraServidor & "', '', '20010101')"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro ALMACENADO con éxito", vbInformation, "Mensaje"
    Else    ' SI ES MODIFICAR
        'If Val(txtClave) = 0 Then MsgBox "No se permite modificar la clave 0. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
       
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rsBuscar.Open "select cveGasto as clave, TipodeGasto, Concepto  as descripcion from GastosCosteoPT where cveGasto <> " & Val(txtClave) & " and concepto = '" & Trim(txtConcepto) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 Then
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        
        ' SI NO SE ESTÁ USANDO EL REGISTRO, PERMITIR LA MODIFICACIÓN
        de.cn.Execute "update GastosCosteoPT  set tipodegasto = " & Val(txtTipoDeGasto) & ", concepto = '" & txtConcepto & "',  importe = " & Val(txtImporte) & ", usuariomod = '" & varUsuario & "', fechamod = '" & FechaYHoraServidor & "' where cvegasto = " & Trim(txtClave)
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro MODIFICADO con éxito", vbInformation, "Mensaje"
    End If
    
    rsNavega.Requery
    rsNavega.MoveLast
    
    btnNuevo_Click
    LlenaGrid
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
  
    With arGastosCosteoPT
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select  t.cveTipoGasto, t.TipoGasto, Concepto, Importe " & _
            "from GastosCosteoPT  g " & _
            "inner join TiposdeGastos t on g.TipodeGasto = t.cveTipoGasto  " & _
            "order by t.tipogasto"

            .PageSettings.PaperSize = 1
            .PageSettings.LeftMargin = 400
            .PageSettings.RightMargin = 50
            .PageSettings.TopMargin = 800
            .PageSettings.BottomMargin = 200
            
            .lblFechaImp = FechaYHoraNormalServidor
    
            .Show
        End With
        Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    LlenaGrid
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error
    
    txtClave = ""
    LimpiaObjetos
    txtTipoDeGasto.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveFirst
        txtClave = rsNavega!clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnSiguiente_Click()
    On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveNext
        If rsNavega.EOF Then rsNavega.MoveLast
        txtClave = rsNavega!clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
    On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveLast
        txtClave = rsNavega!clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
     On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveGasto as clave from GastosCosteoPT order by cveGasto", de.cn, adOpenKeyset, adLockReadOnly
    
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub Form_Resize()
    On Error Resume Next
    sprDet.Height = Me.Height - 2000
    sprDet.Width = Me.Width - 5200
End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    With sprDet
        If .MaxRows > 0 Then
            .Row = Row
            .Col = 1
            txtClave = Val(.Text)
            rsNavega.Requery
            rsNavega.MoveFirst
            rsNavega.Find " clave = " & Val(.Text)
            txtClave_Validate True
            
            varLlenaGrid = False
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Change()
    LimpiaObjetos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    
    If KeyAscii = 13 Then
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "GastosCosteopt"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtClave = varcveAyuda
        End If
    txtClave_Validate True
    Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Validate(Cancel As Boolean)
    If Trim(txtClave) = "" Then Exit Sub
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Change()
    If varLlenaGrid Then LlenaGrid
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtImporte.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
End Sub

Private Sub txtImporte_KeyPress(KeyAscii As Integer)
     On Error GoTo error
    
    If KeyAscii = 13 Then
        btnGuardar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTipoDeGasto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtTipoDeGasto) = "" Then
            varAyudaCatalogo = "TipodeGastos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtTipoDeGasto = varcveAyuda
        End If
        
        txtTipoDeGasto_Validate True
        txtConcepto.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTipoDeGasto_Validate(Cancel As Boolean)
     On Error GoTo error
    
    If Trim(txtTipoDeGasto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveTipoGasto as clave, TipoGasto as descripcion from TiposdeGastos   where cveTipoGasto = " & Val(txtTipoDeGasto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtTipoDeGasto = rs!clave
        lblTipoDeGasto = rs!descripcion
        txtConcepto.SetFocus
    Else
        MsgBox "No existe gasto con esta clave", vbCritical, "Mensaje"
        txtTipoDeGasto = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
