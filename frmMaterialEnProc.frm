VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmMaterialEnProc 
   BackColor       =   &H8000000D&
   Caption         =   "Material en proceso externo"
   ClientHeight    =   7410
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   7410
   ScaleWidth      =   9600
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2265
      Left            =   300
      TabIndex        =   6
      Top             =   4500
      Width           =   9015
      _Version        =   524288
      _ExtentX        =   15901
      _ExtentY        =   3995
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
      MaxCols         =   5
      MaxRows         =   0
      SpreadDesigner  =   "frmMaterialEnProc.frx":0000
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Buscar"
      ForeColor       =   &H8000000E&
      Height          =   840
      Left            =   300
      TabIndex        =   2
      Top             =   75
      Width           =   9090
      Begin VB.CommandButton Command1 
         Caption         =   "Buscar"
         Height          =   390
         Left            =   7725
         TabIndex        =   4
         Top             =   300
         Width           =   1215
      End
      Begin VB.TextBox txtProv 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   150
         TabIndex        =   3
         Top             =   300
         Width           =   1665
      End
      Begin VB.Label lblProv 
         BackColor       =   &H8000000D&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   1950
         TabIndex        =   5
         Top             =   300
         Width           =   5640
      End
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H0080C0FF&
      Caption         =   "Enviar"
      Height          =   390
      Left            =   7950
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6900
      Width           =   1290
   End
   Begin FPSpreadADO.fpSpread sprProc 
      Height          =   3240
      Left            =   300
      TabIndex        =   0
      Top             =   1050
      Width           =   9015
      _Version        =   524288
      _ExtentX        =   15901
      _ExtentY        =   5715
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
      MaxCols         =   7
      MaxRows         =   0
      SpreadDesigner  =   "frmMaterialEnProc.frx":0568
   End
End
Attribute VB_Name = "frmMaterialEnProc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
    Dim i As Integer
    Dim rsProv As ADODB.Recordset
    Set rsProv = New ADODB.Recordset
    If Trim(txtProv.Text) = "" Then MsgBox "Ingrese un proveedor", vbCritical, "Mensaje": Exit Sub
    rsProv.Open "Select ek.foliokardexmp, ek.tipo, ek.proveedor, p.Proveedor as descr, c.concepto, isnull(ek.referencia, '--') as referencia, ek.total, ek.Salida from EncKardexMP ek inner join ConceptosMovMP c on ek.Concepto = c.cveConcepto inner join Proveedores p on ek.Proveedor = p.cveProveedor where salida = 0 and ek.Proveedor = " & txtProv.Text & "and c.efecto = 'S'", de.cn, adOpenStatic, adLockReadOnly
    If rsProv.RecordCount < 1 Then MsgBox "No hay salidas a proceso con el proveedor capturado", vbInformation: Exit Sub
    With sprProc
        .MaxRows = 0
        rsProv.MoveFirst
        Do While Not rsProv.EOF
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            .Col = 1
            .Text = rsProv!foliokardexmp
            .Col = 2
            .Text = rsProv!tipo
            .Col = 3
            .Text = rsProv!Proveedor
            .Col = 4
            .Text = rsProv!Descr
            .Col = 5
            .Text = rsProv!concepto
            .Col = 6
            .Text = rsProv!referencia
            .Col = 7
            .Text = rsProv!Total
            .Col = 8
            .Value = 0
            rsProv.MoveNext
        Loop
    End With
End Sub

Private Sub Command1_KeyPress(KeyAscii As Integer)
    ValidaSoloEntero KeyAscii
End Sub

Private Sub Command2_Click()
    Dim i As Integer, j
    j = 0
    If sprProc.MaxRows = 0 Then MsgBox "No hay datos mostrandose, por favor haga una busqueda", vbCritical, "Mensaje": Exit Sub
    For i = 1 To sprProc.MaxRows
        sprProc.Row = i
        sprProc.Col = 7
        If sprProc.Value = 1 Then j = j + 1: sprProc.Col = 1: frmEntradasDeMP.txtProceso = sprProc.Text
    Next i
        If j <> 1 Then MsgBox "Seleccion incorrecta, por favor seleccione un renglon", vbCritical, "Mensaje": frmEntradasDeMP.txtProceso = "":  Exit Sub
        Unload Me
End Sub

Private Sub sprProc_Click(ByVal Col As Long, ByVal Row As Long)
    Dim i As Integer
    With sprProc
        .Row = .ActiveRow
        .Col = .ActiveCol
        If .Col = 7 Then
            For i = 1 To sprProc.MaxRows
                .Row = i
                .Col = 7
                .Value = 0
            Next i
'            .Row = .ActiveRow
'            .Col = 7
'            .Value = 1
        End If
    End With
End Sub

Private Sub sprProc_DblClick(ByVal Col As Long, ByVal Row As Long)
    Dim rsDet As ADODB.Recordset
    Set rsDet = New ADODB.Recordset
    sprProc.Row = sprProc.ActiveRow
    sprProc.Col = 1
    rsDet.Open "Select dk.Renglon, m.Material, dk.PU, dk.Cantidad, dk.Importe from DetKardexMP dk inner join Materiales m on dk.Material = m.cveMaterial where foliokardexmp = " & sprProc.Text & "", de.cn, adOpenStatic, adLockReadOnly
    sprDet.MaxRows = 0
    rsDet.MoveFirst
    Do While Not rsDet.EOF
        sprDet.MaxRows = sprDet.MaxRows + 1
        sprDet.Row = sprDet.MaxRows
        sprDet.Col = 1
        sprDet.Text = rsDet!renglon
        sprDet.Col = 2
        sprDet.Text = rsDet!Material
        sprDet.Col = 3
        sprDet.Text = Val(rsDet!PU)
        sprDet.Col = 4
        sprDet.Text = Val(rsDet!Cantidad)
        sprDet.Col = 5
        sprDet.Text = rsDet!Importe
        rsDet.MoveNext
    Loop
End Sub

Private Sub txtProv_Change()
    lblProv.Caption = ""
    sprProc.MaxRows = 0
End Sub

Private Sub txtProv_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtProv) = "" Then
            varAyudaCatalogo = "Proveedores"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtProv = varcveAyuda
        End If
        
        txtProv_Validate True
        If Trim(txtProv) <> "" Then Command1.SetFocus
        Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtProv_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtProv) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from proveedores  where cveProveedor = " & Val(txtProv), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtProv = rs!cveProveedor
        lblProv = rs!Proveedor
        Command1.SetFocus
    Else
        MsgBox "No existe proveedor con esta clave", vbCritical, "Mensaje"
        txtProv = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub
