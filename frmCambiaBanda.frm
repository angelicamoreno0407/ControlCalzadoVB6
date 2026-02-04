VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCambiaBanda 
   BackColor       =   &H00BF6624&
   Caption         =   "Cambiar Banda de Avance"
   ClientHeight    =   7410
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16800
   LinkTopic       =   "Form1"
   ScaleHeight     =   7410
   ScaleWidth      =   16800
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdAplica 
      Caption         =   "Aplicar Cambio de Banda"
      Height          =   540
      Left            =   14175
      TabIndex        =   7
      Top             =   1425
      Width           =   2490
   End
   Begin VB.ComboBox cboBandasNew 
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
      Left            =   9225
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   750
      Width           =   6225
   End
   Begin FPSpreadADO.fpSpread spr 
      Height          =   3165
      Left            =   150
      TabIndex        =   4
      Top             =   1425
      Width           =   13965
      _Version        =   524288
      _ExtentX        =   24633
      _ExtentY        =   5583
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
      SpreadDesigner  =   "frmCambiaBanda.frx":0000
   End
   Begin VB.ComboBox cboBandas 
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
      Left            =   2850
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   750
      Width           =   6225
   End
   Begin VB.TextBox txtLote 
      Height          =   300
      Left            =   150
      TabIndex        =   0
      Top             =   750
      Width           =   2415
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Banda Nueva:"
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
      Left            =   9300
      TabIndex        =   6
      Top             =   450
      Width           =   2130
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Lote:"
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
      Left            =   225
      TabIndex        =   3
      Top             =   450
      Width           =   1155
   End
   Begin VB.Label lblEtiqBandas 
      BackStyle       =   0  'Transparent
      Caption         =   "Bandas Actual:"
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
      Left            =   2925
      TabIndex        =   2
      Top             =   450
      Width           =   2130
   End
End
Attribute VB_Name = "frmCambiaBanda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cboBandas_Click()
Dim rsBA As ADODB.Recordset
Set rsBA = New ADODB.Recordset
cboBandasNew.Clear
rsBA.Open "select cvebandaprod, banda from BandasProd where cvedepartamento = (select cvedepartamento from BandasProd where cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & ")", de.cn, adOpenKeyset, adLockReadOnly
If rsBA.RecordCount > 0 Then
    With cboBandasNew
    rsBA.MoveFirst
    Do While Not rsBA.EOF
        If Not IsNull(rsBA!BANDA) Then .AddItem rsBA!BANDA Else .AddItem " "
        .ItemData(.NewIndex) = rsBA!CVEBANDAPROD
        rsBA.MoveNext
    Loop
    End With
    
    cboBandasNew.ListIndex = 0
End If
rsBA.Close
'ahora llena el spread con la banda indicada para verificar que existe
spr.MaxRows = 0
rsBA.Open "select lote,cveproceso,proceso, cvebandaprod,banda from vwAvancesProd where cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and lote=" & txtLote & ""
Dim x
spr.MaxRows = rsBA.RecordCount
For x = 1 To rsBA.RecordCount
    spr.Row = x
    spr.Col = 1
    spr.Text = rsBA!LOTE
    spr.Col = 2
    spr.Text = rsBA!cveproceso
    spr.Col = 3
    spr.Text = rsBA!proceso
    spr.Col = 4
    spr.Text = rsBA!CVEBANDAPROD
    spr.Col = 5
    spr.Text = rsBA!BANDA
    rsBA.MoveNext
Next x
End Sub

Private Sub cmdAplica_Click()
'llevar un registro del cambio
On Error GoTo errores:
  Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!cambiabanda <> 1 Then
            MsgBox "Usuario sin permisos para cambiar banda. Proceso cancelado", vbCritical, "Mensaje"
            Exit Sub
        End If
       
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        
        Exit Sub
    End If
    rs.Close
    Dim Resp
    Dim x
    Dim l, p, b
    Resp = MsgBox("Esta Seguro de continuar con el cambio de banda??", vbYesNo, "CCalzado")
    If Resp = vbYes Then
        de.cn.BeginTrans
        For x = 1 To spr.MaxRows
           spr.Row = x
           spr.Col = 1
           l = spr.Text
           spr.Col = 2
           p = spr.Text
           spr.Col = 4
           b = spr.Text
           de.cn.Execute "update avancesprod set cvebandaprod=" & cboBandasNew.ItemData(cboBandasNew.ListIndex) & " where lote=" & l & " and cveproceso= " & p & ""
           de.cn.Execute "insert into cambiobandas values(" & l & "," & p & "," & b & "," & cboBandasNew.ItemData(cboBandasNew.ListIndex) & ",'" & FechaYHoraServidor & "') "
        
        Next x
        de.cn.CommitTrans
        MsgBox "Banda actualizada correctamente ", vbInformation, "CCalzado"
        spr.MaxRows = 0
        cboBandas.Clear
        cboBandasNew.Clear
        txtLote.SetFocus
    End If
    Exit Sub
errores:
MsgBox Err.Description, vbCritical, "Error"
 de.cn.RollbackTrans
End Sub

Private Sub txtLote_Change()
spr.MaxRows = 0
cboBandas.Clear
cboBandasNew.Clear

End Sub

Private Sub txtLote_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtLote_Validate False
End Sub

Private Sub txtLote_Validate(Cancel As Boolean)
Dim rsBA As ADODB.Recordset
Set rsBA = New ADODB.Recordset
If IsNumeric(txLOTE) = False Then
    MsgBox "Lote no valido"
    Cancel = True
    txtLote = ""
    cboBandas.Clear
    cboBandasNew.Clear
    Exit Sub
End If

cboBandas.Clear
rsBA.Open "select distinct cvebandaprod,banda from vwAvancesProd where cveproceso<900 and lote=" & txtLote & "", de.cn, adOpenKeyset, adLockReadOnly
If rsBA.RecordCount > 0 Then
    With cboBandas
    rsBA.MoveFirst
    Do While Not rsBA.EOF
        If Not IsNull(rsBA!BANDA) Then .AddItem rsBA!BANDA Else .AddItem " "
        .ItemData(.NewIndex) = rsBA!CVEBANDAPROD
        rsBA.MoveNext
    Loop
    End With
    
    'cboBandas.ListIndex = 0
Else
    MsgBox "Lote no encontrado", vbInformation, "Verifique"
    Exit Sub
End If
rsBA.Close
cboBandas.SetFocus
cboBandasNew.Clear

End Sub
