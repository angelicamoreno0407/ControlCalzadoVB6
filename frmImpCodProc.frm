VERSION 5.00
Begin VB.Form frmImpCodProc 
   BackColor       =   &H00BF6624&
   Caption         =   "Imprimir Codigos de Procesos"
   ClientHeight    =   3810
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6795
   LinkTopic       =   "Form1"
   ScaleHeight     =   3810
   ScaleWidth      =   6795
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir código para fichas técnicas"
      Height          =   465
      Left            =   2400
      TabIndex        =   6
      Top             =   2775
      Width           =   2160
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      ForeColor       =   &H8000000E&
      Height          =   2265
      Left            =   75
      TabIndex        =   0
      Top             =   75
      Width           =   6615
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
         Left            =   525
         TabIndex        =   3
         Top             =   480
         Width           =   5850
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
         Left            =   540
         TabIndex        =   2
         Top             =   1110
         Width           =   5850
      End
      Begin VB.CommandButton btnImprimir 
         Caption         =   "Imprimir"
         Height          =   465
         Left            =   2790
         TabIndex        =   1
         Top             =   1695
         Width           =   1260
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
         Left            =   75
         TabIndex        =   5
         Top             =   150
         Width           =   1155
      End
      Begin VB.Label lblEtiqBandas 
         BackStyle       =   0  'Transparent
         Caption         =   "Bandas:"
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
         Left            =   75
         TabIndex        =   4
         Top             =   825
         Width           =   1155
      End
   End
End
Attribute VB_Name = "frmImpCodProc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
    On Error GoTo error
    
    If Trim(cboProcesos.Text) = "" Then MsgBox "Indique el proceso.", vbCritical, "Mensaje": cboProcesos.SetFocus: Exit Sub
    
    If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
        arCodProc.DataControl1.Source = "select * from vwprocesosybandas order by cveproceso"
    Else
        If cboBandas.ItemData(cboBandas.ListIndex) = 0 Then
            arCodProc.DataControl1.Source = "select * from vwprocesosybandas where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " order by cveproceso"
        Else
            arCodProc.DataControl1.Source = "select * from vwprocesosybandas where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod= " & cboBandas.ItemData(cboBandas.ListIndex) & " order by cveproceso "
        End If
    End If
    arCodProc.DataControl1.ConnectionString = de.cn.ConnectionString
    arCodProc.Show
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Command1_Click()
    arFichaTecnica.Show
End Sub

Private Sub Form_Load()
    On Error GoTo error
    LimpiaObjetos
    llenaProcesos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Private Sub LimpiaObjetos()
    cboProcesos.Clear
    cboBandas.Clear
End Sub

Private Sub llenaProcesos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "select * from procesosProd order by cveproceso ", de.cn, adOpenKeyset, adLockReadOnly
    cboProcesos.Clear
   
    With cboProcesos
            .AddItem "TODOS"
            .ItemData(.NewIndex) = 0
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

Private Sub cboProcesos_Click()
    On Error GoTo error
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Dim Dpto
    rsBus.Open "Select * from procesosprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", de.cn, adOpenKeyset, adLockReadOnly
    If rsBus.RecordCount = 0 Then
    Dpto = 0
    Else
    Dpto = rsBus!cveDepartamento
    End If
    lblDepartamento = cboProcesos.Text
    Set rsBus = New ADODB.Recordset

    rsBus.Open "select * from bandasProd where cvedepartamento= " & Dpto & " order by cvebandaprod ", de.cn, adOpenKeyset, adLockReadOnly
    cboBandas.Clear
   
    With cboBandas
        If rsBus.RecordCount > 0 Then
            .AddItem "TODOS"
            .ItemData(.NewIndex) = 0
            rsBus.MoveFirst
            Do While Not rsBus.EOF
                If Not IsNull(rsBus!banda) Then .AddItem rsBus!banda Else .AddItem " "
                .ItemData(.NewIndex) = rsBus!cveBandaProd
                rsBus.MoveNext
            Loop
            cboBandas.ListIndex = 0
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


