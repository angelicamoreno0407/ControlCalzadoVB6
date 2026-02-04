VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAvances 
   BackColor       =   &H00BF6624&
   Caption         =   "Avances"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtCveMaquilador 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   14160
      Locked          =   -1  'True
      TabIndex        =   26
      Top             =   4800
      Width           =   855
   End
   Begin VB.TextBox txtMaquiladora 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   15120
      Locked          =   -1  'True
      TabIndex        =   24
      Top             =   4800
      Width           =   4935
   End
   Begin VB.ComboBox cboProcesos 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   360
      Left            =   14160
      TabIndex        =   21
      Top             =   3090
      Width           =   5850
   End
   Begin VB.ComboBox cboBandas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   360
      Left            =   14175
      TabIndex        =   3
      Top             =   3915
      Width           =   5850
   End
   Begin VB.Timer TimDisplay 
      Interval        =   1000
      Left            =   12390
      Top             =   45
   End
   Begin VB.CommandButton btnECorte 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ent. Corte"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   18720
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   480
      Visible         =   0   'False
      Width           =   1545
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ent. Corte"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   18720
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   120
      Visible         =   0   'False
      Width           =   1545
   End
   Begin FPSpreadADO.fpSpread sprDatos 
      Height          =   5970
      Left            =   30
      TabIndex        =   4
      Top             =   2685
      Width           =   13905
      _Version        =   524288
      _ExtentX        =   24527
      _ExtentY        =   10530
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   9
      MaxRows         =   1
      SpreadDesigner  =   "frmAvances.frx":0000
   End
   Begin VB.TextBox txtCodigo 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   14295
      TabIndex        =   2
      Top             =   6840
      Width           =   5745
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Código o Lote:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   435
      Left            =   14280
      TabIndex        =   25
      Top             =   6480
      Width           =   5715
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Maquiladora:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   14160
      TabIndex        =   23
      Top             =   4440
      Width           =   1635
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   14160
      TabIndex        =   22
      Top             =   2760
      Width           =   1155
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Avances de producción"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   2415
      TabIndex        =   20
      Top             =   75
      Width           =   9315
   End
   Begin VB.Label lblTotPrs 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   390
      Left            =   17550
      TabIndex        =   19
      Top             =   8760
      Width           =   2295
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H0000FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Tot. Pares"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   17565
      TabIndex        =   18
      Top             =   8310
      Width           =   2280
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   480
      Left            =   375
      TabIndex        =   17
      Top             =   8775
      Width           =   13650
   End
   Begin VB.Label lblBanda 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "-"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   435
      Left            =   2985
      TabIndex        =   16
      Top             =   1560
      Width           =   7410
   End
   Begin VB.Label lblEtiqBandas 
      BackStyle       =   0  'Transparent
      Caption         =   "Bandas:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   14175
      TabIndex        =   15
      Top             =   3585
      Width           =   1155
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Departamento"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   465
      Left            =   3000
      TabIndex        =   14
      Top             =   645
      Width           =   7830
   End
   Begin VB.Label lblDepartamento 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "TODOS"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   18.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   420
      Left            =   2985
      TabIndex        =   13
      Top             =   1140
      Width           =   7410
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "De"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   3840
      TabIndex        =   12
      Top             =   2040
      Width           =   735
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Miercoles"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   21.75
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   60
      TabIndex        =   11
      Top             =   1965
      Width           =   2895
   End
   Begin VB.Label lblMonth 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Septiembre"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   4575
      TabIndex        =   10
      Top             =   2040
      Width           =   2415
   End
   Begin VB.Label lblYear 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "2005"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   7080
      TabIndex        =   9
      Top             =   2040
      Width           =   1215
   End
   Begin VB.Label lblNumber 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "31"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   21.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   3120
      TabIndex        =   8
      Top             =   2040
      Width           =   615
   End
   Begin VB.Label lblTime 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "12:25"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   39.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   810
      Left            =   15435
      TabIndex        =   7
      Top             =   870
      Width           =   2370
   End
   Begin VB.Label lblSeg 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "54"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   27.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   17880
      TabIndex        =   6
      Top             =   1110
      Width           =   735
   End
   Begin VB.Label lblHora 
      BackStyle       =   0  'Transparent
      Caption         =   "Label4"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   18720
      TabIndex        =   5
      Top             =   1410
      Width           =   495
   End
   Begin VB.Shape Shape2 
      Height          =   2775
      Left            =   14040
      Top             =   2760
      Width           =   6135
   End
   Begin VB.Shape Shape1 
      Height          =   2055
      Left            =   14040
      Top             =   480
      Width           =   6135
   End
End
Attribute VB_Name = "frmAvances"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hWnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" _
    (ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
    Const SND_ASYNC = &H1
    
Dim x As Variant
Dim varSonido As String



Private Sub cboProcesos_Click()
Dim rsBus As ADODB.Recordset
Set rsBus = New ADODB.Recordset
Dim Dpto
rsBus.Open "Select * from procesosprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", DE.cn, adOpenKeyset, adLockReadOnly
Dpto = rsBus!cveDepartamento
lblDepartamento = cboProcesos.Text
Set rsBus = New ADODB.Recordset
rsBus.Open "select * from bandasProd where cvedepartamento= " & Dpto & " order by cvebandaprod ", DE.cn, adOpenKeyset, adLockReadOnly
    cboBandas.Clear
   
    With cboBandas
        If rsBus.RecordCount > 0 Then
            rsBus.MoveFirst
            Do While Not rsBus.EOF
                If Not IsNull(rsBus!banda) Then .AddItem rsBus!banda Else .AddItem " "
                .ItemData(.NewIndex) = rsBus!cveBandaProd
                rsBus.MoveNext
            Loop
            cboBandas.ListIndex = 0
        End If
    End With

End Sub

Private Sub Command1_Click()
    x = sndPlaySound(varSonido, SND_ASYNC)
End Sub


Private Sub UbicaBanda(varBanda As Integer)
    Dim i As Integer
    
    With cboBandas
        For i = 0 To .ListCount - 1
            If .ItemData(i) = varBanda Then
               .ListIndex = i
               Exit For
            End If
        Next i
    End With
    
    lblBanda.Caption = cboBandas.Text
End Sub
Private Sub UbicaProceso(varBanda As Integer)
    Dim i As Integer
    
    With cboProcesos
        For i = 0 To .ListCount - 1
            If .ItemData(i) = varBanda Then
               .ListIndex = i
               Exit For
            End If
        Next i
    End With
    
    lblDepartamento.Caption = cboProcesos.Text
End Sub
'Private Sub limpiaObjetos()
'    lblIndica.Caption = ""
'    lblIndica.ForeColor = &HFF&
'    txtCodigo.Text = ""
'    SumaPares
'    txtCodigo.SetFocus
'End Sub

Private Sub SumaPares()
    Dim varPares As Double
    Dim r As Double
    
    lblTotPrs = "0"
    With sprDatos
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: varPares = varPares + Val(Format(.Text, "#0"))
            Next
            
            lblTotPrs = Format(varPares, "#,##0")
        End If
    End With
End Sub

Private Sub MuestraDatos()
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Dim r As Double
    
    
   rsBus.Open "Select * from vwavancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and fechaavance='" & FechaServidor & "' order by lote", DE.cn, adOpenKeyset, adLockPessimistic
    
    If rsBus.RecordCount > 0 Then
        rsBus.MoveFirst
        With sprDatos
            r = 1
            .MaxRows = rsBus.RecordCount
            Do While Not rsBus.EOF
                .Row = r
                .Col = 1: .Text = rsBus!Programa
                .Col = 2: .Text = rsBus!lote
                .Col = 3: .Text = rsBus!totprsren
                .Col = 4: .Text = rsBus!estilo
                .Col = 5: .Text = Val(rsBus!corrida)
                .Col = 6: .Text = rsBus!combinacion
                .Col = 7: .Text = rsBus!cveProceso
                .Col = 8: .Text = Format(rsBus!horaavance, "HH:mm:ss")
                
                r = r + 1
                rsBus.MoveNext
            Loop
        End With
    Else
        lblIndica = "No hay datos para mostrar"
        sprDatos.MaxRows = 0
        lblIndica.ForeColor = vbRed
        txtCodigo = ""
        'txtCodigo.SetFocus
    End If
    
    SumaPares
    sprDatos.Action = 2:
    'txtCodigo.SetFocus
End Sub




Private Sub cboBandas_Click()
Dim rsBus As ADODB.Recordset
Set rsBus = New ADODB.Recordset
Dim Dpto
rsBus.Open "Select * from bandasprod where cveBandaProd=" & cboBandas.ItemData(cboBandas.ListIndex) & "", DE.cn, adOpenKeyset, adLockReadOnly
lblBanda = cboBandas.Text
Dpto = rsBus!cveMaquilador

Set rsBus = New ADODB.Recordset
rsBus.Open "select * from Maquiladoras where cveMaquilador= " & Dpto & "  ", DE.cn, adOpenKeyset, adLockReadOnly
txtMaquiladora = ""
txtMaquiladora = rsBus!Maquilador
txtCveMaquilador = ""
txtCveMaquilador = rsBus!cveMaquilador

    
    MuestraDatos
    'txtCodigo.SetFocus
End Sub

Private Sub cboBandas_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub



Private Sub Form_Load()
    On Error GoTo error
    DE.cn.Open
    LimpiaObjetos
    llenaProcesos
    
   ' LlenaBandas ""
    
    varSonido = App.Path & "\noenc2.wav"
    Exit Sub
    
error:
    lblIndica = Err.Description
    lblIndica.ForeColor = vbRed: txtCodigo = "" ': txtCodigo.SetFocus
End Sub
Private Sub LimpiaObjetos()
lblTotPrs = "0"
cboProcesos.Clear
cboBandas.Clear
txtMaquiladora = ""
txtCveMaquilador = ""
sprDatos.MaxRows = 0
lblDepartamento = ""
lblBanda = ""
    lblIndica.Caption = ""
    lblIndica.ForeColor = &HFF&
    txtCodigo.Text = ""
    SumaPares
End Sub

Private Sub llenaProcesos()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select * from procesosProd order by cveproceso ", DE.cn, adOpenKeyset, adLockReadOnly
    cboProcesos.Clear
   
    With cboProcesos
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                If Not IsNull(rs!proceso) Then .AddItem rs!proceso Else .AddItem " "
                .ItemData(.NewIndex) = rs!cveProceso
                rs.MoveNext
            Loop
            cboProcesos.ListIndex = 0
        End If
    End With

End Sub



Private Sub sprDatos_Click(ByVal Col As Long, ByVal Row As Long)
    Dim varEstilo, varComb, varLote, varProg As Integer
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    On Error GoTo error
    
        If Col = 9 Then
            With sprDatos
            
            
                .Row = Row
                
                .Col = 1: varProg = Val(.Text)
                .Col = 2: varLote = Val(.Text)
                .Col = 4: varEstilo = Val(.Text)
                .Col = 6: varComb = Val(.Text)
            End With
                'tengo que verificar antes de borrar que no exista un proceso posterior que dependa del proceso actual
            'si no primero tendra que borrar los procesos posteriores
            Dim rscheca As ADODB.Recordset
            Set rscheca = New ADODB.Recordset
            rscheca.Open "select * from asignacionprocesosprod where cveprocesoanterior=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", DE.cn, adOpenKeyset, adLockPessimistic
            'ahora busca que existan en avancesprod
            Dim x
            Dim rsbusAvan As ADODB.Recordset
            
            For x = 1 To rscheca.RecordCount
                Set rsbusAvan = New ADODB.Recordset
                rsbusAvan.Open "select AvancesProd.*,procesosprod.proceso from AvancesProd inner join procesosprod on avancesprod.cveproceso=procesosprod.cveproceso where avancesprod.cveproceso=" & rscheca!cveProceso & " and  avancesprod.lote = " & varLote & " order by avancesprod.horaavance desc ", DE.cn, adOpenKeyset, adLockPessimistic
                If rsbusAvan.RecordCount > 0 Then 'quiere decir que si hay un registro posterior
                    MsgBox "Lote registrado en " & rsbusAvan!proceso & ". NO SE PUEDE BORRAR", vbCritical, "Control Calzado"
                    txtCodigo.SetFocus
                    Exit Sub
                End If
            
            Next x
        
                
             DE.cn.Execute "delete from avancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and lote = " & varLote
            lblIndica = "Lote eliminado con éxito"
            lblIndica.ForeColor = vbBlack
        End If
        
        MuestraDatos
    
    Exit Sub
    
error:
    lblIndica = Err.Description
    lblIndica.ForeColor = vbRed: txtCodigo = "": txtCodigo.SetFocus
End Sub

Private Sub timDisplay_Timer()
    Dim Today As Variant
    
    Today = Now
    lblDay.Caption = Format(Today, "dddd")
    lblMonth.Caption = Format(Today, "mmmm")
    lblYear.Caption = Format(Today, "yyyy")
    lblNumber.Caption = Format(Today, "d")
    
    lblTime.Caption = Format(Today, "h:mm ampm")
    lblSeg.Caption = Format(Today, "ss")
    lblHora.Caption = Format(Today, "ampm")
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        txtCodigo_Validate True
    End If
End Sub

Private Sub txtCodigo_Validate(Cancel As Boolean)
    Dim proceso As Integer, banda As Integer
    On Error GoTo error
    If Trim(txtCodigo) = "" Then Exit Sub
    If Len(txtCodigo) = 8 Then  'si el tamaño es de 8 quiere decir que es proceso y banda
        proceso = CInt(Left(txtCodigo, 4))
        banda = CInt(Right(txtCodigo, 4))
        UbicaProceso proceso
        UbicaBanda banda
        'Me falta mostrar los lotes que sean de ese proceso con esa banda
        txtCodigo = ""
        MuestraDatos
        lblIndica = ""
        txtCodigo.SetFocus
        Exit Sub
    
    End If
    
 'valído la estructura del codigo de barras
    If Len(txtCodigo) <> 7 Then
        lblIndica = "Estructura de lote invalida"
        x = sndPlaySound(varSonido, SND_ASYNC)
        lblIndica.ForeColor = vbRed
        txtCodigo = ""
        Exit Sub
    End If
   'aqui va todo el show
   proceso = cboProcesos.ItemData(cboProcesos.ListIndex)
    banda = cboBandas.ItemData(cboBandas.ListIndex)
   Dim rsbusLote As ADODB.Recordset
   Set rsbusLote = New ADODB.Recordset
   rsbusLote.Open "select * from avancesprod where lote=" & txtCodigo.Text & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " ", DE.cn, adOpenKeyset, adLockPessimistic
   If rsbusLote.RecordCount > 0 Then
        MuestraDatos
        lblIndica = "Lote ya registrado en " & cboProcesos.Text & " el dia " & rsbusLote!fechaavance & " "
        txtCodigo = ""
        
        Exit Sub
   Else
        'voy a buscar en la tabla asignacion de procesos cual es el proceso anterior para
        '1. verifico si tiene registro en el proceso anterior si si registro el avance
        '2. si no le indico que primero tiene que registra el proceso anterior
        
        'Primero busco el lote para saber a que producto pertenece
        Dim rsLote As ADODB.Recordset
        Set rsLote = New ADODB.Recordset
        rsLote.Open "Select * from vwLotesproductos where lote=" & txtCodigo & "", DE.cn, adOpenKeyset, adLockPessimistic
        If rsLote.RecordCount > 0 Then
            Dim rsbusAsigProceso As ADODB.Recordset
            Set rsbusAsigProceso = New ADODB.Recordset
            'busco el proceso para ese producto con el maquilador seleccionado en la banda
            'rsbusAsigProceso.Open "select * from asignacionprocesosprod where cveMaquilador = " & txtCveMaquilador & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", de.cn, adOpenKeyset, adLockPessimistic
            'aqui lo abri para cualquier maquilador
            rsbusAsigProceso.Open "select * from asignacionprocesosprod where  cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", DE.cn, adOpenKeyset, adLockPessimistic
            If rsbusAsigProceso.RecordCount = 0 Then ' si no encontro entonces lo busca con el producto 0 que es el general para todos
                rsbusAsigProceso.Close
                'igual aqui abierto para cualquier maquilador
                'rsbusAsigProceso.Open "select * from asignacionprocesosprod where cveMaquilador = " & txtCveMaquilador & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=0 ", de.cn, adOpenKeyset, adLockPessimistic
                rsbusAsigProceso.Open "select * from asignacionprocesosprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=0 ", DE.cn, adOpenKeyset, adLockPessimistic
            
            End If
            
            If rsbusAsigProceso.RecordCount > 0 Then  ' SI SI ENTONCES VERIFICA QUE EL PROCESO ANTERIOR TENGA REGISTRO EN TABLA DE AVANCES
                
                If rsbusAsigProceso!cveProcesoAnterior = 0 Then 'no tiene ninguna dependencia y entonces guarda
                    'guardo en avances
                    DE.cn.Execute "insert into avancesprod values (" & txtCodigo.Text & "," & proceso & "," & banda & ",'" & FechaServidor & "','" & FechaYHoraServidor & "')"
                    lblIndica.ForeColor = vbBlack
                    txtCodigo = ""
                    MuestraDatos
                    lblIndica = "Lote registrado correctamente"
                    'txtCodigo.SetFocus
                    Exit Sub

                    
                Else 'busca la dependencia para ver si hay registro en avances
                        Dim rsAvanceAnterior As ADODB.Recordset
                        Set rsAvanceAnterior = New ADODB.Recordset
                        
                        rsAvanceAnterior.Open "select * from avancesprod where lote=" & txtCodigo.Text & " and cveproceso=" & rsbusAsigProceso!cveProcesoAnterior & " ", DE.cn, adOpenKeyset, adLockPessimistic
                        If rsAvanceAnterior.RecordCount > 0 Then 'si tiene registro y  procedemos a la insercion del avance
                                 'primero tengo que checar que la banda corresponda
                                Dim rsProcActual As ADODB.Recordset
                                Set rsProcActual = New ADODB.Recordset
                                rsProcActual.Open "select * from procesosprod where cveproceso= " & proceso & "", DE.cn, adOpenKeyset, adLockPessimistic
                                
                                Dim rsProcAnterior As ADODB.Recordset
                                Set rsProcAnterior = New ADODB.Recordset
                                rsProcAnterior.Open "select * from procesosprod where cveproceso=" & rsbusAsigProceso!cveProcesoAnterior & " ", DE.cn, adOpenKeyset, adLockPessimistic
                                If rsProcActual!tipo = "S" And rsProcActual!cveDepartamento = rsProcAnterior!cveDepartamento And rsProcAnterior!tipo = "E" Then
                                       If rsAvanceAnterior!cveBandaProd <> banda Then
                                            MuestraDatos
                                            lblIndica = "La banda no corresponde al proceso anterior "
                                            txtCodigo = ""
                                            txtCodigo.SetFocus
                                            Exit Sub
                                       
                                       End If
                                End If
                                'aqui tengo que checar que la fecha del proceso anterior sea menor a la fecha actual para posterior inventario
                                    Dim fechayhoraactualX
                                    fechayhoraactualX = FechaYHoraNormalServidor
                                    If CDate(rsAvanceAnterior!horaavance) > CDate(fechayhoraactualX) Then
                                        lblIndica = "LA FECHA Y HORA NO CORRESPONDEN "
                                            txtCodigo = ""
                                            txtCodigo.SetFocus
                                            Exit Sub
                                       
                                    End If
                                    
                                'por fin guarda el avance
                                DE.cn.Execute "insert into avancesprod values (" & txtCodigo.Text & "," & proceso & "," & banda & ",'" & FechaServidor & "','" & FechaYHoraServidor & "')"
                                
                                lblIndica.ForeColor = vbBlack
                                txtCodigo = ""
                                MuestraDatos
                                lblIndica = "Lote registrado correctamente"
                                'txtCodigo.SetFocus
                                Exit Sub

                                
                                
                        
                        Else
                                MuestraDatos
                                'checo quien es el anterior para mostrarlo
                                Dim rsProcAnt As ADODB.Recordset
                                Set rsProcAnt = New ADODB.Recordset
                                rsProcAnt.Open "select * from procesosprod where cveproceso= " & rsbusAsigProceso!cveProcesoAnterior & "", DE.cn, adOpenKeyset, adLockPessimistic
                                
                                lblIndica = "NO TIENE REGISTRO EN EL PROCESO ANTERIOR " & rsProcAnt!proceso & " "
                                txtCodigo = ""
                                'txtCodigo.SetFocus
                                Exit Sub
                        
                        End If
                End If
                    
            Else
                MuestraDatos
                lblIndica = "Este producto no tiene procesos asignados. NO SE PUDO REALIZAR REGISTRO "
                txtCodigo = ""
                'txtCodigo.SetFocus
                Exit Sub
            
            End If
            
        Else
            MuestraDatos
            lblIndica = "Lote No encontrado en Lotificacion. NO SE REGISTRO EN AVANCE "
            txtCodigo = ""
            'txtCodigo.SetFocus
            Exit Sub
        End If
        
            
            
    End If
   
             
             
             
             
    

    Exit Sub

error:

    lblIndica = Err.Description
    lblIndica.ForeColor = vbRed: txtCodigo = "": txtCodigo.SetFocus
End Sub


