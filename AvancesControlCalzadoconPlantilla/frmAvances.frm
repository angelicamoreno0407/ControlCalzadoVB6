VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAvances 
   BackColor       =   &H00BF6624&
   Caption         =   "Avances    Ver. 11oct2023 (Plantillas)"
   ClientHeight    =   9345
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   19755
   LinkTopic       =   "Form1"
   ScaleHeight     =   9345
   ScaleWidth      =   19755
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command4 
      Caption         =   "Cambia Usuario Activo"
      Height          =   240
      Left            =   14775
      TabIndex        =   31
      Top             =   1800
      Width           =   4740
   End
   Begin VB.CommandButton Command3 
      Caption         =   "Consultar Inventario"
      Height          =   390
      Left            =   150
      TabIndex        =   29
      Top             =   750
      Width           =   1740
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Consultar Avances"
      Height          =   390
      Left            =   150
      TabIndex        =   28
      Top             =   225
      Width           =   1740
   End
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
      Height          =   360
      Left            =   14910
      Locked          =   -1  'True
      TabIndex        =   3
      Top             =   4875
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
      Height          =   360
      Left            =   15870
      Locked          =   -1  'True
      TabIndex        =   25
      Top             =   4875
      Width           =   3660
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
      Left            =   14910
      TabIndex        =   1
      Top             =   3165
      Width           =   4575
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
      Left            =   14925
      TabIndex        =   2
      Top             =   3990
      Width           =   4575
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
      Left            =   18045
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   5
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
      Left            =   18045
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   120
      Visible         =   0   'False
      Width           =   1545
   End
   Begin FPSpreadADO.fpSpread sprDatos 
      Height          =   5820
      Left            =   30
      TabIndex        =   6
      Top             =   2835
      Width           =   14580
      _Version        =   524288
      _ExtentX        =   25717
      _ExtentY        =   10266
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
      MaxCols         =   10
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
      Height          =   480
      Left            =   16155
      TabIndex        =   0
      Top             =   6840
      Width           =   3165
   End
   Begin VB.Label lblUsuario 
      Alignment       =   2  'Center
      Caption         =   "Label8"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   390
      Left            =   14775
      TabIndex        =   30
      Top             =   2025
      Width           =   4740
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "CONSULTA DE FICHA TECNICA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   1035
      Left            =   14850
      TabIndex        =   27
      Top             =   5475
      Visible         =   0   'False
      Width           =   4740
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
      Left            =   16155
      TabIndex        =   26
      Top             =   6480
      Width           =   3165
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
      Left            =   14910
      TabIndex        =   24
      Top             =   4515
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
      Left            =   14910
      TabIndex        =   23
      Top             =   2835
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
      TabIndex        =   22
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
      Left            =   16875
      TabIndex        =   21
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
      Left            =   16890
      TabIndex        =   20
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
      TabIndex        =   19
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
      TabIndex        =   18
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
      Left            =   14925
      TabIndex        =   17
      Top             =   3660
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
      TabIndex        =   16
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
      TabIndex        =   15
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
      TabIndex        =   14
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
      TabIndex        =   13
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
      TabIndex        =   12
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
      TabIndex        =   11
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
      TabIndex        =   10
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
      Left            =   15510
      TabIndex        =   9
      Top             =   645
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
      Left            =   17955
      TabIndex        =   8
      Top             =   885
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
      Left            =   18795
      TabIndex        =   7
      Top             =   1185
      Width           =   495
   End
   Begin VB.Shape Shape2 
      BorderColor     =   &H00FFFFFF&
      Height          =   2625
      Left            =   14775
      Top             =   2760
      Width           =   4860
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00FFFFFF&
      Height          =   1230
      Left            =   15300
      Top             =   450
      Width           =   4260
   End
End
Attribute VB_Name = "frmAvances"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long

Private Declare Function sndPlaySound Lib "winmm.dll" Alias "sndPlaySoundA" _
    (ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
    Const SND_ASYNC = &H1
    
Dim x As Variant
Dim varSonido As String

Public Sub EjecutarArchivos(ruta As String)
Dim ejecutarShell As Variant
On Error GoTo error
ejecutarShell = Shell("rundll32.exe url.dll,FileProtocolHandler " & (ruta), 1)
Exit Sub
error: MsgBox Err.Description, vbExclamation, "Error al procesar la información"
End Sub


Private Sub cboProcesos_Click()
    On Error GoTo error
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Dim Dpto
    rsBus.Open "Select * from procesosprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", DE.cn, adOpenKeyset, adLockReadOnly
    Dpto = rsBus!cvedepartamento
    lblDepartamento = cboProcesos.Text
    Set rsBus = New ADODB.Recordset
    rsBus.Open "select * from vwUsuariosprocesosbandas where cveproceso= " & cboProcesos.ItemData(cboProcesos.ListIndex) & " and isnull(suspendido,0)<> 1 and cveUsuario= " & varUsuario & " order by cvebanda ", DE.cn, adOpenKeyset, adLockReadOnly
    cboBandas.Clear
   
    With cboBandas
        If rsBus.RecordCount > 0 Then
            rsBus.MoveFirst
            Do While Not rsBus.EOF
                If Not IsNull(rsBus!banda) Then .AddItem rsBus!banda Else .AddItem " "
                .ItemData(.NewIndex) = rsBus!cveBanda
                rsBus.MoveNext
            Loop
            cboBandas.ListIndex = 0
        End If
    End With
    
    'sprDatos.MaxRows = 0
    'txtCodigo.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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
    
    
    rsBus.Open "Select distinct programa, lote, totprsren, estilo, corrida, combinacion, cveproceso, horaavance, clientec as cliente from vwavancesprodri where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and fechaavance='" & FechaServidor & "' order by horaavance, lote", DE.cn, adOpenKeyset, adLockReadOnly
    
    If rsBus.RecordCount > 0 Then
        rsBus.MoveFirst
        With sprDatos
            r = 1
            .MaxRows = rsBus.RecordCount
            Do While Not rsBus.EOF
                .Row = r
                .Col = 1: .Text = rsBus!Programa
                .Col = 2: .Text = rsBus!lote
                .Col = 3: .Text = Str(rsBus!totprsren)
                .Col = 4: .Text = rsBus!Estilo
                .Col = 5: .Text = rsBus!Corrida
                .Col = 6: .Text = rsBus!Combinacion
                .Col = 7: .Text = rsBus!cveproceso
                .Col = 8: .Text = Format(rsBus!HoraAvance, "HH:mm:ss")
                .Col = 9: .Text = rsBus!cliente
                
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
    'sprDatos.Action = 2:
    'txtCodigo.SetFocus
End Sub

Private Sub cboBandas_Click()
    On Error GoTo error
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Dim Dpto
    rsBus.Open "Select * from bandasprod where cveBandaProd=" & cboBandas.ItemData(cboBandas.ListIndex) & "", DE.cn, adOpenKeyset, adLockReadOnly
    lblBanda = cboBandas.Text
    Dpto = rsBus!cveMaquilador
    
    Set rsBus = New ADODB.Recordset
    rsBus.Open "select * from Maquiladoras where cveMaquilador= " & Dpto & "  ", DE.cn, adOpenKeyset, adLockReadOnly
    txtMaquiladora = ""
    txtMaquiladora = rsBus!maquilador
    txtCveMaquilador = ""
    txtCveMaquilador = rsBus!cveMaquilador

    MuestraDatos
    txtCodigo.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cboBandas_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Command2_Click()
frmConsultaAvances.Show
End Sub

Private Sub Command3_Click()
frmConsultaAvancesInventario.Show
End Sub

Private Sub Command4_Click()

        varProceso = "CAMBIA USUARIO"
        varAutorizado = ""
            frmContraseña.Show 1

        If varAutorizado <> "AUTORIZADO" Then
            MsgBox "Usuario no autorizado para este proceso.", vbCritical, "Mensaje"
            txtCodigo.SetFocus
            Exit Sub
        End If
        lblUsuario = UCase(varNombreUsuario)
        limpiaObjetos
        llenaProcesos
        txtCodigo.SetFocus
        
End Sub

Private Sub Form_Load()
    On Error GoTo errores
    DE.cn.CommandTimeout = 0
    limpiaObjetos
    llenaProcesos
    lblUsuario = UCase(varNombreUsuario)
   ' LlenaBandas ""
    
    varSonido = App.Path & "\noenc2.wav"
    Exit Sub
errores:
MsgBox Err.Description
lblIndica = Err.Description
lblIndica.ForeColor = vbRed: txtCodigo = "" ': txtCodigo.SetFocus
End



    
    
    
    
    
    
    
    
   
    
End Sub

Private Sub limpiaObjetos()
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
    rs.Open "select distinct proceso,cveproceso from vwusuariosprocesosbandas where cveusuario=" & varUsuario & " order by cveproceso ", DE.cn, adOpenKeyset, adLockReadOnly
    cboProcesos.Clear
   
    With cboProcesos
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                If Not IsNull(rs!proceso) Then .AddItem rs!proceso Else .AddItem " "
                .ItemData(.NewIndex) = rs!cveproceso
                rs.MoveNext
            Loop
            'cboProcesos.ListIndex = 0
        End If
    End With

End Sub

Private Sub Form_Terminate()
Dim cnLicencia As ADODB.Connection
    Set cnLicencia = New ADODB.Connection
    cnLicencia.ConnectionString = CnNube
    'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=mssql-124753-0.cloudclusters.net,17954;Database=Licencias;UID=Infoserv;PWD=Sa180570*;"
    
    cnLicencia.Open
  
cnLicencia.Execute "update estatuslicencias set conexionesactivas=CONEXIONESACTIVAS-1 where cvesistema=1 and cveempresa=" & varEmpresaNube & " and conexionesactivas>0"
DE.cn.Execute "UPDATE SESIONESABIERTAS SET SALIDA='" & FechaYHoraServidor & "' WHERE SESION= '" & Sesion & "' AND USUARIO= " & varUsuario & ""
cnLicencia.Close

End
End Sub


Private Sub sprDatos_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    Dim varEstilo, varComb, varLote, varProg As Integer
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    If Col = 10 Then ' borrar el renglón
    
        varProceso = "ELIMINA AVANCE"
        varAutorizado = ""
            frmContraseña.Show 1

        If varAutorizado <> "AUTORIZADO" Then
            MsgBox "Usuario no autorizado para este proceso.", vbCritical, "Mensaje"
            Exit Sub
        End If
        With sprDatos
            .Row = Row
            
            .Col = 1: varProg = Val(.Text)
            .Col = 2: varLote = Val(.Text)
            .Col = 4: varEstilo = Val(.Text)
            .Col = 6: varComb = Val(.Text)
        End With
        
        
        '''''''''
        
        
        Dim rsLote As ADODB.Recordset
        Set rsLote = New ADODB.Recordset
        
        'primero voy a checar que no exista en la tabla de pagos a maquilas
        rsLote.Open "Select lote from PagosMaquilas where lote=" & varLote & " AND cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cveBandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & "", DE.cn, adOpenKeyset, adLockReadOnly
        If rsLote.RecordCount > 0 Then
            MsgBox " El Lote ya cuenta con un registro de pago a maquila. No puede ser borrado", vbCritical, "CCalzado"
            Exit Sub
        
        End If
        rsLote.Close
        
        rsLote.Open "Select * from vwLotesproductos where lote=" & varLote & "", DE.cn, adOpenKeyset, adLockReadOnly
        If rsLote.RecordCount > 0 Then
            Dim rscheca As ADODB.Recordset
            Set rscheca = New ADODB.Recordset
            'busco el proceso para ese producto con el maquilador seleccionado en la banda
            'rsbusAsigProceso.Open "select * from asignacionprocesosprod where cveMaquilador = " & txtCveMaquilador & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", de.cn, adOpenKeyset, adLockReadOnly
            'aqui lo abri para cualquier maquilador
            'CHECO SI TIENE PLANTILLA ASIGNADA EL PRODUCTO O USA LA GENERAL
            Dim RSPlantillaAsig As ADODB.Recordset
            Set RSPlantillaAsig = New ADODB.Recordset
            RSPlantillaAsig.Open "Select * from plantillasproductos where  cveProducto=" & rsLote!producto & " ", DE.cn, adOpenKeyset, adLockReadOnly
            'si si quiere decir que si tiene su propia plantilla
            If RSPlantillaAsig.RecordCount > 0 Then
                'rsbusAsigProceso.Open "select * from vwasignacionprocesosprodnew where  cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", DE.cn, adOpenKeyset, adLockReadOnly
                rscheca.Open "select * from vwasignacionprocesosprodnew where cveprocesoanterior=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "AND cveProducto=" & rsLote!producto & " ", DE.cn, adOpenKeyset, adLockReadOnly
            Else 'si no tiene plantilla asignada toma la general
            
                'rsbusAsigProceso.Open " select * from DetPlantilladeAsignacionProcesosProd det inner join EncPlantilladeAsignacionProcesosProd enc on enc.cvePlantilla=det.cvePlantilla where enc.general=1 and det.cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " ", DE.cn, adOpenKeyset, adLockReadOnly
                rscheca.Open "select * from DetPlantilladeAsignacionProcesosProd  det inner join EncPlantilladeAsignacionProcesosProd enc on enc.cvePlantilla=det.cvePlantilla where enc.general=1 and det.cveprocesoanterior=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", DE.cn, adOpenKeyset, adLockReadOnly
            End If
            RSPlantillaAsig.Close
        End If
        
        
        ''''''''
        
        
        
        
        
        
        
        
        
        'tengo que verificar antes de borrar que no exista un proceso posterior que dependa del proceso actual
        'si no primero tendra que borrar los procesos posteriores
        'Dim rscheca As ADODB.Recordset
        'Set rscheca = New ADODB.Recordset
        'rscheca.Open "select * from asignacionprocesosprod where cveprocesoanterior=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", DE.cn, adOpenKeyset, adLockReadOnly
        'ahora busca que existan en avancesprod
        Dim x
        Dim rsbusAvan As ADODB.Recordset
        
        For x = 1 To rscheca.RecordCount
            Set rsbusAvan = New ADODB.Recordset
            rsbusAvan.Open "select AvancesProd.*,procesosprod.proceso from AvancesProd inner join procesosprod on avancesprod.cveproceso=procesosprod.cveproceso where avancesprod.cveproceso=" & rscheca!cveproceso & " and  avancesprod.lote = " & varLote & " order by avancesprod.horaavance desc ", DE.cn, adOpenKeyset, adLockReadOnly
            If rsbusAvan.RecordCount > 0 Then 'quiere decir que si hay un registro posterior
                MsgBox "Lote registrado en " & rsbusAvan!proceso & ". NO SE PUEDE BORRAR", vbCritical, "Control Calzado"
                txtCodigo.SetFocus
                Exit Sub
            End If
        
        Next x
    
        DE.cn.Execute "delete from avancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and lote = " & varLote
        lblIndica = "Lote eliminado con éxito"
        lblIndica.ForeColor = vbBlack
        
        txtCodigo.SetFocus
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
    On Error GoTo error
    If KeyAscii = 13 Then
        txtCodigo_Validate True
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCodigo_Validate(Cancel As Boolean)
    Dim proceso As Integer, banda As Integer
    Dim rsCon As ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    On Error GoTo error
    
    If Trim(txtCodigo) = "" Then Exit Sub
    If Trim(txtCodigo.Text) = "1234CONSULTAFTECNICA" Then Label7.Visible = True: txtCodigo.Text = "": Exit Sub
    If Len(txtCodigo) = 8 Then  'si el tamaño es de 8 quiere decir que es proceso y banda
        Label7.Visible = False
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
    If Label7.Visible = True Then
        rsCon.Open "Select p.RutaFichaTecnica as ruta from Lotes l inner join DetPedidos dp on l.Pedido = dp.Pedido and l.renpedido = dp.renglon inner join productos p on dp.Producto = p.cveProducto where l.lote = " & txtCodigo.Text, DE.cn, adOpenStatic, adLockReadOnly
        If rsCon.RecordCount = 0 Then MsgBox "Lote incorrecto", vbCritical: Exit Sub
        If rsCon!ruta = "" Then MsgBox "La ficha técnica no ha sido creada o no existe la ruta", vbExclamation: txtCodigo.Text = "": Exit Sub
        EjecutarArchivos (rsCon!ruta)
        txtCodigo = ""
        Exit Sub
    End If
    'aqui va todo el show
    proceso = cboProcesos.ItemData(cboProcesos.ListIndex)
    banda = cboBandas.ItemData(cboBandas.ListIndex)
    Dim rsbusLote As ADODB.Recordset
    Set rsbusLote = New ADODB.Recordset
    rsbusLote.Open "select * from avancesprod where lote=" & txtCodigo.Text & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " ", DE.cn, adOpenKeyset, adLockReadOnly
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
        
        rsLote.Open "Select * from vwLotesproductos where lote=" & txtCodigo & "", DE.cn, adOpenKeyset, adLockReadOnly
        If rsLote.RecordCount > 0 Then
            'agruegue este codigo para verificar si es una maquila completa, si es asi entonces la maquila debe coincidir con el lote
            If rsLote!sinavances = 1 Then
                If rsLote!cveMaquilador <> CInt(txtCveMaquilador) Then
                    lblIndica.ForeColor = vbRed
                    lblIndica = "El maquilador no corresponde con El lote de Maquila completa. Seleccione una BANDA valida!!"
                    txtCodigo = ""
                    txtCodigo.SetFocus
                    Exit Sub
                End If
            End If
            Dim rsbusAsigProceso As ADODB.Recordset
            Set rsbusAsigProceso = New ADODB.Recordset
            'busco el proceso para ese producto con el maquilador seleccionado en la banda
            'rsbusAsigProceso.Open "select * from asignacionprocesosprod where cveMaquilador = " & txtCveMaquilador & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", de.cn, adOpenKeyset, adLockReadOnly
            'aqui lo abri para cualquier maquilador
            'CHECO SI TIENE PLANTILLA ASIGNADA EL PRODUCTO O USA LA GENERAL
            Dim RSPlantillaAsig As ADODB.Recordset
            Set RSPlantillaAsig = New ADODB.Recordset
            RSPlantillaAsig.Open "Select * from plantillasproductos where  cveProducto=" & rsLote!producto & " ", DE.cn, adOpenKeyset, adLockReadOnly
            'si si quiere decir que si tiene su propia plantilla
            If RSPlantillaAsig.RecordCount > 0 Then
                rsbusAsigProceso.Open "select * from vwasignacionprocesosprodnew where  cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", DE.cn, adOpenKeyset, adLockReadOnly
            Else 'si no tiene plantilla asignada toma la general
            
                rsbusAsigProceso.Open " select * from DetPlantilladeAsignacionProcesosProd det inner join EncPlantilladeAsignacionProcesosProd enc on enc.cvePlantilla=det.cvePlantilla where enc.general=1 and det.cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " ", DE.cn, adOpenKeyset, adLockReadOnly
            End If
            RSPlantillaAsig.Close
            
            If rsbusAsigProceso.RecordCount > 0 Then  ' SI SI ENTONCES VERIFICA QUE EL PROCESO ANTERIOR TENGA REGISTRO EN TABLA DE AVANCES
                If rsbusAsigProceso!cveProcesoAnterior = 0 Then 'no tiene ninguna dependencia y entonces guarda
                    'guardo en avances
                    DE.cn.Execute "insert into avancesprod values (" & txtCodigo.Text & "," & proceso & "," & banda & ",'" & FechaServidor & "','" & FechaYHoraServidor & "'," & varUsuario & ")"
                    lblIndica.ForeColor = vbBlack
                    txtCodigo = ""
                    MuestraDatos
                    lblIndica = "Lote registrado correctamente"
                    'txtCodigo.SetFocus
                    Exit Sub
                Else 'busca la dependencia para ver si hay registro en avances
                    Dim rsAvanceAnterior As ADODB.Recordset
                    Set rsAvanceAnterior = New ADODB.Recordset
                    
                    rsAvanceAnterior.Open "select * from avancesprod where lote=" & txtCodigo.Text & " and cveproceso=" & rsbusAsigProceso!cveProcesoAnterior & " ", DE.cn, adOpenKeyset, adLockReadOnly
                    If rsAvanceAnterior.RecordCount > 0 Then 'si tiene registro y  procedemos a la insercion del avance
                         'primero tengo que checar que la banda corresponda
                        Dim rsProcActual As ADODB.Recordset
                        Set rsProcActual = New ADODB.Recordset
                        rsProcActual.Open "select * from procesosprod where cveproceso= " & proceso & "", DE.cn, adOpenKeyset, adLockReadOnly
                        
                        Dim rsProcAnterior As ADODB.Recordset
                        Set rsProcAnterior = New ADODB.Recordset
                        rsProcAnterior.Open "select * from procesosprod where cveproceso=" & rsbusAsigProceso!cveProcesoAnterior & " ", DE.cn, adOpenKeyset, adLockReadOnly
                        If rsProcActual!tipo = "S" And rsProcActual!cvedepartamento = rsProcAnterior!cvedepartamento And rsProcAnterior!tipo = "E" Then
                            If rsAvanceAnterior!CVEBANDAPROD <> banda Then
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
                        
                        If CDate(rsAvanceAnterior!HoraAvance) > CDate(fechayhoraactualX) Then
                            lblIndica = "LA FECHA Y HORA NO CORRESPONDEN "
                            txtCodigo = ""
                            txtCodigo.SetFocus
                            Exit Sub
                        End If
                            
                        'por fin guarda el avance
                        DE.cn.Execute "insert into avancesprod values (" & txtCodigo.Text & "," & proceso & "," & banda & ",'" & FechaServidor & "','" & FechaYHoraServidor & "'," & varUsuario & ")"
                        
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
                        rsProcAnt.Open "select * from procesosprod where cveproceso= " & rsbusAsigProceso!cveProcesoAnterior & "", DE.cn, adOpenKeyset, adLockReadOnly
                        
                        lblIndica = "NO TIENE REGISTRO EN EL PROCESO ANTERIOR " & rsProcAnt!proceso & " "
                        txtCodigo = ""
                        'txtCodigo.SetFocus
                        Exit Sub
                    End If
                End If
            Else
                MuestraDatos
                lblIndica = "El proceso no corresponde a la plantilla del producto. NO SE PUDO REALIZAR REGISTRO "
                txtCodigo = ""
                'txtCodigo.SetFocus
                Exit Sub
            End If
        Else
            MuestraDatos
            lblIndica = "Lote no encontrado en lotificacion o con estatus de cancelado. NO SE REGISTRO EN AVANCE "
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


