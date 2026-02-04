VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaAvancesOriginal 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta Avances"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Filtrar"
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
      Height          =   1065
      Left            =   150
      TabIndex        =   27
      Top             =   1275
      Width           =   7215
      Begin VB.CommandButton Command2 
         Caption         =   "Buscar"
         Height          =   345
         Left            =   525
         TabIndex        =   36
         Top             =   675
         Width           =   2490
      End
      Begin VB.TextBox txtLote 
         Height          =   375
         Left            =   4530
         TabIndex        =   34
         Top             =   195
         Width           =   2415
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   330
         Left            =   525
         TabIndex        =   30
         Top             =   225
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   582
         _Version        =   393216
         Format          =   70582273
         CurrentDate     =   43816
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   330
         Left            =   2250
         TabIndex        =   31
         Top             =   225
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   582
         _Version        =   393216
         Format          =   70582273
         CurrentDate     =   43816
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Lote:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   4050
         TabIndex        =   35
         Top             =   315
         Width           =   735
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   33
         Top             =   330
         Width           =   285
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2025
         TabIndex        =   32
         Top             =   330
         Width           =   225
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Forma"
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
      Height          =   915
      Left            =   7500
      TabIndex        =   26
      Top             =   1350
      Width           =   4365
      Begin VB.OptionButton opDetallado 
         BackColor       =   &H00BF6624&
         Caption         =   "Muestra Desglozado"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2070
         TabIndex        =   29
         Top             =   225
         Width           =   1950
      End
      Begin VB.OptionButton opAgrupado 
         BackColor       =   &H00BF6624&
         Caption         =   "Muestra Agrupado"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   300
         TabIndex        =   28
         Top             =   225
         Value           =   -1  'True
         Width           =   1650
      End
   End
   Begin VB.TextBox txtCveMaquilador 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   12045
      Locked          =   -1  'True
      TabIndex        =   24
      Top             =   1755
      Width           =   855
   End
   Begin VB.TextBox txtMaquiladora 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   13005
      Locked          =   -1  'True
      TabIndex        =   23
      Top             =   1755
      Width           =   3660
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
      Left            =   12045
      TabIndex        =   20
      Top             =   375
      Width           =   4575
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
      Left            =   12060
      TabIndex        =   2
      Top             =   1035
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
      Height          =   6645
      Left            =   75
      TabIndex        =   25
      Top             =   2400
      Width           =   20025
      _Version        =   524288
      _ExtentX        =   35322
      _ExtentY        =   11721
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   15
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaAvancesOriginal.frx":0000
   End
   Begin FPSpreadADO.fpSpread sprDatosb 
      Height          =   4470
      Left            =   75
      TabIndex        =   3
      Top             =   3825
      Visible         =   0   'False
      Width           =   20025
      _Version        =   524288
      _ExtentX        =   35322
      _ExtentY        =   7885
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   13
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaAvancesOriginal.frx":07B0
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H00FFFFFF&
      BorderStyle     =   6  'Inside Solid
      Height          =   1215
      Left            =   120
      Top             =   0
      Width           =   3615
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Maquiladora:"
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
      Left            =   12045
      TabIndex        =   22
      Top             =   1395
      Width           =   1635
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
      Left            =   12045
      TabIndex        =   21
      Top             =   75
      Width           =   1155
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Consulta de Avances de producción"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0080FFFF&
      Height          =   420
      Left            =   5370
      TabIndex        =   19
      Top             =   0
      Width           =   6015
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
      Left            =   17025
      TabIndex        =   18
      Top             =   1860
      Width           =   2295
   End
   Begin VB.Label lbltotPares1 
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
      Left            =   17040
      TabIndex        =   17
      Top             =   1410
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
      TabIndex        =   16
      Top             =   8775
      Visible         =   0   'False
      Width           =   13650
   End
   Begin VB.Label lblBanda 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "---"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5445
      TabIndex        =   15
      Top             =   975
      Width           =   5940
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
      Left            =   12060
      TabIndex        =   14
      Top             =   795
      Width           =   1155
   End
   Begin VB.Label Label15 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Departamento"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   285
      Left            =   5400
      TabIndex        =   13
      Top             =   375
      Width           =   6015
   End
   Begin VB.Label lblDepartamento 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "TODOS"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   285
      Left            =   5415
      TabIndex        =   12
      Top             =   675
      Width           =   5940
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "De"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   720
      TabIndex        =   11
      Top             =   240
      Width           =   735
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Miercoles"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   960
      TabIndex        =   10
      Top             =   0
      Width           =   1815
   End
   Begin VB.Label lblMonth 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Septiembre"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   1320
      TabIndex        =   9
      Top             =   240
      Width           =   1695
   End
   Begin VB.Label lblYear 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "2005"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2760
      TabIndex        =   8
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lblNumber 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "31"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   240
      TabIndex        =   7
      Top             =   240
      Width           =   615
   End
   Begin VB.Label lblTime 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "12:25"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   120
      TabIndex        =   6
      Top             =   720
      Width           =   720
   End
   Begin VB.Label lblSeg 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "54"
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   960
      TabIndex        =   5
      Top             =   720
      Width           =   615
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
      Left            =   1560
      TabIndex        =   4
      Top             =   720
      Width           =   495
   End
   Begin VB.Shape Shape2 
      BorderColor     =   &H00FFFFFF&
      Height          =   2175
      Left            =   11925
      Top             =   75
      Width           =   5010
   End
End
Attribute VB_Name = "frmConsultaAvancesOriginal"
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

Private Sub cboProcesos_Click()
    On Error GoTo error
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    
    Dim Dpto
    
    rsBus.Open "Select * from procesosprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", de.cn, adOpenKeyset, adLockReadOnly
    If rsBus.RecordCount = 0 Then
        Dpto = 0
    Else
        Dpto = rsBus!cvedepartamento
    End If
    
    lblDepartamento = cboProcesos.Text
    Set rsBus = New ADODB.Recordset

    rsBus.Open "select * from bandasProd where cvedepartamento= " & Dpto & " order by cvebandaprod ", de.cn, adOpenKeyset, adLockReadOnly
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
'        If cboProcesos.Text = "PROGRAMADOS" Then
'            .AddItem " "
'            .ItemData(.NewIndex) = 0
'        End If
        
    End With
    
    MuestraDatos
    If cboProcesos.Text = "TODOS" Then
        lbltotPares1.Visible = False
        lblTotPrs.Visible = False
    Else
        lbltotPares1.Visible = True
        lblTotPrs.Visible = True
    End If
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
                .Col = 7: varPares = varPares + Val(Format(.Text, "#0"))
            Next
            
            lblTotPrs = Format(varPares, "#,##0")
        End If
    End With
End Sub

Private Sub MuestraDatos()
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Dim r As Double
    de.cn.CommandTimeout = 0
    If opAgrupado Then
        If RTrim(LTrim(Trim(txtLote))) = "" Then
             If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                  rsBus.Open "Select * from vwavancesprod where fechaavance between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' order by lote,FECHAAVANCE", de.cn, adOpenKeyset, adLockPessimistic
                  lbltotPares1.Visible = False
                  lblTotPrs.Visible = False
             Else
                If cboProcesos.Text = "PROGRAMADOS" Then
                  rsBus.Open "Select * from vwavancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=0 and fechaavance between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' order by lote", de.cn, adOpenKeyset, adLockPessimistic
                Else
                  
                  rsBus.Open "Select * from vwavancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and fechaavance between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' order by lote", de.cn, adOpenKeyset, adLockPessimistic
                End If
                  lbltotPares1.Visible = True
                  lblTotPrs.Visible = True
             End If
         Else
             If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                  rsBus.Open "Select * from vwavancesprod where Lote=" & txtLote & "   order by lote,horaAVANCE", de.cn, adOpenKeyset, adLockPessimistic
                  lbltotPares1.Visible = False
                  lblTotPrs.Visible = False
             Else
                If cboProcesos.Text = "PROGRAMADOS" Then
                    rsBus.Open "Select * from vwavancesprod where Lote=" & txtLote & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "   order by lote,horaavance", de.cn, adOpenKeyset, adLockPessimistic
                Else
                  
                    rsBus.Open "Select * from vwavancesprod where Lote=" & txtLote & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "   order by lote,horaavance", de.cn, adOpenKeyset, adLockPessimistic
                End If
                  lbltotPares1.Visible = True
                  lblTotPrs.Visible = True
             End If
         End If
     
        If rsBus.RecordCount > 0 Then
            lblIndica.Caption = ""
            rsBus.MoveFirst
            With sprDatos
                r = 1
                .MaxRows = 0
                Do While Not rsBus.EOF
                    .Row = r
                    .MaxRows = rsBus.RecordCount
                    If rsBus!CantREgistros > 1 Then
                        .Row = r
                        Dim colu
                        For colu = 1 To 12
                            .Col = colu
                            .BackColor = &HC0C0C0
                        Next colu
                     End If
                     
                    Dim rsBuscaDatos As ADODB.Recordset
                    Set rsBuscaDatos = New ADODB.Recordset
                    rsBuscaDatos.Open "select * from vwlotespedidoscliente where lote= " & rsBus!LOTE, de.cn, adOpenKeyset, adLockPessimistic
                    .Col = 1: .Text = ""
                    .Col = 2: .Text = ""
                    
                    If rsBuscaDatos.RecordCount > 0 Then
                        If rsBus!CantREgistros > 1 Then 'quiere decir que son varios registros para ese lote
                            'checo si son varios clientes
                            Dim rsbuscacliente As ADODB.Recordset
                            Set rsbuscacliente = New ADODB.Recordset
                             
                            rsbuscacliente.Open "select distinct cliente from vwlotespedidoscliente where lote= " & rsBus!LOTE & " ", de.cn, adOpenKeyset, adLockPessimistic
                            If rsbuscacliente.RecordCount = 1 Then
                                .Col = 1: .Text = rsbuscacliente!cliente
                            Else
                                .Col = 1: .Text = "VARIOS CLIENTES"
                            End If
                             
                            'checo si son varios pedidos
                            Set rsbuscacliente = New ADODB.Recordset
                            rsbuscacliente.Open "select distinct pedido from vwlotespedidoscliente where lote= " & rsBus!LOTE & " ", de.cn, adOpenKeyset, adLockPessimistic
                            If rsbuscacliente.RecordCount = 1 Then
                                .Col = 2: .Text = rsbuscacliente!pedido
                            Else
                                .Col = 2: .Text = "VARIOS"
                            End If
                              
                            'checo si son varios renglones
                            Set rsbuscacliente = New ADODB.Recordset
                            rsbuscacliente.Open "select distinct renpedido from vwlotespedidoscliente where lote= " & rsBus!LOTE & " ", de.cn, adOpenKeyset, adLockPessimistic
                            If rsbuscacliente.RecordCount = 1 Then
                                .Col = 3: .Text = rsbuscacliente!renpedido
                            Else
                                .Col = 3: .Text = "VARIOS"
                            End If
                                     
                            'checo si son variAS ORDENES
                            Dim rsbuscaReferencia As ADODB.Recordset
                            Set rsbuscaReferencia = New ADODB.Recordset
                            rsbuscaReferencia.Open "select distinct referenciacte from vwlotespedidoscliente where lote= " & rsBus!LOTE & " ", de.cn, adOpenKeyset, adLockPessimistic
                            If rsbuscaReferencia.RecordCount = 1 Then
                               .Col = 4: .Text = rsbuscaReferencia!referenciacte
                            Else
                               .Col = 4: .Text = "VARIAS REFERENCIAS"
                            End If
                        Else
                            .Col = 1: .Text = rsBuscaDatos!cliente
                            .Col = 2: .Text = rsBuscaDatos!pedido
                            .Col = 3: .Text = rsBuscaDatos!renpedido
                            .Col = 4: .Text = rsBuscaDatos!referenciacte
                        End If
                    End If
                        
                    .Col = 5: .Text = rsBus!Programa
                    .Col = 6: .Text = rsBus!LOTE
                    .Col = 7: .Text = rsBus!totprsren
                    .Col = 8: .Text = rsBus!Estilo
                    .Col = 9: .Text = Val(rsBus!Corrida)
                    .Col = 10: .Text = rsBus!Combinacion
                    .Col = 11: .Text = rsBus!proceso
                    .Col = 12: .Text = rsBus!banda
                    .Col = 13: .Text = Format(rsBus!fechaavance, "dd/mm/yyyy")
                    .Col = 14: .Text = Format(rsBus!HoraAvance, "HH:mm:ss")
                    
                    r = r + 1
                    rsBus.MoveNext
                Loop
            End With
        Else
            lblIndica = "No hay datos para mostrar"
            sprDatos.MaxRows = 0
            lblIndica.ForeColor = vbRed
            'txtCodigo = ""
            'txtCodigo.SetFocus
        End If
    End If
    

    If opDetallado Then
        If RTrim(LTrim(Trim(txtLote))) = "" Then
             If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                  rsBus.Open "Select * from vwavancesprodDetallado where fechaavance between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' order by lote,FECHAAVANCE", de.cn, adOpenKeyset, adLockPessimistic
             Else
                If cboProcesos.Text = "PROGRAMADOS" Then
                    rsBus.Open "Select * from vwavancesprodDetallado where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=0 and fechaavance between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' order by lote", de.cn, adOpenKeyset, adLockPessimistic
                Else
                  rsBus.Open "Select * from vwavancesprodDetallado where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and fechaavance between '" & FechaFormatoSQL(dtpDel) & "' and '" & FechaFormatoSQL(dtpAl) & "' order by lote", de.cn, adOpenKeyset, adLockPessimistic
                End If
             End If
        Else
             If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                  rsBus.Open "Select * from vwavancesprodDetallado where Lote=" & txtLote & "   order by lote,horaAVANCE", de.cn, adOpenKeyset, adLockPessimistic
             Else
                If cboProcesos.Text = "PROGRAMADOS" Then
                    rsBus.Open "Select * from vwavancesprodDetallado where Lote=" & txtLote & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "   order by lote,horaavance", de.cn, adOpenKeyset, adLockPessimistic
                Else
                  rsBus.Open "Select * from vwavancesprodDetallado where Lote=" & txtLote & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "   order by lote,horaavance", de.cn, adOpenKeyset, adLockPessimistic
                End If
             End If
        End If
     
        If rsBus.RecordCount > 0 Then
            lblIndica.Caption = ""
            rsBus.MoveFirst
            
            With sprDatos
                r = 1
                .MaxRows = 0
                Do While Not rsBus.EOF
                    .Row = r
                    .MaxRows = rsBus.RecordCount
                    
                    .Col = 1: .Text = rsBus!cliente
                    .Col = 2: .Text = rsBus!pedido
                    .Col = 3: .Text = rsBus!renpedido
                    .Col = 4: .Text = rsBus!referenciacte
               
                        
                    .Col = 5: .Text = rsBus!Programa
                    .Col = 6: .Text = rsBus!LOTE
                    .Col = 7: .Text = rsBus!TotPrsProgramados
                    .Col = 8: .Text = rsBus!Estilo
                    .Col = 9: .Text = Val(rsBus!Corrida)
                    .Col = 10: .Text = rsBus!Combinacion
                    .Col = 11: .Text = rsBus!proceso
                    .Col = 12: .Text = rsBus!banda
                    .Col = 13: .Text = Format(rsBus!fechaavance, "dd/mm/yyyy")
                    .Col = 14: .Text = Format(rsBus!HoraAvance, "HH:mm:ss")
                    
                    r = r + 1
                    rsBus.MoveNext
                Loop
            End With
        Else
            lblIndica = "No hay datos para mostrar"
            sprDatos.MaxRows = 0
            lblIndica.ForeColor = vbRed
            'txtCodigo = ""
            'txtCodigo.SetFocus
        End If
    End If
   
    SumaPares
    sprDatos.Action = 2:
    'txtCodigo.SetFocus
End Sub

Private Sub cboBandas_Click()
    On Error GoTo error
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
    Dim Dpto
    rsBus.Open "Select * from bandasprod where cveBandaProd=" & cboBandas.ItemData(cboBandas.ListIndex) & "", de.cn, adOpenKeyset, adLockReadOnly
    lblBanda = cboBandas.Text
    Dpto = rsBus!cveMaquilador
    
    Set rsBus = New ADODB.Recordset
    rsBus.Open "select * from Maquiladoras where cveMaquilador= " & Dpto & "  ", de.cn, adOpenKeyset, adLockReadOnly
    txtMaquiladora = ""
    txtMaquiladora = rsBus!maquilador
    txtCveMaquilador = ""
    txtCveMaquilador = rsBus!cveMaquilador

    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cboBandas_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Command2_Click()
MuestraDatos
End Sub

Private Sub dtpAl_Change()
    On Error GoTo error
    'MuestraDatos
    sprDatos.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub dtpDel_Change()
    On Error GoTo error
    sprDatos.MaxRows = 0
    'MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
    On Error GoTo error
    'de.cn.Open
    limpiaObjetos
    llenaProcesos
    dtpDel.Value = Date
    dtpAl.Value = Date
   ' LlenaBandas ""
    MuestraDatos
    varSonido = App.Path & "\noenc2.wav"
    Exit Sub
    
error:
    lblIndica = Err.Description
    lblIndica.ForeColor = vbRed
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
    'txtCodigo.Text = ""
    SumaPares
End Sub

Private Sub llenaProcesos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "select * from procesosProd order by cveproceso ", de.cn, adOpenKeyset, adLockReadOnly
    cboProcesos.Clear
   
    With cboProcesos
        .AddItem "TODOS"
        .ItemData(.NewIndex) = 0
        .AddItem "PROGRAMADOS"
        .ItemData(.NewIndex) = 999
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

Private Sub Form_Resize()
    On Error Resume Next
    sprDatos.Width = Me.Width - 900
    sprDatos.Height = Me.Height - 3800
End Sub

Private Sub opAgrupado_Click()
    On Error GoTo error
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub opDetallado_Click()
    On Error GoTo error
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDatos_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
    On Error GoTo error
    sprDatos.Col = 6
    sprDatos.Row = Row
    
    LoteDetalle = sprDatos.Text
    frmDetallesLote.Show 1
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub timDisplay_Timer()
    On Error Resume Next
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

Private Sub txtLote_Change()
    On Error GoTo error
    sprDatos.MaxRows = 0
    'MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
