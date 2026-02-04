VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmConsultaAvancesInventarioOriginal 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta Avances"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmConsultaAvancesInventarioOriginal.frx":0000
      Height          =   735
      Left            =   11175
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaAvancesInventarioOriginal.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "Imprimir"
      Top             =   1500
      Width           =   735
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
      Height          =   690
      Left            =   75
      TabIndex        =   29
      Top             =   1575
      Width           =   4365
      Begin VB.OptionButton opAgrupado 
         BackColor       =   &H00BF6624&
         Caption         =   "Muestra Agrupado"
         ForeColor       =   &H00FFFFFF&
         Height          =   300
         Left            =   300
         TabIndex        =   31
         Top             =   225
         Value           =   -1  'True
         Width           =   1650
      End
      Begin VB.OptionButton opDetallado 
         BackColor       =   &H00BF6624&
         Caption         =   "Muestra Desglozado"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   2070
         TabIndex        =   30
         Top             =   225
         Width           =   1950
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   12000
      MaskColor       =   &H8000000D&
      Picture         =   "frmConsultaAvancesInventarioOriginal.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Imprimir"
      Top             =   1515
      Width           =   735
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Command2"
      Height          =   615
      Left            =   10920
      TabIndex        =   27
      Top             =   0
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtCliente 
      Alignment       =   2  'Center
      Height          =   375
      Left            =   1605
      TabIndex        =   25
      Top             =   1230
      Width           =   930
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
      Left            =   12945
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
      Left            =   13905
      Locked          =   -1  'True
      TabIndex        =   23
      Top             =   1755
      Width           =   3360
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
      Left            =   12945
      TabIndex        =   20
      Top             =   405
      Width           =   4275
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
      Left            =   12960
      TabIndex        =   2
      Top             =   1035
      Width           =   4275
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
      Height          =   5820
      Left            =   30
      TabIndex        =   3
      Top             =   2325
      Width           =   20025
      _Version        =   524288
      _ExtentX        =   35322
      _ExtentY        =   10266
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
      SpreadDesigner  =   "frmConsultaAvancesInventarioOriginal.frx":1A5E
   End
   Begin VB.Label lblCliente 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2550
      TabIndex        =   32
      Top             =   1350
      Width           =   4320
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente en especifico:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   45
      TabIndex        =   26
      Top             =   1350
      Width           =   1695
   End
   Begin VB.Shape Shape1 
      BorderColor     =   &H0000FFFF&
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
      Left            =   12945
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
      Left            =   12945
      TabIndex        =   21
      Top             =   75
      Width           =   1155
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Consulta Inventario de Avances de producción"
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
      Height          =   345
      Left            =   3720
      TabIndex        =   19
      Top             =   0
      Width           =   8715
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
      Left            =   17700
      TabIndex        =   18
      Top             =   1860
      Width           =   2295
   End
   Begin VB.Label lblEtiqTotPrs 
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
      Left            =   17715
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
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   7650
      TabIndex        =   15
      Top             =   870
      Width           =   240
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
      Left            =   12960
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
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   7005
      TabIndex        =   13
      Top             =   375
      Width           =   1500
   End
   Begin VB.Label lblDepartamento 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "TODOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FFFF&
      Height          =   240
      Left            =   7380
      TabIndex        =   12
      Top             =   630
      Width           =   810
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
         Italic          =   -1  'True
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
      Left            =   12825
      Top             =   75
      Width           =   4710
   End
End
Attribute VB_Name = "frmConsultaAvancesInventarioOriginal"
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



Private Sub btnBuscar_Click()

End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    If opDetallado Then
        arInventarioAvancesDetallado.DataControl1.ConnectionString = de.cn.ConnectionString
        If RTrim(LTrim(Trim(txtCliente))) = "" Then
            If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                arInventarioAvancesDetallado.DataControl1.Source = "Select * from vwInventarioAvancesproddetallado where TotPrsRenexis > 0 order by cveproceso,lote,FECHAAVANCE,horaavance"
            Else
                 If cboBandas.ItemData(cboBandas.ListIndex) = 0 Then
                    arInventarioAvancesDetallado.DataControl1.Source = "Select * from vwInventarioAvancesproddetallado where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and TotPrsRen > 0 order by cveproceso,horaavance"
                 Else
                    arInventarioAvancesDetallado.DataControl1.Source = "Select * from vwInventarioAvancesproddetallado where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod = " & cboBandas.ItemData(cboBandas.ListIndex) & " and TotPrsRen > 0 order by cveproceso,horaavance"
                 End If
            End If
        Else
            If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                 arInventarioAvancesDetallado.DataControl1.Source = "Select * from vwInventarioAvancesproddetallado WHERE cveCLIENTE = " & Val(txtCliente) & " and totprsren > 0 order by cveproceso, lote,horaAVANCE"
            Else
                 arInventarioAvancesDetallado.DataControl1.Source = "Select * from vwInventarioAvancesproddetallado where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cvecliente = " & Val(txtCliente) & " and totprsren > 0  order by cveproceso, lote,horaavance"
            End If
        
        
        End If
        arInventarioAvancesDetallado.Show
    End If


    If opAgrupado Then
        arInventarioAvances.DataControl1.ConnectionString = de.cn.ConnectionString
    
        If RTrim(LTrim(Trim(txtCliente))) = "" Then
            If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                 arInventarioAvances.DataControl1.Source = "Select * from vwInventarioAvancesprod where totprsren > 0 order by cveProceso,lote,FECHAAVANCE,horaavance"
            Else
                 If cboBandas.ItemData(cboBandas.ListIndex) = 0 Then
                    arInventarioAvances.DataControl1.Source = "Select * from vwInventarioAvancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and totprsren > 0 order by cveproceso,horaavance"
                 Else
                    arInventarioAvances.DataControl1.Source = "Select * from vwInventarioAvancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and totprsren > 0 order by cveproceso,horaavance"
                 End If
            End If
        Else
            If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                 arInventarioAvances.DataControl1.Source = "Select * from vwInventarioAvancesprod WHERE LOTE IN (SELECT LOTE FROM VWLOTESPEDIDOSCLIENTE WHERE cveCLIENTE = " & Val(txtCliente) & ") and totprsren > 0 order by cveproceso,lote,horaAVANCE"
            Else
                 arInventarioAvances.DataControl1.Source = "Select * from vwInventarioAvancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND LOTE IN (SELECT LOTE FROM VWLOTESPEDIDOSCLIENTE WHERE cveCLIENTE= " & Val(txtCliente) & ") and totprsren > 0 order by cveproceso,lote,horaavance"
            End If
        End If
                
        arInventarioAvances.Show
    
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
MuestraDatos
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
    Dpto = rsBus!cvedepartamento
    End If
    lblDepartamento = cboProcesos.Text
    Set rsBus = New ADODB.Recordset
    
    rsBus.Open "select * from bandasProd where cvedepartamento= " & Dpto & " order by cvebandaprod ", de.cn, adOpenKeyset, adLockReadOnly
    cboBandas.Clear
   
    With cboBandas
        .AddItem "TODOS"
        .ItemData(.NewIndex) = 0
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
    If cboProcesos.Text = "PROGRAMADOS" Then
    With cboBandas
        .AddItem " "
        .ItemData(.NewIndex) = 0
       .ListIndex = 0
      End With
    End If
    
    If cboProcesos.Text = "ALMACÉN PT" Then
    With cboBandas
        .AddItem " "
        .ItemData(.NewIndex) = 0
       .ListIndex = 0
      End With
    End If
    
    
    If cboProcesos.Text = "TODOS" Or cboProcesos.Text = "PROGRAMADOS" Or cboBandas.Text = "TODOS" Then
        MuestraDatos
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
    
    '******************************************aqui para agrupado
    If opAgrupado.Value Then
             'aqui el txt del lote ahora indica el cliente
            If RTrim(LTrim(Trim(txtCliente))) = "" Then
                 If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                        
                      rsBus.Open "Select * from vwInventarioAvancesprod where totprsren > 0 order by lote,FECHAAVANCE,horaavance", de.cn, adOpenKeyset, adLockPessimistic
                 Else
                      If cboBandas.ItemData(cboBandas.ListIndex) = 0 Then
'                        If cboProcesos.Text = "ALMACÉN PT" Then
'                            rsBus.Open "Select lp.programa, lp.lote, l.Existencia as totprsrenexis, lp.CantREgistros, lp.Estilo, lp.Corrida, lp.combinacion,  ua.FechaAvance, ua.HoraAvance, 'ALMACÉN PT' as proceso, ' ' as banda from InventarioPTPorLotes l inner join vwLotesProductos lp on l.lote = lp.Lote inner join vwUltimoAvancesProd ua on l.lote = ua.Lote where l.existencia>0", de.cn, adOpenKeyset, adLockPessimistic
'                            'l.lote not in(Select lote from DetFacturas)
'                        Else
                            rsBus.Open "Select * from vwInventarioAvancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " order by horaavance", de.cn, adOpenKeyset, adLockPessimistic
                        'End If
                      Else
                         rsBus.Open "Select * from vwInventarioAvancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod = " & cboBandas.ItemData(cboBandas.ListIndex) & " order by horaavance", de.cn, adOpenKeyset, adLockPessimistic
                      End If
                 End If
            Else
                 'If cboProcesos.Text = "ALMACÉN PT" Then
                  '  rsBus.Open "Select lpt.*, cli.cliente from (Select lp.programa, lp.lote, l.Existencia as totprsrenexis, lp.CantREgistros, lp.Estilo, lp.Corrida, lp.combinacion,  ua.FechaAvance, ua.HoraAvance, 'ALMACÉN PT' as proceso, ' ' as banda from InventarioPTPorLotes l inner join vwLotesProductos lp on l.lote = lp.Lote inner join vwUltimoAvancesProd ua on l.lote = ua.Lote where l.existencia>0) lpt inner join lotes l on lpt.Lote = l.Lote inner join EncPedidos ep on l.Pedido = ep.Pedido inner join clientes cli on ep.Cliente = cli.cveCliente where cli.cveCliente = " & txtCliente, de.cn, adOpenKeyset, adLockPessimistic
                 'Else
                    If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                         rsBus.Open "Select * from vwInventarioAvancesprod WHERE LOTE IN (SELECT LOTE FROM VWLOTESPEDIDOSCLIENTE WHERE cveCLIENTE = " & Val(txtCliente) & ") order by lote,horaAVANCE", de.cn, adOpenKeyset, adLockPessimistic
                    Else
                         rsBus.Open "Select * from vwInventarioAvancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND LOTE IN (SELECT LOTE FROM VWLOTESPEDIDOSCLIENTE WHERE cveCLIENTE = " & Val(txtCliente) & ")  order by lote,horaavance", de.cn, adOpenKeyset, adLockPessimistic
                    End If
                'End If
             
             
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
                             For colu = 1 To 14
                                 .Col = colu
                                 .BackColor = &HC0C0C0
                             Next colu
                          End If
                             
                             
                             
                        Dim rsBuscaDatos As ADODB.Recordset
                        Set rsBuscaDatos = New ADODB.Recordset
                        rsBuscaDatos.Open "select * from vwlotespedidoscliente where lote= " & rsBus!LOTE & " ", de.cn, adOpenKeyset, adLockPessimistic
                        .Col = 1: .Text = ""
                        .Col = 2: .Text = ""
                        .Col = 3: .Text = ""
                        .Col = 4: .Text = ""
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
                         .Col = 7: .Text = rsBus!TotPrsRenExis
                         .Col = 8: .Text = rsBus!Estilo
                         .Col = 9: .Text = rsBus!Corrida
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
   
   
    If opDetallado.Value Then
             'aqui el txt del lote ahora indica el cliente
            If RTrim(LTrim(Trim(txtCliente))) = "" Then
                 If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                      rsBus.Open "Select * from vwInventarioAvancesproddetallado where totprsren > 0 order by lote,FECHAAVANCE,horaavance", de.cn, adOpenKeyset, adLockPessimistic
                 Else
                      If cboBandas.ItemData(cboBandas.ListIndex) = 0 Then
                         rsBus.Open "Select * from vwInventarioAvancesproddetallado where cveproceso = " & cboProcesos.ItemData(cboProcesos.ListIndex) & " order by horaavance", de.cn, adOpenKeyset, adLockPessimistic
                      Else
                         rsBus.Open "Select * from vwInventarioAvancesproddetallado where cveproceso = " & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod = " & cboBandas.ItemData(cboBandas.ListIndex) & " order by horaavance", de.cn, adOpenKeyset, adLockPessimistic
                      End If
                 End If
             Else
                 If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
                      rsBus.Open "Select * from vwInventarioAvancesproddetallado WHERE cveCLIENTE = " & Val(txtCliente) & " order by lote,horaAVANCE", de.cn, adOpenKeyset, adLockPessimistic
                 Else
                      rsBus.Open "Select * from vwInventarioAvancesproddetallado where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cvecliente = " & Val(txtCliente) & " order by lote,horaavance", de.cn, adOpenKeyset, adLockPessimistic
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
                         If rsBus!proceso = "ALMACÉN PT" Then .Col = 7: .Text = rsBus!TotPrsRenExis Else .Col = 7: .Text = rsBus!Existenciaenprod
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
Dim rsBus As ADODB.Recordset
Set rsBus = New ADODB.Recordset
Dim Dpto
If cboBandas.ItemData(cboBandas.ListIndex) = 0 Then Exit Sub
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
    'txtCodigo.SetFocus
End Sub

Private Sub cboBandas_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub



Private Sub dtpAl_Change()
MuestraDatos
End Sub

Private Sub dtpDel_Change()
MuestraDatos
End Sub

Private Sub Command2_Click()
'sprDatos.PrintOrientation = PrintOrientationLandscape
'sprDatos.PrintAbortMsg = "Printing - Click Cancel to quit"
'sprDatos.PrintJobName = "XYZ Software"
'sprDatos.PrintHeader = "/cPrint Header/rPage #/p/n2nd Line"
'sprDatos.PrintFooter = "/cPrint Footer/rPage #/p/n2nd Line"
'sprDatos.PrintBorder = True
'sprDatos.PrintColHeaders = True
'sprDatos.PrintColor = True
'sprDatos.PrintGrid = True
'sprDatos.PrintMarginTop = 500
'sprDatos.PrintMarginBottom = 500
'sprDatos.PrintMarginLeft = 50
'sprDatos.PrintMarginRight = 50
''sprDatos.PrintType = SPRD_PRINT_ALL
'sprDatos.PrintRowHeaders = False
'sprDatos.PrintShadows = True
'sprDatos.PrintUseDataMax = True
'
'
'
'
'' Use preview to see how this will look
'fpSpreadPreview1.hWndSpread = sprDatos.hwnd
'' Print the sheet
''sprDatos.PrintSheet 0
' el codigo anterior se usa para imprimir el grid

End Sub

Private Sub Form_Load()
    On Error GoTo error
    limpiaObjetos
    llenaProcesos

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
        .AddItem "ALMACÉN PT"
        .ItemData(.NewIndex) = 998
    End With
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    sprDatos.Width = Me.Width - 900
    sprDatos.Height = Me.Height - 3800
End Sub

Private Sub opAgrupado_Click()
    On Error GoTo error
    
'    lblEtiqTotPrs.Visible = True
'    lblTotPrs.Visible = True
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub opDetallado_Click()
    On Error GoTo error
    
    ' por el momento no mostra rel total cuando es detallado hasta que no se reestructuren las consultas para usar la columna de inventarioenprod para cuando se quiere mostrar el inventario de en proceso
'    lblEtiqTotPrs.Visible = False
'    lblTotPrs.Visible = False
    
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

Private Sub sprDatos_Click(ByVal Col As Long, ByVal Row As Long)
'    Dim varEstilo, varComb, varLote, varProg As Integer
'    Dim rsBus As ADODB.Recordset
'    Set rsBus = New ADODB.Recordset
'
'    On Error GoTo error
'
'    With sprDatos
'        If Col = 9 Then
'            .Row = Row
'
'            .Col = 1: varProg = Val(.Text)
'            .Col = 2: varLote = Val(.Text)
'            .Col = 4: varEstilo = Val(.Text)
'            .Col = 6: varComb = Val(.Text)
'
'             de.cn.Execute "delete from avancesprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " and lote = " & varLote
'            lblIndica = "Lote eliminado con éxito"
'            lblIndica.ForeColor = vbBlack
'        End If
'
'        MuestraDatos
'    End With
'    Exit Sub
'
'error:
'    lblIndica = Err.Description
'    lblIndica.ForeColor = vbRed: txtCodigo = "": txtCodigo.SetFocus
End Sub

Private Sub timDisplay_Timer()
    On Error GoTo error
    Dim Today As Variant
    
    Today = Now
    lblDay.Caption = Format(Today, "dddd")
    lblMonth.Caption = Format(Today, "mmmm")
    lblYear.Caption = Format(Today, "yyyy")
    lblNumber.Caption = Format(Today, "d")
    
    lblTime.Caption = Format(Today, "h:mm ampm")
    lblSeg.Caption = Format(Today, "ss")
    lblHora.Caption = Format(Today, "ampm")
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

'''Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
'''    If KeyAscii = 13 Then
'''        txtCodigo_Validate True
'''    End If
'''End Sub

'''Private Sub txtCodigo_Validate(Cancel As Boolean)
'''    Dim proceso As Integer, banda As Integer
'''    On Error GoTo error
'''    If Trim(txtCodigo) = "" Then Exit Sub
'''    If Len(txtCodigo) = 8 Then  'si el tamaño es de 8 quiere decir que es proceso y banda
'''        proceso = CInt(Left(txtCodigo, 4))
'''        banda = CInt(Right(txtCodigo, 4))
'''        UbicaProceso proceso
'''        UbicaBanda banda
'''        'Me falta mostrar los lotes que sean de ese proceso con esa banda
'''        txtCodigo = ""
'''        MuestraDatos
'''        lblIndica = ""
'''        txtCodigo.SetFocus
'''        Exit Sub
'''
'''    End If
'''
''' 'valído la estructura del codigo de barras
'''    If Len(txtCodigo) <> 7 Then
'''        lblIndica = "Estructura de lote invalida"
'''        X = sndPlaySound(varSonido, SND_ASYNC)
'''        lblIndica.ForeColor = vbRed
'''        txtCodigo = ""
'''        Exit Sub
'''    End If
'''   'aqui va todo el show
'''   proceso = cboProcesos.ItemData(cboProcesos.ListIndex)
'''    banda = cboBandas.ItemData(cboBandas.ListIndex)
'''   Dim rsbusLote As ADODB.Recordset
'''   Set rsbusLote = New ADODB.Recordset
'''   rsbusLote.Open "select * from avancesprod where lote=" & txtCodigo.Text & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " ", de.cn, adOpenKeyset, adLockPessimistic
'''   If rsbusLote.RecordCount > 0 Then
'''        MuestraDatos
'''        lblIndica = "Lote ya registrado el dia " & rsbusLote!fechaavance & " "
'''        txtCodigo = ""
'''
'''        Exit Sub
'''   Else
'''        'voy a buscar en la tabla asignacion de procesos cual es el proceso anterior para
'''        '1. verifico si tiene registro en el proceso anterior si si registro el avance
'''        '2. si no le indico que primero tiene que registra el proceso anterior
'''
'''        'Primero busco el lote para saber a que producto pertenece
'''        Dim rsLote As ADODB.Recordset
'''        Set rsLote = New ADODB.Recordset
'''        rsLote.Open "Select * from vwLotesproductos where lote=" & txtCodigo & "", de.cn, adOpenKeyset, adLockPessimistic
'''        If rsLote.RecordCount > 0 Then
'''            Dim rsbusAsigProceso As ADODB.Recordset
'''            Set rsbusAsigProceso = New ADODB.Recordset
'''            'busco el proceso para ese producto con el maquilador seleccionado en la banda
'''            'rsbusAsigProceso.Open "select * from asignacionprocesosprod where cveMaquilador = " & txtCveMaquilador & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", de.cn, adOpenKeyset, adLockPessimistic
'''            'aqui lo abri para cualquier maquilador
'''            rsbusAsigProceso.Open "select * from asignacionprocesosprod where  cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=" & rsLote!producto & " ", de.cn, adOpenKeyset, adLockPessimistic
'''            If rsbusAsigProceso.RecordCount = 0 Then ' si no encontro entonces lo busca con el producto 0 que es el general para todos
'''                rsbusAsigProceso.Close
'''                'igual aqui abierto para cualquier maquilador
'''                'rsbusAsigProceso.Open "select * from asignacionprocesosprod where cveMaquilador = " & txtCveMaquilador & " and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=0 ", de.cn, adOpenKeyset, adLockPessimistic
'''                rsbusAsigProceso.Open "select * from asignacionprocesosprod where  and cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & " AND cveProducto=0 ", de.cn, adOpenKeyset, adLockPessimistic
'''
'''            End If
'''
'''            If rsbusAsigProceso.RecordCount > 0 Then  ' SI SI ENTONCES VERIFICA QUE EL PROCESO ANTERIOR TENGA REGISTRO EN TABLA DE AVANCES
'''
'''                If rsbusAsigProceso!cveprocesoanterior = 0 Then 'no tiene ninguna dependencia y entonces guarda
'''                    'guardo en avances
'''                    de.cn.Execute "insert into avancesprod values (" & txtCodigo.Text & "," & proceso & "," & banda & ",'" & FechaServidor & "','" & FechaYHoraServidor & "')"
'''                    lblIndica.ForeColor = vbBlack
'''                    txtCodigo = ""
'''                    MuestraDatos
'''                    lblIndica = "Lote registrado correctamente"
'''                    'txtCodigo.SetFocus
'''                    Exit Sub
'''
'''
'''                Else 'busca la dependencia para ver si hay registro en avances
'''                        Dim rsAvanceAnterior As ADODB.Recordset
'''                        Set rsAvanceAnterior = New ADODB.Recordset
'''
'''                        rsAvanceAnterior.Open "select * from avancesprod where lote=" & txtCodigo.Text & " and cveproceso=" & rsbusAsigProceso!cveprocesoanterior & " ", de.cn, adOpenKeyset, adLockPessimistic
'''                        If rsAvanceAnterior.RecordCount > 0 Then 'si tiene registro y  procedemos a la insercion del avance
'''                                 'primero tengo que checar que la banda corresponda
'''                                Dim rsProcActual As ADODB.Recordset
'''                                Set rsProcActual = New ADODB.Recordset
'''                                rsProcActual.Open "select * from procesosprod where cveproceso= " & proceso & "", de.cn, adOpenKeyset, adLockPessimistic
'''
'''                                Dim rsProcAnterior As ADODB.Recordset
'''                                Set rsProcAnterior = New ADODB.Recordset
'''                                rsProcAnterior.Open "select * from procesosprod where cveproceso=" & rsbusAsigProceso!cveprocesoanterior & " ", de.cn, adOpenKeyset, adLockPessimistic
'''                                If rsProcActual!tipo = "S" And rsProcActual!cveDepartamento = rsProcAnterior!cveDepartamento And rsProcAnterior!tipo = "E" Then
'''                                       If rsAvanceAnterior!cveBandaProd <> banda Then
'''                                            MuestraDatos
'''                                            lblIndica = "La banda no corresponde al proceso anterior "
'''                                            txtCodigo = ""
'''                                            Exit Sub
'''
'''                                       End If
'''                                End If
'''
'''                                'por fin guarda el avance
'''                                de.cn.Execute "insert into avancesprod values (" & txtCodigo.Text & "," & proceso & "," & banda & ",'" & FechaServidor & "','" & FechaYHoraServidor & "')"
'''
'''                                lblIndica.ForeColor = vbBlack
'''                                txtCodigo = ""
'''                                MuestraDatos
'''                                lblIndica = "Lote registrado correctamente"
'''                                'txtCodigo.SetFocus
'''                                Exit Sub
'''
'''
'''
'''
'''                        Else
'''                                MuestraDatos
'''                                lblIndica = "NO TIENE REGISTRO EN EL PROCESO ANTERIOR "
'''                                txtCodigo = ""
'''                                'txtCodigo.SetFocus
'''                                Exit Sub
'''
'''                        End If
'''                End If
'''
'''            Else
'''                MuestraDatos
'''                lblIndica = "Este producto no tiene procesos asignados. NO SE PUDO REALIZAR REGISTRO "
'''                txtCodigo = ""
'''                'txtCodigo.SetFocus
'''                Exit Sub
'''
'''            End If
'''
'''        Else
'''            MuestraDatos
'''            lblIndica = "Lote No encontrado en Lotificacion. NO SE REGISTRO EN AVANCE "
'''            txtCodigo = ""
'''            'txtCodigo.SetFocus
'''            Exit Sub
'''        End If
'''
'''
'''
'''    End If
'''
'''
'''
'''
'''
'''
'''
'''    Exit Sub
'''
'''error:
'''
'''    lblIndica = Err.Description
'''    lblIndica.ForeColor = vbRed: txtCodigo = "": txtCodigo.SetFocus
'''End Sub


Private Sub txtCliente_Change()
    On Error GoTo error
    lblCliente = ""
    sprDatos.MaxRows = 0
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            
            txtCliente = varcveAyuda
        End If
        
        txtCliente_Validate True
        MuestraDatos
        
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada.", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
