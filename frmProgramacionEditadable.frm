VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmProgramacionEditable 
   BackColor       =   &H8000000D&
   Caption         =   "Programción"
   ClientHeight    =   11715
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20175
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   ScaleHeight     =   11715
   ScaleWidth      =   20175
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame6 
      BackColor       =   &H00BF6624&
      Caption         =   "Orden:"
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
      Height          =   1035
      Left            =   4875
      TabIndex        =   45
      Top             =   600
      Width           =   1095
      Begin VB.OptionButton optOrPedido 
         BackColor       =   &H00BF6624&
         Caption         =   "Pedido"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   47
         Top             =   225
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.OptionButton optOrEstilo 
         BackColor       =   &H00BF6624&
         Caption         =   "Estilo"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   46
         Top             =   525
         Width           =   915
      End
   End
   Begin VB.TextBox txtMaquilador 
      Height          =   320
      Left            =   3930
      TabIndex        =   42
      Top             =   6375
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton btnBuscaMaquilado 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   4650
      Picture         =   "frmProgramacionEditadable.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   41
      Top             =   6375
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.CheckBox chkSA 
      BackColor       =   &H8000000D&
      Caption         =   "Maquila Completa"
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
      Height          =   315
      Left            =   150
      TabIndex        =   40
      Top             =   6450
      Width           =   2340
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H00BF6624&
      Caption         =   "Pre-Lotificar"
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
      Height          =   1635
      Left            =   12375
      TabIndex        =   37
      Top             =   0
      Width           =   3270
      Begin VB.CommandButton btnSeleccionar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Pre-Lotificar Selección"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1185
         Left            =   150
         Picture         =   "frmProgramacionEditadable.frx":02D0
         Style           =   1  'Graphical
         TabIndex        =   39
         ToolTipText     =   "Pre-Lotificar Seleccionados"
         Top             =   375
         Width           =   1485
      End
      Begin VB.CommandButton btnDesglosar 
         BackColor       =   &H00C0C0C0&
         Cancel          =   -1  'True
         Caption         =   "Desglosar Renglon "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1185
         Left            =   1725
         Picture         =   "frmProgramacionEditadable.frx":05DA
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   375
         Width           =   1485
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Pre-Lotificar Agrupado"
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
      Height          =   1635
      Left            =   15750
      TabIndex        =   33
      Top             =   0
      Width           =   3345
      Begin VB.CommandButton btnAgrupar 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Pre-Lotificar Agrupado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   810
         Left            =   150
         Picture         =   "frmProgramacionEditadable.frx":0A1C
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   750
         Width           =   2985
      End
      Begin VB.CommandButton btnSelNinguno 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Desmarcar Grupo"
         Height          =   495
         Left            =   1575
         Picture         =   "frmProgramacionEditadable.frx":18E6
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   225
         Width           =   1530
      End
      Begin VB.CommandButton btnSelTodo 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Agrupar Todo"
         Height          =   495
         Left            =   150
         Picture         =   "frmProgramacionEditadable.frx":1D28
         Style           =   1  'Graphical
         TabIndex        =   34
         Top             =   225
         Width           =   1380
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Lotificar por"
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
      Height          =   1110
      Left            =   9450
      TabIndex        =   29
      Top             =   525
      Width           =   2895
      Begin VB.CommandButton btnEnviaAProgramacion 
         BackColor       =   &H0000C000&
         Caption         =   "Enviar a programación"
         Height          =   795
         Left            =   1200
         Picture         =   "frmProgramacionEditadable.frx":216A
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   225
         Width           =   1605
      End
      Begin VB.OptionButton optLotificarPorEstilo 
         BackColor       =   &H00BF6624&
         Caption         =   "Estilo"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   31
         Top             =   525
         Width           =   915
      End
      Begin VB.OptionButton optLotificarPorSeleccion 
         BackColor       =   &H00BF6624&
         Caption         =   "Selección"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   30
         Top             =   225
         Width           =   1065
      End
   End
   Begin VB.CommandButton btnOcultaDist 
      Caption         =   "--"
      Height          =   240
      Left            =   19125
      TabIndex        =   27
      ToolTipText     =   "Ver Menos"
      Top             =   1425
      Width           =   390
   End
   Begin VB.CommandButton btnMostrarDist 
      Caption         =   "+"
      Height          =   240
      Left            =   19125
      TabIndex        =   26
      ToolTipText     =   "Ver más"
      Top             =   1200
      Width           =   390
   End
   Begin VB.CommandButton btnCancelarSeleccion 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Regresar Pre-Lotificado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   15975
      Picture         =   "frmProgramacionEditadable.frx":2918
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   6300
      Width           =   2535
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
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
      Height          =   1035
      Left            =   6075
      TabIndex        =   17
      Top             =   600
      Width           =   3345
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         MaxLength       =   6
         TabIndex        =   19
         Top             =   150
         Width           =   700
      End
      Begin VB.TextBox txtSemana 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         MaxLength       =   6
         TabIndex        =   18
         Top             =   495
         Width           =   700
      End
      Begin MSComCtl2.DTPicker dtpFProduccion 
         Height          =   315
         Left            =   150
         TabIndex        =   22
         Top             =   525
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   43612
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "F. Producción:"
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
         Left            =   150
         TabIndex        =   23
         Top             =   180
         Width           =   1350
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Año:"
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
         Height          =   255
         Left            =   1950
         TabIndex        =   21
         Top             =   180
         Width           =   450
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Semana:"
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
         Height          =   255
         Left            =   1635
         TabIndex        =   20
         Top             =   555
         Width           =   825
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   810
      Left            =   19200
      Picture         =   "frmProgramacionEditadable.frx":30C6
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   150
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3975
      Picture         =   "frmProgramacionEditadable.frx":35E1
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   900
      Width           =   735
   End
   Begin VB.TextBox txtPedido 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   975
      TabIndex        =   3
      Top             =   525
      Width           =   1290
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Lotes con fecha de entrega"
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
      Height          =   735
      Left            =   150
      TabIndex        =   11
      Top             =   885
      Width           =   3720
      Begin MSComCtl2.DTPicker dtpFEntAl 
         Height          =   315
         Left            =   2175
         TabIndex        =   2
         Top             =   300
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   42185
      End
      Begin MSComCtl2.DTPicker dtpFEntDel 
         Height          =   315
         Left            =   495
         TabIndex        =   1
         Top             =   300
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   42185
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   135
         TabIndex        =   13
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1935
         TabIndex        =   12
         Top             =   360
         Width           =   195
      End
   End
   Begin VB.TextBox txtCliente 
      Height          =   315
      Left            =   960
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
   Begin VB.CommandButton btnImprimirPreProgramacion 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pre-Programación"
      Height          =   500
      Left            =   7800
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   0
      Visible         =   0   'False
      Width           =   1680
   End
   Begin FPSpreadADO.fpSpread sprSel 
      Height          =   4320
      Left            =   45
      TabIndex        =   25
      Top             =   6960
      Width           =   16065
      _Version        =   524288
      _ExtentX        =   28337
      _ExtentY        =   7620
      _StockProps     =   64
      ColsFrozen      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   61
      MaxRows         =   1
      SpreadDesigner  =   "frmProgramacionEditadable.frx":3A3E
   End
   Begin FPSpreadADO.fpSpread sprDisp 
      Height          =   4320
      Left            =   75
      TabIndex        =   28
      Top             =   1800
      Width           =   16065
      _Version        =   524288
      _ExtentX        =   28337
      _ExtentY        =   7620
      _StockProps     =   64
      ColsFrozen      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   61
      MaxRows         =   1
      SpreadDesigner  =   "frmProgramacionEditadable.frx":5677
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Maquilador:"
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
      Height          =   255
      Left            =   2850
      TabIndex        =   44
      Top             =   6465
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.Label lblMaquilador 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   5370
      TabIndex        =   43
      Top             =   6435
      Visible         =   0   'False
      Width           =   3495
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Pedido:"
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
      Left            =   150
      TabIndex        =   14
      Top             =   600
      Width           =   675
   End
   Begin VB.Label lblTotParesDisp 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000FF00&
      Height          =   255
      Left            =   11250
      TabIndex        =   10
      Top             =   45
      Width           =   975
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Tot. Disp.:"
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
      Height          =   255
      Left            =   10200
      TabIndex        =   9
      Top             =   45
      Width           =   975
   End
   Begin VB.Label lblTotParesSel 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0"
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
      Height          =   255
      Left            =   11235
      TabIndex        =   8
      Top             =   330
      Width           =   975
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Tot. Sel.:"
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
      Height          =   255
      Left            =   10215
      TabIndex        =   7
      Top             =   330
      Width           =   975
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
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
      Left            =   150
      TabIndex        =   6
      Top             =   180
      Width           =   675
   End
   Begin VB.Label lblCliente 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2325
      TabIndex        =   5
      Top             =   180
      Width           =   4230
   End
End
Attribute VB_Name = "frmProgramacionEditable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim varRenSel As Double
Private Sub marcarPreprog()
    
End Sub

Private Sub OcultarDist()
    Dim c As Integer
    
    With sprSel
        If .MaxRows > 0 Then
            For c = 18 To .MaxCols
                .ColWidth(c) = 0
            Next
        End If
    End With
    
    With sprDisp
        If .MaxRows > 0 Then
            For c = 17 To .MaxCols
                .ColWidth(c) = 0
            Next
        End If
    End With
End Sub

Private Sub MostrarDist()
    Dim c As Integer
    Dim r As Double
    Dim varPrs As Double
    
    With sprSel
        If .MaxRows > 0 Then
            For c = 18 To .MaxCols
                .Col = c
                varPrs = 0
                
                For r = 1 To .MaxRows
                    .Row = r
                    varPrs = varPrs + Val(Format(.Text, "#0"))
                Next
                
                If varPrs > 0 Then .ColWidth(c) = 4 Else .ColWidth(c) = 0
            Next
        End If
    End With
    
    With sprDisp
        If .MaxRows > 0 Then
            For c = 17 To .MaxCols
                .Col = c
                varPrs = 0
                
                For r = 1 To .MaxRows
                    .Row = r
                    varPrs = varPrs + Val(Format(.Text, "#0"))
                Next
                If varPrs > 0 Then .ColWidth(c) = 4 Else .ColWidth(c) = 0
            Next
        End If
    End With
End Sub

Private Sub CalculaSemanayAño()
    Dim varSemana As Integer

    txtSemana = Format(dtpFProduccion.Value, "WW")
    txtaño = Format(dtpFProduccion.Value, "yyyy")
End Sub

Private Sub SumaParesSel()
    Dim varPares As Double
    Dim r As Double

    varPares = 0

    With sprSel
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 12: varPares = varPares + Val(.Text)
            Next
        End If
    End With

    lblTotParesSel = Format(varPares, "#,##0")
End Sub

Private Sub SumaParesDisp()
    Dim varPares, varParesSel As Double
    Dim r As Double

    varPares = 0

    With sprDisp
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 11: varPares = varPares + Val(.Text)
            Next
        End If
    End With

'    ' sumo los seleccionados para descontarlos del total que hay en el grid de disponibles
'    With sprSel
'        If .MaxRows > 0 Then
'            For r = 1 To .MaxRows
'                .Row = r
'                .Col = 14: varParesSel = varParesSel + Val(.Text)
'            Next
'        End If
'    End With
'
'    lblTotParesDisp = Format(varPares - varParesSel, "#,##0")
    lblTotParesDisp = Format(varPares, "#,##0")
End Sub

Private Sub LlenaDisponibles()
    
    Dim rs As ADODB.Recordset
    Dim rsDP As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsDP = New ADODB.Recordset
    
    Dim r As Double
    Dim varFiltro As String
    Dim varOrdenG As String
    
    sprDisp.MaxRows = 0
    sprSel.MaxRows = 0
    
    ' ISRA 2020/06/15
    rs.Open "select distinct pedido, renped from prelotificado", de.cn, adOpenKeyset, adLockReadOnly
    rsDP.Open " select distinct e.pedido, d.renglon " & _
            "from EncPedidos e " & _
            "inner join DetPedidos d on e.Pedido = d.Pedido " & _
            "where e.Estatus = 'A' and d.Estatus = 'A' and Lotificado = 'NO' and PreLotificado = 'SI'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <> rsDP.RecordCount Then
        MsgBox "Existe una inconsistencia de datos en la programación, se reiniciará esta por lo que se debe hacer nuevamente la selección de pedidos a programar.", vbCritical, "¡¡  A D V E R T E N C I A   !!"
        ' si los pedidos y renglones no cuadran entre la tabla de prelotificado y el estatus de prelotificado en la tabla de detpedidos, hay una inconsistencia de datos, no debería de pasar pereo ya me pasó, este proceso es para detectar el error y corregirlo de forma automática y con eso asegurarme que cuadre
        de.cn.Execute "delete prelotificado"
        de.cn.Execute "update detpedidos set prelotificado = 'NO' where lotificado = 'NO'"
    End If
    rs.Close
    
    If Val(txtPedido) > 0 Then  ' si se quiere filtrar por pedido no se considera entonces el rango de fechas ni el filtro del cliente
        varFiltro = varFiltro & " and dp.pedido = " & Val(txtPedido)
    Else
        ' PARA SQL
        varFiltro = " and (ep.FEntrega >= '" & FechaFormatoSQL(dtpFEntDel.Value) & "' and ep.FEntrega <= '" & FechaFormatoSQL(dtpFEntAl.Value) & "')"
        ' PARA ACCES
        'varFiltro = " and (e.fentrega >= DATEVALUE('" & dtpFEntDel.Value & "') and e.fentrega <= DATEVALUE('" & dtpFEntAl.Value & "'))"
        
        If Trim(txtCliente) <> "" Then varFiltro = varFiltro & " and c.cvecliente = " & Val(txtCliente)
    End If
    If optOrPedido Then
        varOrdenG = " order by Dp.PEDIDO, Dp.RENGLON "
    Else
        varOrdenG = " order by e.estilo,cr.cvecorrida,cb.cvecombinacion,c.cvecliente,dp.pedido,dp.renglon "
    End If
    rs.Open "select  c.cvecliente, ep.preexplosionado, c.Cliente, rs.cveRazonSocial, rs.RazonSocial, dp.pedido, ep.referenciacte, dp.Renglon, DP.PRODUCTO, e.cveEstilo, e.estilo, " & _
        "cr.cveCorrida, cr.Corrida, cb.cveCombinacion, cb.Combinacion, dp.TotPrsRen, dp.PedCte, ep.FEntrega, ep.Observaciones, dp.obsren  " & _
        ", dp.p10, dp.p105, dp.p11, dp.p115, dp.p12, dp.p125, dp.p13, dp.p135, dp.p14, dp.p145, dp.p15, dp.p155, dp.p16, dp.p165, dp.p17, dp.p175, dp.p18, dp.p185, dp.p19, dp.p195, dp.p20, dp.p205, dp.p21, dp.p215 " & _
        ", dp.p22, dp.p225, dp.p23, dp.p235, dp.p24, dp.p245, dp.p25, dp.p255, dp.p26, dp.p265, dp.p27, dp.p275, dp.p28, dp.p285, dp.p29, dp.p295, dp.p30, dp.p305, dp.p31, dp.p315 " & _
        "from detpedidos dp " & _
        "inner join EncPedidos ep on dp.Pedido = ep.Pedido " & _
        "left join RazonesSociales rs on ep.Cliente = rs.Cliente and ep.RazonSocial = rs.cveRazonSocial " & _
        "left join Clientes c on ep.Cliente = c.cveCliente " & _
        "inner join Productos p on dp.Producto = p.cveProducto " & _
        "left join Estilos e on p.Estilo = e.cveEstilo " & _
        "left join Corridas cr on p.Corrida = cr.cveCorrida " & _
        "left join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "where  dp.estatus = 'A' and ep.estatus = 'A' and dp.lotificado <> 'SI' and dp.prelotificado = 'NO' " & varFiltro & _
        " " & varOrdenG & " ", de.cn, adOpenKeyset, adLockReadOnly
'Dp.PEDIDO, Dp.RENGLON
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDisp
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!cvecliente
                .Col = 2: .Text = rs!cliente
                .Col = 3: .Text = rs!CveRazonSocial
                .Col = 4: .Text = rs!RazonSocial
                .Col = 5: .Text = rs!pedido
                .Col = 6: .Text = rs!renglon
                .Col = 7: .Text = rs!producto
                .Col = 8: .Text = rs!Estilo
                .Col = 9: .Text = rs!Corrida
                .Col = 10: .Text = rs!Combinacion
                .Col = 11: .Text = rs!totprsren
                .Col = 12: .Text = rs!referenciacte
                .Col = 13: .Text = rs!FEntrega
                .Col = 15: .Text = rs!obsren
                
                ' detalle
                .Col = 17: If rs!p10 > 0 Then .Text = rs!p10
                .Col = 18: If rs!p105 > 0 Then .Text = rs!p105
                .Col = 19: If rs!p11 > 0 Then .Text = rs!p11
                .Col = 29: If rs!p115 > 0 Then .Text = rs!p115
                .Col = 21: If rs!p12 > 0 Then .Text = rs!p12
                .Col = 22: If rs!p125 > 0 Then .Text = rs!p125
                .Col = 23: If rs!p13 > 0 Then .Text = rs!p13
                .Col = 24: If rs!p135 > 0 Then .Text = rs!p135
                .Col = 25: If rs!p14 > 0 Then .Text = rs!p14
                .Col = 26: If rs!p145 > 0 Then .Text = rs!p145
                .Col = 27: If rs!p15 > 0 Then .Text = rs!p15
                .Col = 28: If rs!p155 > 0 Then .Text = rs!p155
                .Col = 29: If rs!p16 > 0 Then .Text = rs!p16
                .Col = 30: If rs!p165 > 0 Then .Text = rs!p165
                .Col = 31: If rs!p17 > 0 Then .Text = rs!p17
                .Col = 32: If rs!p175 > 0 Then .Text = rs!p175
                .Col = 33: If rs!p18 > 0 Then .Text = rs!p18
                .Col = 34: If rs!p185 > 0 Then .Text = rs!p185
                .Col = 35: If rs!p19 > 0 Then .Text = rs!p19
                .Col = 36: If rs!p195 > 0 Then .Text = rs!p195
                .Col = 37: If rs!p20 > 0 Then .Text = rs!p20
                .Col = 38: If rs!p205 > 0 Then .Text = rs!p205
                .Col = 39: If rs!p21 > 0 Then .Text = rs!p21
                .Col = 40: If rs!p215 > 0 Then .Text = rs!p215
                .Col = 41: If rs!p22 > 0 Then .Text = rs!p22
                .Col = 42: If rs!p225 > 0 Then .Text = rs!p225
                .Col = 43: If rs!p23 > 0 Then .Text = rs!p23
                .Col = 44: If rs!p235 > 0 Then .Text = rs!p235
                .Col = 45: If rs!p24 > 0 Then .Text = rs!p24
                .Col = 46: If rs!p245 > 0 Then .Text = rs!p245
                .Col = 47: If rs!p25 > 0 Then .Text = rs!p25
                .Col = 48: If rs!p255 > 0 Then .Text = rs!p255
                .Col = 49: If rs!p26 > 0 Then .Text = rs!p26
                .Col = 50: If rs!p265 > 0 Then .Text = rs!p265
                .Col = 51: If rs!p27 > 0 Then .Text = rs!p27
                .Col = 52: If rs!p275 > 0 Then .Text = rs!p275
                .Col = 53: If rs!p28 > 0 Then .Text = rs!p28
                .Col = 54: If rs!p285 > 0 Then .Text = rs!p285
                .Col = 55: If rs!p29 > 0 Then .Text = rs!p29
                .Col = 56: If rs!p295 > 0 Then .Text = rs!p295
                .Col = 57: If rs!p30 > 0 Then .Text = rs!p30
                .Col = 58: If rs!p305 > 0 Then .Text = rs!p305
                .Col = 59: If rs!p31 > 0 Then .Text = rs!p31
                .Col = 60: If rs!p315 > 0 Then .Text = rs!p315
                .Col = 61: .Text = rs!preexplosionado
                r = r + 1
                rs.MoveNext
            Loop
            Dim i As Integer, j
            For i = 1 To .MaxRows
                .Row = i
                .Col = 61
                If Val(.Text) = 1 Then
                    For j = 1 To 10
                        .Col = j
                        .BackColor = &HC0FFC0
                    Next j
                End If
            Next i

'            .ColWidth(1) = 0
'            .ColWidth(4) = 0
'            .ColWidth(6) = 0
'            .ColWidth(8) = 0
        End With
    Else
        MsgBox "No hay datos para mostrar", vbExclamation, "Mensaje"
    End If

End Sub

Private Sub LlenaSeleccionados()
    Dim rs As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
 
    Dim r As Integer
    Dim varFiltro As String

    sprSel.MaxRows = 0
    
    '  para mostrar lo que se ha seleccionado no se aplican filtros, esto para que sepan que es todo lo que ya se ha seleccionado sin importar el cliente o fecha de entrega
    ' se supone que todo lo que se ha seleccionado es pq se va a programar
    
'    If Val(txtPedido) > 0 Then
'        varFiltro = varFiltro & " and dp.pedido = " & Val(txtPedido)
'    Else
'        ' PARA SQL
'        varFiltro = " and (ep.fentrega >= '" & FechaFormatoSQL(dtpFEntDel.Value) & "' and ep.fentrega <= '" & FechaFormatoSQL(dtpFEntAl.Value) & "')"
'        ' PARA ACCES
'        'varFiltro = " and (e.fentrega >= DATEVALUE('" & dtpFEntDel.Value & "') and e.fentrega <= DATEVALUE('" & dtpFEntAl.Value & "'))"
'    End If
    
    ' 2020/06/19  Isra.  Nunca filtrar los pedidos que ya se agregaron al prelotificado, en punto que el usuario simpre vea que ya se ha seleccionado, no importa si es de otro cliente
    'If Trim(txtCliente) <> "" Then varFiltro = varFiltro & " and ep.cliente = '" & Trim(txtCliente) & "'"

    rs.Open "select  pl.lotetemp, c.cvecliente, c.Cliente, rs.cveRazonSocial, rs.RazonSocial, pl.pedido, ep.referenciacte, pl.RenPed, DP.PRODUCTO, e.cveEstilo, e.estilo, cr.cveCorrida, cr.Corrida, cb.cveCombinacion, cb.Combinacion, pl.TotPrs, dp.PedCte, ep.FEntrega, ep.Observaciones, dp.obsren, Totlote.TotPrsLote " & _
        ", pl.p10, pl.p105, pl.p11, pl.p115, pl.p12, pl.p125, pl.p13, pl.p135, pl.p14, pl.p145, pl.p15, pl.p155, pl.p16, pl.p165, pl.p17, pl.p175, pl.p18, pl.p185, pl.p19, pl.p195, pl.p20, pl.p205, pl.p21, pl.p215 " & _
        ", pl.p22, pl.p225, pl.p23, pl.p235, pl.p24, pl.p245, pl.p25, pl.p255, pl.p26, pl.p265, pl.p27, pl.p275, pl.p28, pl.p285, pl.p29, pl.p295, pl.p30, pl.p305, pl.p31, pl.p315 " & _
        "from PreLotificado pl " & _
        "inner join detpedidos dp on pl.pedido = dp.pedido and pl.renped = dp.renglon " & _
        "inner join EncPedidos ep on dp.Pedido = ep.Pedido " & _
        "left join RazonesSociales rs on ep.Cliente = rs.Cliente and ep.RazonSocial = rs.cveRazonSocial " & _
        "left join Clientes c on ep.Cliente = c.cveCliente " & _
        "inner join Productos p on dp.Producto = p.cveProducto " & _
        "left join Estilos e on p.Estilo = e.cveEstilo " & _
        "left join Corridas cr on p.Corrida = cr.cveCorrida " & _
        "left join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "inner join (select lotetemp, sum(totprs) as TotPrsLote from PreLotificado group by lotetemp) TotLote on pl.lotetemp = totlote.lotetemp " & _
        "where  dp.estatus = 'A' and ep.estatus = 'A' and dp.lotificado <> 'SI' and dp.prelotificado = 'SI' " & varFiltro & _
        " order by PL.lotetemp, dp.PEDIDO, dp.RENGLON ", de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprSel
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!lotetemp
                .Col = 2: .Text = rs!cvecliente
                .Col = 3: .Text = rs!cliente
                .Col = 4: .Text = rs!CveRazonSocial
                .Col = 5: .Text = rs!RazonSocial
                .Col = 6: .Text = rs!pedido
                .Col = 7: .Text = rs!renped
                .Col = 8: .Text = rs!producto
                .Col = 9: .Text = rs!Estilo
                .Col = 10: .Text = rs!Corrida
                .Col = 11: .Text = rs!Combinacion
                .Col = 12: .Text = rs!totprs
                .Col = 13: .Text = rs!totprslote
                .Col = 14: .Text = rs!referenciacte
                .Col = 15: .Text = rs!FEntrega
                .Col = 17: .Text = rs!obsren
                
                ' detalle
                .Col = 18: If rs!p10 > 0 Then .Text = rs!p10
                .Col = 19: If rs!p105 > 0 Then .Text = rs!p105
                .Col = 20: If rs!p11 > 0 Then .Text = rs!p11
                .Col = 21: If rs!p115 > 0 Then .Text = rs!p115
                .Col = 22: If rs!p12 > 0 Then .Text = rs!p12
                .Col = 23: If rs!p125 > 0 Then .Text = rs!p125
                .Col = 24: If rs!p13 > 0 Then .Text = rs!p13
                .Col = 25: If rs!p135 > 0 Then .Text = rs!p135
                .Col = 26: If rs!p14 > 0 Then .Text = rs!p14
                .Col = 27: If rs!p145 > 0 Then .Text = rs!p145
                .Col = 28: If rs!p15 > 0 Then .Text = rs!p15
                .Col = 29: If rs!p155 > 0 Then .Text = rs!p155
                .Col = 30: If rs!p16 > 0 Then .Text = rs!p16
                .Col = 31: If rs!p165 > 0 Then .Text = rs!p165
                .Col = 32: If rs!p17 > 0 Then .Text = rs!p17
                .Col = 33: If rs!p175 > 0 Then .Text = rs!p175
                .Col = 34: If rs!p18 > 0 Then .Text = rs!p18
                .Col = 35: If rs!p185 > 0 Then .Text = rs!p185
                .Col = 36: If rs!p19 > 0 Then .Text = rs!p19
                .Col = 37: If rs!p195 > 0 Then .Text = rs!p195
                .Col = 38: If rs!p20 > 0 Then .Text = rs!p20
                .Col = 39: If rs!p205 > 0 Then .Text = rs!p205
                .Col = 40: If rs!p21 > 0 Then .Text = rs!p21
                .Col = 41: If rs!p215 > 0 Then .Text = rs!p215
                .Col = 42: If rs!p22 > 0 Then .Text = rs!p22
                .Col = 43: If rs!p225 > 0 Then .Text = rs!p225
                .Col = 44: If rs!p23 > 0 Then .Text = rs!p23
                .Col = 45: If rs!p235 > 0 Then .Text = rs!p235
                .Col = 46: If rs!p24 > 0 Then .Text = rs!p24
                .Col = 47: If rs!p245 > 0 Then .Text = rs!p245
                .Col = 48: If rs!p25 > 0 Then .Text = rs!p25
                .Col = 49: If rs!p255 > 0 Then .Text = rs!p255
                .Col = 50: If rs!p26 > 0 Then .Text = rs!p26
                .Col = 51: If rs!p265 > 0 Then .Text = rs!p265
                .Col = 52: If rs!p27 > 0 Then .Text = rs!p27
                .Col = 53: If rs!p275 > 0 Then .Text = rs!p275
                .Col = 54: If rs!p28 > 0 Then .Text = rs!p28
                .Col = 55: If rs!p285 > 0 Then .Text = rs!p285
                .Col = 56: If rs!p29 > 0 Then .Text = rs!p29
                .Col = 57: If rs!p295 > 0 Then .Text = rs!p295
                .Col = 58: If rs!p30 > 0 Then .Text = rs!p30
                .Col = 59: If rs!p305 > 0 Then .Text = rs!p305
                .Col = 60: If rs!p31 > 0 Then .Text = rs!p31
                .Col = 61: If rs!p315 > 0 Then .Text = rs!p315
                
                r = r + 1
                rs.MoveNext
            Loop

'            .ColWidth(2) = 0
'            .ColWidth(5) = 0
'            .ColWidth(7) = 0
'            .ColWidth(9) = 0
        End With
    End If
End Sub

Private Sub btnAgrupar_Click()
    On Error GoTo error

    varRenSel = 0
    
    Dim varTrans As Boolean
    varTrans = False

    Dim r As Double
    Dim varProd As Double
    Dim varLoteTemp As Double
    Dim varPedido As Double
    Dim varRenPed As Double

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    With sprDisp
        If .MaxRows <= 0 Then MsgBox "No existen datos para procesar.", vbCritical, "Mensaje": Exit Sub
        varProd = 0
        
'        For r = .SelBlockRow To .SelBlockRow2
'            .Row = r
'            .Col = 16
'            .Value = True
'        Next
        
        ' valido que todos lo pedidos y renglones seleccionados tengan el mismo producto
        For r = 1 To .MaxRows
            .Row = r

            .Col = 16
            If .Value = True Then
                .Col = 7    ' producto

                If varProd <> 0 Then    ' cuando ya la variable tiene un valor
                    If varProd <> Val(.Text) Then MsgBox "Seleccionó renglones con diferente producto. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
                Else
                    ' si es el primer renglón seleccionado que se lee, solo le paso el producto a la variable, ya que esta debe estar todavía en cero por lo que no es necesario hacer validación alguna
                    varProd = Val(.Text)
                End If
            End If
        Next
        
        

        de.cn.BeginTrans
        varTrans = True

        ' actualizo con el lote temporal cada renglón seleccionado
        rs.Open "select isnull(max(lotetemp), 0) as LoteTemp from prelotificado", de.cn, adOpenKeyset, adLockReadOnly
        varLoteTemp = rs!lotetemp + 1

        For r = 1 To .MaxRows
            .Row = r

            .Col = 16
            If .Value = True Then
                .Col = 5: varPedido = Val(.Text)
                .Col = 6: varRenPed = Val(.Text)

                ' marco con el mismo lote todos los renglones seleccionados para agrupar
                de.cn.Execute "update detpedidos set prelotificado = 'SI' where pedido = " & varPedido & " and renglon = " & varRenPed
                ' inserto en prelotificado
                de.cn.Execute "insert prelotificado select " & varLoteTemp & ", pedido, renglon " & _
                    ", p10, p105, p11, p115, p12, p125, p13, p135, p14, p145, p15, p155, p16, p165, p17, p175, p18, p185, p19, p195 " & _
                    ", p20, p205, p21, p215, p22, p225, p23, p235, p24, p245, p25, p255, p26, p265, p27, p275, p28, p285, p29, p295 " & _
                    ", p30, p305, p31, p315 " & _
                    ", TotPrsRen, 'SI' " & _
                    "From DetPedidos " & _
                    "where pedido = " & varPedido & " and renglon = " & varRenPed
            End If
        Next

        de.cn.CommitTrans
        varTrans = False
        
        LlenaDisponibles
        LlenaSeleccionados
    
        SumaParesDisp
        SumaParesSel
        MostrarDist
    End With
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub btnBuscaMaquilado_Click()
  On Error GoTo error

    varAyudaCatalogo = "MaquilasProd"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtMaquilador = varcveAyuda
    txtMaquilador_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnCancelarSeleccion_Click()
    On Error GoTo error
    varRenSel = 0
    ' busco el lote que sigue, ya sea de la tabla de folios o busco el máximo de la tabla de programash

    Dim varTrans As Boolean


    Dim rs As ADODB.Recordset
    Dim rsDetPed As ADODB.Recordset


    Set rs = New ADODB.Recordset
    Set rsDetPed = New ADODB.Recordset

    Dim varPedido As Double
    Dim varPrograma As Double
    Dim varLoteTemp As Double
    
    Dim varRen As Integer
    'Dim varRenglon As String
    Dim r As Double

    de.cn.BeginTrans
    varTrans = True

    With sprSel
        For r = .SelBlockRow To .SelBlockRow2
            .Row = r
            .Col = 1: varLoteTemp = Val(.Text)
            .Col = 6: varPedido = Val(.Text)
            .Col = 7: varRen = Val(.Text)
            
            ' valido el detalle del pedido
            If rsDetPed.State = 1 Then rsDetPed.Close
            rsDetPed.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
            If rsDetPed.RecordCount > 0 Then

                If rsDetPed!lotificado = "SI" Then
                    MsgBox "Renglón   " & varRen & "  delpedido   " & varPedido & "   ya lotificado, no se permite su modificación. Actualice los datos en pantalla. Proceso cancelado.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            End If
            
            
            If rs.State = 1 Then rs.Close
            ' recupero todos los pedidos y renglones contenidos en el lote temporal
            rs.Open "select * from prelotificado where lotetemp = " & varLoteTemp, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                rs.MoveFirst
                Do While Not rs.EOF
                    de.cn.Execute "update detpedidos set lotetemp = 0, prelotificado = 'NO' where pedido = " & rs!pedido & " and renglon = " & rs!renped
                    ' Para cuando se agruparon varios pedidos y renglones en un solo lote
                    de.cn.Execute "delete prelotificado where lotetemp = " & varLoteTemp
                    ' Para cuando se desglosa un renglón de un solo pedido en varios lotes
                    de.cn.Execute "delete prelotificado where pedido = " & rs!pedido & " and renped = " & rs!renped
                    rs.MoveNext
                Loop
            End If
        Next

        de.cn.CommitTrans
        varTrans = False

        LlenaDisponibles
        LlenaSeleccionados
        SumaParesDisp
        SumaParesSel
        MostrarDist
    End With
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnDesglosar_Click()
    
    If varRenSel = 0 Then MsgBox "Indique el renglón a desglozar.", vbCritical, "Mensaje": Exit Sub
    
    Dim varPedido As Double
    Dim varRen As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    With frmDesglozaRenPedParaProg
        sprDisp.Row = varRenSel
        sprDisp.Col = 5: .lblPedido = Val(sprDisp.Text): varPedido = Val(sprDisp.Text)
        sprDisp.Col = 6: .lblREnglon = Val(sprDisp.Text): varRen = Val(sprDisp.Text)
        sprDisp.Col = 7: .lblProduto = Val(sprDisp.Text)
        sprDisp.Col = 8: .lblEstilo = Trim(sprDisp.Text)
        sprDisp.Col = 10: .lblCombinacion = Trim(sprDisp.Text)
        
        ' lleno la distribución
        rs.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            With .sprOrigen
                .MaxRows = 0
                .MaxRows = 2
                .Row = 1
                
                .Col = 1: If rs!p10 > 0 Then .Text = rs!p10 Else .Text = ""
                .Col = 2: If rs!p105 > 0 Then .Text = rs!p105 Else .Text = ""
                .Col = 3: If rs!p11 > 0 Then .Text = rs!p11 Else .Text = ""
                .Col = 4: If rs!p115 > 0 Then .Text = rs!p115 Else .Text = ""
                .Col = 5: If rs!p12 > 0 Then .Text = rs!p12 Else .Text = ""
                .Col = 6: If rs!p125 > 0 Then .Text = rs!p125 Else .Text = ""
                .Col = 7: If rs!p13 > 0 Then .Text = rs!p13 Else .Text = ""
                .Col = 8: If rs!p135 > 0 Then .Text = rs!p135 Else .Text = ""
                .Col = 9: If rs!p14 > 0 Then .Text = rs!p14 Else .Text = ""
                .Col = 10: If rs!p145 > 0 Then .Text = rs!p145 Else .Text = ""
                .Col = 11: If rs!p15 > 0 Then .Text = rs!p15 Else .Text = ""
                .Col = 12: If rs!p155 > 0 Then .Text = rs!p155 Else .Text = ""
                .Col = 13: If rs!p16 > 0 Then .Text = rs!p16 Else .Text = ""
                .Col = 14: If rs!p165 > 0 Then .Text = rs!p165 Else .Text = ""
                .Col = 15: If rs!p17 > 0 Then .Text = rs!p17 Else .Text = ""
                .Col = 16: If rs!p175 > 0 Then .Text = rs!p175 Else .Text = ""
                .Col = 17: If rs!p18 > 0 Then .Text = rs!p18 Else .Text = ""
                .Col = 18: If rs!p185 > 0 Then .Text = rs!p185 Else .Text = ""
                .Col = 19: If rs!p19 > 0 Then .Text = rs!p19 Else .Text = ""
                .Col = 20: If rs!p195 > 0 Then .Text = rs!p195 Else .Text = ""
                .Col = 21: If rs!p20 > 0 Then .Text = rs!p20 Else .Text = ""
                .Col = 22: If rs!p205 > 0 Then .Text = rs!p205 Else .Text = ""
                .Col = 23: If rs!p21 > 0 Then .Text = rs!p21 Else .Text = ""
                .Col = 24: If rs!p215 > 0 Then .Text = rs!p215 Else .Text = ""
                .Col = 25: If rs!p22 > 0 Then .Text = rs!p22 Else .Text = ""
                .Col = 26: If rs!p225 > 0 Then .Text = rs!p225 Else .Text = ""
                .Col = 27: If rs!p23 > 0 Then .Text = rs!p23 Else .Text = ""
                .Col = 28: If rs!p235 > 0 Then .Text = rs!p235 Else .Text = ""
                .Col = 29: If rs!p24 > 0 Then .Text = rs!p24 Else .Text = ""
                .Col = 30: If rs!p245 > 0 Then .Text = rs!p245 Else .Text = ""
                .Col = 31: If rs!p25 > 0 Then .Text = rs!p25 Else .Text = ""
                .Col = 32: If rs!p255 > 0 Then .Text = rs!p255 Else .Text = ""
                .Col = 33: If rs!p26 > 0 Then .Text = rs!p26 Else .Text = ""
                .Col = 34: If rs!p265 > 0 Then .Text = rs!p265 Else .Text = ""
                .Col = 35: If rs!p27 > 0 Then .Text = rs!p27 Else .Text = ""
                .Col = 36: If rs!p275 > 0 Then .Text = rs!p275 Else .Text = ""
                .Col = 37: If rs!p28 > 0 Then .Text = rs!p28 Else .Text = ""
                .Col = 38: If rs!p285 > 0 Then .Text = rs!p285 Else .Text = ""
                .Col = 39: If rs!p29 > 0 Then .Text = rs!p29 Else .Text = ""
                .Col = 40: If rs!p295 > 0 Then .Text = rs!p295 Else .Text = ""
                .Col = 41: If rs!p30 > 0 Then .Text = rs!p30 Else .Text = ""
                .Col = 42: If rs!p305 > 0 Then .Text = rs!p305 Else .Text = ""
                .Col = 43: If rs!p31 > 0 Then .Text = rs!p31 Else .Text = ""
                .Col = 44: If rs!p315 > 0 Then .Text = rs!p315 Else .Text = ""
                .Col = 45: .Text = Format(rs!totprsren, "#,##0")
            End With
            
            .lblTotalOrigen = Format(rs!totprsren, "#,##0")
        Else
            MsgBox "No se localiza detalle del renglón.", vbCritical, "Mensaje"
        End If
        
        .Show 1
        MostrarDist
    End With
End Sub

Private Sub btnEnviaAProgramacion_Click()
    On Error GoTo error
    Dim varTrans As Boolean
     Dim VarSinAvances, VarMaquilador
    'antes que nada checa si son lotes sin avances
    If chkSA.Enabled Then
        If chkSA.Value = 1 Then
            MsgBox "Esta Intentando generar una programacion PARA MAQUILA COMPLETA, se requiere autorizacion.", vbInformation, "NOTIFICACION"
            
            varProceso = "SinAvances"
            frmContraseña.Show 1
            If varAutorizado <> "AUTORIZADO" Then MsgBox "Usuario sin permisos para LOTES CON MAQUILA COMPLETA. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
            VarSinAvances = 1
            VarMaquilador = Trim(txtMaquilador)
            
        Else
            VarSinAvances = 0
            VarMaquilador = 0
        End If
    Else
        VarSinAvances = chkSA.Value
    End If
    
    If chkSA.Value = 1 Then
        If Trim(txtMaquilador) = "" Then
            MsgBox "Seleccione un Maquilador", vbCritical, "CCalzado"
            Exit Sub
        
        End If
    
    End If
    
    varTrans = False
    Dim varOrdenLotificacion As String
    
    Dim varLote As Double
    Dim varLoteI As Double
    Dim varPrograma As Double
    Dim varPedido As Double
    Dim varRenPed As Integer
    
    Dim rs As ADODB.Recordset
    Dim rsDetPed As ADODB.Recordset
    Dim rsSel As ADODB.Recordset
    Dim rsSelDet As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsDetPed = New ADODB.Recordset
    Set rsSel = New ADODB.Recordset
    Set rsSelDet = New ADODB.Recordset
    
    Dim r As Double
    
    varTrans = False
    If optLotificarPorSeleccion = False And optLotificarPorEstilo = False Then MsgBox "Selecciones el orden para generar los lotes.", vbCritical, "Mensaje": Exit Sub
    
    If optLotificarPorSeleccion Then If MsgBox("Los lotes se generarán conforme se seleccionaron los pedidos, ¿Desea continuar?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    If optLotificarPorEstilo Then If MsgBox("Los lotes se generarán ordenando la selección por estilo, corrida y combinación, ¿Desea continuar?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    If Len(Trim(txtaño)) <> 4 Then MsgBox "Longitud del año inválida. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtSemana) < 1 Then MsgBox "La semana minima permirida es 1. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    If MsgBox("¿Desea Generar la lotificación?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡C O N F I R M A C I Ó N") = vbNo Then Exit Sub
    If Val(txtaño) < 2000 Or Val(txtaño) > 3000 Then MsgBox "Año no permitido", vbCritical, "Mensaje": Exit Sub
    
    If Val(txtaño) < AñoServidor Then MsgBox "El año debe ser mayor o igual a  " & AñoServidor & ". Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    'If Val(txtSemana) < SemanaServidor Then MsgBox "La semana debe ser mayor o igual a  " & SemanaServidor & ". Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    If MsgBox("Confirme que desea generar los lotes para el " & vbCr & vbCr & "Año   " & Val(txtaño) & vbCr & "Semana   " & Val(txtSemana) & vbCr & "Inicio de producción  :   " & dtpFProduccion.Value, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    ' refresco la información que está en pantalla por si acaso algún otro usuario abrió este mismo módulo y ya hizo cambios.
    LlenaDisponibles
    LlenaSeleccionados
    
    SumaParesDisp
    SumaParesSel
    
    ' recupero solo los número de lotes temporales generados
    
    ' con la siguiente consulta se lotifica conforme se fueron seleccionando los renglones a lotificar
    'rsSel.Open "select distinct lotetemp from prelotificado order by lotetemp", de.cn, adOpenKeyset, adLockReadOnly
    
    If optLotificarPorEstilo Then varOrdenLotificacion = " order by vwp.Estilo, vwp.Corrida, vwp.Combinacion, p.LoteTemp"
    If optLotificarPorSeleccion Then varOrdenLotificacion = " order by p.lotetemp "
    
    rsSel.Open "select distinct vwp.Estilo, vwp.Corrida, vwp.Combinacion, p.LoteTemp " & _
        "from PreLotificado p " & _
        "inner join DetPedidos dp on p.Pedido = dp.Pedido and p.RenPed = dp.Renglon " & _
        "inner join vwProductos vwP on dp.producto = vwp.cveproducto " & _
        varOrdenLotificacion, de.cn, adOpenKeyset, adLockReadOnly
            
       
        
    If rsSel.RecordCount > 0 Then
        rsSel.MoveFirst
        
        ' valido los pedidos antes de generar los lotes
        Do While Not rsSel.EOF
            If rsSelDet.State = 1 Then rsSelDet.Close
            ' recupero los registros generados del lote temporal, esto para cuando se agrupa o desgloza pedidos y renglones
            rsSelDet.Open "select * from prelotificado where lotetemp = " & rsSel!lotetemp, de.cn, adOpenKeyset, adLockReadOnly
            If rsSelDet.RecordCount > 0 Then
                Do While Not rsSelDet.EOF
                    ' valido el encabezado del pedido
                    If rs.State = 1 Then rs.Close
                    rs.Open "select * from encpedidos where pedido = " & rsSelDet!pedido, de.cn, adOpenKeyset, adLockReadOnly
                    If rs.RecordCount > 0 Then
                        If rs!Estatus <> "A" Then MsgBox "Pedido   " & rsSelDet!pedido & "   con estatus diferente a activo. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    Else
                        MsgBox "No se localiza el pedido   " & rsSelDet!pedido & ".  Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    End If
            
                    ' valido el detalle del pedido
                    If rsDetPed.State = 1 Then rsDetPed.Close
                    rsDetPed.Open "select * from detpedidos where pedido = " & rsSelDet!pedido & " and renglon = " & rsSelDet!renped, de.cn, adOpenKeyset, adLockReadOnly
                    If rsDetPed.RecordCount > 0 Then
                        If rsDetPed!Estatus <> "A" Then MsgBox "Renglón  " & rsSelDet!renped & "  del pedido  " & rsSelDet!pedido & "  tiene estatus diferente a activo. No se permite su programación.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                        If rsDetPed!lotificado = "SI" Then MsgBox "El renglón   " & rsDetPed!renglon & "   del pedido   " & rsDetPed!pedido & "   ya se lotificó con anterioridad. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    Else
                        MsgBox "Error al localizar el detalle del pedido  " & rsDetPed!pedido & "  renglón  " & rsDetPed!renglon & " . Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    End If
                    
                    rsSelDet.MoveNext
                Loop
            Else
                MsgBox "Error al localizar el pedido  " & rsSel!lotetemp & "  seleccionado para lotificar. Proceso cancelado. ", vbCritical, "Mensaje"
                de.cn.RollbackTrans
                Exit Sub
            End If
            
            rsSel.MoveNext
        Loop
        rs.Close
        
        
        ' busco el lote que sigue
        rs.Open "select isnull(max(lote), 0) as Lote from lotes where año = " & Val(txtaño), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If rs!LOTE = 0 Then
                varLote = Right(Trim(txtaño), 2) & Format(1, "0000#")
                varLoteI = Right(Trim(txtaño), 2) & Format(1, "0000#")
            Else
                varLote = rs!LOTE + 1
                varLoteI = rs!LOTE + 1
            End If
        Else
            ' si no hay lotes del año seleccionado
            varLote = Right(Trim(txtaño), 2) & Format(1, "0000#")
            varLoteI = Right(Trim(txtaño), 2) & Format(1, "0000#")
        End If
        rs.Close
           
        ' Busco el Programa
        rs.Open "select isnull(max(programa), 0) + 1 as Programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
        varPrograma = rs!Programa
              
        rsSel.MoveFirst
        
        ' genero los lotes
        Do While Not rsSel.EOF
            If rsSelDet.State = 1 Then rsSelDet.Close
            ' recupero los registros generados del lote temporal recuperado el rssel
            rsSelDet.Open "select * from prelotificado where lotetemp = " & rsSel!lotetemp, de.cn, adOpenKeyset, adLockReadOnly
            If rsSelDet.RecordCount > 0 Then
                Do While Not rsSelDet.EOF
                    ' si el consecutivo del lote rebasa los 99999 ya no se permite continuar, tendrán que programarlo en el siguente año
                    If Right(varLote, 5) > 99999 Then MsgBox "Se ha superado la cantidad de lotes permitidos por año, debe lotificarlos con el año siguiente. Prceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                    
                    de.cn.Execute "insert lotes values (" & Val(txtaño) & ", " & Val(txtSemana) & " ," & varPrograma & ", " & varLote & ", " & rsSelDet!pedido & ", " & rsSelDet!renped & ", 0, 'A', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFProduccion.Value) & "', " & rsSelDet!p10 & ", " & rsSelDet!p105 & ", " & rsSelDet!p11 & ", " & rsSelDet!p115 & ", " & rsSelDet!p12 & ", " & rsSelDet!p125 & ", " & rsSelDet!p13 & ", " & rsSelDet!p135 & ", " & rsSelDet!p14 & ", " & rsSelDet!p145 & ", " & rsSelDet!p15 & ", " & rsSelDet!p155 & ", " & rsSelDet!p16 & ", " & rsSelDet!p165 & ", " & rsSelDet!p17 & ", " & rsSelDet!p175 & ", " & rsSelDet!p18 & ", " & rsSelDet!p185 & ", " & rsSelDet!p19 & ", " & rsSelDet!p195 & ", " & _
                        rsSelDet!p20 & ", " & rsSelDet!p205 & ", " & rsSelDet!p21 & ", " & rsSelDet!p215 & ", " & rsSelDet!p22 & ", " & rsSelDet!p225 & ", " & rsSelDet!p23 & ", " & rsSelDet!p235 & ", " & rsSelDet!p24 & ", " & rsSelDet!p245 & ", " & rsSelDet!p25 & ", " & rsSelDet!p255 & ", " & rsSelDet!p26 & ", " & rsSelDet!p265 & ", " & rsSelDet!p27 & ", " & rsSelDet!p275 & ", " & rsSelDet!p28 & ", " & rsSelDet!p285 & ", " & rsSelDet!p29 & ", " & rsSelDet!p295 & ", " & rsSelDet!p30 & ", " & rsSelDet!p305 & ", " & rsSelDet!p31 & ", " & rsSelDet!p315 & ", " & rsSelDet!totprs & ", " & rsSelDet!totprs & ", '" & rsSelDet!agrupado & "', " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101'," & VarSinAvances & "," & VarMaquilador & ")"
                        
                    de.cn.Execute "update detpedidos  set lotificado = 'SI' where pedido = " & rsSelDet!pedido & " and renglon = " & rsSelDet!renped
                    
                    rsSelDet.MoveNext
                Loop
            Else
                MsgBox "Error al localizar los registros del lote temporal  :  " & rsSel!lotetemp & ".  Proceso cancelado.", vbCritical, "Mensaje"
                de.cn.RollbackTrans
                Exit Sub
            End If
            
            varLote = varLote + 1
            rsSel.MoveNext
        Loop
    Else
        MsgBox "No se localizan datos para lotificar.", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    
    ' limpio la tabla del prelotificado para iniciar una nueva selección
    de.cn.Execute "delete prelotificado"
    
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Programación generada correctamente." & vbCr & vbCr & "Año  :  " & txtaño & vbCr & "Semana  :  " & txtSemana & vbCr & "Programa  :  " & varPrograma & vbCr & "Lotes de  :  " & varLoteI & "   al   " & varLote - 1 & vbCr & "Inicio de producción  :  " & dtpFProduccion.Value, vbInformation, "Mensaje"
    
    lblTotParesDisp = "0"
    lblTotParesSel = "0"
    chkSA = 0
    txtMaquilador = ""
    lblMaquilador = ""
    LlenaDisponibles
    LlenaSeleccionados
    SumaParesSel
    SumaParesDisp
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    If dtpFEntDel.Value > dtpFEntAl.Value Then MsgBox "La fecha de inicial debe ser menor o igual a la fecha final", vbCritical, "Mensaje": Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    LlenaDisponibles
    LlenaSeleccionados
    
    de.cn.CommitTrans
    varTrans = False
    
    SumaParesDisp
    SumaParesSel
    varRenSel = 0
    
    MostrarDist
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrarDist_Click()
    MostrarDist
End Sub

Private Sub btnOcultaDist_Click()
    OcultarDist
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnSeleccionar_Click()
    On Error GoTo error
    varRenSel = 0
    ' busco el lote que sigue, ya sea de la tabla de folios o busco el máximo de la tabla de programash

    Dim varTrans As Boolean

    Dim rsLote As ADODB.Recordset
    Dim rsMObra As ADODB.Recordset
    Dim rsProducto As ADODB.Recordset
    Dim rsPed As ADODB.Recordset
    Dim rsDetPed As ADODB.Recordset
    Dim rsCostos As ADODB.Recordset

    Set rsLote = New ADODB.Recordset
    Set rsMObra = New ADODB.Recordset
    Set rsProducto = New ADODB.Recordset
    Set rsPed = New ADODB.Recordset
    Set rsDetPed = New ADODB.Recordset
    Set rsCostos = New ADODB.Recordset

    Dim varLoteTemp As Double
    Dim varPedido As Double
    Dim varPrograma As Double
    Dim varRen As Integer
    'Dim varEstilo As String
    'Dim varCor As Integer
    'Dim varComb As Integer
    Dim varRenglon As String
    Dim r As Double

    de.cn.BeginTrans
    varTrans = True

    With sprDisp
        rsLote.Open "select isnull(MAX(LoteTemp),0) + 1 as varLoteTemp from prelotificado ", de.cn, adOpenKeyset, adLockReadOnly
        varLoteTemp = rsLote!varLoteTemp

        For r = .SelBlockRow To .SelBlockRow2
            .Row = r

            .Col = 5: varPedido = Val(.Text)
            .Col = 6: varRen = Val(.Text)
            '.Col = 8: varEstilo = Trim(.Text)
            '.Col = 10: varCor = Val(.Text)
            '.Col = 12: varComb = Val(.Text)

            ' verifico que el producto tenga consumos
            If rsProducto.State = 1 Then rsProducto.Close
            rsProducto.Open "select producto from DetPedidos  where Pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
            If rsProducto.RecordCount <= 0 Then MsgBox "Error al localizar el producto del pedido  :  " & varPedido & ",  renglón  :  " & varRen, vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub

            If rsCostos.State = 1 Then rsCostos.Close
            rsCostos.Open "select * from ConsumosXPieza where Producto = " & rsProducto!producto, de.cn, adOpenKeyset, adLockReadOnly
            If rsCostos.RecordCount <= 0 Then
                MsgBox "Producto " & rsProducto!producto & " sin consumos. No se permite su programación", vbCritical, "Mensaje"
                de.cn.RollbackTrans
                Exit Sub
            End If

            ' verifico que el producto tenga costos de mano de obra
            If rsMObra.State = 1 Then rsMObra.Close
            rsMObra.Open "select * from MObra where producto = " & rsProducto!producto, de.cn, adOpenKeyset, adLockReadOnly
            If rsMObra.RecordCount <= 0 Then
                MsgBox "Producto " & rsProducto!producto & " sin costo de mano de obra. ", vbExclamation, "Mensaje"
            End If

            ' verifico que no hayan cancelado el pedido
            If rsPed.State = 1 Then rsPed.Close
            rsPed.Open "select * from encpedidos where pedido = " & varPedido, de.cn, adOpenKeyset, adLockReadOnly
            If rsPed.RecordCount > 0 Then
                If rsPed!Estatus <> "A" Then
                    MsgBox "Pedido con estatus diferente a activo. Verifique estatus.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            End If

            ' verifico que no hayan cancelado el renglón de pedido
            If rsDetPed.State = 1 Then rsDetPed.Close
            rsDetPed.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
            If rsDetPed.RecordCount > 0 Then
                If rsDetPed!Estatus <> "A" Then
                    MsgBox "Renglón de pedido con estatus diferente a activo. Verifique estatus.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            End If

            'de.cn.Execute "update detpedidos set lotetemp = " & varLoteTemp & ", FactorDivisorEnProg = 1 where pedido = " & varPedido & " and renglon = " & varRen
            
            ' actualizo el detalle del pedido
            de.cn.Execute "update detpedidos set prelotificado = 'SI' where pedido = " & varPedido & " and renglon = " & varRen
            
            ' inserto en prelotificado
            de.cn.Execute "insert prelotificado select " & varLoteTemp & ", pedido, renglon " & _
                ", p10, p105, p11, p115, p12, p125, p13, p135, p14, p145, p15, p155, p16, p165, p17, p175, p18, p185, p19, p195 " & _
                ", p20, p205, p21, p215, p22, p225, p23, p235, p24, p245, p25, p255, p26, p265, p27, p275, p28, p285, p29, p295 " & _
                ", p30, p305, p31, p315 " & _
                ", TotPrsRen, 'NO' " & _
                "From DetPedidos " & _
                "where pedido = " & varPedido & " and renglon = " & varRen


            varLoteTemp = varLoteTemp + 1
        Next

        de.cn.CommitTrans
        varTrans = False

        LlenaDisponibles
        LlenaSeleccionados
        SumaParesDisp
        SumaParesSel
        MostrarDist
    End With
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub btnSelNinguno_Click()
    Dim r As Double
    
    With sprDisp
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 16: .Value = False
            Next
        End If
    End With
End Sub

Private Sub btnSelTodo_Click()
    Dim r As Double
    
    With sprDisp
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 16: .Value = True
            Next
        End If
    End With
End Sub

Private Sub chkSA_Click()
If chkSA = 1 Then
    txtMaquilador.Visible = True
    btnBuscaMaquilado.Visible = True
    Label1.Visible = True
    lblMaquilador.Visible = True
    txtMaquilador = ""
    lblMaquilador = ""
Else
    txtMaquilador.Visible = False
    btnBuscaMaquilado.Visible = False
    txtMaquilador = ""
    lblMaquilador = ""
    Label1.Visible = False
    lblMaquilador.Visible = False

End If
End Sub

Private Sub dtpFProduccion_Change()
    CalculaSemanayAño
End Sub

Private Sub dtpFProduccion_Click()
    CalculaSemanayAño
End Sub

Private Sub Form_Activate()
    btnMostrar_Click
End Sub

Private Sub Form_Load()
    On Error GoTo error
    dtpFEntDel.Value = Date - 30
    dtpFEntAl.Value = Date + 60

    dtpFProduccion.Value = Date
    CalculaSemanayAño
    
    Dim rsSinAvances As ADODB.Recordset
    Set rsSinAvances = New ADODB.Recordset
    rsSinAvances.Open "Select sinavances from empresa", de.cn, adOpenKeyset, adLockPessimistic
    If rsSinAvances!sinavances = 1 Then
        chkSA.Value = 1
        chkSA.Enabled = False
    Else
        chkSA.Value = 0
        chkSA.Enabled = True
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    sprDisp.Width = Me.Width - 800
    sprSel.Width = Me.Width - 800
End Sub

Private Sub sprDisp_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error

    varRenSel = Row
    
    If Col = 14 Then
        Dim varTrans As Boolean

        With sprDisp
            .Col = 14
            .Row = Row
            'If .TypeButtonText = "Agregar" Then
                ' busco el lote que sigue, ya sea de la tabla de folios o busco el máximo de la tabla de programash
                Dim rsLote As ADODB.Recordset
                Dim rsMObra As ADODB.Recordset
                Dim rsProducto As ADODB.Recordset
                Dim rsPed As ADODB.Recordset
                Dim rsDetPed As ADODB.Recordset
                Dim rsCostos As ADODB.Recordset

                Set rsLote = New ADODB.Recordset
                Set rsMObra = New ADODB.Recordset
                Set rsProducto = New ADODB.Recordset
                Set rsPed = New ADODB.Recordset
                Set rsDetPed = New ADODB.Recordset
                Set rsCostos = New ADODB.Recordset

                Dim varLoteTemp As Double
                Dim varPedido As Double
                Dim varPrograma As Double
                Dim varRen As Integer
                Dim varEstilo As String
                Dim varCor As Integer
                Dim varComb As Long
                Dim varRenglon As String


                de.cn.BeginTrans
                varTrans = True

                rsLote.Open "select isnull(MAX(LoteTemp),0) + 1 as varLoteTemp from prelotificado ", de.cn, adOpenKeyset, adLockReadOnly

                .Col = 5: varPedido = Val(.Text)
                .Col = 6: varRen = Val(.Text)
                .Col = 8: varEstilo = Trim(.Text)
                .Col = 10: varCor = Val(.Text)
                .Col = 12: varComb = Val(.Text)

                ' verifico que el producto tenga consumos
                If rsProducto.State = 1 Then rsProducto.Close
                rsProducto.Open "select producto from DetPedidos  where Pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
                If rsProducto.RecordCount <= 0 Then MsgBox "Error al localizar el producto del pedido", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub

                If rsCostos.State = 1 Then rsCostos.Close
                rsCostos.Open "select * from ConsumosXPieza where Producto = " & rsProducto!producto, de.cn, adOpenKeyset, adLockReadOnly
                If rsCostos.RecordCount <= 0 Then
                    MsgBox "Producto " & rsProducto!producto & " sin consumos. No se permite su programación", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If

                ' verifico que el producto tenga costos de mano de obr
                If rsMObra.State = 1 Then rsMObra.Close
                rsMObra.Open "select * from MObra where producto = " & rsProducto!producto, de.cn, adOpenKeyset, adLockReadOnly
                If rsMObra.RecordCount <= 0 Then
                    MsgBox "Producto " & rsProducto!producto & " sin costo de mano de obra. ", vbExclamation, "Mensaje"
                End If

                ' verifico que no hayan cancelado el pedido
                rsPed.Open "select * from encpedidos where pedido = " & varPedido, de.cn, adOpenKeyset, adLockReadOnly
                If rsPed.RecordCount > 0 Then
                    If rsPed!Estatus <> "A" Then MsgBox "Pedido con estatus diferente a activo. Verifique estatus.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                End If

                ' verifico que no hayan cancelado el renglón de pedido
                rsDetPed.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
                If rsDetPed.RecordCount > 0 Then
                    If rsDetPed!Estatus <> "A" Then
                        MsgBox "Renglón de pedido con estatus diferente a activo. Verifique estatus.", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                End If


                ' actualizo el detalle del pedido
                de.cn.Execute "update detpedidos set prelotificado = 'SI' where pedido = " & varPedido & " and renglon = " & varRen
                
                ' inserto en prelotificado
                de.cn.Execute "insert prelotificado select " & rsLote!varLoteTemp & ", pedido, renglon " & _
                    ", p10, p105, p11, p115, p12, p125, p13, p135, p14, p145, p15, p155, p16, p165, p17, p175, p18, p185, p19, p195 " & _
                    ", p20, p205, p21, p215, p22, p225, p23, p235, p24, p245, p25, p255, p26, p265, p27, p275, p28, p285, p29, p295 " & _
                    ", p30, p305, p31, p315 " & _
                    ", TotPrsRen, 'NO' " & _
                    "From DetPedidos " & _
                    "where pedido = " & varPedido & " and renglon = " & varRen

                    
                de.cn.CommitTrans
                varTrans = False

                varRenglon = .Row

                LlenaDisponibles
                LlenaSeleccionados

                If varRenglon > .MaxRows Then varRenglon = varRenglon - 1
                .SetActiveCell 15, varRenglon

                SumaParesDisp
                SumaParesSel

                '.Col = 11
                '.TypeButtonText = "Agregado"
                '.ForeColor = vbRed
            'End If
        End With
        MostrarDist
        btnMostrar.SetFocus

    End If
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprSel_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    varRenSel = 0
    
    Dim rs As ADODB.Recordset
    Dim rsDetPed As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsDetPed = New ADODB.Recordset
    
    Dim varTrans As Boolean
    Dim varLoteTemp As Double
    Dim varPedido As Double
    Dim varRen As Integer
    
    varTrans = False

    If Col = 16 Then
        With sprSel
            .Row = Row
            .Col = 1: varLoteTemp = Val(.Text)
            .Col = 6: varPedido = Val(.Text)
            .Col = 7: varRen = Val(.Text)
            
            'If MsgBox("Desea quitar de la selección el pedido  :  " & varPedido & ",  renglón  :  " & varRenglon, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
            de.cn.BeginTrans
            varTrans = True
            
            ' valido el detalle del pedido
            If rsDetPed.State = 1 Then rsDetPed.Close
            rsDetPed.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
            If rsDetPed.RecordCount > 0 Then

                If rsDetPed!lotificado = "SI" Then
                    MsgBox "Renglón   " & varRen & "  delpedido   " & varPedido & "   ya lotificado, no se permite su modificación. Actualice los datos en pantalla. Proceso cancelado.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            End If
            
            
            If rs.State = 1 Then rs.Close
            ' recupero todos los pedidos y renglones contenidos en el lote temporal
            rs.Open "select * from prelotificado where lotetemp = " & varLoteTemp, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                rs.MoveFirst
                Do While Not rs.EOF
                    de.cn.Execute "update detpedidos set lotetemp = 0, prelotificado = 'NO' where pedido = " & rs!pedido & " and renglon = " & rs!renped
                    ' Para cuando se agruparon varios pedidos y renglones en un solo lote
                    de.cn.Execute "delete prelotificado where lotetemp = " & varLoteTemp
                    ' Para cuando se desglosa un renglón de un solo pedido en varios lotes
                    de.cn.Execute "delete prelotificado where pedido = " & rs!pedido & " and renped = " & rs!renped
                    rs.MoveNext
                Loop
            End If
            
            de.cn.CommitTrans
            varTrans = False

            varRen = .Row

            LlenaDisponibles
            LlenaSeleccionados

            If varRen > .MaxRows Then varRen = varRen - 1
            .SetActiveCell 15, varRen

            SumaParesDisp
            SumaParesSel
            MostrarDist
            btnMostrar.SetFocus
        End With
    End If
    'btnMostrar.SetFocus
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
'    If KeyAscii = 13 Then txtSemana.SetFocus: Exit Sub
    KeyAscii = 0
    'ValidaSoloEntero KeyAscii
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error

    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            If Trim(varcveAyuda) <> "" Then
                txtCliente = varcveAyuda
                lblCliente = varDescAyuda
                btnMostrar.SetFocus
            End If
        Else
            txtCliente_Validate True
        End If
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

    rs.Open "select * from clientes where cvecliente = '" & Trim(txtCliente) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
        btnMostrar.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub txtMaquilador_Change()
lblMaquilador = ""
End Sub

Private Sub txtMaquilador_KeyPress(KeyAscii As Integer)
 On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMaquilador) = "" Then
            varAyudaCatalogo = "MaquilasProd"
            varcveAyuda = ""
            varAyudaFiltro = ""
            frmAyudaCatalogos.Show 1
            txtMaquilador = varcveAyuda
        End If
        
        txtMaquilador_Validate True
        
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaquilador_Validate(Cancel As Boolean)
On Error GoTo error
    
    If Trim(txtMaquilador) = "" Then Exit Sub
    
    Dim rsM As ADODB.Recordset
    Set rsM = New ADODB.Recordset
    
    rsM.Open "select cveMaquilador as clave, Maquilador as descripcion from Maquiladoras where cveMaquilador = " & Val(txtMaquilador), de.cn, adOpenKeyset, adLockReadOnly
    If rsM.RecordCount > 0 Then
        'txtMaquilador = rs!Clave
        lblMaquilador = rsM!Descripcion
    Else
        MsgBox "No existe Maquiladora con esta clave", vbCritical, "Mensaje"
        txtMaquilador = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtPedido_Change()
    txtCliente = ""
End Sub

Private Sub txtPedido_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnMostrar.SetFocus: Exit Sub

    ValidaSoloEntero KeyAscii
End Sub



Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
'    If KeyAscii = 13 Then txtAño.SetFocus: Exit Sub
'    ValidaSoloEntero KeyAscii
End Sub
